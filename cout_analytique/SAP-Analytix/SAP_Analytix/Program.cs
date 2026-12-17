using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;
using SAPbobsCOM;
using SAPbouiCOM;

namespace SAP_Analytix
{
    /// <summary>
    /// Contient toutes les données analytiques récupérées depuis la fiche article (OITM) :
    /// - Valeur(s) UDF personnalisée(s) (code brut + code/libellé résolu via OOCR/OPRC)
    /// - Valeurs pour chacun des 5 axes analytiques SAP B1 (Dimensions 1 à 5 : OcrCode à OcrCode5)
    /// </summary>
    public class ItemAnalyticalData
    {
        public string CustomUdfValue { get; set; } = string.Empty;
        public string ResolvedOcrCode { get; set; } = string.Empty;
        public string ResolvedOcrName { get; set; } = string.Empty;

        // Tous les champs U_* analytiques trouvés sur OITM (Nom du champ -> Valeur)
        public Dictionary<string, string> AllUdfValues { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // Alias (OcrCode, OcrName) résolus pour chaque valeur brute rencontrée
        public Dictionary<string, string[]> ValueAliases { get; } = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);

        // Codes par axe analytique SAP (1 = OcrCode, 2 = OcrCode2, 3 = OcrCode3, 4 = OcrCode4, 5 = OcrCode5)
        public Dictionary<int, string> DimensionValues { get; } = new Dictionary<int, string>();

        public bool HasAnyValue =>
            !string.IsNullOrEmpty(CustomUdfValue) ||
            DimensionValues.Count > 0 ||
            AllUdfValues.Count > 0;
    }

    public static class Program
    {
        public static SAPbouiCOM.Application sboApplication;
        public static SAPbobsCOM.Company oCompany;

        // Mode interactif (true quand exécuté avec SAP B1 et la boucle WinForms, false en --selftest)
        private static bool _isInteractiveMode = false;

        // Garde anti-réentrance : empêche un événement déclenché par l'add-on de se re-déclencher
        private static bool _isProcessingEvent = false;

        // Mémorise le dernier article sélectionné via ChooseFromList par ligne
        private static string _lastSelectedItemCode = string.Empty;
        private static int _lastSelectedRow = -1;

        // =====================================================================
        // CACHES MÉMOIRE (éliminent les requêtes SQL et scans COM répétitifs)
        // =====================================================================

        private static readonly TimeSpan CostCenterCacheTtl = TimeSpan.FromMinutes(30);
        private static readonly TimeSpan ItemCacheTtl = TimeSpan.FromMinutes(2);
        private static readonly TimeSpan TypeLayoutTtl = TimeSpan.FromMinutes(60);
        private static readonly TimeSpan PendingVerificationTtl = TimeSpan.FromSeconds(12);
        private const int MaxItemCacheEntries = 2000;

        private sealed class CostCenterEntry
        {
            public string Code;
            public string Name;
            public int DimCode;
        }

        private sealed class CachedItemEntry
        {
            public ItemAnalyticalData Data;
            public DateTime CachedAtUtc;
        }

        private sealed class FormColumnLayout
        {
            public readonly Dictionary<int, string> DimensionColumns = new Dictionary<int, string>();
            public readonly Dictionary<string, bool> CheckedMatrixColumns = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, List<Tuple<string, string>>> ComboValidValuesCache = new Dictionary<string, List<Tuple<string, string>>>(StringComparer.OrdinalIgnoreCase);
            public bool CustomUdfChecked;
            public string CustomUdfColumn = string.Empty;
            public bool FullScanCompleted;
            public DateTime CachedAtUtc = DateTime.UtcNow;
        }

        private sealed class PendingRowVerification
        {
            public string FormUID;
            public string FormTypeEx;
            public int Row;
            public string ItemCode;
            public DateTime CreatedAtUtc;
            public int RetryCount;
            public bool FromValidate;
        }

        private enum WriteCellOutcome
        {
            Failed,
            CellNotEditable,
            AlreadyUpToDate,
            Written
        }

        // Cache des colonnes analytiques réellement présentes dans OITM (découvertes 1 seule fois via CUFD)
        private static bool _oitmSchemaInitialized = false;
        private static List<string> _oitmAnalyticalColumns = null;

        // Cache global OOCR + OPRC (centres de coûts / règles de répartition)
        private static bool _costCenterCacheLoaded = false;
        private static DateTime _costCenterCacheLoadedAtUtc = DateTime.MinValue;
        private static readonly Dictionary<string, CostCenterEntry> _costCenterByKey =
            new Dictionary<string, CostCenterEntry>(StringComparer.OrdinalIgnoreCase);

        // Valeurs déjà recherchées en base et introuvables dans OOCR/OPRC (évite de rejouer 2 requêtes SQL à chaque article)
        private static readonly HashSet<string> _costCenterMisses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // Cache court par ItemCode
        private static readonly Dictionary<string, CachedItemEntry> _itemAnalyticalCache =
            new Dictionary<string, CachedItemEntry>(StringComparer.OrdinalIgnoreCase);

        // Cache des colonnes analytiques découvertes par FormUID (évite de scanner les ~150 colonnes à chaque ligne)
        private static readonly Dictionary<string, FormColumnLayout> _formColumnCache =
            new Dictionary<string, FormColumnLayout>(StringComparer.Ordinal);

        // Modèle de colonnes validé par type de formulaire (FormTypeEx) : réutilisé par tous les nouveaux documents du même type
        // => le scan COM des colonnes n'est fait qu'une seule fois par type de document et non à chaque nouvelle fenêtre.
        private static readonly Dictionary<string, FormColumnLayout> _typeLayoutTemplates =
            new Dictionary<string, FormColumnLayout>(StringComparer.OrdinalIgnoreCase);

        // Vérification et écriture différée hors callback COM ItemEvent (évite le blocage de réentrance SAP de ~2.5s)
        private static readonly Dictionary<string, PendingRowVerification> _pendingVerifications =
            new Dictionary<string, PendingRowVerification>(StringComparer.Ordinal);
        private static readonly object _pendingLock = new object();
        private static System.Windows.Forms.Timer _verificationTimer;
        private static Control _uiDispatcher;

        // Journalisation asynchrone non-bloquante (ne fige jamais le thread UI de SAP)
        private static readonly ConcurrentQueue<string> _logQueue = new ConcurrentQueue<string>();
        private static int _logFlushScheduled = 0;

        // Colonnes UDF personnalisées candidates sur les lignes de documents
        public static readonly string[] CandidateCustomUdfCols = new string[]
        {
            "U_DocAnalytique",
            "U_Analytique",
            "U_CodeAnalytique",
            "U_CentreCout"
        };

        // Correspondance des 5 axes analytiques SAP Business One dans la matrice des lignes (UIDs UI API & Alias DB)
        public static readonly Dictionary<int, string[]> DimensionColumnCandidates = new Dictionary<int, string[]>
        {
            // Axe 1 (OcrCode)
            { 1, new[] { "2004", "110000109", "OcrCode" } },
            // Axe 2 (OcrCode2)
            { 2, new[] { "2005", "110000110", "10001066", "OcrCode2" } },
            // Axe 3 (OcrCode3 - ex: Direction commerciale)
            { 3, new[] { "2006", "110000111", "10001068", "OcrCode3" } },
            // Axe 4 (OcrCode4 - ex: Maintenance)
            { 4, new[] { "2007", "110000112", "10001070", "OcrCode4" } },
            // Axe 5 (OcrCode5 - ex: Support)
            { 5, new[] { "2008", "110000113", "10001072", "OcrCode5" } }
        };

        // Liste globale pour compatibilité ascendante
        public static readonly string[] CandidateCostCenterCols = new string[]
        {
            "U_DocAnalytique",
            "U_Analytique",
            "U_CodeAnalytique",
            "U_CentreCout",
            "110000109", "2004",
            "110000110", "2005", "10001066",
            "110000111", "2006", "10001068",
            "110000112", "2007", "10001070",
            "110000113", "2008", "10001072"
        };

        // Configuration des formulaires gérés avec leurs paramètres (Codes FormTypeEx UI API + fallback ObjectType)
        public static readonly Dictionary<string, FormConfig> FormConfigurations = new Dictionary<string, FormConfig>
        {
            // Commandes clients (ORDR - FormTypeEx 139)
            { "139", new FormConfig { FormType = "139", FormName = "Commande Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "17",  new FormConfig { FormType = "17",  FormName = "Commande Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Commandes fournisseurs (OPOR - FormTypeEx 142)
            { "142", new FormConfig { FormType = "142", FormName = "Commande Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "22",  new FormConfig { FormType = "22",  FormName = "Commande Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Réception de marchandises / Entrée de marchandises OPOR (OPDN - FormTypeEx 143)
            { "143", new FormConfig { FormType = "143", FormName = "Réception de Marchandises", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "20",  new FormConfig { FormType = "20",  FormName = "Réception de Marchandises", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Livraison client (ODLN - FormTypeEx 140)
            { "140", new FormConfig { FormType = "140", FormName = "Livraison Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "15",  new FormConfig { FormType = "15",  FormName = "Livraison Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "16",  new FormConfig { FormType = "16",  FormName = "Retour / Livraison", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Facture client (OINV - FormTypeEx 133)
            { "133", new FormConfig { FormType = "133", FormName = "Facture Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "13",  new FormConfig { FormType = "13",  FormName = "Facture Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Facture fournisseur (OPCH - FormTypeEx 141)
            { "141", new FormConfig { FormType = "141", FormName = "Facture Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "18",  new FormConfig { FormType = "18",  FormName = "Facture Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },

            // Offres & Demandes d'achat / Devis / Avoirs / Sorties & Entrées de stock
            { "149", new FormConfig { FormType = "149", FormName = "Devis Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "179", new FormConfig { FormType = "179", FormName = "Avoir Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "180", new FormConfig { FormType = "180", FormName = "Retour Client", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "181", new FormConfig { FormType = "181", FormName = "Avoir Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "182", new FormConfig { FormType = "182", FormName = "Retour Marchandises Fournisseur", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "720", new FormConfig { FormType = "720", FormName = "Sortie de Marchandises", MatrixUID = "13", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "721", new FormConfig { FormType = "721", FormName = "Entrée de Marchandises", MatrixUID = "13", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "1470000200", new FormConfig { FormType = "1470000200", FormName = "Demande d'Achat", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } },
            { "540000988",  new FormConfig { FormType = "540000988",  FormName = "Offre d'Achat", MatrixUID = "38", ItemCodeCol = "1", CostCenterCol = "U_DocAnalytique" } }
        };

        private static string _resolvedLogPath;
        private static string LogFilePath => _resolvedLogPath ?? Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SAP_Analytix_debug.log");

        /// <summary>
        /// Réinitialise tous les caches en mémoire (utile au changement de société et pour les tests unitaires).
        /// </summary>
        public static void ResetCaches()
        {
            _oitmSchemaInitialized = false;
            _oitmAnalyticalColumns = null;
            _costCenterCacheLoaded = false;
            _costCenterCacheLoadedAtUtc = DateTime.MinValue;
            _costCenterByKey.Clear();
            _costCenterMisses.Clear();
            _itemAnalyticalCache.Clear();
            _formColumnCache.Clear();
            _typeLayoutTemplates.Clear();
            lock (_pendingLock)
            {
                _pendingVerifications.Clear();
            }
            _lastSelectedItemCode = string.Empty;
            _lastSelectedRow = -1;
            _isProcessingEvent = false;
        }

        public static void Log(string message)
        {
            try
            {
                string entry = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}] {message}";
                if (_isInteractiveMode)
                {
                    Trace.WriteLine(entry);
                    try { Console.WriteLine(entry); } catch { }
                }
                _logQueue.Enqueue(entry);
                if (Interlocked.CompareExchange(ref _logFlushScheduled, 1, 0) == 0)
                {
                    ThreadPool.QueueUserWorkItem(_ => FlushLogQueue());
                }
            }
            catch
            {
                // Ignorer les erreurs de mise en file du journal
            }
        }

        private static void FlushLogQueue()
        {
            try
            {
                var sb = new StringBuilder();
                while (_logQueue.TryDequeue(out string line))
                {
                    sb.AppendLine(line);
                }

                if (sb.Length > 0)
                {
                    string text = sb.ToString();
                    try
                    {
                        File.AppendAllText(LogFilePath, text);
                    }
                    catch
                    {
                        // Si le dossier d'installation (ex: Program Files) est en lecture seule pour un utilisateur non-admin,
                        // on bascule automatiquement vers %LOCALAPPDATA%\SAP_Analytix\SAP_Analytix_debug.log
                        string localDir = Path.Combine(
                            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                            "SAP_Analytix");
                        Directory.CreateDirectory(localDir);
                        _resolvedLogPath = Path.Combine(localDir, "SAP_Analytix_debug.log");
                        File.AppendAllText(_resolvedLogPath, text);
                    }
                }
            }
            catch
            {
                // Ignorer les erreurs d'écriture disque
            }
            finally
            {
                Interlocked.Exchange(ref _logFlushScheduled, 0);
                if (!_logQueue.IsEmpty && Interlocked.CompareExchange(ref _logFlushScheduled, 1, 0) == 0)
                {
                    ThreadPool.QueueUserWorkItem(_ => FlushLogQueue());
                }
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                // Mode d'auto-test hors-ligne pour valider toute la logique C# sans SAP ouvert
                if (args != null && args.Length > 0 && args[0] == "--selftest")
                {
                    _isInteractiveMode = false;
                    Environment.ExitCode = SelfTestRunner.RunAllTests();
                    return;
                }

                _isInteractiveMode = true;
                Log("Démarrage de SAP_Analytix (Optimisé : EventFilters + Caches mémoire + Multi-axes 1 à 5)...");

                // 1. Récupération de la chaîne de connexion passée par SAP B1
                string connectionString = string.Empty;
                string[] cmdArgs = Environment.GetCommandLineArgs();

                if (cmdArgs.Length > 1 && !string.IsNullOrWhiteSpace(cmdArgs[1]))
                {
                    connectionString = cmdArgs[1];
                }
                else
                {
                    // Chaîne de connexion par défaut pour l'environnement de développement SAP B1 Studio
                    connectionString = "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056";
                }

                // 2. Connexion à l'UI API
                SboGuiApi sboGuiApi = new SboGuiApi();
                try
                {
                    sboGuiApi.Connect(connectionString);
                }
                catch (Exception ex)
                {
                    Log("Échec connexion UI API : " + ex.Message);
                    MessageBox.Show(
                        "Impossible de se connecter au client SAP Business One.\n" +
                        "Veuillez vous assurer que SAP Business One est ouvert et en cours d'exécution.\n\nDétail : " + ex.Message,
                        "SAP_Analytix - Connexion impossible",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                sboApplication = sboGuiApi.GetApplication(-1);

                // 3. Connexion à la DI API (via Single Sign-On avec l'application UI)
                oCompany = (SAPbobsCOM.Company)sboApplication.Company.GetDICompany();

                if (oCompany == null || !oCompany.Connected)
                {
                    Log("Échec connexion DI API.");
                    sboApplication.StatusBar.SetText(
                        "SAP_Analytix : Impossible d'établir la connexion DI-API.",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error);
                    return;
                }

                Log($"Connecté à la société : {oCompany.CompanyName} ({oCompany.CompanyDB}) | Utilisateur : {oCompany.UserName}");

                // 4. Préchargement des métadonnées OITM (CUFD) et du référentiel OOCR/OPRC en mémoire
                EnsureOitmSchemaLoaded();
                EnsureCostCenterCacheLoaded(forceRefresh: true);

                // 5. Filtrage natif SAP B1 (indispensable pour éviter les ralentissements UI globaux)
                ConfigureEventFilters();

                // 6. Initialisation du timer STA de vérification post-CFL (80ms)
                InitializeVerificationTimer();

                // 7. Abonnement aux événements UI et Cycle de vie de l'application
                sboApplication.ItemEvent += new _IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
                sboApplication.AppEvent += new _IApplicationEvents_AppEventEventHandler(SBO_Application_AppEvent);

                sboApplication.StatusBar.SetText(
                    "SAP_Analytix connecté avec succès (Gestion analytique optimisée active)",
                    BoMessageTime.bmt_Short,
                    BoStatusBarMessageType.smt_Success);

                // Démarrage de la boucle de messages Windows
                System.Windows.Forms.Application.Run();
            }
            catch (Exception ex)
            {
                Log("Erreur critique Main : " + ex);
                MessageBox.Show("Erreur critique SAP_Analytix : " + ex.Message, "Erreur", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                CleanupResources();
            }
        }

        /// <summary>
        /// Configure le filtre d'événements UI API directement côté client SAP Business One.
        /// Sans ce filtre, SAP envoie 100 % des événements de toute l'application en COM RPC synchrone.
        /// </summary>
        private static void ConfigureEventFilters()
        {
            EventFilters oFilters = null;
            try
            {
                oFilters = new EventFilters();

                BoEventTypes[] watchedEvents = new[]
                {
                    BoEventTypes.et_CHOOSE_FROM_LIST,
                    BoEventTypes.et_VALIDATE,
                    BoEventTypes.et_FORM_CLOSE
                };

                foreach (BoEventTypes evtType in watchedEvents)
                {
                    EventFilter oFilter = null;
                    try
                    {
                        oFilter = oFilters.Add(evtType);
                        foreach (string formType in FormConfigurations.Keys)
                        {
                            oFilter.AddEx(formType);
                        }
                    }
                    finally
                    {
                        ReleaseCom(ref oFilter);
                    }
                }

                sboApplication.SetFilter(oFilters);
                Log($"EventFilters SAP B1 configurés ({watchedEvents.Length} types d'événements, {FormConfigurations.Count} formulaires).");
            }
            catch (Exception ex)
            {
                Log("Avertissement ConfigureEventFilters : " + ex.Message);
            }
            finally
            {
                ReleaseCom(ref oFilters);
            }
        }

        private static void InitializeVerificationTimer()
        {
            if (!_isInteractiveMode)
                return;

            // Crée un handle Win32 léger sur le thread STA principal pour garantir que le Timer WinForms
            // tourne toujours sur la pompe de messages principale (même quand armé depuis un thread RPC COM).
            _uiDispatcher = new Control();
            IntPtr _ = _uiDispatcher.Handle;

            _verificationTimer = new System.Windows.Forms.Timer
            {
                Interval = 40
            };
            _verificationTimer.Tick += VerificationTimer_Tick;
        }

        private static void StartTimerOnUiThread(int intervalMs)
        {
            if (!_isInteractiveMode || _verificationTimer == null)
                return;

            int safeInterval = Math.Max(15, intervalMs);
            void Arm()
            {
                if (_verificationTimer == null)
                    return;
                _verificationTimer.Stop();
                _verificationTimer.Interval = safeInterval;
                _verificationTimer.Start();
            }

            try
            {
                if (_uiDispatcher != null && _uiDispatcher.IsHandleCreated && _uiDispatcher.InvokeRequired)
                {
                    _uiDispatcher.BeginInvoke((MethodInvoker)Arm);
                }
                else
                {
                    Arm();
                }
            }
            catch
            {
                // Ignorer si l'application est en cours de fermeture
            }
        }

        private static void SchedulePostCflVerification(string formUID, string formTypeEx, int row, string itemCode, int delayMs = 800, int retryCount = 0, bool fromValidate = false)
        {
            string key = BuildPendingKey(formUID, row);
            lock (_pendingLock)
            {
                DateTime createdAt = DateTime.UtcNow;
                if (retryCount > 0 && _pendingVerifications.TryGetValue(key, out PendingRowVerification existing))
                {
                    createdAt = existing.CreatedAtUtc;
                }

                _pendingVerifications[key] = new PendingRowVerification
                {
                    FormUID = formUID,
                    FormTypeEx = formTypeEx,
                    Row = row,
                    ItemCode = itemCode,
                    CreatedAtUtc = createdAt,
                    RetryCount = retryCount,
                    FromValidate = fromValidate
                };
            }

            StartTimerOnUiThread(delayMs);
        }

        private static string BuildPendingKey(string formUID, int row) => $"{formUID}#{row}";

        private static bool TryGetPendingVerification(string formUID, int row, out PendingRowVerification pending)
        {
            string key = BuildPendingKey(formUID, row);
            lock (_pendingLock)
            {
                if (_pendingVerifications.TryGetValue(key, out pending))
                {
                    if ((DateTime.UtcNow - pending.CreatedAtUtc) <= PendingVerificationTtl)
                        return true;

                    _pendingVerifications.Remove(key);
                    pending = null;
                }
            }
            return false;
        }

        private static bool HasPendingVerification(string formUID, int row)
        {
            return TryGetPendingVerification(formUID, row, out _);
        }

        private static void ClearPendingVerification(string formUID, int row)
        {
            lock (_pendingLock)
            {
                _pendingVerifications.Remove(BuildPendingKey(formUID, row));
            }
        }

        private static void ClearFormState(string formUID)
        {
            if (string.IsNullOrEmpty(formUID))
                return;

            _formColumnCache.Remove(formUID);

            lock (_pendingLock)
            {
                if (_pendingVerifications.Count > 0)
                {
                    var keysToRemove = new List<string>();
                    string prefix = formUID + "#";
                    foreach (string key in _pendingVerifications.Keys)
                    {
                        if (key.StartsWith(prefix, StringComparison.Ordinal))
                            keysToRemove.Add(key);
                    }
                    foreach (string key in keysToRemove)
                    {
                        _pendingVerifications.Remove(key);
                    }
                }
            }
        }

        /// <summary>
        /// Applique les codes analytiques sur le thread STA principal, en dehors du callback synchrone ItemEvent
        /// afin d'éviter la double re-validation COM de Col=1 (~2.5 s) et l'erreur "Form item is not editable" pendant CFL.
        /// </summary>
        private static void VerificationTimer_Tick(object sender, EventArgs e)
        {
            if (_verificationTimer != null)
                _verificationTimer.Stop();

            if (sboApplication == null)
                return;

            if (_isProcessingEvent)
            {
                StartTimerOnUiThread(40);
                return;
            }

            List<PendingRowVerification> snapshot;
            lock (_pendingLock)
            {
                if (_pendingVerifications.Count == 0)
                    return;

                snapshot = new List<PendingRowVerification>(_pendingVerifications.Values);
                _pendingVerifications.Clear();
            }

            var groupedByForm = new Dictionary<string, List<PendingRowVerification>>(StringComparer.Ordinal);
            DateTime now = DateTime.UtcNow;
            foreach (PendingRowVerification item in snapshot)
            {
                if ((now - item.CreatedAtUtc) > PendingVerificationTtl)
                    continue;

                if (!groupedByForm.TryGetValue(item.FormUID, out List<PendingRowVerification> list))
                {
                    list = new List<PendingRowVerification>();
                    groupedByForm[item.FormUID] = list;
                }
                list.Add(item);
            }

            var retryItems = new List<PendingRowVerification>();
            var waitingForValidateItems = new List<PendingRowVerification>();

            _isProcessingEvent = true;
            try
            {
                foreach (KeyValuePair<string, List<PendingRowVerification>> formGroup in groupedByForm)
                {
                    string formUID = formGroup.Key;
                    List<PendingRowVerification> rows = formGroup.Value;
                    if (rows.Count == 0 || !FormConfigurations.TryGetValue(rows[0].FormTypeEx, out FormConfig config))
                        continue;

                    Stopwatch swDeferred = Stopwatch.StartNew();
                    SAPbouiCOM.Form oForm = null;
                    SAPbouiCOM.Matrix oMatrix = null;
                    bool batchFrozen = false;
                    try
                    {
                        oForm = sboApplication.Forms.Item(formUID);
                        oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(config.MatrixUID).Specific;
                        int rowCount = oMatrix.RowCount;

                        if (rows.Count > 1)
                        {
                            batchFrozen = TryFreezeForm(oForm, true);
                        }

                        foreach (PendingRowVerification entry in rows)
                        {
                            if (entry.Row <= 0 || entry.Row > rowCount)
                            {
                                if (entry.RetryCount < 3 && (DateTime.UtcNow - entry.CreatedAtUtc) <= PendingVerificationTtl)
                                {
                                    entry.RetryCount++;
                                    retryItems.Add(entry);
                                }
                                else if ((DateTime.UtcNow - entry.CreatedAtUtc) <= PendingVerificationTtl)
                                {
                                    waitingForValidateItems.Add(entry);
                                }
                                continue;
                            }

                            ItemAnalyticalData data = GetAnalyticalDataFromItem(entry.ItemCode);
                            if (data != null && data.HasAnyValue)
                            {
                                ApplyAnalyticalDataToRowInternal(
                                    formUID,
                                    oForm,
                                    oMatrix,
                                    config,
                                    entry.Row,
                                    data,
                                    BoEventTypes.et_VALIDATE,
                                    emitStatusIfAlreadySet: false,
                                    alreadyFrozen: batchFrozen,
                                    out bool hadNonEditableCell);

                                if (hadNonEditableCell)
                                {
                                    // Si on vient de et_VALIDATE et que la cellule est encore verrouillée, on retente 3 fois ;
                                    // si on vient seulement du CFL, on laisse l'entrée en attente pour et_VALIDATE sans spammer COM.
                                    if (entry.FromValidate && entry.RetryCount < 3 && (DateTime.UtcNow - entry.CreatedAtUtc) <= PendingVerificationTtl)
                                    {
                                        entry.RetryCount++;
                                        retryItems.Add(entry);
                                    }
                                    else if (!entry.FromValidate && (DateTime.UtcNow - entry.CreatedAtUtc) <= PendingVerificationTtl)
                                    {
                                        waitingForValidateItems.Add(entry);
                                    }
                                    else if (entry.FromValidate)
                                    {
                                        string lockMsg = $"SAP_Analytix [{config.FormName}] ligne {entry.Row} : colonne analytique non modifiable par cet utilisateur.";
                                        Log(lockMsg);
                                        sboApplication?.StatusBar?.SetText(lockMsg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                                    }
                                }
                            }
                        }

                        swDeferred.Stop();
                        if (_isInteractiveMode)
                        {
                            Log($"[PERF] DeferredApply Form={config.FormType} Rows={rows.Count} Retries={retryItems.Count} WaitingValidate={waitingForValidateItems.Count} Total={swDeferred.ElapsedMilliseconds}ms");
                        }
                    }
                    catch (Exception ex)
                    {
                        Log($"Avertissement DeferredApply Form={formUID} : {ex.Message}");
                    }
                    finally
                    {
                        if (batchFrozen)
                        {
                            TryFreezeForm(oForm, false);
                        }
                        ReleaseCom(ref oMatrix);
                        ReleaseCom(ref oForm);
                    }
                }
            }
            finally
            {
                _isProcessingEvent = false;
            }

            if (waitingForValidateItems.Count > 0 || retryItems.Count > 0)
            {
                lock (_pendingLock)
                {
                    foreach (PendingRowVerification w in waitingForValidateItems)
                    {
                        string key = BuildPendingKey(w.FormUID, w.Row);
                        if (!_pendingVerifications.ContainsKey(key))
                        {
                            _pendingVerifications[key] = w;
                        }
                    }
                    foreach (PendingRowVerification retry in retryItems)
                    {
                        string key = BuildPendingKey(retry.FormUID, retry.Row);
                        if (!_pendingVerifications.ContainsKey(key))
                        {
                            _pendingVerifications[key] = retry;
                        }
                    }
                }
                if (retryItems.Count > 0)
                {
                    StartTimerOnUiThread(150);
                }
            }
        }

        /// <summary>
        /// Gestion des événements du cycle de vie de SAP Business One (fermeture, changement de société)
        /// </summary>
        public static void SBO_Application_AppEvent(BoAppEventTypes EventType)
        {
            switch (EventType)
            {
                case BoAppEventTypes.aet_ShutDown:
                case BoAppEventTypes.aet_CompanyChanged:
                case BoAppEventTypes.aet_LanguageChanged:
                case BoAppEventTypes.aet_ServerTerminition:
                    ResetCaches();
                    System.Windows.Forms.Application.Exit();
                    break;
            }
        }

        /// <summary>
        /// Gestion des événements UI sur les formulaires
        /// </summary>
        public static void SBO_Application_ItemEvent(string FormUID, ref ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal == null || pVal.BeforeAction)
                    return;

                // Nettoyage immédiat du cache de colonnes à la fermeture d'un document
                if (pVal.EventType == BoEventTypes.et_FORM_CLOSE)
                {
                    ClearFormState(FormUID);
                    return;
                }

                // Évite toute réentrance déclenchée par les écritures de l'add-on lui-même
                if (_isProcessingEvent)
                    return;

                if (string.IsNullOrEmpty(pVal.FormTypeEx) || !FormConfigurations.TryGetValue(pVal.FormTypeEx, out FormConfig config))
                {
                    if (_isInteractiveMode && pVal.EventType == BoEventTypes.et_CHOOSE_FROM_LIST)
                    {
                        Log($"[DIAG] Formulaire non géré ignoré : FormTypeEx='{pVal.FormTypeEx}' ItemUID='{pVal.ItemUID}' Col='{pVal.ColUID}' Row={pVal.Row}");
                    }
                    return;
                }

                if (pVal.ItemUID != config.MatrixUID || pVal.Row <= 0)
                    return;

                bool isItemColumn = (pVal.ColUID == config.ItemCodeCol || pVal.ColUID == "3");
                if (!isItemColumn)
                    return;

                bool isCflEvent = pVal.EventType == BoEventTypes.et_CHOOSE_FROM_LIST;
                bool hasPending = pVal.EventType == BoEventTypes.et_VALIDATE && HasPendingVerification(FormUID, pVal.Row);
                bool isValidateEvent =
                    pVal.EventType == BoEventTypes.et_VALIDATE &&
                    (pVal.ItemChanged || hasPending);

                // On ne déclenche PLUS sur et_LOST_FOCUS (cause majeure de freezes à la navigation)
                if (!isCflEvent && !isValidateEvent)
                {
                    if (_isInteractiveMode && pVal.EventType == BoEventTypes.et_VALIDATE)
                    {
                        Log($"[DIAG] et_VALIDATE ignoré sur Col={pVal.ColUID} Row={pVal.Row} (ItemChanged={pVal.ItemChanged}, Pending={hasPending})");
                    }
                    return;
                }

                _isProcessingEvent = true;
                Stopwatch swTotal = Stopwatch.StartNew();
                long dbMs = 0;

                SAPbouiCOM.Form oForm = null;
                SAPbouiCOM.Matrix oMatrix = null;
                SAPbouiCOM.EditText oEditItem = null;

                try
                {
                    oForm = sboApplication.Forms.Item(FormUID);
                    oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(config.MatrixUID).Specific;

                    int rowCount = oMatrix.RowCount;
                    if (pVal.Row > rowCount)
                        return;

                    // Liste des couples (Ligne, CodeArticle) à traiter (supporte la sélection multiple dans CFL)
                    var rowsToProcess = new List<Tuple<int, string>>();

                    if (isCflEvent)
                    {
                        try
                        {
                            IChooseFromListEvent oCFLEvento = (IChooseFromListEvent)pVal;
                            DataTable oDataTable = oCFLEvento.SelectedObjects;
                            if (oDataTable != null && oDataTable.Rows != null && oDataTable.Rows.Count > 0)
                            {
                                int selectedCount = oDataTable.Rows.Count;
                                for (int idx = 0; idx < selectedCount; idx++)
                                {
                                    int targetRow = pVal.Row + idx;
                                    string selectedCode = Convert.ToString(oDataTable.GetValue("ItemCode", idx))?.Trim() ?? string.Empty;
                                    if (!string.IsNullOrEmpty(selectedCode))
                                    {
                                        rowsToProcess.Add(Tuple.Create(targetRow, selectedCode));
                                    }
                                }

                                if (rowsToProcess.Count > 0)
                                {
                                    _lastSelectedRow = rowsToProcess[0].Item1;
                                    _lastSelectedItemCode = rowsToProcess[0].Item2;
                                }
                            }
                        }
                        catch
                        {
                            // Fallback sur la lecture de la cellule ci-dessous
                        }
                    }

                    // Fallback lecture cellule si pas de CFL ou CFL vide
                    if (rowsToProcess.Count == 0)
                    {
                        string itemCode = string.Empty;
                        try
                        {
                            oEditItem = (SAPbouiCOM.EditText)oMatrix.GetCellSpecific(config.ItemCodeCol, pVal.Row);
                            itemCode = oEditItem?.Value != null ? oEditItem.Value.Trim() : string.Empty;
                        }
                        catch
                        {
                            // Ignorer
                        }

                        if (string.IsNullOrEmpty(itemCode) && TryGetPendingVerification(FormUID, pVal.Row, out PendingRowVerification pendingRow) && !string.IsNullOrEmpty(pendingRow.ItemCode))
                        {
                            itemCode = pendingRow.ItemCode;
                        }

                        if (string.IsNullOrEmpty(itemCode) && _lastSelectedRow == pVal.Row && !string.IsNullOrEmpty(_lastSelectedItemCode))
                        {
                            itemCode = _lastSelectedItemCode;
                        }

                        if (!string.IsNullOrEmpty(itemCode))
                        {
                            rowsToProcess.Add(Tuple.Create(pVal.Row, itemCode));
                        }
                    }

                    if (rowsToProcess.Count == 0)
                        return;

                    // Pré-résolution des données analytiques (quasi instantané grâce aux caches)
                    Stopwatch swDb = Stopwatch.StartNew();
                    var resolvedRows = new List<Tuple<int, string, ItemAnalyticalData>>(rowsToProcess.Count);
                    foreach (Tuple<int, string> pair in rowsToProcess)
                    {
                        int targetRow = pair.Item1;
                        string itemCode = pair.Item2;
                        ItemAnalyticalData analyticalData = GetAnalyticalDataFromItem(itemCode);

                        if (analyticalData == null || !analyticalData.HasAnyValue)
                        {
                            ClearPendingVerification(FormUID, targetRow);
                            if (rowsToProcess.Count == 1)
                            {
                                string msg = $"SAP_Analytix : Aucun code analytique défini sur l'article '{itemCode}'.";
                                Log(msg);
                                sboApplication.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                            }
                            continue;
                        }

                        resolvedRows.Add(Tuple.Create(targetRow, itemCode, analyticalData));
                    }
                    swDb.Stop();
                    dbMs = swDb.ElapsedMilliseconds;

                    if (resolvedRows.Count == 0)
                        return;

                    // Mode interactif SAP B1 :
                    // 1) Précharge le mapping XML des colonnes du formulaire en 1 seul appel COM (~15 ms au lieu de 2 300 ms)
                    // 2) Planifie l'écriture sur le thread STA principal HORS du callback ItemEvent :
                    //    - évite l'échec "Form item is not editable" pendant et_CHOOSE_FROM_LIST (ligne non encore créée par SAP)
                    //    - évite le gel de réentrance COM (~2,5 s) provoqué par la modification d'une autre cellule pendant et_VALIDATE de Col=1
                    if (_isInteractiveMode && _uiDispatcher != null)
                    {
                        FormColumnLayout prewarmLayout = GetOrCreateFormLayout(FormUID, config.FormType);
                        EnsureFormLayoutFromXml(oForm, config.MatrixUID, prewarmLayout, config.CostCenterCol, config.FormType);

                        int pendingCount;
                        lock (_pendingLock)
                        {
                            pendingCount = _pendingVerifications.Count;
                        }

                        int delayMs = isCflEvent
                            ? 800
                            : ((resolvedRows.Count > 1 || pendingCount > 1) ? 50 : 15);

                        foreach (Tuple<int, string, ItemAnalyticalData> item in resolvedRows)
                        {
                            SchedulePostCflVerification(FormUID, pVal.FormTypeEx, item.Item1, item.Item2, delayMs: delayMs, fromValidate: !isCflEvent);
                        }

                        swTotal.Stop();
                        Log($"[PERF] Evt={pVal.EventType} Form={pVal.FormTypeEx} Row={pVal.Row} Rows={resolvedRows.Count} Prewarm+Schedule={swTotal.ElapsedMilliseconds}ms (DB/Cache={dbMs}ms, Delay={delayMs}ms)");
                        return;
                    }

                    // Si plusieurs lignes (multi-sélection CFL), on fige le formulaire une seule fois pour tout le lot
                    bool batchFreeze = resolvedRows.Count > 1;
                    bool batchFrozen = false;
                    try
                    {
                        if (batchFreeze)
                        {
                            batchFrozen = TryFreezeForm(oForm, true);
                        }

                        foreach (Tuple<int, string, ItemAnalyticalData> item in resolvedRows)
                        {
                            if (item.Item1 <= rowCount)
                            {
                                ApplyAnalyticalDataToRowInternal(
                                    FormUID,
                                    oForm,
                                    oMatrix,
                                    config,
                                    item.Item1,
                                    item.Item3,
                                    pVal.EventType,
                                    emitStatusIfAlreadySet: false,
                                    alreadyFrozen: batchFrozen,
                                    out _);
                            }

                            if (isCflEvent)
                            {
                                SchedulePostCflVerification(FormUID, pVal.FormTypeEx, item.Item1, item.Item2);
                            }
                            else
                            {
                                ClearPendingVerification(FormUID, item.Item1);
                            }
                        }
                    }
                    finally
                    {
                        if (batchFrozen)
                        {
                            TryFreezeForm(oForm, false);
                        }
                    }

                    swTotal.Stop();
                    if (_isInteractiveMode)
                    {
                        Log($"[PERF] Evt={pVal.EventType} Form={pVal.FormTypeEx} Row={pVal.Row} Col={pVal.ColUID} Rows={resolvedRows.Count} Total={swTotal.ElapsedMilliseconds}ms (DB/Cache={dbMs}ms, Ecriture={swTotal.ElapsedMilliseconds - dbMs}ms)");
                    }
                }
                catch (Exception ex)
                {
                    Log($"Erreur SBO_Application_ItemEvent (Form={pVal.FormTypeEx}, Row={pVal.Row}) : {ex}");
                    sboApplication.StatusBar.SetText(
                        $"SAP_Analytix - Erreur ligne {pVal.Row} : {ex.Message}",
                        BoMessageTime.bmt_Short,
                        BoStatusBarMessageType.smt_Error);
                }
                finally
                {
                    ReleaseCom(ref oEditItem);
                    ReleaseCom(ref oMatrix);
                    ReleaseCom(ref oForm);
                    _isProcessingEvent = false;
                }
            }
            catch (Exception ex)
            {
                _isProcessingEvent = false;
                Log("Erreur globale ItemEvent : " + ex.Message);
                sboApplication?.StatusBar?.SetText("Erreur Add-on : " + ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
        }

        private static bool TryFreezeForm(SAPbouiCOM.Form oForm, bool freeze)
        {
            if (oForm == null)
                return false;
            try
            {
                oForm.Freeze(freeze);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Applique les codes analytiques de l'article sur les colonnes correspondantes (Axes 1 à 5 + UDF) de la ligne.
        /// Signature publique conservée pour compatibilité.
        /// </summary>
        public static bool ApplyAnalyticalDataToRow(
            SAPbouiCOM.Form oForm,
            SAPbouiCOM.Matrix oMatrix,
            FormConfig config,
            int row,
            ItemAnalyticalData data,
            BoEventTypes eventType)
        {
            string formUID = string.Empty;
            try
            {
                formUID = oForm?.UniqueID ?? string.Empty;
            }
            catch
            {
                formUID = string.Empty;
            }

            return ApplyAnalyticalDataToRowInternal(
                formUID,
                oForm,
                oMatrix,
                config,
                row,
                data,
                eventType,
                emitStatusIfAlreadySet: true,
                alreadyFrozen: false,
                out _);
        }

        private static bool ApplyAnalyticalDataToRowInternal(
            string formUID,
            SAPbouiCOM.Form oForm,
            SAPbouiCOM.Matrix oMatrix,
            FormConfig config,
            int row,
            ItemAnalyticalData data,
            BoEventTypes eventType,
            bool emitStatusIfAlreadySet,
            bool alreadyFrozen,
            out bool hadNonEditableCell)
        {
            hadNonEditableCell = false;
            List<string> writtenSummary = new List<string>();
            List<string> alreadySetSummary = new List<string>();
            bool anyColumnFound = false;

            FormColumnLayout layout = GetOrCreateFormLayout(formUID, config.FormType);
            Stopwatch swPrep = Stopwatch.StartNew();

            // Découverte instantanée en 1 seul appel COM via oForm.GetAsXML() (~15 ms au lieu de 2 300 ms de scan COM)
            EnsureFormLayoutFromXml(oForm, config.MatrixUID, layout, config.CostCenterCol, config.FormType);

            // Liste des variantes de valeur à essayer (code brut, code OcrCode résolu, libellé OcrName résolu)
            List<string> BuildCandidates(string primaryVal, bool includeGlobalResolved)
            {
                var list = new List<string>();
                void AddUnique(string v)
                {
                    if (!string.IsNullOrWhiteSpace(v) && !list.Contains(v))
                        list.Add(v);
                }

                AddUnique(primaryVal);
                if (!string.IsNullOrEmpty(primaryVal) && data.ValueAliases.TryGetValue(primaryVal, out string[] aliases))
                {
                    foreach (string alias in aliases)
                        AddUnique(alias);
                }

                if (includeGlobalResolved)
                {
                    AddUnique(data.ResolvedOcrCode);
                    AddUnique(data.ResolvedOcrName);
                }

                return list;
            }

            // Prépare les cibles (colUID, label, candidateValues) avant de geler le formulaire
            var targets = new List<Tuple<string, string, List<string>>>();
            var targetedCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            void AddTarget(string colUID, string summaryLabel, List<string> candidates)
            {
                if (string.IsNullOrEmpty(colUID) || candidates == null || candidates.Count == 0)
                    return;

                anyColumnFound = true;
                if (targetedCols.Add(colUID))
                {
                    targets.Add(Tuple.Create(colUID, summaryLabel, candidates));
                }
            }

            // 1. Colonnes d'axes analytiques standard SAP (Dimensions 1 à 5 : Direction commerciale, Maintenance, Support, etc.)
            foreach (KeyValuePair<int, string> kvp in data.DimensionValues)
            {
                int dimCode = kvp.Key;
                string costCenter = kvp.Value;
                if (string.IsNullOrEmpty(costCenter))
                    continue;

                string dimColUID = FindColumnForDimensionCached(oMatrix, layout, dimCode);
                if (!string.IsNullOrEmpty(dimColUID))
                {
                    AddTarget(dimColUID, $"Axe {dimCode}: '{costCenter}' (col {dimColUID})", BuildCandidates(costCenter, includeGlobalResolved: false));
                }
            }

            // 2. Champs UDF spécifiques sur OITM (ex: U_DirComm, U_Maintenance, U_Support) qui existent aussi sur la ligne
            foreach (KeyValuePair<string, string> udfKvp in data.AllUdfValues)
            {
                if (string.Equals(udfKvp.Key, "U_Analytique", StringComparison.OrdinalIgnoreCase))
                    continue;

                if (ColumnExistsInMatrixCached(oMatrix, layout, udfKvp.Key))
                {
                    AddTarget(udfKvp.Key, $"{udfKvp.Key}: '{udfKvp.Value}'", BuildCandidates(udfKvp.Value, includeGlobalResolved: false));
                }
            }

            // 3. Colonne UDF principale (ex: U_DocAnalytique) si elle existe sur la ligne
            if (!string.IsNullOrEmpty(data.CustomUdfValue))
            {
                List<string> customCandidates = BuildCandidates(data.CustomUdfValue, includeGlobalResolved: true);
                string udfColUID = FindCustomUdfColumnUIDCached(oMatrix, layout, config.CostCenterCol, allowFullMatrixScan: !anyColumnFound);
                if (!string.IsNullOrEmpty(udfColUID))
                {
                    AddTarget(udfColUID, $"{udfColUID}: '{data.CustomUdfValue}'", customCandidates);
                }
                else if (!anyColumnFound)
                {
                    // Repli générique sur n'importe quelle colonne analytique disponible dans la matrice
                    string fallbackColUID = FindTargetColumnUIDCached(oMatrix, layout, config.CostCenterCol);
                    if (!string.IsNullOrEmpty(fallbackColUID))
                    {
                        AddTarget(fallbackColUID, $"{fallbackColUID}: '{data.CustomUdfValue}'", customCandidates);
                    }
                }
            }

            if (!anyColumnFound)
            {
                // Si aucune colonne trouvée et que le cache a plus de 3s, on l'invalide pour la prochaine tentative
                if (layout != null && (DateTime.UtcNow - layout.CachedAtUtc).TotalSeconds > 3)
                {
                    _formColumnCache.Remove(formUID);
                    _typeLayoutTemplates.Remove(config.FormType);
                }

                string msg = $"SAP_Analytix : Colonnes analytiques introuvables ou masquées dans [{config.FormName}]. Activez les axes (1 à 5) ou '{config.CostCenterCol}' dans Paramètres de formulaire.";
                Log(msg);
                sboApplication.StatusBar.SetText(msg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                return false;
            }

            swPrep.Stop();
            if (_isInteractiveMode)
                Log($"[PERF] Row={row} Recherche colonnes={swPrep.ElapsedMilliseconds}ms Cibles={targets.Count}");

            // Écriture dans les cellules : on fige toujours le formulaire dès qu'une cellule doit être écrite
            bool localFrozen = false;
            bool anyWriteFailed = false;
            try
            {
                foreach (Tuple<string, string, List<string>> target in targets)
                {
                    Stopwatch swCell = Stopwatch.StartNew();
                    WriteCellOutcome outcome = WriteValueToMatrixCell(
                        oMatrix,
                        layout,
                        target.Item1,
                        row,
                        target.Item3,
                        beforeWrite: () =>
                        {
                            if (targets.Count >= 1 && !alreadyFrozen && !localFrozen)
                            {
                                localFrozen = TryFreezeForm(oForm, true);
                            }
                        });
                    swCell.Stop();
                    if (_isInteractiveMode)
                        Log($"[PERF] Row={row} Ecriture col={target.Item1} -> {outcome} en {swCell.ElapsedMilliseconds}ms");

                    if (outcome == WriteCellOutcome.Written)
                    {
                        writtenSummary.Add(target.Item2);
                    }
                    else if (outcome == WriteCellOutcome.AlreadyUpToDate)
                    {
                        alreadySetSummary.Add(target.Item2);
                    }
                    else if (outcome == WriteCellOutcome.CellNotEditable)
                    {
                        // La ligne est encore verrouillée par SAP : NE PAS vider le cache des colonnes !
                        hadNonEditableCell = true;
                    }
                    else if (outcome == WriteCellOutcome.Failed && !string.IsNullOrEmpty(formUID))
                    {
                        // La colonne a peut-être été masquée dans Paramètres de formulaire
                        _formColumnCache.Remove(formUID);
                        _typeLayoutTemplates.Remove(config.FormType);
                        anyWriteFailed = true;
                    }
                }
            }
            finally
            {
                if (localFrozen)
                {
                    TryFreezeForm(oForm, false);
                }
            }

            // Mémorise le layout validé comme modèle pour les prochains documents du même type
            if (!anyWriteFailed && layout != null && !string.IsNullOrEmpty(config.FormType) &&
                (writtenSummary.Count > 0 || alreadySetSummary.Count > 0))
            {
                _typeLayoutTemplates[config.FormType] = layout;
            }

            if (writtenSummary.Count > 0)
            {
                string successMsg = $"[{config.FormName}] Code analytique appliqué ligne {row} -> {string.Join(", ", writtenSummary)}";
                Log(successMsg);
                sboApplication.StatusBar.SetText(successMsg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                return true;
            }

            if (alreadySetSummary.Count > 0)
            {
                if (emitStatusIfAlreadySet)
                {
                    string okMsg = $"[{config.FormName}] Code analytique déjà défini ligne {row} -> {string.Join(", ", alreadySetSummary)}";
                    sboApplication.StatusBar.SetText(okMsg, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                }
                return true;
            }

            return false;
        }

        private static WriteCellOutcome WriteValueToMatrixCell(
            SAPbouiCOM.Matrix oMatrix,
            FormColumnLayout layout,
            string targetColUID,
            int row,
            List<string> candidateValues,
            System.Action beforeWrite)
        {
            if (candidateValues == null || candidateValues.Count == 0)
                return WriteCellOutcome.Failed;

            object cellObj = null;
            try
            {
                cellObj = oMatrix.GetCellSpecific(targetColUID, row);
                if (cellObj == null)
                    return WriteCellOutcome.Failed;

                // Cas 1 : Champ texte (EditText)
                if (cellObj is SAPbouiCOM.EditText oEditCostCenter)
                {
                    string currentValue = oEditCostCenter.Value != null ? oEditCostCenter.Value.Trim() : string.Empty;
                    foreach (string val in candidateValues)
                    {
                        if (string.Equals(currentValue, val, StringComparison.OrdinalIgnoreCase))
                            return WriteCellOutcome.AlreadyUpToDate;
                    }

                    beforeWrite?.Invoke();

                    foreach (string val in candidateValues)
                    {
                        try
                        {
                            oEditCostCenter.Value = val;
                            return WriteCellOutcome.Written;
                        }
                        catch (Exception ex)
                        {
                            Log($"Tentative EditText col={targetColUID} val='{val}' échouée : {ex.Message}");
                            if (IsItemNotEditableException(ex))
                            {
                                return WriteCellOutcome.CellNotEditable;
                            }
                        }
                    }
                    return WriteCellOutcome.Failed;
                }
                // Cas 2 : Liste déroulante (ComboBox) avec cache ValidValues par colonne
                else if (cellObj is SAPbouiCOM.ComboBox oComboCostCenter)
                {
                    SAPbouiCOM.ValidValue selected = null;
                    string currentValue = string.Empty;
                    string currentDesc = string.Empty;
                    try
                    {
                        selected = oComboCostCenter.Selected;
                        currentValue = selected?.Value != null ? selected.Value.Trim() : string.Empty;
                        currentDesc = selected?.Description != null ? selected.Description.Trim() : string.Empty;
                    }
                    finally
                    {
                        ReleaseCom(ref selected);
                    }

                    foreach (string val in candidateValues)
                    {
                        string normVal = NormalizeForComparison(val);
                        if ((!string.IsNullOrEmpty(currentValue) && NormalizeForComparison(currentValue) == normVal) ||
                            (!string.IsNullOrEmpty(currentDesc) && NormalizeForComparison(currentDesc) == normVal))
                        {
                            return WriteCellOutcome.AlreadyUpToDate;
                        }
                    }

                    beforeWrite?.Invoke();

                    // A. Recherche intelligente dans ValidValues (mise en cache par colonne)
                    List<Tuple<string, string>> cachedValidValues = GetOrLoadComboValidValues(oComboCostCenter, layout, targetColUID);
                    if (cachedValidValues != null && cachedValidValues.Count > 0)
                    {
                        foreach (string candidate in candidateValues)
                        {
                            string normCandidate = NormalizeForComparison(candidate);

                            for (int i = 0; i < cachedValidValues.Count; i++)
                            {
                                string vCode = cachedValidValues[i].Item1;
                                string vDesc = cachedValidValues[i].Item2;

                                if ((!string.IsNullOrEmpty(vCode) && NormalizeForComparison(vCode) == normCandidate) ||
                                    (!string.IsNullOrEmpty(vDesc) && NormalizeForComparison(vDesc) == normCandidate))
                                {
                                    try
                                    {
                                        oComboCostCenter.Select(vCode, BoSearchKey.psk_ByValue);
                                    }
                                    catch
                                    {
                                        oComboCostCenter.Select(i, BoSearchKey.psk_Index);
                                    }
                                    return WriteCellOutcome.Written;
                                }
                            }
                        }
                    }

                    // B. Sélection directe par valeur puis par description
                    foreach (string val in candidateValues)
                    {
                        try
                        {
                            oComboCostCenter.Select(val, BoSearchKey.psk_ByValue);
                            return WriteCellOutcome.Written;
                        }
                        catch (Exception ex)
                        {
                            if (IsItemNotEditableException(ex))
                            {
                                return WriteCellOutcome.CellNotEditable;
                            }
                            try
                            {
                                oComboCostCenter.Select(val, BoSearchKey.psk_ByDescription);
                                return WriteCellOutcome.Written;
                            }
                            catch (Exception ex2)
                            {
                                if (IsItemNotEditableException(ex2))
                                {
                                    return WriteCellOutcome.CellNotEditable;
                                }
                                // Essayer le candidat suivant
                            }
                        }
                    }

                    return WriteCellOutcome.Failed;
                }

                return WriteCellOutcome.Failed;
            }
            catch (Exception ex)
            {
                Log($"Erreur écriture cellule col={targetColUID}, row={row} : {ex.Message}");
                if (IsItemNotEditableException(ex))
                    return WriteCellOutcome.CellNotEditable;
                return WriteCellOutcome.Failed;
            }
            finally
            {
                ReleaseCom(ref cellObj);
            }
        }

        private static List<Tuple<string, string>> GetOrLoadComboValidValues(
            SAPbouiCOM.ComboBox oCombo,
            FormColumnLayout layout,
            string colUID)
        {
            if (layout != null && layout.ComboValidValuesCache.TryGetValue(colUID, out List<Tuple<string, string>> cached))
            {
                return cached;
            }

            var list = new List<Tuple<string, string>>();
            SAPbouiCOM.ValidValues validValues = null;
            try
            {
                validValues = oCombo.ValidValues;
                if (validValues != null && validValues.Count > 0)
                {
                    int count = validValues.Count;
                    for (int i = 0; i < count; i++)
                    {
                        SAPbouiCOM.ValidValue vv = null;
                        try
                        {
                            vv = validValues.Item(i);
                            string vCode = vv?.Value?.Trim() ?? string.Empty;
                            string vDesc = vv?.Description?.Trim() ?? string.Empty;
                            list.Add(Tuple.Create(vCode, vDesc));
                        }
                        finally
                        {
                            ReleaseCom(ref vv);
                        }
                    }
                }
            }
            catch
            {
                // Ignorer si ValidValues inaccessible
            }
            finally
            {
                ReleaseCom(ref validValues);
            }

            if (layout != null)
            {
                layout.ComboValidValuesCache[colUID] = list;
            }

            return list;
        }

        /// <summary>
        /// Normalise une chaîne (majuscules, sans accents, espaces normalisés) pour comparer
        /// "Direction commerciale" avec "DIRECTION COMMERCIALE" ou "Direction Commerciale".
        /// </summary>
        public static string NormalizeForComparison(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return string.Empty;

            string normalized = input.Trim().Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(normalized.Length);
            bool previousWasSpace = false;
            foreach (char c in normalized)
            {
                UnicodeCategory uc = CharUnicodeInfo.GetUnicodeCategory(c);
                if (uc == UnicodeCategory.NonSpacingMark)
                    continue;

                if (char.IsWhiteSpace(c))
                {
                    if (!previousWasSpace)
                    {
                        sb.Append(' ');
                        previousWasSpace = true;
                    }
                }
                else
                {
                    sb.Append(char.ToUpperInvariant(c));
                    previousWasSpace = false;
                }
            }
            return sb.ToString().Normalize(NormalizationForm.FormC);
        }

        private static FormColumnLayout GetOrCreateFormLayout(string formUID, string formTypeEx = null)
        {
            if (string.IsNullOrEmpty(formUID))
                return null;

            if (!_formColumnCache.TryGetValue(formUID, out FormColumnLayout layout))
            {
                // Réutilise le modèle de colonnes déjà validé pour ce type de document (évite un nouveau scan COM)
                if (!string.IsNullOrEmpty(formTypeEx) &&
                    _typeLayoutTemplates.TryGetValue(formTypeEx, out FormColumnLayout template) &&
                    (DateTime.UtcNow - template.CachedAtUtc) < TypeLayoutTtl)
                {
                    layout = template;
                }
                else
                {
                    layout = new FormColumnLayout();
                }
                _formColumnCache[formUID] = layout;
            }
            return layout;
        }

        private static string FindColumnForDimensionCached(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, int dimCode)
        {
            if (layout != null && layout.DimensionColumns.TryGetValue(dimCode, out string cachedCol))
            {
                return cachedCol;
            }

            string found = FindColumnForDimensionInternal(oMatrix, layout, dimCode);
            if (layout != null)
            {
                layout.DimensionColumns[dimCode] = found;
            }
            return found;
        }

        private static string FindCustomUdfColumnUIDCached(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, string preferredCol, bool allowFullMatrixScan = true)
        {
            if (layout != null && layout.CustomUdfChecked)
            {
                return layout.CustomUdfColumn;
            }

            string found = FindCustomUdfColumnUIDInternal(oMatrix, layout, preferredCol, allowFullMatrixScan);
            if (layout != null)
            {
                layout.CustomUdfChecked = true;
                layout.CustomUdfColumn = found;
            }
            return found;
        }

        private static string FindTargetColumnUIDCached(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, string preferredCol)
        {
            string udfCol = FindCustomUdfColumnUIDCached(oMatrix, layout, preferredCol);
            if (!string.IsNullOrEmpty(udfCol))
                return udfCol;

            for (int dim = 1; dim <= 5; dim++)
            {
                string dimCol = FindColumnForDimensionCached(oMatrix, layout, dim);
                if (!string.IsNullOrEmpty(dimCol))
                    return dimCol;
            }

            return string.Empty;
        }

        private static bool ColumnExistsInMatrixCached(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, string colUID)
        {
            if (string.IsNullOrEmpty(colUID))
                return false;

            if (layout != null && layout.CheckedMatrixColumns.TryGetValue(colUID, out bool cachedExists))
            {
                return cachedExists;
            }

            bool exists = ColumnExistsInMatrix(oMatrix, colUID);
            if (layout != null)
            {
                layout.CheckedMatrixColumns[colUID] = exists;
            }
            return exists;
        }

        /// <summary>
        /// Scanne une seule fois toutes les colonnes visibles/éditables de la matrice pour remplir le cache
        /// (axes 1..5 et UDF analytique) au lieu de refaire un scan complet à chaque ligne.
        /// </summary>
        private static void PopulateLayoutFromSingleMatrixScan(SAPbouiCOM.Columns oCols, FormColumnLayout layout)
        {
            if (layout != null && layout.FullScanCompleted)
                return;

            int count = oCols.Count;
            for (int i = 0; i < count; i++)
            {
                SAPbouiCOM.Column col = null;
                SAPbouiCOM.DataBind db = null;
                try
                {
                    col = oCols.Item(i);
                    // Vérifier Visible EN PREMIER coupe immédiatement ~80 % des colonnes cachées de SAP B1
                    if (col == null || !col.Visible || !col.Editable)
                        continue;

                    string uid = col.UniqueID ?? string.Empty;
                    if (string.IsNullOrEmpty(uid))
                        continue;

                    if (layout != null)
                    {
                        layout.CheckedMatrixColumns[uid] = true;
                    }

                    // Détection UDF analytique
                    if (layout != null && string.IsNullOrEmpty(layout.CustomUdfColumn) &&
                        uid.StartsWith("U_", StringComparison.OrdinalIgnoreCase) &&
                        (uid.IndexOf("Analyt", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         uid.IndexOf("Cout", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         uid.IndexOf("Cost", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        layout.CustomUdfColumn = uid;
                    }

                    // Détection directe par UID = OcrCode / OcrCode2..5
                    int dimFromUid = ParseDimensionFromAlias(uid);
                    if (dimFromUid >= 1 && dimFromUid <= 5 && layout != null && !layout.DimensionColumns.ContainsKey(dimFromUid))
                    {
                        layout.DimensionColumns[dimFromUid] = uid;
                        continue;
                    }

                    // Détection par DataBind.Alias (OcrCode..OcrCode5)
                    try
                    {
                        db = col.DataBind;
                        string alias = db?.Alias ?? string.Empty;
                        int dimFromAlias = ParseDimensionFromAlias(alias);
                        if (dimFromAlias >= 1 && dimFromAlias <= 5 && layout != null && !layout.DimensionColumns.ContainsKey(dimFromAlias))
                        {
                            layout.DimensionColumns[dimFromAlias] = uid;
                        }
                    }
                    catch
                    {
                        // Ignorer si DataBind non accessible
                    }
                }
                catch
                {
                    // Ignorer
                }
                finally
                {
                    ReleaseCom(ref db);
                    ReleaseCom(ref col);
                }
            }

            if (layout != null)
            {
                layout.FullScanCompleted = true;
                layout.CustomUdfChecked = true;
            }
        }

        private static bool IsItemNotEditableException(Exception ex)
        {
            if (ex == null || string.IsNullOrEmpty(ex.Message))
                return false;

            string msg = ex.Message;
            return msg.IndexOf("not editable", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   msg.IndexOf("pas modifiable", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   msg.IndexOf("is disabled", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>
        /// Découvre instantanément en UN SEUL appel COM (oForm.GetAsXML(), ~10-20 ms au lieu de ~2 300 ms)
        /// toutes les colonnes visibles/éditables de la matrice (Axes 1..5 via DataBind.Alias + UDF analytiques).
        /// </summary>
        private static bool EnsureFormLayoutFromXml(
            SAPbouiCOM.Form oForm,
            string matrixUID,
            FormColumnLayout layout,
            string preferredUdfCol,
            string formTypeEx)
        {
            if (oForm == null || layout == null || layout.FullScanCompleted || string.IsNullOrEmpty(matrixUID))
                return layout != null && layout.FullScanCompleted;

            try
            {
                Stopwatch swXml = Stopwatch.StartNew();
                string xml = oForm.GetAsXML();
                if (string.IsNullOrWhiteSpace(xml))
                    return false;

                XDocument doc = XDocument.Parse(xml);
                XElement matrixElem = null;
                foreach (XElement itemElem in doc.Descendants())
                {
                    if (!string.Equals(itemElem.Name.LocalName, "item", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string uidAttr = GetXmlAttrIgnoreCase(itemElem, "uid");
                    if (string.Equals(uidAttr, matrixUID, StringComparison.OrdinalIgnoreCase))
                    {
                        matrixElem = itemElem;
                        break;
                    }
                }

                if (matrixElem == null)
                    return false;

                int totalColsParsed = 0;
                var editableUdfs = new List<string>();
                var skippedAnalyticalCols = new List<string>();

                foreach (XElement colElem in matrixElem.Descendants())
                {
                    if (!string.Equals(colElem.Name.LocalName, "column", StringComparison.OrdinalIgnoreCase))
                        continue;

                    totalColsParsed++;
                    string colUid = GetXmlAttrIgnoreCase(colElem, "uid");
                    if (string.IsNullOrEmpty(colUid))
                        continue;

                    bool isVisible = IsXmlTruthy(GetXmlAttrIgnoreCase(colElem, "visible"), defaultIfMissing: true);
                    bool isEditable = IsXmlTruthy(GetXmlAttrIgnoreCase(colElem, "editable"), defaultIfMissing: true);

                    int dim = ParseDimensionFromAlias(colUid);
                    if (dim == 0)
                    {
                        foreach (XElement child in colElem.Descendants())
                        {
                            if (string.Equals(child.Name.LocalName, "databind", StringComparison.OrdinalIgnoreCase))
                            {
                                string alias = GetXmlAttrIgnoreCase(child, "alias");
                                dim = ParseDimensionFromAlias(alias);
                                break;
                            }
                        }
                    }

                    if (!isVisible || !isEditable)
                    {
                        layout.CheckedMatrixColumns[colUid] = false;
                        if (dim >= 1 && dim <= 5)
                        {
                            skippedAnalyticalCols.Add($"Axe{dim}(col {colUid}: visible={isVisible}, editable={isEditable})");
                        }
                        else if (colUid.StartsWith("U_", StringComparison.OrdinalIgnoreCase) && IsAnalyticalUdfFieldName(colUid))
                        {
                            skippedAnalyticalCols.Add($"{colUid}(visible={isVisible}, editable={isEditable})");
                        }
                        continue;
                    }

                    layout.CheckedMatrixColumns[colUid] = true;

                    if (colUid.StartsWith("U_", StringComparison.OrdinalIgnoreCase))
                    {
                        editableUdfs.Add(colUid);
                    }

                    if (dim >= 1 && dim <= 5 && !layout.DimensionColumns.ContainsKey(dim))
                    {
                        layout.DimensionColumns[dim] = colUid;
                    }
                }

                if (totalColsParsed == 0)
                    return false;

                // Sélection prioritaire de la colonne UDF principale parmi les UDF visibles/éditables
                string chosenUdf = string.Empty;
                if (!string.IsNullOrEmpty(preferredUdfCol) &&
                    editableUdfs.Exists(u => string.Equals(u, preferredUdfCol, StringComparison.OrdinalIgnoreCase)))
                {
                    chosenUdf = editableUdfs.Find(u => string.Equals(u, preferredUdfCol, StringComparison.OrdinalIgnoreCase));
                }
                if (string.IsNullOrEmpty(chosenUdf))
                {
                    foreach (string cand in CandidateCustomUdfCols)
                    {
                        string match = editableUdfs.Find(u => string.Equals(u, cand, StringComparison.OrdinalIgnoreCase));
                        if (!string.IsNullOrEmpty(match))
                        {
                            chosenUdf = match;
                            break;
                        }
                    }
                }
                if (string.IsNullOrEmpty(chosenUdf))
                {
                    foreach (string u in editableUdfs)
                    {
                        if (u.IndexOf("Analyt", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            u.IndexOf("Cout", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            u.IndexOf("Cost", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            chosenUdf = u;
                            break;
                        }
                    }
                }

                // Remplit explicitement "" pour les dimensions absentes afin d'éviter tout fallback COM ultérieur
                var summaryParts = new List<string>();
                for (int d = 1; d <= 5; d++)
                {
                    if (!layout.DimensionColumns.TryGetValue(d, out string mappedUid))
                    {
                        layout.DimensionColumns[d] = string.Empty;
                    }
                    else if (!string.IsNullOrEmpty(mappedUid))
                    {
                        summaryParts.Add($"Axe{d}=col {mappedUid}");
                    }
                }

                layout.CustomUdfColumn = chosenUdf ?? string.Empty;
                layout.CustomUdfChecked = true;
                layout.FullScanCompleted = true;

                if (!string.IsNullOrEmpty(formTypeEx) && (summaryParts.Count > 0 || !string.IsNullOrEmpty(layout.CustomUdfColumn)))
                {
                    _typeLayoutTemplates[formTypeEx] = layout;
                }

                swXml.Stop();
                if (_isInteractiveMode)
                {
                    string udfInfo = string.IsNullOrEmpty(layout.CustomUdfColumn) ? "aucun" : layout.CustomUdfColumn;
                    Log($"[PERF] XML Layout FormType={formTypeEx} ({totalColsParsed} cols) -> [{string.Join(", ", summaryParts)}] UDF={udfInfo} en {swXml.ElapsedMilliseconds}ms");
                    if (skippedAnalyticalCols.Count > 0)
                    {
                        Log($"[DIAG] Colonnes analytiques IGNORÉES sur ce profil utilisateur ({formTypeEx}) : {string.Join(", ", skippedAnalyticalCols)}");
                    }
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static string GetXmlAttrIgnoreCase(XElement elem, string attrName)
        {
            if (elem == null || !elem.HasAttributes)
                return string.Empty;

            foreach (XAttribute attr in elem.Attributes())
            {
                if (string.Equals(attr.Name.LocalName, attrName, StringComparison.OrdinalIgnoreCase))
                    return attr.Value ?? string.Empty;
            }
            return string.Empty;
        }

        private static bool IsXmlTruthy(string val, bool defaultIfMissing)
        {
            if (string.IsNullOrEmpty(val))
                return defaultIfMissing;

            return string.Equals(val, "1", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(val, "true", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(val, "Y", StringComparison.OrdinalIgnoreCase);
        }

        private static int ParseDimensionFromAlias(string alias)
        {
            if (string.IsNullOrEmpty(alias))
                return 0;
            if (string.Equals(alias, "OcrCode", StringComparison.OrdinalIgnoreCase))
                return 1;
            if (string.Equals(alias, "OcrCode2", StringComparison.OrdinalIgnoreCase))
                return 2;
            if (string.Equals(alias, "OcrCode3", StringComparison.OrdinalIgnoreCase))
                return 3;
            if (string.Equals(alias, "OcrCode4", StringComparison.OrdinalIgnoreCase))
                return 4;
            if (string.Equals(alias, "OcrCode5", StringComparison.OrdinalIgnoreCase))
                return 5;
            return 0;
        }

        /// <summary>
        /// Trouve la colonne de la matrice correspondant exactement à l'axe analytique SAP (1 à 5)
        /// via son DataBind.Alias (OcrCode, OcrCode2..5) ou son UID standard (2004..2008 / 110000109..110000113 / 10001066..10001072)
        /// </summary>
        public static string FindColumnForDimension(SAPbouiCOM.Matrix oMatrix, int dimCode)
        {
            return FindColumnForDimensionInternal(oMatrix, null, dimCode);
        }

        private static string FindColumnForDimensionInternal(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, int dimCode)
        {
            SAPbouiCOM.Columns oCols = null;
            try
            {
                oCols = oMatrix.Columns;

                // 1. Tester d'abord les UIDs candidats connus pour cette dimension en vérifiant aussi DataBind.Alias
                // (car dans SAP B1 10.0, ex. Form 142, col '2003'=OcrCode2, col '2004'=OcrCode3, etc.)
                if (DimensionColumnCandidates.TryGetValue(dimCode, out string[] candidates))
                {
                    foreach (string colUID in candidates)
                    {
                        if (ColumnExistsEditableAndMatchesDim(oCols, colUID, dimCode))
                            return colUID;
                    }
                }

                // 2. Fallback : un seul scan de la matrice (mémorisé dans layout pour toute la vie du formulaire)
                if (layout != null)
                {
                    PopulateLayoutFromSingleMatrixScan(oCols, layout);
                    if (layout.DimensionColumns.TryGetValue(dimCode, out string scannedCol))
                        return scannedCol;
                    return string.Empty;
                }

                // Appel direct hors cache
                var tempLayout = new FormColumnLayout();
                PopulateLayoutFromSingleMatrixScan(oCols, tempLayout);
                return tempLayout.DimensionColumns.TryGetValue(dimCode, out string colFound) ? colFound : string.Empty;
            }
            finally
            {
                ReleaseCom(ref oCols);
            }
        }

        public static string FindCustomUdfColumnUID(SAPbouiCOM.Matrix oMatrix, string preferredCol)
        {
            return FindCustomUdfColumnUIDInternal(oMatrix, null, preferredCol, allowFullMatrixScan: true);
        }

        private static string FindCustomUdfColumnUIDInternal(SAPbouiCOM.Matrix oMatrix, FormColumnLayout layout, string preferredCol, bool allowFullMatrixScan = true)
        {
            SAPbouiCOM.Columns oCols = null;
            try
            {
                oCols = oMatrix.Columns;

                if (ColumnExistsAndEditable(oCols, preferredCol))
                    return preferredCol;

                foreach (string candidate in CandidateCustomUdfCols)
                {
                    if (string.Equals(candidate, preferredCol, StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (ColumnExistsAndEditable(oCols, candidate))
                        return candidate;
                }

                if (!allowFullMatrixScan)
                    return string.Empty;

                // Si aucun UDF candidat direct trouvé, un seul scan mémorisé dans le layout du formulaire
                if (layout != null)
                {
                    PopulateLayoutFromSingleMatrixScan(oCols, layout);
                    return layout.CustomUdfColumn ?? string.Empty;
                }

                var tempLayout = new FormColumnLayout();
                PopulateLayoutFromSingleMatrixScan(oCols, tempLayout);
                return tempLayout.CustomUdfColumn ?? string.Empty;
            }
            finally
            {
                ReleaseCom(ref oCols);
            }
        }

        /// <summary>
        /// Recherche n'importe quelle colonne analytique présente et visible dans la matrice
        /// </summary>
        public static string FindTargetColumnUID(SAPbouiCOM.Matrix oMatrix, string preferredCol)
        {
            string udfCol = FindCustomUdfColumnUID(oMatrix, preferredCol);
            if (!string.IsNullOrEmpty(udfCol))
                return udfCol;

            for (int dim = 1; dim <= 5; dim++)
            {
                string dimCol = FindColumnForDimension(oMatrix, dim);
                if (!string.IsNullOrEmpty(dimCol))
                    return dimCol;
            }

            return string.Empty;
        }

        private static bool ColumnExistsInMatrix(SAPbouiCOM.Matrix oMatrix, string colUID)
        {
            SAPbouiCOM.Columns oCols = null;
            try
            {
                oCols = oMatrix.Columns;
                return ColumnExistsAndEditable(oCols, colUID);
            }
            finally
            {
                ReleaseCom(ref oCols);
            }
        }

        private static bool ColumnExistsEditableAndMatchesDim(SAPbouiCOM.Columns oCols, string colUID, int expectedDim)
        {
            if (string.IsNullOrEmpty(colUID))
                return false;

            SAPbouiCOM.Column oCol = null;
            SAPbouiCOM.DataBind db = null;
            try
            {
                oCol = oCols.Item(colUID);
                if (oCol == null || !oCol.Visible || !oCol.Editable)
                    return false;

                try
                {
                    db = oCol.DataBind;
                    string alias = db?.Alias ?? string.Empty;
                    int actualDim = ParseDimensionFromAlias(alias);
                    // Si la colonne est liée à un autre axe OcrCodeX, ne surtout pas la confondre !
                    if (actualDim >= 1 && actualDim <= 5 && actualDim != expectedDim)
                        return false;
                }
                catch
                {
                    // Ignorer si DataBind non supporté
                }

                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                ReleaseCom(ref db);
                ReleaseCom(ref oCol);
            }
        }

        private static bool ColumnExistsAndEditable(SAPbouiCOM.Columns oCols, string colUID)
        {
            if (string.IsNullOrEmpty(colUID))
                return false;

            SAPbouiCOM.Column oCol = null;
            try
            {
                oCol = oCols.Item(colUID);
                return oCol != null && oCol.Visible && oCol.Editable;
            }
            catch
            {
                return false;
            }
            finally
            {
                ReleaseCom(ref oCol);
            }
        }

        /// <summary>
        /// Découvre une seule fois les colonnes UDF analytiques existantes sur OITM via la table système CUFD.
        /// Permet d'exécuter un SELECT ciblé (1 à 2 colonnes) au lieu d'un SELECT * sur ~300 colonnes.
        /// </summary>
        private static void EnsureOitmSchemaLoaded()
        {
            if (_oitmSchemaInitialized || oCompany == null || !oCompany.Connected)
                return;

            _oitmSchemaInitialized = true;

            Recordset oRec = null;
            SAPbobsCOM.Fields fields = null;
            try
            {
                oRec = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);
                oRec.DoQuery("SELECT \"AliasID\" FROM \"CUFD\" WHERE \"TableID\" = 'OITM'");

                var discovered = new List<string>();
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                while (!oRec.EoF)
                {
                    fields = oRec.Fields;
                    string aliasId = ReadFieldString(fields, "AliasID");
                    ReleaseCom(ref fields);

                    if (!string.IsNullOrEmpty(aliasId))
                    {
                        string fullName = aliasId.StartsWith("U_", StringComparison.OrdinalIgnoreCase)
                            ? aliasId
                            : "U_" + aliasId;

                        if (IsAnalyticalUdfFieldName(fullName) && seen.Add(fullName))
                        {
                            discovered.Add(fullName);
                        }
                    }

                    oRec.MoveNext();
                }

                if (discovered.Count > 0)
                {
                    // Placer U_Analytique en premier s'il existe
                    discovered.Sort((a, b) =>
                    {
                        bool aMain = string.Equals(a, "U_Analytique", StringComparison.OrdinalIgnoreCase);
                        bool bMain = string.Equals(b, "U_Analytique", StringComparison.OrdinalIgnoreCase);
                        if (aMain && !bMain) return -1;
                        if (!aMain && bMain) return 1;
                        return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
                    });

                    _oitmAnalyticalColumns = discovered;
                    Log($"Schéma OITM découvert via CUFD ({discovered.Count} colonne(s)) : {string.Join(", ", discovered)}");
                }
            }
            catch
            {
                // En cas d'indisponibilité de CUFD (ex: mock), on basculera proprement sur le fallback SELECT *
                _oitmAnalyticalColumns = null;
            }
            finally
            {
                ReleaseCom(ref fields);
                ReleaseCom(ref oRec);
            }
        }

        /// <summary>
        /// Précharge en mémoire les tables OOCR (Règles de répartition) et OPRC (Centres de coûts)
        /// afin que la résolution des codes/libellés/axes s'effectue en O(1) sans aucune requête SQL.
        /// </summary>
        private static void EnsureCostCenterCacheLoaded(bool forceRefresh = false)
        {
            if (oCompany == null || !oCompany.Connected)
                return;

            // Le référentiel est chargé au démarrage ; on ne le recharge JAMAIS de façon synchrone pendant la saisie
            // (un rechargement complet OOCR+OPRC ligne par ligne en COM bloquait SAP plusieurs secondes).
            // Un code inconnu est résolu par requête unitaire dans ResolveCostCenterInSap.
            if (!forceRefresh && _costCenterCacheLoaded)
                return;

            Recordset oRec = null;
            SAPbobsCOM.Fields fields = null;
            bool loadedAnyTable = false;

            try
            {
                var freshMap = new Dictionary<string, CostCenterEntry>(StringComparer.OrdinalIgnoreCase);

                void RegisterEntry(string code, string name, int dim)
                {
                    if (string.IsNullOrEmpty(code) && string.IsNullOrEmpty(name))
                        return;

                    var entry = new CostCenterEntry
                    {
                        Code = !string.IsNullOrEmpty(code) ? code : name,
                        Name = name ?? string.Empty,
                        DimCode = dim
                    };

                    void AddKey(string rawKey)
                    {
                        if (string.IsNullOrWhiteSpace(rawKey))
                            return;
                        string normKey = NormalizeForComparison(rawKey);
                        if (!string.IsNullOrEmpty(normKey) && !freshMap.ContainsKey(normKey))
                        {
                            freshMap[normKey] = entry;
                        }
                    }

                    AddKey(entry.Code);
                    AddKey(entry.Name);
                }

                Stopwatch swCache = Stopwatch.StartNew();
                oRec = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);

                // 1. Charger OOCR (Règles de répartition) — lecture XML en 1 seul appel COM (~20 ms au lieu de ~3 000 ms)
                bool oocrQuerySucceeded = false;
                try
                {
                    oRec.DoQuery("SELECT \"OcrCode\", \"OcrName\", \"DimCode\" FROM \"OOCR\"");
                    oocrQuerySucceeded = true;
                    if (TryParseRecordsetCostCentersXml(oRec, "OcrCode", "OcrName", RegisterEntry, out int xmlRows))
                    {
                        if (xmlRows > 0) loadedAnyTable = true;
                    }
                    else
                    {
                        while (!oRec.EoF)
                        {
                            loadedAnyTable = true;
                            fields = oRec.Fields;
                            string code = ReadFieldString(fields, "OcrCode");
                            string name = ReadFieldString(fields, "OcrName");
                            string dimStr = ReadFieldString(fields, "DimCode");
                            ReleaseCom(ref fields);

                            int dim = 0;
                            if (int.TryParse(dimStr, out int parsedDim) && parsedDim >= 1 && parsedDim <= 5)
                                dim = parsedDim;

                            RegisterEntry(code, name, dim);
                            oRec.MoveNext();
                        }
                    }
                }
                catch
                {
                    // Ignorer si OOCR inaccessible
                }

                // 2. Charger OPRC (Centres de coûts) — lecture XML en 1 seul appel COM
                bool oprcQuerySucceeded = false;
                try
                {
                    oRec.DoQuery("SELECT \"PrcCode\", \"PrcName\", \"DimCode\" FROM \"OPRC\"");
                    oprcQuerySucceeded = true;
                    if (TryParseRecordsetCostCentersXml(oRec, "PrcCode", "PrcName", RegisterEntry, out int xmlRows))
                    {
                        if (xmlRows > 0) loadedAnyTable = true;
                    }
                    else
                    {
                        while (!oRec.EoF)
                        {
                            loadedAnyTable = true;
                            fields = oRec.Fields;
                            string code = ReadFieldString(fields, "PrcCode");
                            string name = ReadFieldString(fields, "PrcName");
                            string dimStr = ReadFieldString(fields, "DimCode");
                            ReleaseCom(ref fields);

                            int dim = 0;
                            if (int.TryParse(dimStr, out int parsedDim) && parsedDim >= 1 && parsedDim <= 5)
                                dim = parsedDim;

                            RegisterEntry(code, name, dim);
                            oRec.MoveNext();
                        }
                    }
                }
                catch
                {
                    // Ignorer si OPRC inaccessible
                }

                if (loadedAnyTable || (oocrQuerySucceeded && oprcQuerySucceeded))
                {
                    _costCenterByKey.Clear();
                    _costCenterMisses.Clear();
                    foreach (KeyValuePair<string, CostCenterEntry> kvp in freshMap)
                    {
                        _costCenterByKey[kvp.Key] = kvp.Value;
                    }
                    _costCenterCacheLoaded = true;
                    _costCenterCacheLoadedAtUtc = DateTime.UtcNow;
                    swCache.Stop();
                    if (_isInteractiveMode)
                    {
                        Log($"[PERF] Référentiel OOCR/OPRC préchargé ({_costCenterByKey.Count} clés) en {swCache.ElapsedMilliseconds}ms");
                    }
                }
            }
            catch
            {
                // Fallback sur requête unitaire dans ResolveCostCenterInSap
            }
            finally
            {
                ReleaseCom(ref fields);
                ReleaseCom(ref oRec);
            }
        }

        private static bool TryParseRecordsetCostCentersXml(
            Recordset oRec,
            string codeTag,
            string nameTag,
            Action<string, string, int> registerEntry,
            out int rowsParsed)
        {
            rowsParsed = 0;
            try
            {
                string xml = oRec.GetAsXML();
                if (string.IsNullOrWhiteSpace(xml))
                    return false;

                XDocument doc = XDocument.Parse(xml);
                if (doc.Root == null)
                    return false;

                foreach (XElement rowElem in doc.Descendants())
                {
                    if (!string.Equals(rowElem.Name.LocalName, "row", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string code = string.Empty;
                    string name = string.Empty;
                    string dimStr = string.Empty;

                    foreach (XElement fieldElem in rowElem.Elements())
                    {
                        string local = fieldElem.Name.LocalName;
                        if (string.Equals(local, codeTag, StringComparison.OrdinalIgnoreCase))
                            code = (fieldElem.Value ?? string.Empty).Trim();
                        else if (string.Equals(local, nameTag, StringComparison.OrdinalIgnoreCase))
                            name = (fieldElem.Value ?? string.Empty).Trim();
                        else if (string.Equals(local, "DimCode", StringComparison.OrdinalIgnoreCase))
                            dimStr = (fieldElem.Value ?? string.Empty).Trim();
                    }

                    int dim = 0;
                    if (int.TryParse(dimStr, out int parsedDim) && parsedDim >= 1 && parsedDim <= 5)
                        dim = parsedDim;

                    if (!string.IsNullOrEmpty(code) || !string.IsNullOrEmpty(name))
                    {
                        registerEntry(code, name, dim);
                        rowsParsed++;
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Récupère toutes les données analytiques d'un article (OITM) :
        /// - Lecture rapide via cache mémoire (TTL 30 s)
        /// - Requête SQL ciblée sur les seules colonnes analytiques découvertes via CUFD (zéro SELECT * en production)
        /// - Résolution instantanée en mémoire via le cache OOCR/OPRC
        /// </summary>
        public static ItemAnalyticalData GetAnalyticalDataFromItem(string itemCode)
        {
            if (oCompany == null || !oCompany.Connected || string.IsNullOrEmpty(itemCode))
                return new ItemAnalyticalData();

            string trimmedCode = itemCode.Trim();
            if (_itemAnalyticalCache.TryGetValue(trimmedCode, out CachedItemEntry cachedEntry) &&
                (DateTime.UtcNow - cachedEntry.CachedAtUtc) < ItemCacheTtl)
            {
                return cachedEntry.Data;
            }

            EnsureOitmSchemaLoaded();
            EnsureCostCenterCacheLoaded();

            ItemAnalyticalData result = new ItemAnalyticalData();

            Recordset oRec = null;
            SAPbobsCOM.Fields fields = null;

            try
            {
                oRec = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);
                string safeItemCode = trimmedCode.Replace("'", "''");

                bool queriedTargeted = false;
                if (_oitmAnalyticalColumns != null && _oitmAnalyticalColumns.Count > 0)
                {
                    try
                    {
                        var colSql = new StringBuilder();
                        for (int i = 0; i < _oitmAnalyticalColumns.Count; i++)
                        {
                            if (i > 0) colSql.Append(", ");
                            colSql.Append('"').Append(_oitmAnalyticalColumns[i].Replace("\"", "\"\"")).Append('"');
                        }

                        string targetedQuery = $"SELECT {colSql} FROM \"OITM\" WHERE \"ItemCode\" = '{safeItemCode}'";
                        oRec.DoQuery(targetedQuery);
                        queriedTargeted = true;

                        if (!oRec.EoF)
                        {
                            fields = oRec.Fields;
                            foreach (string colName in _oitmAnalyticalColumns)
                            {
                                string val = ReadFieldString(fields, colName);
                                if (!string.IsNullOrEmpty(val))
                                {
                                    result.AllUdfValues[colName] = val;
                                    RegisterUdfAnalyticalValue(result, val);
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Si la requête ciblée échoue, on bascule sur le fallback complet
                        queriedTargeted = false;
                        _oitmAnalyticalColumns = null;
                        ReleaseCom(ref fields);
                    }
                }

                if (!queriedTargeted)
                {
                    string query = $"SELECT * FROM \"OITM\" WHERE \"ItemCode\" = '{safeItemCode}'";
                    oRec.DoQuery(query);

                    if (!oRec.EoF)
                    {
                        fields = oRec.Fields;

                        // Lecture en une seule passe sur les champs réellement retournés (évite les exceptions COM sur champs absents)
                        var fieldValues = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        int fieldCount = fields.Count;
                        for (int i = 0; i < fieldCount; i++)
                        {
                            SAPbobsCOM.Field f = null;
                            try
                            {
                                f = fields.Item(i);
                                string name = f?.Name ?? string.Empty;
                                if (string.IsNullOrEmpty(name))
                                    continue;

                                bool isDimField = ParseDimensionFromAlias(name) > 0;
                                bool isUdfField = name.StartsWith("U_", StringComparison.OrdinalIgnoreCase) && IsAnalyticalUdfFieldName(name);
                                if (!isDimField && !isUdfField)
                                    continue;

                                object raw = f.Value;
                                if (raw != null && !(raw is DBNull))
                                {
                                    string strVal = raw.ToString().Trim();
                                    if (!string.IsNullOrEmpty(strVal))
                                    {
                                        fieldValues[name] = strVal;
                                    }
                                }
                            }
                            catch
                            {
                                // Ignorer
                            }
                            finally
                            {
                                ReleaseCom(ref f);
                            }
                        }

                        // 1. Axes analytiques standard (OcrCode..OcrCode5) si présents
                        for (int dim = 1; dim <= 5; dim++)
                        {
                            string ocrFieldName = dim == 1 ? "OcrCode" : $"OcrCode{dim}";
                            if (fieldValues.TryGetValue(ocrFieldName, out string val))
                            {
                                ResolveCostCenterInSap(val, out string resolvedCode, out string resolvedName, out _);
                                string effectiveCode = !string.IsNullOrEmpty(resolvedCode) ? resolvedCode : val;
                                result.DimensionValues[dim] = effectiveCode;
                                RecordValueAliases(result, effectiveCode, val, resolvedCode, resolvedName);
                            }
                        }

                        // 2. UDF prioritaires d'abord
                        string[] udfCandidates = new[] { "U_Analytique", "U_DocAnalytique", "U_CodeAnalytique", "U_CentreCout" };
                        foreach (string udfName in udfCandidates)
                        {
                            if (fieldValues.TryGetValue(udfName, out string val))
                            {
                                result.AllUdfValues[udfName] = val;
                                RegisterUdfAnalyticalValue(result, val);
                            }
                        }

                        // 3. Autres UDF analytiques découverts
                        foreach (KeyValuePair<string, string> kvp in fieldValues)
                        {
                            if (!kvp.Key.StartsWith("U_", StringComparison.OrdinalIgnoreCase))
                                continue;
                            if (!result.AllUdfValues.ContainsKey(kvp.Key))
                            {
                                result.AllUdfValues[kvp.Key] = kvp.Value;
                                RegisterUdfAnalyticalValue(result, kvp.Value);
                            }
                        }
                    }
                }

                // Mise en cache bornée en mémoire
                if (_itemAnalyticalCache.Count >= MaxItemCacheEntries)
                {
                    _itemAnalyticalCache.Clear();
                }
                _itemAnalyticalCache[trimmedCode] = new CachedItemEntry
                {
                    Data = result,
                    CachedAtUtc = DateTime.UtcNow
                };
            }
            catch (Exception ex)
            {
                Log("Erreur GetAnalyticalDataFromItem : " + ex.Message);
                sboApplication?.StatusBar?.SetText("Erreur lecture fiche article : " + ex.Message, BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                ReleaseCom(ref fields);
                ReleaseCom(ref oRec);
            }

            return result;
        }

        private static bool IsAnalyticalUdfFieldName(string name)
        {
            return name.IndexOf("Analyt", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Cout", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Cost", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Axe", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Ocr", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("DirComm", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Direction", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Maintenance", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   name.IndexOf("Support", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void RecordValueAliases(ItemAnalyticalData result, string key, string rawVal, string resolvedCode, string resolvedName)
        {
            var aliases = new List<string>();
            void Add(string s)
            {
                if (!string.IsNullOrWhiteSpace(s) && !aliases.Contains(s))
                    aliases.Add(s);
            }
            Add(rawVal);
            Add(resolvedCode);
            Add(resolvedName);
            if (aliases.Count > 0 && !string.IsNullOrEmpty(key))
            {
                result.ValueAliases[key] = aliases.ToArray();
            }
        }

        private static void RegisterUdfAnalyticalValue(ItemAnalyticalData result, string rawVal)
        {
            if (string.IsNullOrEmpty(rawVal))
                return;

            if (string.IsNullOrEmpty(result.CustomUdfValue))
                result.CustomUdfValue = rawVal;

            int dimCode = ResolveCostCenterInSap(rawVal, out string resolvedCode, out string resolvedName, out _);
            if (!string.IsNullOrEmpty(resolvedCode) && string.IsNullOrEmpty(result.ResolvedOcrCode))
                result.ResolvedOcrCode = resolvedCode;
            if (!string.IsNullOrEmpty(resolvedName) && string.IsNullOrEmpty(result.ResolvedOcrName))
                result.ResolvedOcrName = resolvedName;

            string effectiveCode = !string.IsNullOrEmpty(resolvedCode) ? resolvedCode : rawVal;
            RecordValueAliases(result, rawVal, rawVal, resolvedCode, resolvedName);
            RecordValueAliases(result, effectiveCode, rawVal, resolvedCode, resolvedName);

            if (dimCode >= 1 && dimCode <= 5 && !result.DimensionValues.ContainsKey(dimCode))
            {
                result.DimensionValues[dimCode] = effectiveCode;
            }
        }

        /// <summary>
        /// Résout le code officiel (OcrCode), le libellé (OcrName) et le numéro d'axe (DimCode 1 à 5)
        /// depuis le cache mémoire OOCR/OPRC (O(1), 0 requête SQL), avec fallback SQL unitaire si besoin.
        /// </summary>
        public static int ResolveCostCenterInSap(string codeOrName, out string resolvedCode, out string resolvedName, out int resolvedDim)
        {
            resolvedCode = string.Empty;
            resolvedName = string.Empty;
            resolvedDim = 0;

            if (oCompany == null || !oCompany.Connected || string.IsNullOrEmpty(codeOrName))
                return 0;

            EnsureCostCenterCacheLoaded();

            string normKey = NormalizeForComparison(codeOrName);
            if (_costCenterCacheLoaded && !string.IsNullOrEmpty(normKey))
            {
                if (_costCenterByKey.TryGetValue(normKey, out CostCenterEntry cached))
                {
                    resolvedCode = cached.Code;
                    resolvedName = cached.Name;
                    resolvedDim = cached.DimCode;
                    return resolvedDim;
                }

                // Valeur déjà cherchée en base et inexistante : pas de nouvelle requête
                if (_costCenterMisses.Contains(normKey))
                    return 0;
            }

            // Fallback unitaire (si le préchargement global n'a pas pu tourner, ex. certains mocks)
            Recordset oRec = null;
            SAPbobsCOM.Fields fields = null;

            try
            {
                oRec = (Recordset)oCompany.GetBusinessObject(BoObjectTypes.BoRecordset);
                string safeVal = codeOrName.Replace("'", "''");

                // 1. Recherche exacte (insensible à la casse) dans OOCR par OcrCode ou OcrName
                string query = $"SELECT \"OcrCode\", \"OcrName\", \"DimCode\" FROM \"OOCR\" WHERE UPPER(\"OcrCode\") = UPPER('{safeVal}') OR UPPER(\"OcrName\") = UPPER('{safeVal}')";
                oRec.DoQuery(query);

                if (!oRec.EoF)
                {
                    fields = oRec.Fields;
                    resolvedCode = ReadFieldString(fields, "OcrCode");
                    resolvedName = ReadFieldString(fields, "OcrName");
                    string dimStr = ReadFieldString(fields, "DimCode");
                    if (int.TryParse(dimStr, out int dim) && dim >= 1 && dim <= 5)
                    {
                        resolvedDim = dim;
                    }
                    if (string.IsNullOrEmpty(resolvedCode))
                        resolvedCode = codeOrName;
                    RememberResolvedCostCenter(normKey, resolvedCode, resolvedName, resolvedDim);
                    return resolvedDim;
                }

                // 2. Fallback dans OPRC (Centres de coûts : PrcCode / PrcName / DimCode)
                ReleaseCom(ref fields);
                string queryOprc = $"SELECT \"PrcCode\", \"PrcName\", \"DimCode\" FROM \"OPRC\" WHERE UPPER(\"PrcCode\") = UPPER('{safeVal}') OR UPPER(\"PrcName\") = UPPER('{safeVal}')";
                oRec.DoQuery(queryOprc);

                if (!oRec.EoF)
                {
                    fields = oRec.Fields;
                    resolvedCode = ReadFieldString(fields, "PrcCode");
                    resolvedName = ReadFieldString(fields, "PrcName");
                    string dimStr = ReadFieldString(fields, "DimCode");
                    if (int.TryParse(dimStr, out int dim) && dim >= 1 && dim <= 5)
                    {
                        resolvedDim = dim;
                    }
                    if (string.IsNullOrEmpty(resolvedCode))
                        resolvedCode = codeOrName;
                    RememberResolvedCostCenter(normKey, resolvedCode, resolvedName, resolvedDim);
                    return resolvedDim;
                }

                if (_costCenterCacheLoaded && !string.IsNullOrEmpty(normKey))
                    _costCenterMisses.Add(normKey);
            }
            catch
            {
                // Ignorer si les tables ne sont pas accessibles
            }
            finally
            {
                ReleaseCom(ref fields);
                ReleaseCom(ref oRec);
            }

            return 0;
        }

        private static void RememberResolvedCostCenter(string normKey, string code, string name, int dim)
        {
            if (!_costCenterCacheLoaded || string.IsNullOrEmpty(normKey))
                return;

            var entry = new CostCenterEntry { Code = code, Name = name ?? string.Empty, DimCode = dim };
            _costCenterByKey[normKey] = entry;
            string normCode = NormalizeForComparison(code);
            if (!string.IsNullOrEmpty(normCode) && !_costCenterByKey.ContainsKey(normCode))
                _costCenterByKey[normCode] = entry;
        }

        public static int GetDimensionForCostCenter(string costCenterCode)
        {
            return ResolveCostCenterInSap(costCenterCode, out _, out _, out _);
        }

        private static string ReadFieldString(SAPbobsCOM.Fields fields, string fieldName)
        {
            SAPbobsCOM.Field field = null;
            try
            {
                field = fields.Item(fieldName);
                object val = field?.Value;
                if (val != null && !(val is DBNull))
                {
                    return val.ToString().Trim();
                }
            }
            catch
            {
                // Le champ n'existe pas
            }
            finally
            {
                ReleaseCom(ref field);
            }
            return string.Empty;
        }

        private static void ReleaseCom<T>(ref T comObj) where T : class
        {
            if (comObj != null)
            {
                try
                {
                    if (Marshal.IsComObject(comObj))
                    {
                        Marshal.ReleaseComObject(comObj);
                    }
                }
                catch
                {
                    // Ignorer en mode test unitaire
                }
                comObj = null;
            }
        }

        /// <summary>
        /// Nettoyage propre des objets COM à l'arrêt du programme
        /// </summary>
        private static void CleanupResources()
        {
            try
            {
                if (_verificationTimer != null)
                {
                    _verificationTimer.Stop();
                    _verificationTimer.Dispose();
                    _verificationTimer = null;
                }

                if (_uiDispatcher != null)
                {
                    _uiDispatcher.Dispose();
                    _uiDispatcher = null;
                }

                FlushLogQueue();
                ResetCaches();

                if (oCompany != null)
                {
                    if (oCompany.Connected)
                    {
                        oCompany.Disconnect();
                    }
                    ReleaseCom(ref oCompany);
                }

                ReleaseCom(ref sboApplication);

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            catch
            {
                // Ignorer les erreurs lors du nettoyage de fermeture
            }
        }
    }

    /// <summary>
    /// Configuration pour chaque type de formulaire SAP géré
    /// </summary>
    public class FormConfig
    {
        public string FormType { get; set; }
        public string FormName { get; set; }
        public string MatrixUID { get; set; }
        public string ItemCodeCol { get; set; }
        public string CostCenterCol { get; set; }
    }
}
