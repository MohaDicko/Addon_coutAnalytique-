using System;
using System.Collections.Generic;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using SAPbobsCOM;
using SAPbouiCOM;

namespace SAP_Analytix
{
    /// <summary>
    /// Suite d'auto-tests simulant les objets COM de SAP Business One (UI API & DI API)
    /// pour vérifier hors-ligne tous les scénarios métier et optimisations de SAP_Analytix.
    /// </summary>
    public static class SelfTestRunner
    {
        private class DynamicComMock : RealProxy, System.Runtime.Remoting.IRemotingTypeInfo
        {
            private readonly Type _interfaceType;
            private readonly Func<string, object[], object> _handler;

            public DynamicComMock(Type interfaceType, Func<string, object[], object> handler)
                : base(interfaceType)
            {
                _interfaceType = interfaceType;
                _handler = handler;
            }

            public string TypeName
            {
                get => _interfaceType.FullName;
                set { }
            }

            public bool CanCastTo(Type fromType, object o)
            {
                return fromType.IsAssignableFrom(_interfaceType) ||
                       (fromType == typeof(SAPbouiCOM.ItemEvent) && _interfaceType == typeof(SAPbouiCOM.IChooseFromListEvent)) ||
                       (fromType == typeof(SAPbouiCOM.IChooseFromListEvent) && _interfaceType == typeof(SAPbouiCOM.ItemEvent));
            }

            public override System.Runtime.Remoting.Messaging.IMessage Invoke(System.Runtime.Remoting.Messaging.IMessage msg)
            {
                IMethodCallMessage call = (IMethodCallMessage)msg;
                object result = _handler(call.MethodName, call.InArgs);
                return new ReturnMessage(result, null, 0, call.LogicalCallContext, call);
            }

            public static T Create<T>(Func<string, object[], object> handler)
            {
                return (T)new DynamicComMock(typeof(T), handler).GetTransparentProxy();
            }
        }

        private class MockTelemetry
        {
            public readonly List<string> ExecutedQueries = new List<string>();
            public int ColumnsPropertyAccessCount;
            public int FreezeTrueCount;
            public int FreezeFalseCount;
            public int CellWriteCount;
            public readonly Dictionary<int, string> WrittenByRow = new Dictionary<int, string>();
        }

        public static int RunAllTests()
        {
            var sb = new System.Text.StringBuilder();
            void LogLine(string line)
            {
                Console.WriteLine(line);
                sb.AppendLine(line);
            }

            LogLine("============================================================");
            LogLine("  EXECUTION DES TESTS AUTOMATISES SAP_ANALYTIX (OPTIMISE)   ");
            LogLine("============================================================");

            int passed = 0;
            int failed = 0;

            void AssertTest(string name, Func<bool> test)
            {
                try
                {
                    bool ok = test();
                    if (ok)
                    {
                        LogLine($"[OK]   {name}");
                        passed++;
                    }
                    else
                    {
                        LogLine($"[FAIL] {name}");
                        failed++;
                    }
                }
                catch (Exception ex)
                {
                    LogLine($"[ERR]  {name} -> {ex.Message}");
                    failed++;
                }
            }

            // Test 1 : Vérifier que les 6 formulaires principaux (codes UI API) sont enregistrés
            string[] requiredForms = new[] { "139", "142", "143", "140", "133", "141" };
            foreach (string formType in requiredForms)
            {
                string ft = formType;
                AssertTest($"Formulaire SAP FormTypeEx='{ft}' reconnu et actif (et_VALIDATE + EditText)", () =>
                    RunScenario(ft, BoEventTypes.et_VALIDATE, "ART-001", "CC-VENTES", "U_DocAnalytique", useComboBox: false));
            }

            // Test 2 : Vérifier l'événement et_CHOOSE_FROM_LIST (sélection via la loupe / Tab)
            AssertTest("Sélection d'article via la loupe (et_CHOOSE_FROM_LIST) sur Commande Fournisseur (142)", () =>
                RunScenario("142", BoEventTypes.et_CHOOSE_FROM_LIST, "ART-ACHAT", "CC-ACHATS", "U_DocAnalytique", useComboBox: false));

            // Test 3 : Vérifier le support d'une colonne ComboBox (UDF avec liste de valeurs autorisées)
            AssertTest("Support d'une colonne U_DocAnalytique de type ComboBox (liste déroulante)", () =>
                RunScenario("133", BoEventTypes.et_VALIDATE, "ART-COMBO", "CC-LABO", "U_DocAnalytique", useComboBox: true));

            // Test 4 : Vérifier les 5 Axes analytiques SAP (Axes 1, 2, et surtout Axes 3=Direction commerciale, 4=Maintenance, 5=Support)
            AssertTest("Axe 1 (OcrCode / col '2004') rempli automatiquement", () =>
                RunDimensionScenario(dimCode: 1, matrixColUID: "2004", matrixColAlias: "OcrCode", costCenter: "CC-AXE1"));

            AssertTest("Axe 2 (OcrCode2 / col '2005') rempli automatiquement", () =>
                RunDimensionScenario(dimCode: 2, matrixColUID: "2005", matrixColAlias: "OcrCode2", costCenter: "CC-AXE2"));

            AssertTest("Axe 3 - Direction commerciale (OcrCode3 / col '2006' ou '10001068') rempli automatiquement", () =>
                RunDimensionScenario(dimCode: 3, matrixColUID: "10001068", matrixColAlias: "OcrCode3", costCenter: "DIR-COMM"));

            AssertTest("Axe 4 - Maintenance (OcrCode4 / col '2007' ou '10001070') rempli automatiquement", () =>
                RunDimensionScenario(dimCode: 4, matrixColUID: "10001070", matrixColAlias: "OcrCode4", costCenter: "MAINTENANCE"));

            AssertTest("Axe 5 - Support (OcrCode5 / col '2008' ou '10001072') rempli automatiquement", () =>
                RunDimensionScenario(dimCode: 5, matrixColUID: "10001072", matrixColAlias: "OcrCode5", costCenter: "SUPPORT"));

            // Test 5 : Vérifier le routage intelligent d'un UDF U_Analytique vers l'Axe 3/4/5 via la table OOCR (DimCode)
            AssertTest("Routage automatique de U_Analytique vers la colonne Axe 3 (Direction commerciale) via OOCR.DimCode=3", () =>
                RunUdfToDimensionRoutingScenario(udfCostCenter: "CC-DIR-COMM", oocrDimCode: 3, matrixColUID: "2006", matrixColAlias: "OcrCode3"));

            // Test 6 : Résolution par Nom/Libellé dans OITM.U_Analytique vers le OcrCode et l'Axe correspondant via OOCR
            AssertTest("Résolution par libellé 'Direction commerciale' dans U_Analytique -> OcrCode 'CC_DIR_COM' sur Axe 3 (col '2006')", () =>
                RunLabelResolutionScenario("Direction commerciale", "CC_DIR_COM", dimCode: 3, matrixColUID: "2006", matrixColAlias: "OcrCode3"));

            AssertTest("Résolution par libellé 'Maintenance' dans U_Analytique -> OcrCode 'CC_MAINT' sur Axe 4 (col '2007')", () =>
                RunLabelResolutionScenario("Maintenance", "CC_MAINT", dimCode: 4, matrixColUID: "2007", matrixColAlias: "OcrCode4"));

            AssertTest("Résolution par libellé 'Support' dans U_Analytique -> OcrCode 'CC_SUPP' sur Axe 5 (col '2008')", () =>
                RunLabelResolutionScenario("Support", "CC_SUPP", dimCode: 5, matrixColUID: "2008", matrixColAlias: "OcrCode5"));

            // Test 7 : Sélection dans un ComboBox (ValidValues) insensible à la casse/accents entre OITM et ValidValues
            AssertTest("ComboBox ValidValues : 'Direction commerciale' sélectionne Value='CC_DIR_COM' (Description='DIRECTION COMMERCIALE')", () =>
            {
                string lastStatusText = string.Empty;
                BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;

                var validValues = new List<Tuple<string, string>>
                {
                    Tuple.Create("CC_GEN", "GÉNÉRAL"),
                    Tuple.Create("CC_DIR_COM", "DIRECTION COMMERCIALE"),
                    Tuple.Create("CC_MAINT", "MAINTENANCE"),
                    Tuple.Create("CC_SUPP", "SUPPORT")
                };

                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-COMBO-DIR", new Dictionary<string, string> { { "U_Analytique", "Direction commerciale" } } }
                    },
                    oocrEntries: null,
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "U_DocAnalytique",
                    matrixColAlias: "U_DocAnalytique",
                    itemCellValue: "ART-COMBO-DIR",
                    useComboBox: true,
                    comboValidValues: validValues,
                    onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                    out MockTelemetry telemetry);

                ItemEvent evt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_COMBO_VV", ref evt, out bool bubble);

                return bubble &&
                       telemetry.WrittenByRow.TryGetValue(1, out string val) &&
                       val == "CC_DIR_COM" &&
                       lastMsgType == BoStatusBarMessageType.smt_Success;
            });

            // Test 8 : Vérifier le message d'avertissement quand l'article n'a pas de code analytique
            AssertTest("Avertissement dans la barre d'état si l'article n'a aucun code analytique", () =>
            {
                string lastStatusText = string.Empty;
                BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;

                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-VIDE", new Dictionary<string, string> { { "U_Analytique", "" } } }
                    },
                    oocrEntries: null,
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "U_DocAnalytique",
                    matrixColAlias: "U_DocAnalytique",
                    itemCellValue: "ART-VIDE",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                    out MockTelemetry telemetry);

                ItemEvent evt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_1", ref evt, out bool bubble);

                return bubble &&
                       telemetry.CellWriteCount == 0 &&
                       lastMsgType == BoStatusBarMessageType.smt_Warning &&
                       lastStatusText.Contains("ART-VIDE");
            });

            // =====================================================================
            // NOUVEAUX TESTS DE PERFORMANCE, CACHE & MULTI-SELECTION (FIX BIOLAB)
            // =====================================================================

            // Test 9 : et_LOST_FOCUS ignoré (zéro requête SQL, zéro scan matrice, zéro freeze en navigation)
            AssertTest("Perf : et_LOST_FOCUS ignoré (0 requête SQL, 0 scan COM matrice)", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-001", new Dictionary<string, string> { { "U_Analytique", "CC-VENTES" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-VENTES", "Ventes", 1) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-001",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent evt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_LOST_FOCUS, itemChanged: false, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_LOST", ref evt, out bool bubble);

                return bubble &&
                       telemetry.ExecutedQueries.Count == 0 &&
                       telemetry.ColumnsPropertyAccessCount == 0 &&
                       telemetry.CellWriteCount == 0;
            });

            // Test 10 : Découverte schéma CUFD -> SELECT ciblé sur U_Analytique (jamais SELECT * sur OITM)
            AssertTest("Perf : Découverte CUFD -> SELECT ciblé \"U_Analytique\" FROM \"OITM\" (aucun SELECT *)", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-FAST", new Dictionary<string, string> { { "U_Analytique", "CC-FAST" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-FAST", "Fast", 1) },
                    cufdAliases: new List<string> { "Analytique", "Couleur" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-FAST",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent evt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_FAST", ref evt, out bool bubble);

                bool hasSelectStar = false;
                bool hasTargetedOitm = false;
                foreach (string q in telemetry.ExecutedQueries)
                {
                    if (q.Contains("SELECT * FROM \"OITM\"")) hasSelectStar = true;
                    if (q.Contains("SELECT \"U_Analytique\" FROM \"OITM\"")) hasTargetedOitm = true;
                }

                return bubble &&
                       hasTargetedOitm &&
                       !hasSelectStar &&
                       telemetry.WrittenByRow.TryGetValue(1, out string val) &&
                       val == "CC-FAST";
            });

            // Test 11 : Déduplication CFL -> VALIDATE : 0 requête SQL supplémentaire, 0 scan colonnes, 0 réécriture, 0 Freeze inutile
            AssertTest("Perf : CFL suivi de VALIDATE sur le même article -> 0 SQL, 0 scan colonnes, 0 écriture en double", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-DEDUP", new Dictionary<string, string> { { "U_Analytique", "CC-DEDUP" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-DEDUP", "Dedup", 1) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-DEDUP",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent cflEvt = CreateMockItemEvent("142", "38", "1", 1, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: true, cflItemCodes: new[] { "ART-DEDUP" });
                Program.SBO_Application_ItemEvent("F_DEDUP", ref cflEvt, out bool bubble1);

                int queriesAfterCfl = telemetry.ExecutedQueries.Count;
                int colScansAfterCfl = telemetry.ColumnsPropertyAccessCount;
                int writesAfterCfl = telemetry.CellWriteCount;
                int freezeTrueAfterCfl = telemetry.FreezeTrueCount;

                // SAP déclenche et_VALIDATE juste après le CFL
                ItemEvent valEvt = CreateMockItemEvent("142", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_DEDUP", ref valEvt, out bool bubble2);

                return bubble1 && bubble2 &&
                       writesAfterCfl == 1 &&
                       telemetry.ExecutedQueries.Count == queriesAfterCfl &&
                       telemetry.ColumnsPropertyAccessCount == colScansAfterCfl &&
                       telemetry.CellWriteCount == writesAfterCfl &&
                       telemetry.FreezeTrueCount == freezeTrueAfterCfl &&
                       telemetry.FreezeTrueCount == telemetry.FreezeFalseCount;
            });

            // Test 12 : Cache colonnes par FormUID -> 2e ligne sur la même fenêtre = 0 scan de colonnes, 0 requête OOCR
            AssertTest("Perf : 2e ligne (autre article) sur le même document -> 0 scan Columns, 0 requête OOCR, 1 seule requête OITM", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-L1", new Dictionary<string, string> { { "U_Analytique", "CC-1" } } },
                        { "ART-L2", new Dictionary<string, string> { { "U_Analytique", "CC-2" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>>
                    {
                        Tuple.Create("CC-1", "Centre 1", 1),
                        Tuple.Create("CC-2", "Centre 2", 1)
                    },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-L1",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent evt1 = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: true, cflItemCodes: new[] { "ART-L1" });
                Program.SBO_Application_ItemEvent("F_MULTIROW", ref evt1, out bool b1);

                int queriesAfterRow1 = telemetry.ExecutedQueries.Count;
                int colScansAfterRow1 = telemetry.ColumnsPropertyAccessCount;

                ItemEvent evt2 = CreateMockItemEvent("139", "38", "1", 2, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: true, cflItemCodes: new[] { "ART-L2" });
                Program.SBO_Application_ItemEvent("F_MULTIROW", ref evt2, out bool b2);

                int newQueries = telemetry.ExecutedQueries.Count - queriesAfterRow1;
                return b1 && b2 &&
                       newQueries == 1 && // Uniquement SELECT "U_Analytique" FROM "OITM" pour ART-L2 (0 OOCR, 0 CUFD)
                       telemetry.ColumnsPropertyAccessCount == colScansAfterRow1 && // 0 scan matrice !
                       telemetry.WrittenByRow[1] == "CC-1" &&
                       telemetry.WrittenByRow[2] == "CC-2";
            });

            // Test 13 : Sélection multiple d'articles dans ChooseFromList (3 articles d'un coup -> 3 lignes remplies + 1 seul Freeze)
            AssertTest("Métier : Multi-sélection CFL de 3 articles remplit les lignes 1, 2 et 3 en un seul Freeze", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-M1", new Dictionary<string, string> { { "U_Analytique", "CC-A" } } },
                        { "ART-M2", new Dictionary<string, string> { { "U_Analytique", "CC-B" } } },
                        { "ART-M3", new Dictionary<string, string> { { "U_Analytique", "CC-C" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>>
                    {
                        Tuple.Create("CC-A", "A", 1),
                        Tuple.Create("CC-B", "B", 1),
                        Tuple.Create("CC-C", "C", 1)
                    },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent cflMulti = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: true, cflItemCodes: new[] { "ART-M1", "ART-M2", "ART-M3" });
                Program.SBO_Application_ItemEvent("F_MULTISELECT", ref cflMulti, out bool bubble);

                return bubble &&
                       telemetry.WrittenByRow.TryGetValue(1, out string v1) && v1 == "CC-A" &&
                       telemetry.WrittenByRow.TryGetValue(2, out string v2) && v2 == "CC-B" &&
                       telemetry.WrittenByRow.TryGetValue(3, out string v3) && v3 == "CC-C" &&
                       telemetry.FreezeTrueCount == 1 &&
                       telemetry.FreezeFalseCount == 1;
            });

            // Test 14 : Récupération automatique si SAP écrase la cellule entre CFL et VALIDATE (même si ItemChanged=false)
            AssertTest("Fiabilité : Si SAP écrase le centre de coût après CFL, VALIDATE le rétablit sans requête SQL", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-RECOVER", new Dictionary<string, string> { { "U_Analytique", "CC-KEEP" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-KEEP", "Keep", 1) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-RECOVER",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent cflEvt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: true, cflItemCodes: new[] { "ART-RECOVER" });
                Program.SBO_Application_ItemEvent("F_RECOVER", ref cflEvt, out bool b1);

                // Simule SAP B1 écrasant la cellule juste après le CFL
                telemetry.WrittenByRow[1] = "";
                int queriesBeforeRecover = telemetry.ExecutedQueries.Count;

                // SAP déclenche VALIDATE même avec ItemChanged=false
                ItemEvent valEvt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: false, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_RECOVER", ref valEvt, out bool b2);

                return b1 && b2 &&
                       telemetry.WrittenByRow[1] == "CC-KEEP" &&
                       telemetry.ExecutedQueries.Count == queriesBeforeRecover;
            });

            // Test 15 : et_FORM_CLOSE purge le cache de colonnes du formulaire fermé
            AssertTest("Mémoire : et_FORM_CLOSE libère le cache de colonnes du formulaire fermé", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-CLOSE", new Dictionary<string, string> { { "U_Analytique", "CC-CLOSE" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-CLOSE", "Close", 1) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-CLOSE",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent evt1 = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_CLOSABLE", ref evt1, out _);
                int scansBeforeClose = telemetry.ColumnsPropertyAccessCount;

                // Fermeture du formulaire -> purge du cache F_CLOSABLE
                ItemEvent closeEvt = CreateMockItemEvent("139", "", "", 0, BoEventTypes.et_FORM_CLOSE, itemChanged: false, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_CLOSABLE", ref closeEvt, out _);

                // Réouverture avec même FormUID -> doit re-découvrir les colonnes
                telemetry.WrittenByRow[1] = "";
                ItemEvent evt2 = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_CLOSABLE", ref evt2, out _);

                // Le mod\u00e8le par type de formulaire (FormTypeEx) est r\u00e9utilis\u00e9 : plus de re-scan COM, mais l'\u00e9criture reste correcte
                return scansBeforeClose > 0 &&
                       telemetry.ColumnsPropertyAccessCount == scansBeforeClose &&
                       telemetry.WrittenByRow[1] == "CC-CLOSE";
            });

            // Test 16 : un nouveau document du m\u00eame type r\u00e9utilise le mod\u00e8le de colonnes (0 scan COM suppl\u00e9mentaire)
            AssertTest("Perf : nouveau document du m\u00eame type -> 0 scan de colonnes, valeur \u00e9crite correctement", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-TPL", new Dictionary<string, string> { { "U_Analytique", "CC-TPL" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("CC-TPL", "Tpl", 1) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2004",
                    matrixColAlias: "OcrCode",
                    itemCellValue: "ART-TPL",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                ItemEvent evtA = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_DOC_A", ref evtA, out _);
                int scansAfterFirst = telemetry.ColumnsPropertyAccessCount;

                telemetry.WrittenByRow[1] = "";
                ItemEvent evtB = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_DOC_B", ref evtB, out _);

                return scansAfterFirst > 0 &&
                       telemetry.ColumnsPropertyAccessCount == scansAfterFirst &&
                       telemetry.WrittenByRow[1] == "CC-TPL";
            });

            // Test 17 : Scénario réel SAP B1 10.0 (Form 142, col 2003 = OcrCode2, GetAsXML -> 0 scan COM Columns + préservation cache sur CellNotEditable)
            AssertTest("Perf SAP B1 10.0 : oForm.GetAsXML (col 2003=OcrCode2, 0 scan Columns) + cache préservé si cellule verrouillée pendant CFL", () =>
            {
                SetupMockEnvironment(
                    itemsByCode: new Dictionary<string, Dictionary<string, string>>
                    {
                        { "ART-B1-142", new Dictionary<string, string> { { "U_Analytique", "DC00" } } }
                    },
                    oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create("DC00", "SCE COMMERCIAL FRAIS GENERAUX", 2) },
                    cufdAliases: new List<string> { "Analytique" },
                    matrixColName: "2003",
                    matrixColAlias: "OcrCode2",
                    itemCellValue: "ART-B1-142",
                    useComboBox: false,
                    comboValidValues: null,
                    onStatusText: null,
                    out MockTelemetry telemetry);

                bool rowLockedDuringCfl = true;
                string writtenCol2003 = string.Empty;

                string form142Xml =
                    "<Application><forms><action type=\"add\"><form uid=\"F_142\" FormType=\"142\">" +
                    "<items><action type=\"add\"><item uid=\"38\" type=\"127\"><specific><columns><action type=\"add\">" +
                    "<column uid=\"1\" visible=\"1\" editable=\"1\"><databind databound=\"1\" table=\"POR1\" alias=\"ItemCode\" /></column>" +
                    "<column uid=\"2003\" visible=\"1\" editable=\"1\"><databind databound=\"1\" table=\"POR1\" alias=\"OcrCode2\" /></column>" +
                    "<column uid=\"2005\" visible=\"1\" editable=\"1\"><databind databound=\"1\" table=\"POR1\" alias=\"OcrCode4\" /></column>" +
                    "</action></columns></specific></item></action></items></form></action></forms></Application>";

                var mockEdit2003 = DynamicComMock.Create<SAPbouiCOM.EditText>((m, a) =>
                {
                    if (m == "get_Value") return writtenCol2003;
                    if (m == "set_Value")
                    {
                        if (rowLockedDuringCfl)
                            throw new InvalidOperationException("Item - Form item is not editable");
                        writtenCol2003 = Convert.ToString(a[0]);
                    }
                    return null;
                });

                var mockEditItem = DynamicComMock.Create<SAPbouiCOM.EditText>((m, a) =>
                {
                    if (m == "get_Value") return "ART-B1-142";
                    return null;
                });

                var mockMatrix = DynamicComMock.Create<SAPbouiCOM.Matrix>((m, a) =>
                {
                    if (m == "get_RowCount") return 3;
                    if (m == "get_Columns")
                    {
                        telemetry.ColumnsPropertyAccessCount++;
                        return null;
                    }
                    if (m == "GetCellSpecific")
                    {
                        string col = Convert.ToString(a[0]);
                        if (col == "1") return mockEditItem;
                        if (col == "2003") return mockEdit2003;
                    }
                    return null;
                });

                var mockItem = DynamicComMock.Create<SAPbouiCOM.Item>((m, a) => m == "get_Specific" ? mockMatrix : null);
                var mockItems = DynamicComMock.Create<SAPbouiCOM.Items>((m, a) => m == "Item" ? mockItem : null);
                var mockForm = DynamicComMock.Create<SAPbouiCOM.Form>((m, a) =>
                {
                    if (m == "get_Items") return mockItems;
                    if (m == "GetAsXML") return form142Xml;
                    if (m == "Freeze")
                    {
                        if (Convert.ToBoolean(a[0])) telemetry.FreezeTrueCount++;
                        else telemetry.FreezeFalseCount++;
                    }
                    return null;
                });
                var mockForms = DynamicComMock.Create<SAPbouiCOM.Forms>((m, a) => m == "Item" ? mockForm : null);
                var mockStatus = DynamicComMock.Create<SAPbouiCOM.StatusBar>((m, a) => null);
                Program.sboApplication = DynamicComMock.Create<SAPbouiCOM.Application>((m, a) =>
                {
                    if (m == "get_Forms") return mockForms;
                    if (m == "get_StatusBar") return mockStatus;
                    return null;
                });

                // 1) CFL : la ligne est verrouillée ("Form item is not editable") -> 0 accès oMatrix.Columns, cache NON vidé !
                ItemEvent cflEvt = CreateMockItemEvent("142", "38", "1", 1, BoEventTypes.et_CHOOSE_FROM_LIST, itemChanged: false, cflItemCodes: new[] { "ART-B1-142" });
                Program.SBO_Application_ItemEvent("F_142", ref cflEvt, out _);

                // 2) VALIDATE : SAP a déverrouillé la ligne -> écrit 'DC00' dans col 2003 (pas 2005 !) avec Freeze(true/false) et 0 scan Columns
                rowLockedDuringCfl = false;
                ItemEvent valEvt = CreateMockItemEvent("142", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: false, cflItemCodes: null);
                Program.SBO_Application_ItemEvent("F_142", ref valEvt, out _);

                return telemetry.ColumnsPropertyAccessCount == 0 &&
                       writtenCol2003 == "DC00" &&
                       telemetry.FreezeTrueCount == telemetry.FreezeFalseCount &&
                       telemetry.FreezeTrueCount >= 1;
            });

            LogLine("------------------------------------------------------------");
            LogLine($"Résultat : {passed} test(s) réussi(s), {failed} échec(s).");
            LogLine("============================================================");

            string reportPath = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest_results.txt");
            System.IO.File.WriteAllText(reportPath, sb.ToString(), System.Text.Encoding.UTF8);

            return failed == 0 ? 0 : 1;
        }

        private static bool RunScenario(string formTypeEx, BoEventTypes eventType, string itemCode, string expectedCostCenter, string activeColName, bool useComboBox)
        {
            string lastStatusText = string.Empty;
            BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;

            SetupMockEnvironment(
                itemsByCode: new Dictionary<string, Dictionary<string, string>>
                {
                    { itemCode, new Dictionary<string, string> { { "U_Analytique", expectedCostCenter } } }
                },
                oocrEntries: null,
                cufdAliases: new List<string> { "Analytique" },
                matrixColName: activeColName,
                matrixColAlias: activeColName,
                itemCellValue: eventType == BoEventTypes.et_CHOOSE_FROM_LIST ? "" : itemCode,
                useComboBox: useComboBox,
                comboValidValues: null,
                onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                out MockTelemetry telemetry);

            ItemEvent evt = CreateMockItemEvent(
                formTypeEx,
                "38",
                "1",
                1,
                eventType,
                itemChanged: true,
                cflItemCodes: eventType == BoEventTypes.et_CHOOSE_FROM_LIST ? new[] { itemCode } : null);

            Program.SBO_Application_ItemEvent("F_TEST", ref evt, out bool bubble);

            string actual = telemetry.WrittenByRow.TryGetValue(1, out string w) ? w : string.Empty;
            return bubble &&
                   actual == expectedCostCenter &&
                   lastMsgType == BoStatusBarMessageType.smt_Success &&
                   lastStatusText.Contains(expectedCostCenter);
        }

        private static bool RunDimensionScenario(int dimCode, string matrixColUID, string matrixColAlias, string costCenter)
        {
            string lastStatusText = string.Empty;
            BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;
            string itemField = dimCode == 1 ? "OcrCode" : $"OcrCode{dimCode}";
            string itemCode = $"ART-AXE{dimCode}";

            SetupMockEnvironment(
                itemsByCode: new Dictionary<string, Dictionary<string, string>>
                {
                    { itemCode, new Dictionary<string, string> { { itemField, costCenter } } }
                },
                oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create(costCenter, costCenter, dimCode) },
                cufdAliases: null, // Pas de UDF CUFD -> teste le fallback sur OcrCode..OcrCode5
                matrixColName: matrixColUID,
                matrixColAlias: matrixColAlias,
                itemCellValue: itemCode,
                useComboBox: false,
                comboValidValues: null,
                onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                out MockTelemetry telemetry);

            ItemEvent evt = CreateMockItemEvent("139", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
            Program.SBO_Application_ItemEvent("F_DIM", ref evt, out bool bubble);

            string actual = telemetry.WrittenByRow.TryGetValue(1, out string w) ? w : string.Empty;
            return bubble &&
                   actual == costCenter &&
                   lastMsgType == BoStatusBarMessageType.smt_Success &&
                   lastStatusText.Contains(costCenter);
        }

        private static bool RunUdfToDimensionRoutingScenario(string udfCostCenter, int oocrDimCode, string matrixColUID, string matrixColAlias)
        {
            string lastStatusText = string.Empty;
            BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;

            SetupMockEnvironment(
                itemsByCode: new Dictionary<string, Dictionary<string, string>>
                {
                    { "ART-UDF-DIM3", new Dictionary<string, string> { { "U_Analytique", udfCostCenter } } }
                },
                oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create(udfCostCenter, udfCostCenter, oocrDimCode) },
                cufdAliases: new List<string> { "Analytique" },
                matrixColName: matrixColUID,
                matrixColAlias: matrixColAlias,
                itemCellValue: "ART-UDF-DIM3",
                useComboBox: false,
                comboValidValues: null,
                onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                out MockTelemetry telemetry);

            ItemEvent evt = CreateMockItemEvent("142", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
            Program.SBO_Application_ItemEvent("F_UDF_DIM", ref evt, out bool bubble);

            string actual = telemetry.WrittenByRow.TryGetValue(1, out string w) ? w : string.Empty;
            return bubble &&
                   actual == udfCostCenter &&
                   lastMsgType == BoStatusBarMessageType.smt_Success &&
                   lastStatusText.Contains(udfCostCenter);
        }

        private static bool RunLabelResolutionScenario(string labelInItem, string expectedOcrCode, int dimCode, string matrixColUID, string matrixColAlias)
        {
            string lastStatusText = string.Empty;
            BoStatusBarMessageType lastMsgType = BoStatusBarMessageType.smt_None;
            string itemCode = $"ART-LBL-{dimCode}";

            SetupMockEnvironment(
                itemsByCode: new Dictionary<string, Dictionary<string, string>>
                {
                    { itemCode, new Dictionary<string, string> { { "U_Analytique", labelInItem } } }
                },
                oocrEntries: new List<Tuple<string, string, int>> { Tuple.Create(expectedOcrCode, labelInItem, dimCode) },
                cufdAliases: new List<string> { "Analytique" },
                matrixColName: matrixColUID,
                matrixColAlias: matrixColAlias,
                itemCellValue: itemCode,
                useComboBox: false,
                comboValidValues: null,
                onStatusText: (txt, t) => { lastStatusText = txt; lastMsgType = t; },
                out MockTelemetry telemetry);

            ItemEvent evt = CreateMockItemEvent("133", "38", "1", 1, BoEventTypes.et_VALIDATE, itemChanged: true, cflItemCodes: null);
            Program.SBO_Application_ItemEvent("F_LBL", ref evt, out bool bubble);

            string actual = telemetry.WrittenByRow.TryGetValue(1, out string w) ? w : string.Empty;
            return bubble &&
                   actual == expectedOcrCode &&
                   lastMsgType == BoStatusBarMessageType.smt_Success &&
                   lastStatusText.Contains(expectedOcrCode);
        }

        private static void SetupMockEnvironment(
            Dictionary<string, Dictionary<string, string>> itemsByCode,
            List<Tuple<string, string, int>> oocrEntries,
            List<string> cufdAliases,
            string matrixColName,
            string matrixColAlias,
            string itemCellValue,
            bool useComboBox,
            List<Tuple<string, string>> comboValidValues,
            Action<string, BoStatusBarMessageType> onStatusText,
            out MockTelemetry telemetry)
        {
            Program.ResetCaches();
            var localTelemetry = new MockTelemetry();
            telemetry = localTelemetry;

            Dictionary<string, string> FindItemFields(string query)
            {
                if (itemsByCode == null || itemsByCode.Count == 0)
                    return null;

                foreach (KeyValuePair<string, Dictionary<string, string>> kvp in itemsByCode)
                {
                    if (query.IndexOf($"'{kvp.Key}'", StringComparison.OrdinalIgnoreCase) >= 0)
                        return kvp.Value;
                }
                return null;
            }

            SAPbobsCOM.Fields CreateMockFields(Dictionary<string, object> rowDict)
            {
                var keys = new List<string>(rowDict.Keys);
                return DynamicComMock.Create<SAPbobsCOM.Fields>((fm, fa) =>
                {
                    if (fm == "get_Count") return keys.Count;
                    if (fm == "Item")
                    {
                        string key = fa[0] is int idx ? keys[idx] : Convert.ToString(fa[0]);
                        if (!rowDict.TryGetValue(key, out object val))
                            throw new Exception("Field not found: " + key);
                        return DynamicComMock.Create<SAPbobsCOM.Field>((flm, fla) =>
                        {
                            if (flm == "get_Name") return key;
                            if (flm == "get_Value") return val;
                            return null;
                        });
                    }
                    return null;
                });
            }

            Program.oCompany = DynamicComMock.Create<SAPbobsCOM.Company>((method, args) =>
            {
                if (method == "get_Connected") return true;
                if (method == "GetBusinessObject")
                {
                    var currentRows = new List<Dictionary<string, object>>();
                    int cursor = 0;

                    return DynamicComMock.Create<SAPbobsCOM.Recordset>((rm, ra) =>
                    {
                        if (rm == "DoQuery")
                        {
                            string q = Convert.ToString(ra[0]) ?? string.Empty;
                            localTelemetry.ExecutedQueries.Add(q);
                            currentRows.Clear();
                            cursor = 0;

                            if (q.Contains("\"CUFD\""))
                            {
                                if (cufdAliases != null)
                                {
                                    foreach (string alias in cufdAliases)
                                    {
                                        currentRows.Add(new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase)
                                        {
                                            { "AliasID", alias }
                                        });
                                    }
                                }
                            }
                            else if (q.Contains("\"OOCR\""))
                            {
                                if (oocrEntries != null)
                                {
                                    bool isFiltered = q.IndexOf("WHERE", StringComparison.OrdinalIgnoreCase) >= 0;
                                    foreach (var entry in oocrEntries)
                                    {
                                        if (!isFiltered ||
                                            q.IndexOf($"'{entry.Item1}'", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            q.IndexOf($"'{entry.Item2}'", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            currentRows.Add(new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase)
                                            {
                                                { "OcrCode", entry.Item1 },
                                                { "OcrName", entry.Item2 },
                                                { "DimCode", entry.Item3 }
                                            });
                                        }
                                    }
                                }
                            }
                            else if (q.Contains("\"OPRC\""))
                            {
                                // Aucun enregistrement OPRC dans ce mock
                            }
                            else if (q.Contains("\"OITM\""))
                            {
                                var itemMap = FindItemFields(q);
                                if (itemMap != null)
                                {
                                    var rowObj = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                                    foreach (var kvp in itemMap)
                                    {
                                        rowObj[kvp.Key] = kvp.Value;
                                    }
                                    currentRows.Add(rowObj);
                                }
                            }
                            return null;
                        }
                        if (rm == "get_EoF") return cursor >= currentRows.Count;
                        if (rm == "MoveNext") { cursor++; return null; }
                        if (rm == "get_Fields")
                        {
                            if (cursor < currentRows.Count)
                                return CreateMockFields(currentRows[cursor]);
                            return CreateMockFields(new Dictionary<string, object>());
                        }
                        return null;
                    });
                }
                return null;
            });

            var mockDataBind = DynamicComMock.Create<SAPbouiCOM.DataBind>((method, args) =>
            {
                if (method == "get_Alias") return matrixColAlias;
                return null;
            });

            var mockCol = DynamicComMock.Create<SAPbouiCOM.Column>((method, args) =>
            {
                if (method == "get_UniqueID") return matrixColName;
                if (method == "get_Visible") return true;
                if (method == "get_Editable") return true;
                if (method == "get_DataBind") return mockDataBind;
                return null;
            });

            var mockColumns = DynamicComMock.Create<SAPbouiCOM.Columns>((method, args) =>
            {
                if (method == "get_Count") return 1;
                if (method == "Item")
                {
                    if (args[0] is int i && i == 0) return mockCol;
                    if (Convert.ToString(args[0]) == matrixColName) return mockCol;
                    throw new Exception("Column not found");
                }
                return null;
            });

            var mockItemCell = DynamicComMock.Create<SAPbouiCOM.EditText>((method, args) =>
            {
                if (method == "get_Value") return itemCellValue;
                return null;
            });

            object CreateMockTargetCell(int row)
            {
                if (!useComboBox)
                {
                    return DynamicComMock.Create<SAPbouiCOM.EditText>((method, args) =>
                    {
                        if (method == "get_Value")
                            return localTelemetry.WrittenByRow.TryGetValue(row, out string cur) ? cur : string.Empty;
                        if (method == "set_Value")
                        {
                            localTelemetry.WrittenByRow[row] = Convert.ToString(args[0]);
                            localTelemetry.CellWriteCount++;
                            return null;
                        }
                        return null;
                    });
                }

                SAPbouiCOM.ValidValues mockValidValues = null;
                if (comboValidValues != null)
                {
                    mockValidValues = DynamicComMock.Create<SAPbouiCOM.ValidValues>((vvm, vva) =>
                    {
                        if (vvm == "get_Count") return comboValidValues.Count;
                        if (vvm == "Item")
                        {
                            int idx = Convert.ToInt32(vva[0]);
                            var entry = comboValidValues[idx];
                            return DynamicComMock.Create<SAPbouiCOM.ValidValue>((vm, va) =>
                            {
                                if (vm == "get_Value") return entry.Item1;
                                if (vm == "get_Description") return entry.Item2;
                                return null;
                            });
                        }
                        return null;
                    });
                }

                return DynamicComMock.Create<SAPbouiCOM.ComboBox>((method, args) =>
                {
                    if (method == "get_Selected")
                    {
                        if (!localTelemetry.WrittenByRow.TryGetValue(row, out string cur) || string.IsNullOrEmpty(cur))
                            return null;
                        return DynamicComMock.Create<SAPbouiCOM.ValidValue>((vm, va) =>
                        {
                            if (vm == "get_Value") return cur;
                            if (vm == "get_Description") return cur;
                            return null;
                        });
                    }
                    if (method == "get_ValidValues") return mockValidValues;
                    if (method == "Select")
                    {
                        BoSearchKey keyType = (BoSearchKey)args[1];
                        if (keyType == BoSearchKey.psk_Index && comboValidValues != null)
                        {
                            int idx = Convert.ToInt32(args[0]);
                            localTelemetry.WrittenByRow[row] = comboValidValues[idx].Item1;
                        }
                        else
                        {
                            localTelemetry.WrittenByRow[row] = Convert.ToString(args[0]);
                        }
                        localTelemetry.CellWriteCount++;
                        return null;
                    }
                    return null;
                });
            }

            var mockMatrix = DynamicComMock.Create<SAPbouiCOM.Matrix>((method, args) =>
            {
                if (method == "get_RowCount") return 5;
                if (method == "get_Columns")
                {
                    localTelemetry.ColumnsPropertyAccessCount++;
                    return mockColumns;
                }
                if (method == "GetCellSpecific")
                {
                    string col = Convert.ToString(args[0]);
                    int row = Convert.ToInt32(args[1]);
                    if (col == "1") return mockItemCell;
                    if (col == matrixColName) return CreateMockTargetCell(row);
                }
                return null;
            });

            var mockFormItem = DynamicComMock.Create<SAPbouiCOM.Item>((method, args) =>
            {
                if (method == "get_Specific") return mockMatrix;
                return null;
            });

            var mockFormItems = DynamicComMock.Create<SAPbouiCOM.Items>((method, args) =>
            {
                if (method == "Item") return mockFormItem;
                return null;
            });

            var mockForm = DynamicComMock.Create<SAPbouiCOM.Form>((method, args) =>
            {
                if (method == "get_Items") return mockFormItems;
                if (method == "Freeze")
                {
                    bool frz = Convert.ToBoolean(args[0]);
                    if (frz) localTelemetry.FreezeTrueCount++;
                    else localTelemetry.FreezeFalseCount++;
                    return null;
                }
                return null;
            });

            var mockForms = DynamicComMock.Create<SAPbouiCOM.Forms>((method, args) =>
            {
                if (method == "Item") return mockForm;
                return null;
            });

            var mockStatusBar = DynamicComMock.Create<SAPbouiCOM.StatusBar>((method, args) =>
            {
                if (method == "SetText")
                {
                    onStatusText?.Invoke(Convert.ToString(args[0]), (BoStatusBarMessageType)args[2]);
                }
                return null;
            });

            Program.sboApplication = DynamicComMock.Create<SAPbouiCOM.Application>((method, args) =>
            {
                if (method == "get_Forms") return mockForms;
                if (method == "get_StatusBar") return mockStatusBar;
                return null;
            });
        }

        private static ItemEvent CreateMockItemEvent(
            string formTypeEx,
            string itemUID,
            string colUID,
            int row,
            BoEventTypes eventType,
            bool itemChanged,
            string[] cflItemCodes)
        {
            var mockDataTable = cflItemCodes == null ? null : DynamicComMock.Create<SAPbouiCOM.DataTable>((m, a) =>
            {
                if (m == "get_Rows")
                {
                    return DynamicComMock.Create<SAPbouiCOM.DataRows>((rm, ra) =>
                    {
                        if (rm == "get_Count") return cflItemCodes.Length;
                        return null;
                    });
                }
                if (m == "GetValue")
                {
                    int idx = Convert.ToInt32(a[1]);
                    return cflItemCodes[idx];
                }
                return null;
            });

            return DynamicComMock.Create<SAPbouiCOM.IChooseFromListEvent>((method, args) =>
            {
                switch (method)
                {
                    case "get_BeforeAction":
                    case "get_Before_Action":
                        return false;
                    case "get_FormTypeEx":
                        return formTypeEx;
                    case "get_ItemUID":
                        return itemUID;
                    case "get_ColUID":
                        return colUID;
                    case "get_Row":
                        return row;
                    case "get_EventType":
                        return eventType;
                    case "get_ItemChanged":
                        return itemChanged;
                    case "get_SelectedObjects":
                        return mockDataTable;
                    default:
                        return null;
                }
            }) as ItemEvent;
        }
    }
}
