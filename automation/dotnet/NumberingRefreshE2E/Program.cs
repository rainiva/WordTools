using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace NumberingRefreshE2E
{
    internal enum UiEntryMode
    {
        Headless,
        Ribbon,
    }

    internal static class Program
    {
        private const int ExpectedNumberedImages = 4;

        private static int Main(string[] args)
        {
            var options = ParseArgs(args);
            if (options == null)
            {
                Console.Error.WriteLine("Usage: NumberingRefreshE2E -CaseId AC-N01 -RepoRoot <path> [-Visible false]");
                return 2;
            }

            if (!IsSupportedCaseId(options.CaseId))
            {
                var unsupported = new Dictionary<string, object>
                {
                    ["case_id"] = options.CaseId,
                    ["pass"] = false,
                    ["error"] = "unsupported case: " + options.CaseId,
                };
                WriteJson(unsupported);
                return 1;
            }

            if (options.CaseId.StartsWith("AC-EQ-", StringComparison.OrdinalIgnoreCase)
                || options.CaseId.StartsWith("AC-N-CANCEL-", StringComparison.OrdinalIgnoreCase)
                || options.CaseId == "AC-N-FAILURE-MERGED")
            {
                Environment.SetEnvironmentVariable("WORDTOOLS_NUMBERING_AUTOMATION", "1");
                var eqPayload = new Dictionary<string, object>
                {
                    ["case_id"] = options.CaseId,
                    ["pass"] = false,
                };
                var eqExit = 1;
                var eqThread = new Thread(() => eqExit = options.CaseId.StartsWith("AC-N-CANCEL-", StringComparison.OrdinalIgnoreCase)
                    ? NumberingCancellationRunner.Run(options, eqPayload)
                    : options.CaseId == "AC-N-FAILURE-MERGED"
                        ? NumberingFailureRecoveryRunner.Run(options, eqPayload)
                        : PathEquivalenceRunner.Run(options, eqPayload));
                eqThread.SetApartmentState(ApartmentState.STA);
                eqThread.Start();
                eqThread.Join(TimeSpan.FromMinutes(10));
                if (eqThread.IsAlive)
                {
                    eqPayload["error"] = "path equivalence run timed out after 10 minutes";
                    eqExit = 1;
                }

                WriteJson(eqPayload);
                return eqExit;
            }

            if (options.Entry == UiEntryMode.Ribbon
                || string.Equals(options.CaseId, "AC-RIBBON-N01", StringComparison.OrdinalIgnoreCase))
            {
                var ribbonPayload = new Dictionary<string, object>
                {
                    ["case_id"] = options.CaseId,
                    ["pass"] = false,
                };
                var ribbonExit = 1;
                var ribbonThread = new Thread(() => ribbonExit = RibbonN01Runner.Run(options, ribbonPayload));
                ribbonThread.SetApartmentState(ApartmentState.STA);
                ribbonThread.Start();
                ribbonThread.Join(TimeSpan.FromMinutes(10));
                WriteJson(ribbonPayload);
                return ribbonExit;
            }

            if (string.Equals(options.CaseId, "AC-COM-N01", StringComparison.OrdinalIgnoreCase))
            {
                var comPayload = new Dictionary<string, object>
                {
                    ["case_id"] = options.CaseId,
                    ["pass"] = false,
                };
                var comExit = 1;
                var comThread = new Thread(() => comExit = ComN01Runner.Run(options, comPayload));
                comThread.SetApartmentState(ApartmentState.STA);
                comThread.Start();
                comThread.Join(TimeSpan.FromMinutes(10));
                WriteJson(comPayload);
                return comExit;
            }

            if (string.Equals(options.CaseId, "AC-N00-LIST-PROBE", StringComparison.OrdinalIgnoreCase))
            {
                var probePayload = new Dictionary<string, object>
                {
                    ["case_id"] = options.CaseId,
                    ["pass"] = false,
                };
                var probeExit = 1;
                var probeThread = new Thread(() => probeExit = RunAcN00ListProbe(options, probePayload));
                probeThread.SetApartmentState(ApartmentState.STA);
                probeThread.Start();
                probeThread.Join(TimeSpan.FromMinutes(5));
                if (probeThread.IsAlive)
                {
                    probePayload["error"] = "AC-N00 list probe timed out after 5 minutes";
                    probeExit = 1;
                }

                WriteJson(probePayload);
                return probeExit;
            }

            Environment.SetEnvironmentVariable("WORDTOOLS_NUMBERING_AUTOMATION", "1");

            if (IsGuardCase(options.CaseId))
            {
                return RunAcN01aGuard(options);
            }

            var payload = new Dictionary<string, object>
            {
                ["case_id"] = options.CaseId,
                ["pass"] = false,
            };

            Application word = null;
            Document doc = null;

            try
            {
                var assetsRoot = Path.Combine(options.RepoRoot, "automation", "assets");
                var templatePath = Path.Combine(assetsRoot, "table-template.docx");
                if (!File.Exists(templatePath))
                {
                    payload["error"] = "missing table-template.docx; run automation/scripts/generate-fixtures.ps1";
                    WriteJson(payload);
                    return 1;
                }

                var wordToolsPath = Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll");
                if (!File.Exists(wordToolsPath))
                {
                    payload["error"] = "missing WordTools.dll; build WordTools Release first";
                    WriteJson(payload);
                    return 1;
                }

                var wordToolsAssembly = Assembly.LoadFrom(wordToolsPath);
                word = new Application { Visible = options.Visible };

                doc = word.Documents.Open(templatePath);
                doc.Activate();
                doc.Tables[1].Cell(1, 1).Range.Select();

                var services = BuildHeadlessServices(wordToolsAssembly);
                var isUndoRedo = string.Equals(options.CaseId, "AC-N04", StringComparison.OrdinalIgnoreCase);
                var request = BuildSelectedFourRequest(
                    wordToolsAssembly,
                    assetsRoot,
                    string.Equals(options.CaseId, "AC-N03", StringComparison.OrdinalIgnoreCase) || isUndoRedo);
                ExecuteInsert(wordToolsAssembly, word, request, services);

                payload["inline_shape_count"] = doc.InlineShapes.Count;
                if (doc.InlineShapes.Count != ExpectedNumberedImages)
                {
                    payload["error"] = "setup insert expected " + ExpectedNumberedImages + " images";
                    WriteJson(payload);
                    return 1;
                }

                payload["has_native_list_numbering"] = DocumentAnalyzer.HasNativeListNumbering(doc, ExpectedNumberedImages);

                var isPartialRefresh = string.Equals(options.CaseId, "AC-N01b", StringComparison.OrdinalIgnoreCase);
                var isClearRefresh = string.Equals(options.CaseId, "AC-N02", StringComparison.OrdinalIgnoreCase);
                string beforeRefreshSnapshot = null;
                if (isUndoRedo)
                {
                    if (!DocumentAnalyzer.TryCorruptSecondNumberedCell(doc, out var corruptedRow, out var corruptedCol))
                    {
                        payload["error"] = "unable to corrupt second native numbered cell";
                        WriteJson(payload);
                        return 1;
                    }

                    payload["corrupted_row"] = corruptedRow;
                    payload["corrupted_col"] = corruptedCol;
                    beforeRefreshSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                    doc.Tables[1].Cell(1, 1).Range.Select();
                }
                else if (isPartialRefresh)
                {
                    if (!DocumentAnalyzer.TryCorruptNumberedCellsAt(doc, 1, 2))
                    {
                        payload["error"] = "unable to corrupt second and third numbered description cells";
                        WriteJson(payload);
                        return 1;
                    }

                    payload["first_number_before_refresh"] = DocumentAnalyzer.GetLeadingNumberAt(doc, 0);
                    if (!DocumentAnalyzer.TrySelectNumberedCellImageRow(doc, 2, out var refreshFromRow))
                    {
                        payload["error"] = "unable to select third numbered image row";
                        WriteJson(payload);
                        return 1;
                    }

                    payload["refresh_from_row"] = refreshFromRow;
                }
                else if (isClearRefresh)
                {
                    if (!DocumentAnalyzer.TryClearNumberedCellAt(doc, 1, out var clearedRow, out var clearedCol))
                    {
                        payload["error"] = "unable to clear second numbered description cell";
                        WriteJson(payload);
                        return 1;
                    }

                    payload["cleared_second_number"] = true;
                    payload["cleared_row"] = clearedRow;
                    payload["cleared_col"] = clearedCol;
                    doc.Tables[1].Cell(1, 1).Range.Select();
                }
                else if (!DocumentAnalyzer.TryCorruptSecondNumberedCell(doc, out var corruptedRow, out var corruptedCol))
                {
                    payload["error"] = "unable to corrupt second numbered description cell";
                    WriteJson(payload);
                    return 1;
                }
                else
                {
                    payload["corrupted_row"] = corruptedRow;
                    payload["corrupted_col"] = corruptedCol;
                    doc.Tables[1].Cell(1, 1).Range.Select();
                }

                payload["corrupted"] = !isClearRefresh;
                payload["had_gap_before_refresh"] = DocumentAnalyzer.HasGapInSequence(doc, ExpectedNumberedImages);
                payload["leading_numbers_before_refresh"] = DocumentAnalyzer.CollectLeadingNumbers(doc).ToArray();

                var notification = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
                ExecuteNumberingRefresh(wordToolsAssembly, word, notification);

                if (isUndoRedo)
                {
                    var afterRefreshSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                    payload["state_changed_before_undo"] = !string.Equals(
                        DocumentAnalyzer.ComputeSnapshotHash(beforeRefreshSnapshot),
                        DocumentAnalyzer.ComputeSnapshotHash(afterRefreshSnapshot),
                        StringComparison.Ordinal);

                    doc.Undo();
                    var afterUndoSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                    payload["restored_after_one_undo"] = string.Equals(
                        DocumentAnalyzer.ComputeSnapshotHash(beforeRefreshSnapshot),
                        DocumentAnalyzer.ComputeSnapshotHash(afterUndoSnapshot),
                        StringComparison.Ordinal);

                    doc.Redo();
                    var afterRedoSnapshot = DocumentAnalyzer.CaptureSemanticSnapshot(doc);
                    payload["restored_after_redo"] = string.Equals(
                        DocumentAnalyzer.ComputeSnapshotHash(afterRefreshSnapshot),
                        DocumentAnalyzer.ComputeSnapshotHash(afterRedoSnapshot),
                        StringComparison.Ordinal);
                }

                if (isPartialRefresh)
                {
                    payload["first_number_after_refresh"] = DocumentAnalyzer.GetLeadingNumberAt(doc, 0);
                }

                var sequential = DocumentAnalyzer.HasSequentialNumberedDescriptions(doc, ExpectedNumberedImages);
                payload["has_sequential_numbered_descriptions"] = sequential;
                payload["leading_numbers_after_refresh"] = DocumentAnalyzer.CollectLeadingNumbers(doc).ToArray();
                payload["informations"] = GetNotificationMessages(notification, "Informations");
                payload["warnings"] = GetNotificationMessages(notification, "Warnings");
                payload["errors"] = GetNotificationMessages(notification, "Errors");
                payload["refresh_success_seen"] = ContainsRefreshSuccess(payload["informations"] as string[]);
                var firstUnchanged = !isPartialRefresh
                    || (int)payload["first_number_before_refresh"] == (int)payload["first_number_after_refresh"];
                var undoRedoPass = !isUndoRedo
                    || ((bool)payload["state_changed_before_undo"]
                        && (bool)payload["restored_after_one_undo"]
                        && (bool)payload["restored_after_redo"]);
                payload["pass"] = sequential && (bool)payload["refresh_success_seen"] && firstUnchanged && undoRedoPass;
                WriteJson(payload);
                return (bool)payload["pass"] ? 0 : 1;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                WriteJson(payload);
                return 1;
            }
            finally
            {
                if (doc != null)
                {
                    doc.Close(false);
                }

                if (word != null)
                {
                    word.Quit(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
                }
            }
        }

        private static bool IsSupportedCaseId(string caseId)
        {
            return caseId.StartsWith("AC-EQ-", StringComparison.OrdinalIgnoreCase)
                || caseId.StartsWith("AC-N-CANCEL-", StringComparison.OrdinalIgnoreCase)
                || caseId == "AC-N-FAILURE-MERGED"
                || string.Equals(caseId, "AC-N00-LIST-PROBE", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N01", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N03", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N04", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N01b", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N02", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-COM-N01", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-RIBBON-N01", StringComparison.OrdinalIgnoreCase)
                || IsGuardCase(caseId);
        }

        private static int RunAcN00ListProbe(Options options, Dictionary<string, object> payload)
        {
            Application word = null;
            Document doc = null;

            try
            {
                word = new Application { Visible = options.Visible };
                word.DisplayAlerts = WdAlertLevel.wdAlertsNone;
                doc = word.Documents.Add();
                var table = doc.Tables.Add(doc.Range(0, 0), 4, 2);

                var expectedTexts = new Dictionary<string, string>();
                var expectedAlignments = new Dictionary<string, WdParagraphAlignment>();
                for (var row = 1; row <= 4; row++)
                {
                    for (var col = 1; col <= 2; col++)
                    {
                        var cell = table.Cell(row, col);
                        var range = GetCellBodyRange(cell);
                        var text = col == 1 ? "first item " + row : "second item " + row;
                        var alignment = col == 1
                            ? WdParagraphAlignment.wdAlignParagraphCenter
                            : WdParagraphAlignment.wdAlignParagraphRight;
                        range.Text = text;
                        range.ParagraphFormat.Alignment = alignment;
                        expectedTexts[CellKey(row, col)] = NormalizeCellText(range.Text);
                        expectedAlignments[CellKey(row, col)] = alignment;
                    }
                }

                object firstOutlineNumbered = false;
                object firstName = "AC-N00-First";
                var firstTemplate = doc.ListTemplates.Add(ref firstOutlineNumbered, ref firstName);
                ConfigureProbeListLevel(firstTemplate, 7);

                for (var row = 1; row <= 4; row++)
                {
                    ApplyProbeList(table.Cell(row, 1), firstTemplate, row > 1);
                }

                var firstValues = ReadProbeListValues(table, 1, 4);

                object secondOutlineNumbered = false;
                object secondName = "AC-N00-Second";
                var secondTemplate = doc.ListTemplates.Add(ref secondOutlineNumbered, ref secondName);
                ConfigureProbeListLevel(secondTemplate, 1);
                ApplyProbeList(table.Cell(1, 2), secondTemplate, false);
                ApplyProbeList(table.Cell(2, 2), secondTemplate, true);

                var firstValuesAfterSecondList = ReadProbeListValues(table, 1, 4);
                var secondValues = ReadProbeListValues(table, 2, 2);
                var contentPreserved = true;
                var alignmentPreserved = true;
                for (var row = 1; row <= 4; row++)
                {
                    for (var col = 1; col <= 2; col++)
                    {
                        var key = CellKey(row, col);
                        var range = GetCellBodyRange(table.Cell(row, col));
                        contentPreserved &= string.Equals(
                            NormalizeCellText(range.Text),
                            expectedTexts[key],
                            StringComparison.Ordinal);
                        alignmentPreserved &= range.ParagraphFormat.Alignment == expectedAlignments[key];
                    }
                }

                payload["case_id"] = "AC-N00-LIST-PROBE";
                payload["first_list_values"] = firstValues;
                payload["first_list_values_after_second_list"] = firstValuesAfterSecondList;
                payload["second_list_values"] = secondValues;
                payload["content_preserved"] = contentPreserved;
                payload["alignment_preserved"] = alignmentPreserved;
                payload["pass"] = AreEqual(firstValues, new[] { 7, 8, 9, 10 })
                    && AreEqual(firstValuesAfterSecondList, new[] { 7, 8, 9, 10 })
                    && AreEqual(secondValues, new[] { 1, 2 })
                    && contentPreserved
                    && alignmentPreserved;
                return (bool)payload["pass"] ? 0 : 1;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.GetType().Name + ": " + ex.Message;
                return 1;
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        doc.Close(false);
                    }
                    catch
                    {
                    }

                    Marshal.FinalReleaseComObject(doc);
                }

                if (word != null)
                {
                    try
                    {
                        word.Quit(false);
                    }
                    catch
                    {
                    }

                    Marshal.FinalReleaseComObject(word);
                }
            }
        }

        private static void ConfigureProbeListLevel(ListTemplate template, int startAt)
        {
            var level = template.ListLevels[1];
            level.NumberFormat = "%1.";
            level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
            level.StartAt = startAt;
            level.TrailingCharacter = WdTrailingCharacter.wdTrailingSpace;
        }

        private static void ApplyProbeList(Cell cell, ListTemplate template, bool continuePreviousList)
        {
            var range = GetCellBodyRange(cell);
            object continuePrevious = continuePreviousList;
            object applyTo = WdListApplyTo.wdListApplyToSelection;
            object defaultListBehavior = WdDefaultListBehavior.wdWord10ListBehavior;
            range.ListFormat.ApplyListTemplate(
                template,
                ref continuePrevious,
                ref applyTo,
                ref defaultListBehavior);
            range.ListFormat.ListLevelNumber = 1;
        }

        private static int[] ReadProbeListValues(Table table, int column, int rowCount)
        {
            var values = new int[rowCount];
            for (var row = 1; row <= rowCount; row++)
            {
                values[row - 1] = GetCellBodyRange(table.Cell(row, column)).ListFormat.ListValue;
            }

            return values;
        }

        private static Range GetCellBodyRange(Cell cell)
        {
            var range = cell.Range;
            range.SetRange(range.Start, range.End - 1);
            return range;
        }

        private static string CellKey(int row, int col)
        {
            return row + ":" + col;
        }

        private static string NormalizeCellText(string text)
        {
            return (text ?? string.Empty)
                .Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Replace("\a", string.Empty);
        }

        private static bool AreEqual(int[] actual, int[] expected)
        {
            if (actual == null || expected == null || actual.Length != expected.Length)
            {
                return false;
            }

            for (var index = 0; index < actual.Length; index++)
            {
                if (actual[index] != expected[index])
                {
                    return false;
                }
            }

            return true;
        }

        private static bool IsGuardCase(string caseId)
        {
            return string.Equals(caseId, "AC-N01a-NODOC", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N01a-NOTABLE", StringComparison.OrdinalIgnoreCase);
        }

        private static int RunAcN01aGuard(Options options)
        {
            var payload = new Dictionary<string, object>
            {
                ["case_id"] = options.CaseId,
                ["pass"] = false,
            };

            Application word = null;
            Document doc = null;

            try
            {
                var wordToolsPath = Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll");
                if (!File.Exists(wordToolsPath))
                {
                    payload["error"] = "missing WordTools.dll; build WordTools Release first";
                    WriteJson(payload);
                    return 1;
                }

                var wordToolsAssembly = Assembly.LoadFrom(wordToolsPath);
                word = new Application { Visible = options.Visible };
                var services = BuildHeadlessServices(wordToolsAssembly);
                var notification = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);

                if (string.Equals(options.CaseId, "AC-N01a-NODOC", StringComparison.OrdinalIgnoreCase))
                {
                    while (word.Documents.Count > 0)
                    {
                        word.Documents[1].Close(false);
                    }

                    payload["inline_shape_count_before"] = 0;
                }
                else
                {
                    doc = word.Documents.Add();
                    doc.Activate();
                    var start = doc.Content.Start;
                    word.Selection.SetRange(start, start);
                    payload["inline_shape_count_before"] = doc.InlineShapes.Count;
                }

                ExecuteNumberingRefresh(wordToolsAssembly, word, notification);

                if (doc != null)
                {
                    payload["inline_shape_count"] = doc.InlineShapes.Count;
                }
                else
                {
                    payload["inline_shape_count"] = 0;
                }

                payload["informations"] = GetNotificationMessages(notification, "Informations");
                payload["warnings"] = GetNotificationMessages(notification, "Warnings");
                payload["errors"] = GetNotificationMessages(notification, "Errors");
                payload["refresh_success_seen"] = ContainsRefreshSuccess(payload["informations"] as string[]);
                payload["pass"] = true;
                WriteJson(payload);
                return 0;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                WriteJson(payload);
                return 1;
            }
            finally
            {
                if (doc != null)
                {
                    doc.Close(false);
                }

                if (word != null)
                {
                    word.Quit(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
                }
            }
        }

        private static bool ContainsRefreshSuccess(string[] informations)
        {
            if (informations == null)
            {
                return false;
            }

            foreach (var message in informations)
            {
                if (!string.IsNullOrWhiteSpace(message)
                    && message.IndexOf("表格编号已刷新完成", StringComparison.Ordinal) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        private static Options ParseArgs(string[] args)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < args.Length; i++)
            {
                var key = args[i].TrimStart('-');
                if (i + 1 < args.Length && !args[i + 1].StartsWith("-"))
                {
                    map[key] = args[++i];
                }
            }

            if (!map.TryGetValue("RepoRoot", out var repoRoot) || string.IsNullOrWhiteSpace(repoRoot))
            {
                return null;
            }

            if (!map.TryGetValue("CaseId", out var caseId) || string.IsNullOrWhiteSpace(caseId))
            {
                return null;
            }

            var visible = true;
            if (map.TryGetValue("Visible", out var visibleText))
            {
                visible = !string.Equals(visibleText, "false", StringComparison.OrdinalIgnoreCase);
            }

            var entry = UiEntryMode.Headless;
            if (map.TryGetValue("Entry", out var entryText)
                && string.Equals(entryText, "ribbon", StringComparison.OrdinalIgnoreCase))
            {
                entry = UiEntryMode.Ribbon;
            }

            return new Options
            {
                CaseId = caseId,
                RepoRoot = Path.GetFullPath(repoRoot),
                Visible = visible,
                Entry = entry,
            };
        }

        internal static object BuildHeadlessServices(Assembly wordToolsAssembly)
        {
            var servicesType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosExecutionServices", throwOnError: true);
            var createHeadless = servicesType.GetMethod("CreateHeadless", BindingFlags.Public | BindingFlags.Static);
            return createHeadless.Invoke(null, new object[] { 10, 0 });
        }

        internal static object BuildSelectedFourRequest(Assembly wordToolsAssembly, string assetsRoot, bool useNativeNumbering = false)
        {
            var requestType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosInput", throwOnError: true);
            var modeType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosRequestMode", throwOnError: true);
            var selectedMode = Enum.Parse(modeType, "SelectedFiles");
            var request = Activator.CreateInstance(requestType, nonPublic: true);

            void Set(string name, object value)
            {
                var property = requestType.GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)
                    ?? throw new MissingMemberException(requestType.FullName, name);
                property.SetValue(request, value, null);
            }

            var folder = Path.Combine(assetsRoot, "images", "selected-4");
            Set("Mode", selectedMode);
            Set("ImagesPerRow", 2);
            Set("MinHeight", 30f);
            Set("NeedDescription", false);
            Set("UseFileNameAsDescription", true);
            Set("UseFolderNameAsDescription", false);
            Set("NeedAutoNumbering", true);
            Set("UseNativeNumbering", useNativeNumbering);
            Set("NumberAlignment", 2);
            Set("NumberPosition", 1);
            Set("IncludeRootImages", true);
            Set("IncludeSubFolderImages", true);
            Set("SelectedFiles", new[]
            {
                Path.Combine(folder, "01.jpg"),
                Path.Combine(folder, "02.jpg"),
                Path.Combine(folder, "03.jpg"),
                Path.Combine(folder, "04.jpg"),
            });

            var factoryType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosRequestFactory", throwOnError: true);
            var factory = Activator.CreateInstance(factoryType, nonPublic: true);
            var create = factoryType.GetMethod("Create", BindingFlags.Instance | BindingFlags.NonPublic)
                ?? throw new MissingMethodException(factoryType.FullName, "Create");
            return create.Invoke(factory, new[] { request });
        }

        internal static void ExecuteInsert(Assembly wordToolsAssembly, Application word, object request, object services)
        {
            var orchestratorType = wordToolsAssembly.GetType("WordTools.Services.InsertPhotosOrchestrator", throwOnError: true);
            var notification = services.GetType().GetProperty("NotificationService")?.GetValue(services, null);
            var orchestrator = Activator.CreateInstance(orchestratorType, word, notification);
            var servicesType = services.GetType();
            var execute = orchestratorType.GetMethod("Execute", new[] { request.GetType(), servicesType });
            execute.Invoke(orchestrator, new[] { request, services });
        }

        private static void ExecuteNumberingRefresh(Assembly wordToolsAssembly, Application word, object notification)
        {
            var ctxType = wordToolsAssembly.GetType("WordTools.Services.Adapters.WordApplicationContext", throwOnError: true);
            var ctx = Activator.CreateInstance(ctxType, word);
            var svcType = wordToolsAssembly.GetType("WordTools.Services.NumberingRefreshService", throwOnError: true);
            var svc = Activator.CreateInstance(svcType, ctx, notification);
            svcType.GetMethod("RefreshFromCurrentSelection").Invoke(svc, null);
        }

        private static string[] GetNotificationMessages(object notificationService, string listPropertyName)
        {
            if (notificationService == null)
            {
                return Array.Empty<string>();
            }

            var list = notificationService.GetType().GetProperty(listPropertyName)?.GetValue(notificationService, null) as IEnumerable;
            if (list == null)
            {
                return Array.Empty<string>();
            }

            var messages = new List<string>();
            foreach (var item in list)
            {
                var message = item?.GetType().GetProperty("Message")?.GetValue(item, null) as string;
                if (!string.IsNullOrWhiteSpace(message))
                {
                    messages.Add(message);
                }
            }

            return messages.ToArray();
        }

        private static void WriteJson(Dictionary<string, object> payload)
        {
            AddExecutableCredential(payload);
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine(SimpleJson.Serialize(payload));
        }

        private static void AddExecutableCredential(Dictionary<string, object> payload)
        {
            if (payload.ContainsKey("e2e_exe_sha256"))
            {
                return;
            }

            try
            {
                var executablePath = Assembly.GetExecutingAssembly().Location;
                using (var stream = File.OpenRead(executablePath))
                using (var sha256 = SHA256.Create())
                {
                    payload["e2e_exe_sha256"] = BitConverter.ToString(sha256.ComputeHash(stream))
                        .Replace("-", string.Empty)
                        .ToLowerInvariant();
                }

                payload["e2e_exe_last_write_utc"] = File.GetLastWriteTimeUtc(executablePath).ToString("o");
            }
            catch (Exception ex)
            {
                payload["e2e_credential_error"] = ex.Message;
            }
        }

        internal sealed class Options
        {
            public string CaseId { get; set; }
            public string RepoRoot { get; set; }
            public bool Visible { get; set; }
            public UiEntryMode Entry { get; set; } = UiEntryMode.Headless;
        }
    }
}
