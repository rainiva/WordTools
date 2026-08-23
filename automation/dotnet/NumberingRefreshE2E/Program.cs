using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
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
                var request = BuildSelectedFourRequest(
                    wordToolsAssembly,
                    assetsRoot,
                    string.Equals(options.CaseId, "AC-N03", StringComparison.OrdinalIgnoreCase));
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
                if (isPartialRefresh)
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
                payload["pass"] = sequential && (bool)payload["refresh_success_seen"] && firstUnchanged;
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
            return string.Equals(caseId, "AC-N01", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N03", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N01b", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-N02", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-COM-N01", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseId, "AC-RIBBON-N01", StringComparison.OrdinalIgnoreCase)
                || IsGuardCase(caseId);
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
            var requestType = wordToolsAssembly.GetType("WordTools.Forms.InsertPhotosRequest", throwOnError: true);
            var modeType = wordToolsAssembly.GetType("WordTools.Forms.InsertPhotosRequestMode", throwOnError: true);
            var selectedMode = Enum.Parse(modeType, "SelectedFiles");
            var request = Activator.CreateInstance(requestType);

            void Set(string name, object value)
            {
                requestType.GetProperty(name)?.SetValue(request, value, null);
            }

            var folder = Path.Combine(assetsRoot, "images", "selected-4");
            Set("Mode", selectedMode);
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

            return request;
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
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine(SimpleJson.Serialize(payload));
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
