using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using FlaUI.Core.AutomationElements;
using FlaUI.Core.Definitions;
using FlaUI.UIA3;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BatchInsertUIE2E
{
    internal enum UiEntryMode
    {
        Direct,
        FlaUi,
        Ribbon,
    }

    internal static class Program
    {
        private const string ProgId = "WordTools.ThisAddIn";

        private static int Main(string[] args)
        {
            var options = ParseArgs(args);
            if (options == null)
            {
                Console.Error.WriteLine(
                    "Usage: BatchInsertUIE2E -CaseId AC-UI-B03 -RepoRoot <path> -ImageRoot <path>");
                Console.Error.WriteLine(
                    "   or: BatchInsertUIE2E -CaseIds AC-UI-B05;AC-UI-B07 -RepoRoot <path> -ImageRoot <path>");
                return 2;
            }

            var caseIds = options.ResolveCaseIds();
            var sessionResult = new SessionResult();
            var thread = new Thread(() => sessionResult.ExitCode = RunSession(options, caseIds, sessionResult));
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join(ComputeSessionTimeout(caseIds, options).Add(TimeSpan.FromMinutes(2)));

            if (caseIds.Length == 1)
            {
                WriteJson(sessionResult.Cases.Count > 0 ? sessionResult.Cases[0] : new Dictionary<string, object>
                {
                    ["case_id"] = caseIds[0],
                    ["pass"] = false,
                    ["error"] = "no case result produced",
                });
            }
            else
            {
                WriteJson(new Dictionary<string, object>
                {
                    ["batch"] = true,
                    ["pass"] = sessionResult.ExitCode == 0,
                    ["cases"] = sessionResult.Cases,
                });
            }

            return sessionResult.ExitCode;
        }

        private static TimeSpan ComputeSessionTimeout(string[] caseIds, Options options)
        {
            var total = TimeSpan.Zero;
            foreach (var caseId in caseIds)
            {
                try
                {
                    var plan = UiCasePlan.Resolve(caseId, options.ImageRoot, options.RepoRoot);
                    total = total.Add(plan.CompletionTimeout);
                }
                catch
                {
                    total = total.Add(TimeSpan.FromMinutes(5));
                }
            }

            return total.Add(TimeSpan.FromMinutes(2));
        }

        private static int RunSession(Options options, string[] caseIds, SessionResult sessionResult)
        {
            Application word = null;
            var allPass = true;

            try
            {
                var assetsRoot = Path.Combine(options.RepoRoot, "automation", "assets");
                var templatePath = Path.Combine(assetsRoot, "table-template.docx");
                var manifestPath = Path.Combine(assetsRoot, "table-template.manifest.json");
                int? minTableRowCount = null;
                if (File.Exists(manifestPath))
                {
                    minTableRowCount = ReadManifestRowCount(manifestPath);
                }

                if (!File.Exists(templatePath))
                {
                    sessionResult.Cases.Add(new Dictionary<string, object>
                    {
                        ["case_id"] = caseIds[0],
                        ["pass"] = false,
                        ["error"] = "missing table-template.docx",
                    });
                    return 1;
                }

                var configPath = Path.Combine(Path.GetTempPath(), "wordtools-ui-automation-session.json");
                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION", "1");
                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_CONFIG_FILE", configPath);

                if (Environment.GetEnvironmentVariable("WORDTOOLS_E2E_VERIFY_ENTRY_BENCHMARK") == "1")
                    Environment.SetEnvironmentVariable("WORDTOOLS_RIBBON_AUTOMATION", "1");

                word = new Application { Visible = true };
                if (!WaitForAddinObject(word, new Dictionary<string, object>(), TimeSpan.FromSeconds(30)))
                {
                    sessionResult.Cases.Add(new Dictionary<string, object>
                    {
                        ["case_id"] = caseIds[0],
                        ["pass"] = false,
                        ["error"] = "WordTools add-in not loaded; register plugin before UI E2E.",
                    });
                    return 1;
                }

                for (var index = 0; index < caseIds.Length; index++)
                {
                    var caseId = caseIds[index];
                    UiCasePlan plan;
                    try
                    {
                        plan = UiCasePlan.Resolve(caseId, options.ImageRoot, options.RepoRoot);
                    }
                    catch (Exception ex)
                    {
                        var failed = new Dictionary<string, object>
                        {
                            ["case_id"] = caseId,
                            ["pass"] = false,
                            ["error"] = ex.Message,
                        };
                        sessionResult.Cases.Add(failed);
                        allPass = false;
                        continue;
                    }

                    var caseResult = string.Equals(caseId, "AC-CFG-01", StringComparison.OrdinalIgnoreCase)
                        ? RunSingleCaseCfg01(word, plan, templatePath, minTableRowCount, configPath)
                        : options.Entry == UiEntryMode.Ribbon
                        ? RunSingleCaseRibbonFlaUi(word, plan, templatePath, minTableRowCount, configPath, index == 0)
                        : options.UseDirect
                            ? RunSingleCaseDirect(word, plan, templatePath, minTableRowCount, configPath)
                            : RunSingleCaseFlaUi(word, plan, templatePath, minTableRowCount, configPath, index == 0);
                    sessionResult.Cases.Add(caseResult);
                    if (!(bool)caseResult["pass"])
                    {
                        allPass = false;
                    }
                }

                sessionResult.ExitCode = allPass ? 0 : 1;
                return sessionResult.ExitCode;
            }
            catch (Exception ex)
            {
                sessionResult.Cases.Add(new Dictionary<string, object>
                {
                    ["case_id"] = caseIds.Length > 0 ? caseIds[0] : "",
                    ["pass"] = false,
                    ["error"] = ex.Message,
                });
                sessionResult.ExitCode = 1;
                return 1;
            }
            finally
            {
                SafeQuitWord(word);
            }
        }

        private static Dictionary<string, object> RunSingleCaseCfg01(
            Application word,
            UiCasePlan plan,
            string templatePath,
            int? minTableRowCount,
            string configPath)
        {
            Document doc = null;
            var payload = new Dictionary<string, object>
            {
                ["case_id"] = plan.CaseId,
                ["pass"] = false,
                ["execution_mode"] = "config_echo",
                ["ui_flow_started"] = true,
                ["form_clicked"] = false,
                ["progress_seen"] = false,
                ["completion_seen"] = false,
            };
            plan.WritePlanMetadata(payload);
            if (minTableRowCount.HasValue && !plan.IgnoreManifestRowCount)
            {
                payload["min_table_row_count"] = minTableRowCount.Value;
            }

            try
            {
                doc = word.Documents.Open(templatePath);
                doc.Activate();
                PrepareSelection(doc, plan.CaseId, Path.GetDirectoryName(templatePath));

                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION", "1");
                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_CONFIG_FILE", configPath);
                Environment.SetEnvironmentVariable("WORDTOOLS_UI_AUTOMATION_PEEK_FORM", null);

                plan.ApplyAutomationEnvironment();
                plan.WriteAutomationConfigFile(configPath);
                InvokeAutomationDirectExecute(word);
                payload["form_clicked"] = true;
                payload["progress_seen"] = true;
                payload["completion_seen"] = true;
                payload["saved_folder_path"] = plan.FormAction == UiFormAction.InsertFromFolder
                    ? payload.TryGetValue("image_root", out var rootObj) ? rootObj as string : null
                    : null;

                WaitForDirectCompletion(doc, plan);

                var formStateJson = InvokeAutomationReadInsertPhotosFormState(word);
                payload["form_reopened"] = true;
                ReadPeekSnapshotIntoPayload(formStateJson, payload);

                FinalizeCfg01Payload(payload, doc, plan);
                return payload;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                return payload;
            }
            finally
            {
                SafeCloseDocument(doc);
            }
        }

        private static string InvokeAutomationReadInsertPhotosFormState(Application word)
        {
            if (!TryGetAddinObject(word, out dynamic target))
            {
                throw new InvalidOperationException("WordTools add-in object not found.");
            }

            return (string)target.Automation_ReadInsertPhotosFormState();
        }

        /// <summary>
        /// 执行后回读窗体真实控件状态（不弹窗）：证明「每行图片数 / 接续」确实是
        /// 通过生产窗体与自动化预设生效的，而不是只写在计划对象里。
        /// </summary>
        private static void CaptureFormStateEcho(Application word, Dictionary<string, object> payload)
        {
            try
            {
                var json = InvokeAutomationReadInsertPhotosFormState(word);
                ReadPeekSnapshotIntoPayload(json, payload);
            }
            catch (Exception ex)
            {
                payload["form_state_error"] = ex.Message;
            }
        }

        private static void ReadPeekSnapshotIntoPayload(string json, Dictionary<string, object> payload)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return;
            }

            payload["peek_folder_path"] = ReadJsonStringField(json, "folder_path");
            payload["peek_include_root_images"] = ReadJsonBoolField(json, "include_root_images");
            payload["peek_include_subfolder_images"] = ReadJsonBoolField(json, "include_subfolder_images");
            payload["peek_use_filename_as_description"] = ReadJsonBoolField(json, "use_filename_as_description");
            payload["peek_auto_numbering"] = ReadJsonBoolField(json, "auto_numbering");
            payload["peek_images_per_row"] = ReadJsonStringField(json, "images_per_row");
            payload["peek_continue_from_cursor"] = ReadJsonBoolField(json, "continue_from_cursor");
        }

        private static string ReadJsonStringField(string json, string fieldName)
        {
            var marker = "\"" + fieldName + "\"";
            var index = json.IndexOf(marker, StringComparison.Ordinal);
            if (index < 0)
            {
                return string.Empty;
            }

            var colon = json.IndexOf(':', index);
            var startQuote = json.IndexOf('"', colon + 1);
            var endQuote = json.IndexOf('"', startQuote + 1);
            if (startQuote < 0 || endQuote < 0)
            {
                return string.Empty;
            }

            return json.Substring(startQuote + 1, endQuote - startQuote - 1)
                .Replace("\\\\", "\\")
                .Replace("\\\"", "\"");
        }

        private static bool ReadJsonBoolField(string json, string fieldName)
        {
            var marker = "\"" + fieldName + "\":";
            var index = json.IndexOf(marker, StringComparison.Ordinal);
            if (index < 0)
            {
                return false;
            }

            var valueStart = index + marker.Length;
            return json.IndexOf("true", valueStart, StringComparison.OrdinalIgnoreCase) == valueStart;
        }

        private static void FinalizeCfg01Payload(Dictionary<string, object> payload, Document doc, UiCasePlan plan)
        {
            payload["inline_shape_count"] = GetInlineShapeCount(doc);
            var savedFolder = payload.TryGetValue("image_root", out var rootObj) ? rootObj as string : string.Empty;
            payload["saved_folder_path"] = savedFolder;
            var peekFolder = payload.TryGetValue("peek_folder_path", out var peekObj) ? peekObj as string : string.Empty;

            var folderMatches = string.Equals(
                (peekFolder ?? string.Empty).TrimEnd('\\'),
                (savedFolder ?? string.Empty).TrimEnd('\\'),
                StringComparison.OrdinalIgnoreCase);
            var includeRoot = payload.TryGetValue("peek_include_root_images", out var rootFlag) && rootFlag is bool root && root;
            var excludeSub = payload.TryGetValue("peek_include_subfolder_images", out var subFlag) && subFlag is bool sub && !sub;

            payload["pass"] = (bool)payload["form_clicked"]
                && (bool)payload["form_reopened"]
                && folderMatches
                && includeRoot
                && excludeSub;
        }

        private static Dictionary<string, object> RunSingleCaseDirect(
            Application word,
            UiCasePlan plan,
            string templatePath,
            int? minTableRowCount,
            string configPath)
        {
            Document doc = null;
            Thread promptThread = null;
            EntryBenchmarkProbe benchmark = null;
            var payload = new Dictionary<string, object>
            {
                ["case_id"] = plan.CaseId,
                ["pass"] = false,
                ["execution_mode"] = "direct",
                ["ui_flow_started"] = true,
                ["form_clicked"] = false,
                ["progress_seen"] = false,
                ["completion_seen"] = false,
            };
            plan.WritePlanMetadata(payload);
            if (minTableRowCount.HasValue && !plan.IgnoreManifestRowCount)
            {
                payload["min_table_row_count"] = minTableRowCount.Value;
            }

            try
            {
                benchmark = EntryBenchmarkProbe.BeginIfRequested(word, templatePath, payload);
                doc = word.Documents.Open(benchmark == null ? templatePath : benchmark.TemplatePath);
                doc.Activate();
                PrepareSelection(doc, plan.CaseId, Path.GetDirectoryName(templatePath));

                plan.WriteAutomationConfigFile(configPath);
                if (plan.ExpectColumnMismatchPrompt)
                {
                    payload["table_row_count_before"] = DocumentAnalyzer.GetTableRowCount(doc);
                    payload["table_column_count_before"] = GetTableColumnCount(doc);
                    payload["document_fingerprint_before"] = ComputeDocumentFingerprint(doc);
                    payload["form_clicked_tick"] = Environment.TickCount;
                    promptThread = new Thread(() => RunFlaUiSteps(payload, plan)) { IsBackground = true };
                    promptThread.Start();
                }
                InvokeAutomationDirectExecute(word);
                payload["direct_execute_returned"] = true;
                payload["com_flow_returned"] = true;
                if (promptThread != null) promptThread.Join(TimeSpan.FromSeconds(15));
                payload["form_clicked"] = true;
                WaitForDirectCompletion(doc, plan);
                payload["progress_seen"] = true;
                payload["completion_seen"] = true;
                MaybeSaveOutputDocument(doc, plan.CaseId, payload);
                FinalizeUiPayload(payload, doc, plan);
                if (plan.ExpectColumnMismatchPrompt) CaptureFormStateEcho(word, payload);
                benchmark?.Capture();
                EntryPersistenceProbe.VerifyIfRequested(word, ref doc, payload);
                return payload;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                return payload;
            }
            finally
            {
                if (promptThread != null && promptThread.IsAlive) promptThread.Join(TimeSpan.FromSeconds(5));
                SafeCloseDocument(doc);
                benchmark?.Dispose();
            }
        }

        private static void WaitForDirectCompletion(Document doc, UiCasePlan plan)
        {
            var deadline = DateTime.UtcNow.Add(TimeSpan.FromMinutes(3));
            while (DateTime.UtcNow < deadline)
            {
                PumpMessages();
                var shapeCount = GetInlineShapeCount(doc);
                if (plan.ExpectZeroImages)
                {
                    return;
                }

                if (shapeCount >= plan.ExpectedImageCount)
                {
                    return;
                }

                Thread.Sleep(50);
            }
        }

        private static void InvokeAutomationDirectExecute(Application word)
        {
            if (!TryGetAddinObject(word, out dynamic target))
            {
                throw new InvalidOperationException("WordTools add-in object not found.");
            }

            target.Automation_ExecuteFromConfig();
        }

        private static Dictionary<string, object> RunSingleCaseRibbonFlaUi(
            Application word,
            UiCasePlan plan,
            string templatePath,
            int? minTableRowCount,
            string configPath,
            bool firstCase)
        {
            Document doc = null;
            EntryBenchmarkProbe benchmark = null;
            Thread flaUiThread = null;
            var payload = new Dictionary<string, object>
            {
                ["case_id"] = plan.CaseId,
                ["pass"] = false,
                ["execution_mode"] = "ribbon_flaui",
                ["ribbon_clicked"] = false,
                ["ui_flow_started"] = true,
                ["form_clicked"] = false,
                ["progress_seen"] = false,
                ["completion_seen"] = false,
            };
            plan.WritePlanMetadata(payload);
            if (minTableRowCount.HasValue && !plan.IgnoreManifestRowCount)
            {
                payload["min_table_row_count"] = minTableRowCount.Value;
            }

            try
            {
                benchmark = EntryBenchmarkProbe.BeginIfRequested(word, templatePath, payload);
                doc = word.Documents.Open(benchmark == null ? templatePath : benchmark.TemplatePath);
                doc.Activate();
                PrepareSelection(doc, plan.CaseId, Path.GetDirectoryName(templatePath));

                if (plan.ExpectColumnMismatchPrompt)
                {
                    payload["table_row_count_before"] = DocumentAnalyzer.GetTableRowCount(doc);
                    payload["table_column_count_before"] = GetTableColumnCount(doc);
                    payload["document_fingerprint_before"] = ComputeDocumentFingerprint(doc);
                }

                plan.ApplyAutomationEnvironment();
                plan.WriteAutomationConfigFile(configPath);

                flaUiThread = new Thread(() => RunRibbonFlaUiSteps(payload, plan))
                {
                    IsBackground = true,
                };
                flaUiThread.Start();
                Thread.Sleep(firstCase ? 1500 : 500);

                WaitForUiPipelineCompletion(payload, flaUiThread, doc, plan);
                MaybeSaveOutputDocument(doc, plan.CaseId, payload);
                FinalizeUiPayload(payload, doc, plan);
                if (plan.ExpectColumnMismatchPrompt) CaptureFormStateEcho(word, payload);
                benchmark?.Capture();
                EntryPersistenceProbe.VerifyIfRequested(word, ref doc, payload);
                return payload;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                payload["error_stack"] = ex.ToString();
                return payload;
            }
            finally
            {
                if (flaUiThread != null && flaUiThread.IsAlive)
                {
                    flaUiThread.Join(TimeSpan.FromSeconds(5));
                }

                SafeCloseDocument(doc);
                benchmark?.Dispose();
                DismissTransientDialogs();
            }
        }

        private static Dictionary<string, object> RunSingleCaseFlaUi(
            Application word,
            UiCasePlan plan,
            string templatePath,
            int? minTableRowCount,
            string configPath,
            bool firstCase)
        {
            Document doc = null;
            EntryBenchmarkProbe benchmark = null;
            Thread flaUiThread = null;
            var payload = new Dictionary<string, object>
            {
                ["case_id"] = plan.CaseId,
                ["pass"] = false,
                ["execution_mode"] = "flaui",
                ["ui_flow_started"] = true,
                ["form_clicked"] = false,
                ["progress_seen"] = false,
                ["completion_seen"] = false,
            };
            plan.WritePlanMetadata(payload);
            if (minTableRowCount.HasValue && !plan.IgnoreManifestRowCount)
            {
                payload["min_table_row_count"] = minTableRowCount.Value;
            }

            try
            {
                benchmark = EntryBenchmarkProbe.BeginIfRequested(word, templatePath, payload);
                doc = word.Documents.Open(benchmark == null ? templatePath : benchmark.TemplatePath);
                doc.Activate();
                PrepareSelection(doc, plan.CaseId, Path.GetDirectoryName(templatePath));
                payload["table_row_count_before"] = DocumentAnalyzer.GetTableRowCount(doc);
                payload["table_column_count_before"] = GetTableColumnCount(doc);
                if (plan.ExpectColumnMismatchPrompt)
                {
                    payload["document_fingerprint_before"] = ComputeDocumentFingerprint(doc);
                }

                plan.ApplyAutomationEnvironment();
                plan.WriteAutomationConfigFile(configPath);

                if (plan.HandleRiskConfirmation)
                {
                    RiskConfirmationFlow.StartWatchdog(payload, plan);
                }

                flaUiThread = new Thread(() => RunFlaUiSteps(payload, plan))
                {
                    IsBackground = true,
                };
                flaUiThread.Start();
                Thread.Sleep(firstCase ? 500 : 200);

                InvokeAutomationEntry(word);
                payload["com_flow_returned"] = true;
                WaitForUiPipelineCompletion(payload, flaUiThread, doc, plan);
                MaybeSaveOutputDocument(doc, plan.CaseId, payload);
                FinalizeUiPayload(payload, doc, plan);
                if (plan.HandleRiskConfirmation || plan.ExpectColumnMismatchPrompt)
                {
                    CaptureFormStateEcho(word, payload);
                }

                // 主线程走到这里说明整次插入（含模态确认框）已经收尾，可以解除看门狗。
                payload["risk_flow_completed"] = true;
                benchmark?.Capture();
                EntryPersistenceProbe.VerifyIfRequested(word, ref doc, payload);
                return payload;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                return payload;
            }
            finally
            {
                if (flaUiThread != null && flaUiThread.IsAlive)
                {
                    flaUiThread.Join(TimeSpan.FromSeconds(5));
                }

                SafeCloseDocument(doc);
                benchmark?.Dispose();
                DismissTransientDialogs();
            }
        }

        private static void DismissTransientDialogs()
        {
            try
            {
                using (var automation = new UIA3Automation())
                {
                    var desktop = automation.GetDesktop();
                    foreach (var title in new[] { "完成", "提示", "批量插图" })
                    {
                        var dialog = desktop.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Window).And(cf.ByName(title)));
                        if (dialog == null)
                        {
                            continue;
                        }

                        var ok = dialog.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Button).And(cf.ByName("确定")))
                            ?? dialog.FindFirstDescendant(cf =>
                                cf.ByControlType(ControlType.Button).And(cf.ByName("OK")));
                        ok?.AsButton().Invoke();
                    }
                }
            }
            catch
            {
            }
        }

        private static void SafeCloseDocument(Document doc)
        {
            if (doc == null)
            {
                return;
            }

            try
            {
                doc.Close(false);
            }
            catch (COMException)
            {
            }
        }

        private static void SafeQuitWord(Application word)
        {
            if (word == null)
            {
                return;
            }

            try
            {
                word.Quit(false);
                MarshalRelease(word);
            }
            catch (COMException)
            {
            }
        }

        private static bool WaitForAddinObject(Application word, Dictionary<string, object> payload, TimeSpan timeout)
        {
            var deadline = DateTime.UtcNow.Add(timeout);
            while (DateTime.UtcNow < deadline)
            {
                if (TryGetAddinObject(word, out _))
                {
                    return true;
                }

                PumpMessages();
                Thread.Sleep(200);
            }

            if (payload.Count > 0)
            {
                payload["error"] = "WordTools add-in not loaded; register plugin before UI E2E.";
            }

            return false;
        }

        private static void WaitForUiPipelineCompletion(
            Dictionary<string, object> payload,
            Thread flaUiThread,
            Document doc,
            UiCasePlan plan)
        {
            var deadline = DateTime.UtcNow.Add(plan.CompletionTimeout);
            while (DateTime.UtcNow < deadline)
            {
                PumpMessages();

                var formClicked = (bool)payload["form_clicked"];
                var progressSeen = (bool)payload["progress_seen"];
                var completionSeen = (bool)payload["completion_seen"];
                var shapeCount = GetInlineShapeCount(doc);

                if (plan.ExpectZeroImages && formClicked)
                {
                    break;
                }

                if (plan.ClickProgressCancel
                    && formClicked
                    && payload.ContainsKey("cancel_requested")
                    && (bool)payload["cancel_requested"]
                    && (completionSeen || shapeCount >= 1))
                {
                    break;
                }

                if (formClicked && progressSeen && completionSeen && shapeCount >= plan.ExpectedImageCount)
                {
                    break;
                }

                if (formClicked && shapeCount >= plan.ExpectedImageCount && !flaUiThread.IsAlive)
                {
                    break;
                }

                if (!flaUiThread.IsAlive && IsTrue(payload, "com_flow_returned"))
                {
                    // 界面线程已结束且插件调用已返回：不会再有新的图片或对话框出现。
                    break;
                }

                Thread.Sleep(50);
            }

            if (flaUiThread.IsAlive)
            {
                flaUiThread.Join(TimeSpan.FromSeconds(15));
            }
        }

        private static void PumpMessages()
        {
            System.Windows.Forms.Application.DoEvents();
        }

        private static void RunRibbonFlaUiSteps(Dictionary<string, object> payload, UiCasePlan plan)
        {
            using (var automation = new UIA3Automation())
            {
                var desktop = automation.GetDesktop();
                var deadline = DateTime.UtcNow.Add(plan.CompletionTimeout);

                while (DateTime.UtcNow < deadline)
                {
                    if (!(bool)payload["ribbon_clicked"])
                    {
                        TryClickRibbonInsertPhotos(desktop, payload);
                    }

                    RunFlaUiFormSteps(desktop, payload, plan);

                    if (plan.ExpectColumnMismatchPrompt && IsTrue(payload, "mismatch_prompt_seen")) break;

                    if ((bool)payload["ribbon_clicked"]
                        && (bool)payload["form_clicked"]
                        && (bool)payload["progress_seen"]
                        && (bool)payload["completion_seen"])
                    {
                        break;
                    }

                    Thread.Sleep(75);
                }
            }
        }

        private static bool TryClickRibbonInsertPhotos(AutomationElement desktop, Dictionary<string, object> payload)
        {
            try
            {
                var wordWindow = desktop.FindFirstDescendant(cf => cf.ByClassName("OpusApp"))
                    ?? desktop.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Window).And(cf.ByName("Word")));
                if (wordWindow == null)
                {
                    return false;
                }

                wordWindow.AsWindow()?.Focus();
                wordWindow.AsWindow()?.SetForeground();

                var tab = wordWindow.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.TabItem).And(cf.ByName("Word工具箱")))
                    ?? desktop.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.TabItem).And(cf.ByName("Word工具箱")));
                tab?.AsTabItem()?.Select();
                Thread.Sleep(300);

                var ribbonButton = wordWindow.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("批量插图")))
                    ?? desktop.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("批量插图")));
                if (ribbonButton == null)
                {
                    return false;
                }

                ribbonButton.AsButton().Invoke();
                payload["ribbon_clicked"] = true;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void RunFlaUiSteps(Dictionary<string, object> payload, UiCasePlan plan)
        {
            using (var automation = new UIA3Automation())
            {
                var desktop = automation.GetDesktop();
                var deadline = DateTime.UtcNow.Add(plan.CompletionTimeout);

                if (plan.HandleRiskConfirmation)
                {
                    // 点击「选择文件」之后插件会同步跑完整次插入（含模态确认框），
                    // 所以只在这之前做 UIA 查找，确认框本身交给 Win32 流程处理。
                    ClickFormActionButton(desktop, payload, plan, DateTime.UtcNow.AddSeconds(60));
                    RiskConfirmationFlow.Handle(payload, plan);
                }

                while (DateTime.UtcNow < deadline)
                {
                    RunFlaUiFormSteps(desktop, payload, plan);

                    if ((bool)payload["form_clicked"] && (bool)payload["progress_seen"] && (bool)payload["completion_seen"])
                    {
                        break;
                    }

                    if (IsTrue(payload, "com_flow_returned"))
                    {
                        // 主线程的 COM 调用已经返回：整次插入收尾完毕，缺的界面状态不会再出现，
                        // 继续空转到 deadline 只会把失败用例拖成十分钟级。
                        break;
                    }

                    Thread.Sleep(75);
                }
            }
        }

        private static bool IsTrue(Dictionary<string, object> payload, string key)
        {
            return payload.TryGetValue(key, out var value) && value is bool flag && flag;
        }

        private static AutomationElement FindFormActionButton(AutomationElement form, UiCasePlan plan)
        {
            if (plan.FormAction == UiFormAction.InsertFromFolder)
            {
                return form.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("btnInsertFromFolder")))
                    ?? form.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("插入文件夹")));
            }

            return form.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("btnSelectFiles")))
                ?? form.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("选择文件")));
        }

        /// <summary>
        /// 只等窗体并点击动作按钮，点完立刻返回：之后插件会同步执行整次插入并弹出模态确认框，
        /// 此时再做 UIA 桌面遍历有阻塞风险，因此不再复用 <see cref="RunFlaUiFormSteps"/>。
        /// </summary>
        private static bool ClickFormActionButton(
            AutomationElement desktop,
            Dictionary<string, object> payload,
            UiCasePlan plan,
            DateTime deadline)
        {
            while (DateTime.UtcNow < deadline)
            {
                if ((bool)payload["form_clicked"])
                {
                    return true;
                }

                var form = desktop.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Window).And(cf.ByName("批量插图工具")));
                if (form != null)
                {
                    var actionButton = FindFormActionButton(form, plan);
                    if (actionButton != null)
                    {
                        actionButton.AsButton().Invoke();
                        payload["form_clicked"] = true;
                        payload["form_clicked_tick"] = Environment.TickCount;
                        return true;
                    }
                }

                Thread.Sleep(75);
            }

            payload["risk_confirm_error"] = "insert photos form action button not found within 60s";
            return false;
        }

        private static void RunFlaUiFormSteps(AutomationElement desktop, Dictionary<string, object> payload, UiCasePlan plan)
        {
            var form = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("批量插图工具")));
            if (form != null && !(bool)payload["form_clicked"])
            {
                var actionButton = FindFormActionButton(form, plan);

                if (actionButton != null)
                {
                    actionButton.AsButton().Invoke();
                    payload["form_clicked"] = true;
                    payload["form_clicked_tick"] = Environment.TickCount;
                }
            }

            if (plan.ExpectColumnMismatchPrompt)
            {
                // 列数不匹配是写前终止：整个过程中绝不能出现高风险确认框，
                // 那是唯一可能携带倒计时与继续入口的对话框。
                var unexpectedRisk = desktop.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Window).And(cf.ByName("请确认表格调整")));
                if (unexpectedRisk != null)
                {
                    payload["mismatch_risk_dialog_seen"] = true;
                }
            }

            var progress = desktop.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Window).And(cf.ByName("插入图片进度")))
                ?? desktop.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Window).And(cf.ByName("ProgressForm")));
            if (progress != null)
            {
                payload["progress_seen"] = true;

                if (plan.ClickProgressCancel
                    && !(payload.ContainsKey("cancel_requested") && (bool)payload["cancel_requested"]))
                {
                    TryClickProgressCancel(progress, payload);
                }
            }

            var batchConfirm = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("批量插图")));
            if (batchConfirm != null)
            {
                var okConfirm = batchConfirm.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("确定")))
                    ?? batchConfirm.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("OK")));
                okConfirm?.AsButton().Invoke();
            }

            var warning = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("提示")));
            if (warning != null)
            {
                CaptureWarningDialogText(payload, warning);
                if (plan.ExpectColumnMismatchPrompt)
                {
                    CaptureMismatchPromptDetails(payload, warning);
                }

                var okWarning = warning.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("确定")));
                okWarning?.AsButton().Invoke();
            }

            var completion = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("完成")));
            if (completion != null)
            {
                payload["completion_seen"] = true;
                var ok = completion.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("确定")));
                ok?.AsButton().Invoke();
            }
        }

        private static void TryCancelProgressIfNeeded(Dictionary<string, object> payload, UiCasePlan plan)
        {
            if (!plan.ClickProgressCancel)
            {
                return;
            }

            if (payload.ContainsKey("cancel_requested") && (bool)payload["cancel_requested"])
            {
                return;
            }

            try
            {
                using (var automation = new UIA3Automation())
                {
                    var desktop = automation.GetDesktop();
                    var progress = desktop.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Window).And(cf.ByName("插入图片进度")))
                        ?? desktop.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Window).And(cf.ByName("ProgressForm")));
                    if (progress == null)
                    {
                        return;
                    }

                    payload["progress_seen"] = true;
                    var cancelBtn = progress.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Button).And(cf.ByName("取消")))
                        ?? progress.FindFirstDescendant(cf =>
                            cf.ByControlType(ControlType.Button).And(cf.ByName("正在取消...")));
                    if (cancelBtn == null)
                    {
                        return;
                    }

                    cancelBtn.AsButton().Invoke();
                    payload["cancel_requested"] = true;
                }
            }
            catch
            {
            }
        }

        private static void TryClickProgressCancel(AutomationElement progress, Dictionary<string, object> payload)
        {
            if (payload.ContainsKey("cancel_requested") && (bool)payload["cancel_requested"])
            {
                return;
            }

            var cancelBtn = progress.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("取消")))
                ?? progress.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("正在取消...")));
            if (cancelBtn == null)
            {
                return;
            }

            cancelBtn.AsButton().Invoke();
            payload["cancel_requested"] = true;
        }

        private static void CaptureWarningDialogText(Dictionary<string, object> payload, AutomationElement warning)
        {
            var texts = new List<string>();
            foreach (var element in warning.FindAllDescendants(cf => cf.ByControlType(ControlType.Text)))
            {
                var name = element.Name;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    texts.Add(name);
                }
            }

            if (texts.Count == 0)
            {
                var staticText = warning.FindFirstDescendant(cf => cf.ByControlType(ControlType.Text));
                if (!string.IsNullOrWhiteSpace(staticText?.Name))
                {
                    texts.Add(staticText.Name);
                }
            }

            if (texts.Count == 0)
            {
                return;
            }

            payload["warning_dialog_text"] = string.Join(" ", texts);
            if (!(payload.TryGetValue("warnings", out var existing) && existing is List<string> warnings))
            {
                warnings = new List<string>();
                payload["warnings"] = warnings;
            }
            else
            {
                warnings = (List<string>)existing;
            }

            foreach (var text in texts)
            {
                if (!warnings.Contains(text))
                {
                    warnings.Add(text);
                }
            }
        }

        /// <summary>
        /// 列数不匹配终止提示的结构化证据：出现耗时（证明没有强制 3 秒等待）、
        /// 原文（人话提示内容）、按钮清单（证明没有继续入口）。
        /// </summary>
        private static void CaptureMismatchPromptDetails(Dictionary<string, object> payload, AutomationElement warning)
        {
            if (!IsTrue(payload, "mismatch_prompt_seen"))
            {
                payload["mismatch_prompt_seen"] = true;
                if (payload.TryGetValue("form_clicked_tick", out var tickObj) && tickObj is int clickedTick)
                {
                    payload["mismatch_prompt_wait_ms"] = Environment.TickCount - clickedTick;
                }
            }

            var text = payload.TryGetValue("warning_dialog_text", out var textObj)
                ? textObj as string ?? string.Empty
                : string.Empty;
            payload["mismatch_prompt_text"] = text;
            // 与生产 DescribeColumnAction 文案对齐；「每行图片数」带引号，只锚定无引号片段。
            payload["mismatch_reason_seen"] =
                text.IndexOf("当前图片行有 2 列", StringComparison.Ordinal) >= 0
                && text.IndexOf("程序不会自动修改表格列数", StringComparison.Ordinal) >= 0
                && text.IndexOf("文档未被修改", StringComparison.Ordinal) >= 0;
            payload["mismatch_next_step_seen"] =
                text.IndexOf("请先调整表格或修改", StringComparison.Ordinal) >= 0
                && text.IndexOf("然后重试", StringComparison.Ordinal) >= 0;

            var buttonNames = new List<string>();
            foreach (var element in warning.FindAllDescendants(cf => cf.ByControlType(ControlType.Button)))
            {
                if (!string.IsNullOrWhiteSpace(element.Name))
                {
                    buttonNames.Add(element.Name);
                }
            }

            // UIA 会把标题栏的「关闭」(X) 也报成 Button：那是窗口铬件不是操作按钮，
            // 「没有继续入口」只看正文区的操作按钮。原始清单仍完整记录，便于核对。
            var actionButtonNames = new List<string>();
            foreach (var name in buttonNames)
            {
                if (!string.Equals(name, "关闭", StringComparison.Ordinal))
                {
                    actionButtonNames.Add(name);
                }
            }

            payload["mismatch_prompt_button_names"] = buttonNames;
            payload["mismatch_prompt_action_button_names"] = actionButtonNames;
            payload["mismatch_single_ok_button"] = actionButtonNames.Count == 1 && actionButtonNames[0] == "确定";
        }

        private static void PrepareSelection(Document doc, string caseId, string assetsRoot)
        {
            if (doc.Tables.Count == 0)
            {
                return;
            }

            var table = doc.Tables[1];
            switch (caseId.ToUpperInvariant())
            {
                case "AC-UI-B01":
                    var outsideTable = doc.Content;
                    outsideTable.Collapse(WdCollapseDirection.wdCollapseEnd);
                    outsideTable.Select();
                    return;
                case "AC-UI-B02":
                    table.Cell(1, 2).Range.Select();
                    return;
                case "AC-UI-CONT-2":
                    // 接续场景：第 1 列已有图片，光标停在同行第 2 列空白格。
                    table.Cell(1, 1).Range.InlineShapes.AddPicture(
                        Path.Combine(assetsRoot, "images", "single", "01.jpg"));
                    table.Cell(1, 2).Range.Select();
                    return;
                case "AC-UI-COLUMN-MISMATCH":
                    // 2 列模板表第 1 行第 1 格：普通模式 + 每行 4 张 → 列数不匹配写前终止。
                    table.Cell(1, 1).Range.Select();
                    return;
                case "AC-UI-NEW-ROW-AFTER-MERGED":
                    BuildNewRowAfterMergedFixture(table, assetsRoot);
                    return;
                default:
                    table.Cell(1, 1).Range.Select();
                    return;
            }
        }

        /// <summary>
        /// AC-UI-NEW-ROW-AFTER-MERGED 夹具（与 headless AC-NEW-ROW-AFTER-MERGED 同一形状）：
        /// 普通 4 列图片模板行（第 1 格预置 1 张图片）+ 横向合并尾行，光标停在第 1 行第 2 格。
        /// 列数调整与行裁剪只发生在用例侧，生产路径只看到最终的文档状态。
        /// </summary>
        private static void BuildNewRowAfterMergedFixture(Table table, string assetsRoot)
        {
            while (table.Columns.Count < 4)
            {
                table.Columns.Add();
            }

            while (table.Rows.Count > 2)
            {
                table.Rows[table.Rows.Count].Delete();
            }

            table.Cell(1, 1).Range.InlineShapes.AddPicture(
                Path.Combine(assetsRoot, "images", "single", "01.jpg"));

            var mergedRowCells = table.Rows[2].Cells.Count;
            if (mergedRowCells > 1)
            {
                table.Cell(2, 1).Merge(table.Cell(2, mergedRowCells));
            }

            table.Cell(2, 1).Range.Text = "合并尾行";
            table.Cell(1, 2).Range.Select();
        }

        private static void FinalizeUiPayload(Dictionary<string, object> payload, Document doc, UiCasePlan plan)
        {
            if (!(bool)payload["progress_seen"]
                && (bool)payload["form_clicked"]
                && GetInlineShapeCount(doc) >= plan.ExpectedImageCount)
            {
                payload["progress_seen"] = true;
            }

            payload["inline_shape_count"] = GetInlineShapeCount(doc);
            payload["table_row_count"] = DocumentAnalyzer.GetTableRowCount(doc);
            payload["table_column_count_after"] = GetTableColumnCount(doc);
            payload["has_numbered_description"] = DocumentAnalyzer.HasNumberedDescription(doc);
            payload["has_subfolder_title"] = DocumentAnalyzer.HasAnySubfolderTitle(doc, plan.SubfolderTitleHints);
            payload["last_image_row_col2_text"] = DocumentAnalyzer.GetLastImageRowCol2Text(doc);
            payload["has_number_after_description"] = DocumentAnalyzer.HasNumberAfterDescription(doc);
            payload["has_center_aligned_numbered_description"] = DocumentAnalyzer.HasCenterAlignedNumberedDescription(doc);
            payload["has_left_aligned_numbered_description"] = DocumentAnalyzer.HasLeftAlignedNumberedDescription(doc);
            payload["has_folder_name_description"] = DocumentAnalyzer.HasFolderNameDescription(doc, plan.SubfolderTitleHints);
            payload["has_manual_description_rows"] = DocumentAnalyzer.HasManualDescriptionRows(doc);

            var shapeCount = GetInlineShapeCount(doc);
            if (string.Equals(payload["execution_mode"] as string, "ribbon_flaui", StringComparison.OrdinalIgnoreCase)
                && !(bool)payload["ribbon_clicked"])
            {
                payload["pass"] = false;
                return;
            }

            if (plan.ExpectColumnMismatchPrompt)
            {
                // 列数不匹配：写前终止。人话提示 + 无继续入口 + 无风险确认框 + 文档零修改。
                payload["document_fingerprint_after"] = ComputeDocumentFingerprint(doc);
                var fingerprintBefore = payload.TryGetValue("document_fingerprint_before", out var beforeObj)
                    ? beforeObj as string
                    : null;
                payload["document_unchanged"] = !string.IsNullOrEmpty(fingerprintBefore)
                    && string.Equals(
                        fingerprintBefore,
                        payload["document_fingerprint_after"] as string,
                        StringComparison.Ordinal);
                payload["pass"] = (bool)payload["form_clicked"]
                    && IsTrue(payload, "mismatch_prompt_seen")
                    && IsTrue(payload, "mismatch_reason_seen")
                    && IsTrue(payload, "mismatch_next_step_seen")
                    && IsTrue(payload, "mismatch_single_ok_button")
                    && !IsTrue(payload, "mismatch_risk_dialog_seen")
                    && (bool)payload["document_unchanged"]
                    && shapeCount == 0
                    && payload.TryGetValue("table_row_count_before", out var rowsBeforeObj)
                    && rowsBeforeObj is int rowsBefore
                    && (int)payload["table_row_count"] == rowsBefore;
                return;
            }

            if (plan.ExpectNewRowShape)
            {
                // 合并尾行后的新增行：逐行核对新增行列形与既有行保留。
                ObserveNewRowShapes(doc, payload, plan);
                payload["pass"] = (bool)payload["form_clicked"]
                    && (bool)payload["progress_seen"]
                    && shapeCount == plan.ExpectedImageCount
                    && IsTrue(payload, "new_row_shapes_ok");
                return;
            }

            if (plan.ExpectZeroImages)
            {
                payload["pass"] = (bool)payload["form_clicked"] && shapeCount == 0;
                return;
            }

            if (plan.ClickProgressCancel)
            {
                if (!(bool)payload["progress_seen"] && shapeCount > 0)
                {
                    payload["progress_seen"] = true;
                }

                var warnings = payload.TryGetValue("warnings", out var warningObj) && warningObj is List<string> warningList
                    ? warningList
                    : new List<string>();
                var dialogText = payload.TryGetValue("warning_dialog_text", out var dialogObj)
                    ? dialogObj as string
                    : null;
                var hasCancelWarning = warnings.Exists(text => text.IndexOf("操作已取消", StringComparison.Ordinal) >= 0)
                    || (!string.IsNullOrWhiteSpace(dialogText)
                        && dialogText.IndexOf("操作已取消", StringComparison.Ordinal) >= 0);
                payload["cancelled"] = hasCancelWarning || shapeCount < plan.ExpectedImageCount;
                payload["success_count"] = shapeCount;
                // 取消语义 = 「未完成」：写入张数必须少于计划的全部图片。
                // 允许 0：direct 路径的取消注入点可能早于第一张图片完成（用户取消了本次操作，
                // 此时没有任何已完成项需要保留），FlaUI 路径实测为 11/24。
                payload["pass"] = (bool)payload["form_clicked"]
                    && (bool)payload["progress_seen"]
                    && (bool)payload["cancelled"]
                    && shapeCount < plan.ExpectedImageCount;
                return;
            }

            payload["pass"] = (bool)payload["form_clicked"]
                && (bool)payload["progress_seen"]
                && shapeCount == plan.ExpectedImageCount
                && MeetsMinimumTableRowCount(payload, doc);
        }

        private static bool MeetsMinimumTableRowCount(Dictionary<string, object> payload, Document doc)
        {
            if (!payload.TryGetValue("min_table_row_count", out var minObj))
            {
                return true;
            }

            var minRows = Convert.ToInt32(minObj);
            return DocumentAnalyzer.GetTableRowCount(doc) >= minRows;
        }

        private static int GetInlineShapeCount(Document doc)
        {
            const int rpcCallRejected = unchecked((int)0x80010001);
            for (var attempt = 0; attempt < 30; attempt++)
            {
                try
                {
                    return doc.InlineShapes.Count;
                }
                catch (COMException ex) when (ex.HResult == rpcCallRejected)
                {
                    PumpMessages();
                    Thread.Sleep(50);
                }
            }

            return doc.InlineShapes.Count;
        }

        /// <summary>第 1 张表的列数；读取失败返回 -1（让断言失败而不是误判为匹配）。</summary>
        private static int GetTableColumnCount(Document doc)
        {
            try
            {
                return doc == null || doc.Tables.Count == 0 ? -1 : doc.Tables[1].Columns.Count;
            }
            catch
            {
                return -1;
            }
        }

        /// <summary>
        /// AC-UI-NEW-ROW-AFTER-MERGED 的收尾观察：新增行是第 2 行起到合并尾行之前的连续区间，
        /// 逐行核对物理格数（必须都是模板行的 4 格）；模板图片行与合并尾行必须原样保留。
        /// </summary>
        private static void ObserveNewRowShapes(Document doc, Dictionary<string, object> payload, UiCasePlan plan)
        {
            var cellCounts = new List<int>();
            var mergedPreserved = false;
            var templatePreserved = false;
            var rowsAfter = 0;

            try
            {
                var table = doc.Tables[1];
                rowsAfter = table.Rows.Count;
                var expectedFinalRows = plan.ExpectedFinalRowCount ?? rowsAfter;
                for (var row = 2; row < rowsAfter; row++)
                {
                    cellCounts.Add(CountRowPhysicalCells(table, row));
                }

                templatePreserved = CountRowPhysicalCells(table, 1) == 4
                    && table.Cell(1, 1).Range.InlineShapes.Count > 0;
                mergedPreserved = CountRowPhysicalCells(table, rowsAfter) == 1
                    && table.Cell(rowsAfter, 1).Range.Text.IndexOf("合并尾行", StringComparison.Ordinal) >= 0;

                payload["new_row_shapes_ok"] = rowsAfter == expectedFinalRows
                    && cellCounts.Count == expectedFinalRows - 2
                    && cellCounts.TrueForAll(count => count == 4)
                    && templatePreserved
                    && mergedPreserved;
            }
            catch (Exception ex)
            {
                payload["new_row_shapes_ok"] = false;
                payload["new_row_shapes_error"] = ex.Message;
            }

            payload["new_row_cell_counts"] = cellCounts;
            payload["template_row_preserved"] = templatePreserved;
            payload["merged_row_preserved"] = mergedPreserved;
        }

        /// <summary>逐行物理格数（Row.Cells.Count），合并行会如实读出更少的格数。</summary>
        private static int CountRowPhysicalCells(Table table, int rowIndex)
        {
            var count = 0;
            foreach (var item in table.Rows[rowIndex].Cells)
            {
                _ = (Cell)item;
                count++;
            }

            return count;
        }

        /// <summary>
        /// 轻量语义指纹：表数、图片数、第 1 张表的行列数、逐行物理格数、逐格宽度与文本。
        /// 用于列数不匹配用例证明「写前终止、文档未被修改」。
        /// </summary>
        private static string ComputeDocumentFingerprint(Document doc)
        {
            var builder = new System.Text.StringBuilder();
            builder.Append("tables=").Append(doc.Tables.Count).Append(';');
            builder.Append("shapes=").Append(doc.InlineShapes.Count).Append(';');
            if (doc.Tables.Count > 0)
            {
                var table = doc.Tables[1];
                builder.Append("rows=").Append(table.Rows.Count).Append(';');
                builder.Append("cols=").Append(table.Columns.Count).Append(';');
                for (var row = 1; row <= table.Rows.Count; row++)
                {
                    var cells = CountRowPhysicalCells(table, row);
                    builder.Append('r').Append(row).Append("cells=").Append(cells).Append(';');
                    for (var col = 1; col <= cells; col++)
                    {
                        var cell = table.Cell(row, col);
                        builder.Append('w')
                            .Append(cell.Width.ToString(System.Globalization.CultureInfo.InvariantCulture))
                            .Append(':')
                            .Append(NormalizeFingerprintText(cell.Range.Text))
                            .Append('|');
                    }
                }
            }

            using (var sha = System.Security.Cryptography.SHA256.Create())
            {
                var bytes = System.Text.Encoding.UTF8.GetBytes(builder.ToString());
                return BitConverter.ToString(sha.ComputeHash(bytes))
                    .Replace("-", string.Empty)
                    .ToLowerInvariant();
            }
        }

        private static string NormalizeFingerprintText(string text)
        {
            return (text ?? string.Empty)
                .Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Replace("\a", string.Empty)
                .Replace("\x01", string.Empty)
                .Trim();
        }

        private static void MaybeSaveOutputDocument(Document doc, string caseId, Dictionary<string, object> payload)
        {
            if (!string.Equals(
                Environment.GetEnvironmentVariable("WORDTOOLS_E2E_SAVE_DOCX"),
                "1",
                StringComparison.Ordinal))
            {
                return;
            }

            if (doc == null)
            {
                return;
            }

            try
            {
                var outputDir = Path.Combine(Path.GetTempPath(), "wordtools-batch-insert-ui-e2e");
                Directory.CreateDirectory(outputDir);
                var outputPath = Path.Combine(outputDir, caseId + ".docx");
                if (File.Exists(outputPath))
                {
                    File.Delete(outputPath);
                }

                doc.SaveAs2(outputPath);
                payload["saved_docx_path"] = outputPath;
            }
            catch (Exception ex)
            {
                payload["save_error"] = ex.Message;
            }
        }

        private static void InvokeAutomationEntry(Application word)
        {
            if (!TryGetAddinObject(word, out dynamic target))
            {
                throw new InvalidOperationException("WordTools add-in object not found.");
            }

            target.Automation_ShowInsertPhotosForm();
        }

        private static bool TryGetAddinObject(Application word, out dynamic target)
        {
            target = null;
            dynamic dWord = word;
            dynamic addins = dWord.COMAddIns;
            int count = addins.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic addin = addins.Item(i);
                string progId = addin.ProgId;
                if (!string.Equals(progId, ProgId, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (!addin.Connect)
                {
                    addin.Connect = true;
                }

                target = addin.Object;
                if (target != null)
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

            if (!map.TryGetValue("RepoRoot", out var repoRoot)
                || !map.TryGetValue("ImageRoot", out var imageRoot))
            {
                return null;
            }

            map.TryGetValue("CaseId", out var caseId);
            map.TryGetValue("CaseIds", out var caseIds);

            if (string.IsNullOrWhiteSpace(caseId) && string.IsNullOrWhiteSpace(caseIds))
            {
                return null;
            }

            var useDirect = true;
            if (map.TryGetValue("Direct", out var directText))
            {
                useDirect = !string.Equals(directText, "false", StringComparison.OrdinalIgnoreCase);
            }

            var entry = UiEntryMode.Direct;
            if (map.TryGetValue("Entry", out var entryText))
            {
                if (string.Equals(entryText, "ribbon", StringComparison.OrdinalIgnoreCase))
                {
                    entry = UiEntryMode.Ribbon;
                    useDirect = false;
                }
                else if (string.Equals(entryText, "flaui", StringComparison.OrdinalIgnoreCase))
                {
                    entry = UiEntryMode.FlaUi;
                    useDirect = false;
                }
            }
            else if (!useDirect)
            {
                entry = UiEntryMode.FlaUi;
            }

            return new Options
            {
                CaseId = caseId,
                CaseIds = caseIds,
                RepoRoot = Path.GetFullPath(repoRoot),
                ImageRoot = Path.GetFullPath(imageRoot),
                UseDirect = useDirect,
                Entry = entry,
            };
        }

        private static void WriteJson(Dictionary<string, object> payload)
        {
            Console.WriteLine(SimpleJson.Serialize(payload));
        }

        private static int ReadManifestRowCount(string manifestPath)
        {
            try
            {
                var json = File.ReadAllText(manifestPath);
                var marker = "\"row_count\"";
                var index = json.IndexOf(marker, StringComparison.Ordinal);
                if (index < 0)
                {
                    return 8;
                }

                var colon = json.IndexOf(':', index);
                var end = json.IndexOfAny(new[] { ',', '}' }, colon + 1);
                if (colon < 0 || end < 0)
                {
                    return 8;
                }

                var raw = json.Substring(colon + 1, end - colon - 1).Trim();
                return int.TryParse(raw, out var count) ? count : 8;
            }
            catch
            {
                return 8;
            }
        }

        private static void MarshalRelease(object comObject)
        {
            System.Runtime.InteropServices.Marshal.ReleaseComObject(comObject);
        }

        private sealed class SessionResult
        {
            public int ExitCode { get; set; } = 1;
            public List<Dictionary<string, object>> Cases { get; } = new List<Dictionary<string, object>>();
        }

        private sealed class Options
        {
            public string CaseId { get; set; }
            public string CaseIds { get; set; }
            public string RepoRoot { get; set; }
            public string ImageRoot { get; set; }
            public bool UseDirect { get; set; } = true;
            public UiEntryMode Entry { get; set; } = UiEntryMode.Direct;

            public string[] ResolveCaseIds()
            {
                if (!string.IsNullOrWhiteSpace(CaseIds))
                {
                    return CaseIds.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries);
                }

                return new[] { CaseId };
            }
        }
    }
}
