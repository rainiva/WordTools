using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using FlaUI.Core.AutomationElements;
using FlaUI.Core.Definitions;
using FlaUI.UIA3;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace NumberingRefreshE2E
{
    internal static class RibbonN01Runner
    {
        private const string ProgId = "WordTools.ThisAddIn";
        private const int ExpectedNumberedImages = 4;

        public static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            payload["case_id"] = options.CaseId;
            payload["pass"] = false;
            payload["execution_mode"] = "ribbon_flaui";
            payload["ribbon_refresh_clicked"] = false;
            payload["refresh_success_seen"] = false;
            payload["refresh_scope_confirmed"] = false;
            payload["informations"] = Array.Empty<string>();

            Application word = null;
            Document doc = null;
            Thread flaUiThread = null;

            try
            {
                var assetsRoot = Path.Combine(options.RepoRoot, "automation", "assets");
                var templatePath = Path.Combine(assetsRoot, "table-template.docx");
                if (!System.IO.File.Exists(templatePath))
                {
                    payload["error"] = "missing table-template.docx; run automation/scripts/generate-fixtures.ps1";
                    return 1;
                }

                var wordToolsPath = Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll");
                if (!System.IO.File.Exists(wordToolsPath))
                {
                    payload["error"] = "missing WordTools.dll; build WordTools Release first";
                    return 1;
                }

                var wordToolsAssembly = Assembly.LoadFrom(wordToolsPath);
                word = new Application { Visible = options.Visible };

                if (!WaitForAddinObject(word, payload, TimeSpan.FromSeconds(45)))
                {
                    return 1;
                }

                doc = word.Documents.Open(templatePath);
                doc.Activate();
                doc.Tables[1].Cell(1, 1).Range.Select();

                var services = Program.BuildHeadlessServices(wordToolsAssembly);
                var request = Program.BuildSelectedFourRequest(wordToolsAssembly, assetsRoot);
                Program.ExecuteInsert(wordToolsAssembly, word, request, services);

                payload["inline_shape_count"] = doc.InlineShapes.Count;
                if (doc.InlineShapes.Count != ExpectedNumberedImages)
                {
                    payload["error"] = "setup insert expected " + ExpectedNumberedImages + " images";
                    return 1;
                }

                if (!DocumentAnalyzer.TryCorruptSecondNumberedCell(doc, out var corruptedRow, out var corruptedCol))
                {
                    payload["error"] = "unable to corrupt second numbered description cell";
                    return 1;
                }

                payload["corrupted"] = true;
                payload["corrupted_row"] = corruptedRow;
                payload["corrupted_col"] = corruptedCol;
                payload["had_gap_before_refresh"] = DocumentAnalyzer.HasGapInSequence(doc, ExpectedNumberedImages);
                payload["leading_numbers_before_refresh"] = DocumentAnalyzer.CollectLeadingNumbers(doc).ToArray();

                doc.Tables[1].Cell(1, 1).Range.Select();

                flaUiThread = new Thread(() => RunRibbonRefreshFlaUiSteps(payload))
                {
                    IsBackground = true,
                };
                flaUiThread.Start();
                Thread.Sleep(800);

                WaitForRibbonRefreshCompletion(payload, flaUiThread, doc);

                var sequential = DocumentAnalyzer.HasSequentialNumberedDescriptions(doc, ExpectedNumberedImages);
                payload["has_sequential_numbered_descriptions"] = sequential;
                payload["leading_numbers_after_refresh"] = DocumentAnalyzer.CollectLeadingNumbers(doc).ToArray();
                payload["pass"] = sequential
                    && (bool)payload["ribbon_refresh_clicked"]
                    && (bool)payload["refresh_scope_confirmed"]
                    && (bool)payload["refresh_success_seen"];
                return (bool)payload["pass"] ? 0 : 1;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                return 1;
            }
            finally
            {
                if (flaUiThread != null && flaUiThread.IsAlive)
                {
                    flaUiThread.Join(TimeSpan.FromSeconds(5));
                }

                if (doc != null)
                {
                    try
                    {
                        doc.Close(false);
                    }
                    catch (COMException)
                    {
                    }
                }

                if (word != null)
                {
                    try
                    {
                        word.Quit(false);
                        Marshal.ReleaseComObject(word);
                    }
                    catch (COMException)
                    {
                    }
                }
            }
        }

        private static void WaitForRibbonRefreshCompletion(
            Dictionary<string, object> payload,
            Thread flaUiThread,
            Document doc)
        {
            var deadline = DateTime.UtcNow.Add(TimeSpan.FromMinutes(4));
            while (DateTime.UtcNow < deadline)
            {
                PumpMessages();

                if ((bool)payload["ribbon_refresh_clicked"]
                    && (bool)payload["refresh_success_seen"]
                    && DocumentAnalyzer.HasSequentialNumberedDescriptions(doc, ExpectedNumberedImages))
                {
                    break;
                }

                if ((bool)payload["ribbon_refresh_clicked"]
                    && !flaUiThread.IsAlive
                    && DocumentAnalyzer.HasSequentialNumberedDescriptions(doc, ExpectedNumberedImages))
                {
                    break;
                }

                Thread.Sleep(50);
            }

            if (flaUiThread.IsAlive)
            {
                flaUiThread.Join(TimeSpan.FromSeconds(15));
            }
        }

        private static void RunRibbonRefreshFlaUiSteps(Dictionary<string, object> payload)
        {
            using (var automation = new UIA3Automation())
            {
                var desktop = automation.GetDesktop();
                var deadline = DateTime.UtcNow.Add(TimeSpan.FromMinutes(4));

                while (DateTime.UtcNow < deadline)
                {
                    if (!(bool)payload["ribbon_refresh_clicked"])
                    {
                        TryClickRibbonRefreshNumbering(desktop, payload);
                    }

                    TryConfirmRefreshScopeDialog(desktop, payload);
                    TryDismissRefreshSuccessDialog(desktop, payload);

                    if ((bool)payload["ribbon_refresh_clicked"] && (bool)payload["refresh_success_seen"])
                    {
                        break;
                    }

                    Thread.Sleep(75);
                }
            }
        }

        private static bool TryClickRibbonRefreshNumbering(AutomationElement desktop, Dictionary<string, object> payload)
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
                        cf.ByControlType(ControlType.Button).And(cf.ByName("刷新编号")))
                    ?? desktop.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("刷新编号")));
                if (ribbonButton == null)
                {
                    return false;
                }

                ribbonButton.AsButton().Invoke();
                payload["ribbon_refresh_clicked"] = true;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void TryConfirmRefreshScopeDialog(AutomationElement desktop, Dictionary<string, object> payload)
        {
            if ((bool)payload["refresh_scope_confirmed"]) return;
            var dialog = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("刷新编号范围")));
            if (dialog == null) return;
            var cursor = dialog.FindFirstDescendant(cf => cf.ByAutomationId("radFromCursor"));
            var whole = dialog.FindFirstDescendant(cf => cf.ByAutomationId("radWholeTable"));
            var start = dialog.FindFirstDescendant(cf => cf.ByAutomationId("btnStart"));
            // The visible Ribbon path must show the conservative default on every invocation.
            if (cursor == null || whole == null || start == null
                || !cursor.AsRadioButton().IsChecked || whole.AsRadioButton().IsChecked) return;
            start.AsButton().Invoke();
            payload["refresh_scope_confirmed"] = true;
        }

        private static void TryDismissRefreshSuccessDialog(AutomationElement desktop, Dictionary<string, object> payload)
        {
            var successDialog = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("成功")));
            if (successDialog == null)
            {
                return;
            }

            payload["refresh_success_seen"] = true;
            payload["informations"] = new[] { "表格编号已刷新完成！" };

            var ok = successDialog.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Button).And(cf.ByName("确定")))
                ?? successDialog.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("OK")));
            ok?.AsButton().Invoke();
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

            payload["error"] = "WordTools add-in not loaded; register plugin before Ribbon numbering E2E.";
            return false;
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

        private static void PumpMessages()
        {
            System.Windows.Forms.Application.DoEvents();
        }
    }
}
