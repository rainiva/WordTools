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

namespace RibbonAuxE2E
{
    internal static class R02AboutRunner
    {
        private const string ProgId = "WordTools.ThisAddIn";

        public static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            // INV-TEST-HEADLESS：AC-R02 已从默认/standard 档位移除（见 automation/lib/e2e_tiers.py），
            // 只有显式 ui_integration 命令 + 用户授权才会走到这里。执行前明确告知窗口可见性。
            Console.WriteLine(
                "[AC-R02] NOTICE: this case WILL SHOW real Word/plugin windows " +
                "(Ribbon 关于 -> native MessageBox). 将显示 Word/插件窗口，仅限显式 UI 验收命令运行。");

            payload["case_id"] = "AC-R02";
            payload["pass"] = false;
            payload["execution_mode"] = "ribbon_flaui";

            Application word = null;
            Thread flaUiThread = null;

            try
            {
                Environment.SetEnvironmentVariable("WORDTOOLS_RIBBON_AUTOMATION", "1");
                payload["expected_version"] = ReadExpectedVersion(options.RepoRoot);

                word = new Application { Visible = options.Visible };
                if (!WaitForAddinObject(word, payload, TimeSpan.FromSeconds(45)))
                {
                    return 1;
                }

                if (TryGetAddinObject(word, out dynamic addin))
                {
                    payload["about_message_com"] = (string)addin.Automation_GetAboutMessage();
                }

                flaUiThread = new Thread(() => RunAboutFlaUiSteps(payload))
                {
                    IsBackground = true,
                };
                flaUiThread.Start();
                Thread.Sleep(800);

                var deadline = DateTime.UtcNow.Add(TimeSpan.FromMinutes(2));
                while (DateTime.UtcNow < deadline)
                {
                    PumpMessages();
                    if (payload.ContainsKey("about_dialog_text")
                        && !string.IsNullOrWhiteSpace(payload["about_dialog_text"] as string))
                    {
                        break;
                    }

                    if (!flaUiThread.IsAlive)
                    {
                        break;
                    }

                    Thread.Sleep(50);
                }

                if (flaUiThread.IsAlive)
                {
                    flaUiThread.Join(TimeSpan.FromSeconds(10));
                }

                var aboutText = (payload["about_dialog_text"] as string)
                    ?? (payload["about_message_com"] as string)
                    ?? string.Empty;
                payload["about_dialog_text"] = aboutText;
                var expectedVersion = payload["expected_version"] as string ?? string.Empty;
                payload["pass"] = aboutText.IndexOf("v" + expectedVersion, StringComparison.Ordinal) >= 0
                    || aboutText.IndexOf(expectedVersion, StringComparison.Ordinal) >= 0;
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

        private static string ReadExpectedVersion(string repoRoot)
        {
            var versionPath = Path.Combine(repoRoot, "version.json");
            if (!File.Exists(versionPath))
            {
                return string.Empty;
            }

            var json = File.ReadAllText(versionPath);
            const string marker = "\"version\"";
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

            return json.Substring(startQuote + 1, endQuote - startQuote - 1).Trim();
        }

        private static void RunAboutFlaUiSteps(Dictionary<string, object> payload)
        {
            using (var automation = new UIA3Automation())
            {
                var desktop = automation.GetDesktop();
                var deadline = DateTime.UtcNow.Add(TimeSpan.FromMinutes(2));

                while (DateTime.UtcNow < deadline)
                {
                    if (!payload.ContainsKey("ribbon_about_clicked"))
                    {
                        TryClickRibbonAbout(desktop, payload);
                    }

                    TryCaptureAboutDialog(desktop, payload);

                    if (payload.ContainsKey("about_dialog_text")
                        && !string.IsNullOrWhiteSpace(payload["about_dialog_text"] as string))
                    {
                        break;
                    }

                    Thread.Sleep(75);
                }
            }
        }

        private static bool TryClickRibbonAbout(AutomationElement desktop, Dictionary<string, object> payload)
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

                var aboutButton = wordWindow.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("关于")))
                    ?? desktop.FindFirstDescendant(cf =>
                        cf.ByControlType(ControlType.Button).And(cf.ByName("关于")));
                if (aboutButton == null)
                {
                    return false;
                }

                aboutButton.AsButton().Invoke();
                payload["ribbon_about_clicked"] = true;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void TryCaptureAboutDialog(AutomationElement desktop, Dictionary<string, object> payload)
        {
            var aboutDialog = desktop.FindFirstDescendant(cf =>
                cf.ByControlType(ControlType.Window).And(cf.ByName("关于")));
            if (aboutDialog == null)
            {
                return;
            }

            var texts = new List<string>();
            foreach (var element in aboutDialog.FindAllDescendants(cf => cf.ByControlType(ControlType.Text)))
            {
                if (!string.IsNullOrWhiteSpace(element.Name))
                {
                    texts.Add(element.Name);
                }
            }

            if (texts.Count == 0 && !string.IsNullOrWhiteSpace(aboutDialog.Name))
            {
                texts.Add(aboutDialog.Name);
            }

            if (texts.Count > 0)
            {
                payload["about_dialog_text"] = string.Join("\n", texts);
            }

            var ok = aboutDialog.FindFirstDescendant(cf =>
                    cf.ByControlType(ControlType.Button).And(cf.ByName("确定")))
                ?? aboutDialog.FindFirstDescendant(cf =>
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

            payload["error"] = "WordTools add-in not loaded; register plugin before Ribbon about E2E.";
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
