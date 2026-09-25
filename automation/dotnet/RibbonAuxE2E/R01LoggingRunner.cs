using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace RibbonAuxE2E
{
    internal static class R01LoggingRunner
    {
        private const string ProgId = "WordTools.ThisAddIn";

        public static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            payload["case_id"] = "AC-R01";
            payload["pass"] = false;
            payload["execution_mode"] = "com_automation";
            payload["toggle_steps"] = new List<Dictionary<string, object>>();

            Application word = null;
            Dictionary<string, WordTools.Services.Settings.RegistryValueSnapshot> originalRegistry = null;

            try
            {
                Environment.SetEnvironmentVariable("WORDTOOLS_RIBBON_AUTOMATION", "1");
                originalRegistry = LoggingRegistryReader.CaptureSnapshot();

                word = new Application { Visible = options.Visible };
                if (!WaitForAddinObject(word, payload, TimeSpan.FromSeconds(45)))
                {
                    return 1;
                }

                if (!TryGetAddinObject(word, out dynamic addin))
                {
                    payload["error"] = "WordTools add-in object not found.";
                    return 1;
                }

                ApplyAndRecord(addin, payload, false, false);
                ApplyAndRecord(addin, payload, true, false);
                ApplyAndRecord(addin, payload, true, true);
                ApplyAndRecord(addin, payload, false, false);

                var steps = (List<Dictionary<string, object>>)payload["toggle_steps"];
                payload["pass"] = steps.Count == 4 && steps.TrueForAll(step => (bool)step["pass"]);
                return (bool)payload["pass"] ? 0 : 1;
            }
            catch (Exception ex)
            {
                payload["error"] = ex.Message;
                return 1;
            }
            finally
            {
                if (originalRegistry != null)
                {
                    LoggingRegistryReader.RestoreSnapshot(originalRegistry);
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

        private static void ApplyAndRecord(
            dynamic addin,
            Dictionary<string, object> payload,
            bool detailed,
            bool benchmark)
        {
            addin.Automation_ApplyLoggingSettings(detailed, benchmark);
            PumpMessages();
            Thread.Sleep(100);

            var registry = LoggingRegistryReader.ReadCurrent();
            var comJson = (string)addin.Automation_ReadLoggingSettingsJson();
            var step = new Dictionary<string, object>
            {
                ["requested_detailed"] = detailed,
                ["requested_benchmark"] = benchmark,
                ["registry_detailed"] = registry["detailed_logging"],
                ["registry_benchmark"] = registry["benchmark_logging"],
                ["com_settings_json"] = comJson,
                ["pass"] = registry["detailed_logging"] == detailed && registry["benchmark_logging"] == benchmark,
            };

            ((List<Dictionary<string, object>>)payload["toggle_steps"]).Add(step);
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

            payload["error"] = "WordTools add-in not loaded; register plugin before Ribbon logging E2E.";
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
