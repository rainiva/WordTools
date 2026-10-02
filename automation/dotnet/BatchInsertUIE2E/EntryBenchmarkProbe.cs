using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace BatchInsertUIE2E
{
    internal sealed class EntryBenchmarkProbe : IDisposable
    {
        private readonly Dictionary<string, object> _payload;
        private readonly string _directory;
        private readonly dynamic _target;
        private readonly bool _detailed;
        private readonly bool _benchmark;
        private bool _restoreLogging;

        internal string TemplatePath { get; }

        internal static EntryBenchmarkProbe BeginIfRequested(Application word, string template, Dictionary<string, object> payload)
        {
            return Environment.GetEnvironmentVariable("WORDTOOLS_E2E_VERIFY_ENTRY_BENCHMARK") == "1"
                ? new EntryBenchmarkProbe(word, template, payload) : null;
        }

        private EntryBenchmarkProbe(Application word, string template, Dictionary<string, object> payload)
        {
            _payload = payload;
            _directory = Path.Combine(Path.GetTempPath(), "wordtools-entry-benchmark-" + Guid.NewGuid().ToString("N"));
            if (Directory.Exists(_directory)) throw new IOException("Existing benchmark directory preserved.");
            Directory.CreateDirectory(_directory);
            TemplatePath = Path.Combine(_directory, "fixture.docx");
            try
            {
                File.Copy(template, TemplatePath, false);
                dynamic automationWord = word;
                dynamic addins = automationWord.COMAddIns;
                dynamic addin = addins.Item("WordTools.ThisAddIn");
                _target = addin.Object;
                if (_target == null) throw new InvalidOperationException("Benchmark add-in object missing.");
                string original = _target.Automation_ReadLoggingSettingsJson();
                _detailed = ReadFlag(original, "detailed_logging");
                _benchmark = ReadFlag(original, "benchmark_logging");
                _restoreLogging = true;
                _target.Automation_ApplyLoggingSettings(true, true);
                string enabled = _target.Automation_ReadLoggingSettingsJson();
                if (!ReadFlag(enabled, "benchmark_logging")) throw new InvalidOperationException("Benchmark logging was not enabled.");
                payload["entry_logging_before"] = original;
            }
            catch { Dispose(); throw; }
        }

        internal void Capture()
        {
            var path = Path.Combine(_directory, "wordtools-benchmark.csv");
            if (!File.Exists(path)) throw new InvalidOperationException("Actual benchmark receipt missing.");
            var csv = File.ReadAllText(path, new UTF8Encoding(false, true));
            if (csv.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Length < 2)
                throw new InvalidOperationException("Actual benchmark receipt has no run row.");
            _payload["entry_benchmark_csv"] = csv;
            _payload["entry_benchmark_path"] = path;
        }

        private static bool ReadFlag(string json, string name)
        {
            var match = Regex.Match(json, "\"" + name + "\"\\s*:\\s*(true|false)");
            if (!match.Success) throw new InvalidOperationException("Logging flag missing: " + name);
            return match.Groups[1].Value == "true";
        }

        public void Dispose()
        {
            try
            {
                if (_restoreLogging)
                {
                    _target.Automation_ApplyLoggingSettings(_detailed, _benchmark);
                    string restored = _target.Automation_ReadLoggingSettingsJson();
                    var equal = ReadFlag(restored, "detailed_logging") == _detailed && ReadFlag(restored, "benchmark_logging") == _benchmark;
                    _payload["entry_logging_restored"] = equal;
                    if (!equal) throw new InvalidOperationException("Logging runtime flags were not restored.");
                    _restoreLogging = false;
                }
            }
            catch (Exception ex) { _payload["pass"] = false; _payload["entry_logging_restore_error"] = ex.Message; }
            finally
            {
                var resolved = Path.GetFullPath(_directory);
                var allowed = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar + "wordtools-entry-benchmark-";
                if (!resolved.StartsWith(allowed, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected benchmark cleanup path.");
                if (Directory.Exists(resolved)) Directory.Delete(resolved, true);
                _payload["entry_benchmark_directory_cleaned"] = !Directory.Exists(resolved);
            }
        }
    }
}
