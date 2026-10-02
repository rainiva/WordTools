using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using WordTools.Services.BatchInsert;
using BatchInsertUIE2E;
using Application = Microsoft.Office.Interop.Word.Application;

namespace PhysicalEscE2E
{
    internal static class Program
    {
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint first, uint second, bool attach);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")] private static extern void keybd_event(byte key, byte scan, uint flags, UIntPtr extra);
        private static readonly MethodInfo Capture = typeof(EntryPersistenceProbe).GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic);
        private static object _lastDiagnostic;

        [STAThread]
        private static int Main(string[] args)
        {
            Console.OutputEncoding = new System.Text.UTF8Encoding(false);
            var payload = new Dictionary<string, object> { ["pass"] = false };
            Application word = null;
            try
            {
                var repo = Path.GetFullPath(args[0]);
                var loadedProduct = typeof(InsertPhotosRequest).Assembly.Location;
                payload["loaded_product_path"] = loadedProduct;
                payload["loaded_product_sha256"] = Hash(loadedProduct);
                Assert(Hash(Path.Combine(repo, "WordTools", "bin", "Release", "WordTools.dll")) == (string)payload["loaded_product_sha256"], "Loaded product differs from the acceptance candidate.");
                word = new Application { Visible = true, DisplayAlerts = WdAlertLevel.wdAlertsNone };
                var variants = new List<object>();
                foreach (var continuation in new[] { false, true })
                    foreach (var screenUpdating in new[] { true, false })
                        variants.Add(RunVariant(word, repo, continuation, screenUpdating));
                payload["variants"] = variants;
                payload["pass"] = true;
                payload["signal_scope"] = "OS Esc keydown/keyup events on this probe's Word foreground window, read by unmodified production PhysicalEscapeCancellationSignal. Not a human hardware keypress or a registered Ribbon UI test.";
            }
            catch (Exception ex) { payload["error"] = ex.ToString(); payload["diagnostic"] = _lastDiagnostic; }
            finally
            {
                if (word != null) { word.Quit(false); Marshal.ReleaseComObject(word); }
            }
            Console.WriteLine(SimpleJson.Serialize(payload));
            return (bool)payload["pass"] ? 0 : 1;
        }

        private static object RunVariant(Application word, string repo, bool continuation, bool initialScreenUpdating)
        {
            Document doc = null;
            var path = Path.Combine(Path.GetTempPath(), "wordtools-os-escape-" + Guid.NewGuid().ToString("N") + ".docx");
            if (File.Exists(path)) throw new IOException("Existing acceptance document preserved.");
            var reporter = default(EscapeReporter);
            try
            {
                doc = word.Documents.Add();
                var table = doc.Tables.Add(doc.Range(0, 0), 2, 2);
                table.AllowAutoFit = false;
                var files = new string[4];
                for (var index = 0; index < files.Length; index++) files[index] = Path.Combine(repo, "automation", "assets", "images", "selected-4", (index + 1).ToString("00") + ".jpg");
                if (continuation)
                {
                    var range = table.Cell(1, 1).Range;
                    range.Collapse(WdCollapseDirection.wdCollapseStart);
                    doc.InlineShapes.AddPicture(files[0], false, true, range).Width = 40;
                    table.Cell(2, 1).Range.Text = "baseline description";
                }
                table.Cell(1, continuation ? 2 : 1).Range.Select();
                word.ScreenUpdating = initialScreenUpdating;
                var baseline = Snapshot(doc);
                var signal = new PhysicalEscapeCancellationSignal();
                Assert(!signal.IsCancellationRequested, "Esc was already held; preserving the existing keyboard state.");
                reporter = new EscapeReporter(word, doc, signal, continuation ? 1 : 0);
                var services = InsertPhotosExecutionServices.CreateHeadless(files.Length);
                var risk = new CapturingRiskConfirmationService(true);
                services.RiskConfirmationService = risk;
                services.ProgressReporter = reporter;
                services.CancellationSignal = signal;
                new InsertPhotosOrchestrator(word).Execute(BuildRequest(files, continuation), services);
                reporter.Release();
                var observedWarnings = new List<string>();
                var observedErrors = new List<string>();
                foreach (var warning in ((CapturingNotificationService)services.NotificationService).Warnings) observedWarnings.Add(warning.Message);
                foreach (var error in ((CapturingNotificationService)services.NotificationService).Errors) observedErrors.Add(error.Message);
                _lastDiagnostic = new Dictionary<string, object>
                {
                    ["progress_calls"] = reporter.UpdateCalls, ["key_sent"] = reporter.KeySent,
                    ["physical_state_observed"] = reporter.PhysicalStateObserved,
                    ["key_guard_failure"] = reporter.GuardFailure,
                    ["image_count"] = doc.InlineShapes.Count, ["warnings"] = observedWarnings, ["errors"] = observedErrors,
                };
                Assert(reporter.KeySent && reporter.PhysicalStateObserved, "The production physical key adapter did not observe OS Esc.");
                Assert(!signal.IsCancellationRequested, "Esc key release failed.");
                Assert(word.ScreenUpdating == initialScreenUpdating, "ScreenUpdating was not restored.");
                var after = Snapshot(doc);
                var shapeCount = doc.InlineShapes.Count;
                Assert(shapeCount == 1, "Unexpected cancelled document image count.");
                if (continuation) Assert(SimpleJson.Serialize(baseline) == SimpleJson.Serialize(after), "Continuation Esc did not restore the complete captured baseline.");
                var audit = ((CapturingBatchInsertAuditSink)services.AuditSink).Last;
                Assert(audit != null && audit.WriteStarted, "Production audit did not record actual writes.");
                Assert(audit.RollbackAttempted == continuation, "Unexpected cancellation rollback boundary.");
                if (continuation) Assert(audit.RollbackSucceeded == true && risk.WasAsked, "Continuation rollback or confirmation did not occur.");
                var warnings = new List<string>();
                foreach (var warning in ((CapturingNotificationService)services.NotificationService).Warnings) warnings.Add(warning.Message);
                Assert(warnings.Exists(text => text.Contains("\u53d6\u6d88")), "Production cancellation warning was not recorded.");
                doc.SaveAs2(path);
                doc.Close(false);
                Marshal.ReleaseComObject(doc);
                doc = word.Documents.Open(path, ReadOnly: true);
                var reopened = Snapshot(doc);
                Assert(SimpleJson.Serialize(after) == SimpleJson.Serialize(reopened), "Esc final state changed after readonly reopen.");
                return new Dictionary<string, object>
                {
                    ["pass"] = true, ["continuation"] = continuation, ["initial_screen_updating"] = initialScreenUpdating,
                    ["screen_updating_restored"] = true, ["os_key_sent"] = reporter.KeySent,
                    ["physical_state_observed"] = reporter.PhysicalStateObserved, ["key_released"] = !signal.IsCancellationRequested,
                    ["progress_cancelled"] = reporter.IsCancelled, ["images_at_keydown"] = reporter.ImagesAtKeydown,
                    ["final_image_count"] = shapeCount, ["baseline"] = baseline, ["after"] = after,
                    ["readonly_reopened"] = doc.ReadOnly, ["saved_reopened"] = true,
                    ["rollback_attempted"] = audit.RollbackAttempted, ["rollback_succeeded"] = audit.RollbackSucceeded,
                    ["risk_confirmation_asked"] = risk.WasAsked, ["warnings"] = warnings,
                };
            }
            finally
            {
                if (reporter != null) reporter.Release();
                if (doc != null) { doc.Close(false); Marshal.ReleaseComObject(doc); }
                var resolved = Path.GetFullPath(path);
                var tempRoot = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                if (!resolved.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected Esc probe cleanup path.");
                if (File.Exists(resolved)) File.Delete(resolved);
            }
        }

        private static InsertPhotosRequest BuildRequest(string[] files, bool continuation)
        {
            var assembly = typeof(InsertPhotosRequest).Assembly;
            var inputType = assembly.GetType("WordTools.Services.InsertPhotosInput", true);
            var input = Activator.CreateInstance(inputType, true);
            Action<string, object> set = (name, value) => inputType.GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic).SetValue(input, value);
            set("Mode", InsertPhotosRequestMode.SelectedFiles); set("SelectedFiles", files); set("MinHeight", 30f);
            set("ImagesPerRow", 2); set("ContinueFromCursor", continuation); set("UseFileNameAsDescription", true);
            set("NeedAutoNumbering", true); set("NumberAlignment", 2); set("NumberPosition", 1);
            var factoryType = assembly.GetType("WordTools.Services.InsertPhotosRequestFactory", true);
            return (InsertPhotosRequest)factoryType.GetMethod("Create", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(Activator.CreateInstance(factoryType, true), new[] { input });
        }
        private static object Snapshot(Document doc) { return Capture.Invoke(null, new object[] { doc }); }
        private static string Hash(string path)
        {
            using (var stream = File.OpenRead(path))
            using (var sha = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
        }
        private static void Assert(bool condition, string message) { if (!condition) throw new InvalidOperationException(message); }

        private sealed class EscapeReporter : IProgressReporter
        {
            private readonly Application _word;
            private readonly Document _doc;
            private readonly PhysicalEscapeCancellationSignal _signal;
            private readonly int _threshold;
            private bool _held;
            internal bool KeySent { get; private set; }
            internal bool PhysicalStateObserved { get; private set; }
            internal int ImagesAtKeydown { get; private set; }
            internal int UpdateCalls { get; private set; }
            internal string GuardFailure { get; private set; }
            internal EscapeReporter(Application word, Document doc, PhysicalEscapeCancellationSignal signal, int threshold) { _word = word; _doc = doc; _signal = signal; _threshold = threshold; }
            public bool IsCancelled => false;
            public IntPtr Handle => IntPtr.Zero;
            public void Show() { }
            public void Close() { }
            public void ShowCompletion(int successCount, int failCount, double totalSeconds) { }
            public void UpdateProgress(int current, int total, string currentFile, TimeSpan elapsed)
            {
                UpdateCalls++;
                if (KeySent || _doc.InlineShapes.Count < _threshold) return;
                var wordWindow = new IntPtr(_word.ActiveWindow.Hwnd);
                uint wordProcess, foregroundProcess;
                var wordThread = GetWindowThreadProcessId(wordWindow, out wordProcess);
                var foregroundThread = GetWindowThreadProcessId(GetForegroundWindow(), out foregroundProcess);
                var currentThread = GetCurrentThreadId();
                var attachedWord = false;
                var attachedForeground = false;
                try
                {
                    if (currentThread != wordThread) attachedWord = AttachThreadInput(currentThread, wordThread, true);
                    if (foregroundThread != 0 && foregroundThread != wordThread && foregroundThread != currentThread)
                        attachedForeground = AttachThreadInput(currentThread, foregroundThread, true);
                    SetForegroundWindow(wordWindow);
                }
                finally
                {
                    if (attachedForeground) AttachThreadInput(currentThread, foregroundThread, false);
                    if (attachedWord) AttachThreadInput(currentThread, wordThread, false);
                }
                GetWindowThreadProcessId(GetForegroundWindow(), out foregroundProcess);
                if (wordProcess == 0 || wordProcess != foregroundProcess)
                {
                    GuardFailure = "Word is not foreground; no keyboard event sent.";
                    return;
                }
                ImagesAtKeydown = _doc.InlineShapes.Count;
                _held = true;
                keybd_event(0x1B, 0, 0, UIntPtr.Zero);
                KeySent = true;
                for (var attempt = 0; attempt < 20 && !PhysicalStateObserved; attempt++)
                {
                    PhysicalStateObserved = _signal.IsCancellationRequested;
                    if (!PhysicalStateObserved) Thread.Sleep(5);
                }
            }
            internal void Release()
            {
                if (!_held) return;
                keybd_event(0x1B, 0, 2, UIntPtr.Zero);
                _held = false;
                for (var attempt = 0; attempt < 20 && _signal.IsCancellationRequested; attempt++) Thread.Sleep(5);
            }
        }
    }
}
