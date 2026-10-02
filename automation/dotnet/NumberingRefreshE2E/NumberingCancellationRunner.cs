using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace NumberingRefreshE2E
{
    internal static class NumberingCancellationRunner
    {
        private const BindingFlags InternalInstance = BindingFlags.Instance | BindingFlags.NonPublic;
        private static readonly MethodInfo Capture = typeof(PathEquivalenceRunner).GetMethod("CaptureTable", BindingFlags.Static | BindingFlags.NonPublic);

        internal static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            Application word = null;
            try
            {
                var beforeWrite = options.CaseId == "AC-N-CANCEL-BEFORE";
                if (!beforeWrite && options.CaseId != "AC-N-CANCEL-AFTER-ONE") throw new ArgumentException("Unsupported cancellation case.");
                var product = Assembly.LoadFrom(Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll"));
                var image = Path.Combine(options.RepoRoot, "automation", "assets", "images", "selected-4", "01.jpg");
                word = new Application { Visible = options.Visible, DisplayAlerts = WdAlertLevel.wdAlertsNone };
                var variants = new List<object>();
                foreach (var initialScreenUpdating in new[] { true, false })
                {
                    variants.Add(RunVariant(word, product, image, beforeWrite, initialScreenUpdating));
                }
                payload["variants"] = variants;
                payload["signal_scope"] = "Production NumberingRefreshCommand Func<bool> operation-boundary signal; not physical Esc or a Ribbon cancellation control.";
                payload["pass"] = true;
                return 0;
            }
            catch (Exception ex)
            {
                payload["pass"] = false;
                payload["error"] = ex.ToString();
                return 1;
            }
            finally
            {
                if (word != null) { word.Quit(false); Marshal.ReleaseComObject(word); }
            }
        }

        private static object RunVariant(Application word, Assembly product, string image, bool beforeWrite, bool initialScreenUpdating)
        {
            Document doc = null;
            var paths = new List<string>();
            try
            {
                doc = word.Documents.Add();
                var table = doc.Tables.Add(doc.Range(0, 0), 2, 2);
                for (var column = 1; column <= 2; column++)
                {
                    var range = table.Cell(1, column).Range;
                    range.Collapse(WdCollapseDirection.wdCollapseStart);
                    doc.InlineShapes.AddPicture(image, false, true, range).Width = 40;
                }
                table.Cell(2, 1).Range.Text = "9. alpha";
                table.Cell(2, 2).Range.Text = "8. beta";
                table.Cell(1, 1).Range.Select();
                word.ScreenUpdating = initialScreenUpdating;
                var baseline = Snapshot(table);
                var polls = 0;
                var requested = false;
                Func<bool> cancellation = () => { polls++; requested = beforeWrite || polls >= 3; return requested; };
                var progress = new List<string>();
                var result = Execute(product, word, doc, table, cancellation, progress, !beforeWrite);
                var partial = Snapshot(table);
                Assert(requested, "Cancellation signal was not consumed.");
                Assert(word.ScreenUpdating == initialScreenUpdating, "ScreenUpdating was not restored after cancellation.");
                Assert(Count(result, "Attempted") == (beforeWrite ? 0 : 1), "Unexpected cancellation attempted count.");
                Assert(Count(result, "Succeeded") == (beforeWrite ? 0 : 1), "Unexpected cancellation success count.");
                Assert(((IList)result.GetType().GetProperty("Failures").GetValue(result)).Count == 0, "Cancellation introduced a write failure.");
                if (beforeWrite) Assert(SimpleJson.Serialize(baseline) == SimpleJson.Serialize(partial), "Pre-write cancellation modified cells.");
                else
                {
                    Assert((int)Cell(partial, 2, 1)["number"] == 1, "First completed number was not retained.");
                    Assert((string)Cell(partial, 2, 2)["text"] == "8. beta", "Remaining operation executed after cancellation.");
                }

                var partialPath = NewPath(paths);
                doc.SaveAs2(partialPath);
                var undoVerified = false;
                string restoredPath = null;
                if (!beforeWrite)
                {
                    doc.Undo();
                    Assert(SimpleJson.Serialize(baseline) == SimpleJson.Serialize(Snapshot(table)), "Single Undo failed to restore the cancelled numbering operation.");
                    undoVerified = true;
                    restoredPath = NewPath(paths);
                    doc.SaveAs2(restoredPath);
                }
                Close(ref doc);
                VerifyReopened(word, partialPath, partial);
                if (restoredPath != null) VerifyReopened(word, restoredPath, baseline);

                doc = word.Documents.Open(partialPath);
                table = doc.Tables[1];
                table.Cell(1, 1).Range.Select();
                word.ScreenUpdating = initialScreenUpdating;
                var resumed = Execute(product, word, doc, table, null, new List<string>(), true);
                var expectedResumedWrites = beforeWrite ? 2 : 1;
                Assert(Count(resumed, "Attempted") == expectedResumedWrites && Count(resumed, "Succeeded") == expectedResumedWrites, "Resume did not finish exactly the remaining operations.");
                var completed = Snapshot(table);
                Assert((int)Cell(completed, 2, 1)["number"] == 1 && (int)Cell(completed, 2, 2)["number"] == 2, "Resume did not produce sequential numbering.");
                Assert(word.ScreenUpdating == initialScreenUpdating, "ScreenUpdating was not restored after resume.");
                doc.Save();
                Close(ref doc);
                VerifyReopened(word, partialPath, completed);
                return new Dictionary<string, object>
                {
                    ["pass"] = true,
                    ["initial_screen_updating"] = initialScreenUpdating,
                    ["screen_updating_restored"] = true,
                    ["cancellation_polls"] = polls,
                    ["cancellation_requested"] = requested,
                    ["cancel_attempted"] = Count(result, "Attempted"),
                    ["cancel_succeeded"] = Count(result, "Succeeded"),
                    ["baseline"] = baseline,
                    ["cancelled_state"] = partial,
                    ["single_undo_restored"] = undoVerified,
                    ["resume_attempted"] = Count(resumed, "Attempted"),
                    ["resume_succeeded"] = Count(resumed, "Succeeded"),
                    ["completed_state"] = completed,
                    ["cancelled_state_saved_reopened"] = true,
                    ["restored_state_saved_reopened"] = restoredPath != null,
                    ["completed_state_saved_reopened"] = true,
                    ["progress"] = progress,
                };
            }
            finally
            {
                Close(ref doc);
                var tempRoot = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                foreach (var path in paths)
                {
                    var resolved = Path.GetFullPath(path);
                    if (!resolved.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected cancellation cleanup path.");
                    if (File.Exists(resolved)) File.Delete(resolved);
                }
            }
        }

        internal static object Execute(Assembly product, Application word, Document doc, Table table, Func<bool> cancellation, List<string> progress, bool undo)
        {
            var commandType = product.GetType("WordTools.Services.Numbering.NumberingRefreshCommand", true);
            var command = Activator.CreateInstance(commandType, true);
            commandType.GetProperty("Table", InternalInstance).SetValue(command, table);
            commandType.GetProperty("Document", InternalInstance).SetValue(command, doc);
            commandType.GetProperty("Alignment", InternalInstance).SetValue(command, 2);
            commandType.GetProperty("IsCancellationRequested", InternalInstance).SetValue(command, cancellation);
            commandType.GetProperty("Progress", InternalInstance).SetValue(command, new Action<string>(progress.Add));
            var useCaseType = product.GetType("WordTools.Services.Numbering.NumberingRefreshUseCase", true);
            var useCase = Activator.CreateInstance(useCaseType);
            object result = null;
            Action action = () => result = useCaseType.GetMethod("Execute", InternalInstance).Invoke(useCase, new[] { command });
            if (undo)
            {
                var context = Activator.CreateInstance(product.GetType("WordTools.Services.Adapters.WordUndoRecordContext", true), new object[] { word });
                product.GetType("WordTools.Services.NumberingUndoRunner", true).GetMethod("RunRefresh").Invoke(null, new object[] { context, action });
            }
            else action();
            Assert(result != null, "Numbering execution did not run.");
            return result;
        }

        internal static List<object> Snapshot(Table table) { return (List<object>)Capture.Invoke(null, new object[] { table }); }
        internal static Dictionary<string, object> Cell(List<object> snapshot, int row, int column)
        {
            foreach (Dictionary<string, object> cell in snapshot)
                if ((int)cell["row"] == row && (int)cell["col"] == column) return cell;
            throw new InvalidOperationException("Expected cell was not captured.");
        }
        internal static int Count(object result, string name) { return (int)result.GetType().GetProperty(name).GetValue(result); }
        internal static string NewPath(List<string> paths)
        {
            var path = Path.Combine(Path.GetTempPath(), "wordtools-numbering-cancel-" + Guid.NewGuid().ToString("N") + ".docx");
            if (File.Exists(path)) throw new IOException("Existing acceptance file preserved.");
            paths.Add(path);
            return path;
        }
        internal static void VerifyReopened(Application word, string path, List<object> expected)
        {
            Document reopened = null;
            try
            {
                reopened = word.Documents.Open(path, ReadOnly: true);
                Assert(SimpleJson.Serialize(expected) == SimpleJson.Serialize(Snapshot(reopened.Tables[1])), "Saved numbering state changed after readonly reopen.");
            }
            finally { Close(ref reopened); }
        }
        internal static void Close(ref Document doc)
        {
            if (doc == null) return;
            doc.Close(false);
            Marshal.ReleaseComObject(doc);
            doc = null;
        }
        internal static void Assert(bool condition, string message) { if (!condition) throw new InvalidOperationException(message); }
    }
}
