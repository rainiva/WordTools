using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;
using Recovery = NumberingRefreshE2E.NumberingCancellationRunner;

namespace NumberingRefreshE2E
{
    internal static class NumberingFailureRecoveryRunner
    {
        internal static int Run(Program.Options options, Dictionary<string, object> payload)
        {
            Application word = null;
            try
            {
                var product = Assembly.LoadFrom(Path.Combine(options.RepoRoot, "WordTools", "bin", "Release", "WordTools.dll"));
                var image = Path.Combine(options.RepoRoot, "automation", "assets", "images", "selected-4", "01.jpg");
                word = new Application { Visible = options.Visible, DisplayAlerts = WdAlertLevel.wdAlertsNone };
                var variants = new List<object>();
                foreach (var screenUpdating in new[] { true, false }) variants.Add(RunVariant(word, product, image, screenUpdating));
                payload["variants"] = variants;
                payload["recovery_scope"] = "Real merged-cell partial failure, single Undo, then retry after the fixture's merged description cell is explicitly split; no automatic repair claim.";
                payload["pass"] = true;
                return 0;
            }
            catch (Exception ex) { payload["pass"] = false; payload["error"] = ex.ToString(); return 1; }
            finally { if (word != null) { word.Quit(false); Marshal.ReleaseComObject(word); } }
        }

        private static object RunVariant(Application word, Assembly product, string image, bool screenUpdating)
        {
            Document doc = null;
            var paths = new List<string>();
            try
            {
                doc = word.Documents.Add();
                var table = doc.Tables.Add(doc.Range(0, 0), 2, 3);
                for (var column = 1; column <= 3; column++)
                {
                    var range = table.Cell(1, column).Range;
                    range.Collapse(WdCollapseDirection.wdCollapseStart);
                    doc.InlineShapes.AddPicture(image, false, true, range).Width = 40;
                }
                table.Cell(2, 2).Merge(table.Cell(2, 3));
                table.Cell(2, 1).Range.Text = "1. alpha";
                table.Cell(2, 2).Range.Text = "beta";
                table.Cell(1, 1).Range.Select();
                word.ScreenUpdating = screenUpdating;
                var baseline = Recovery.Snapshot(table);
                var result = Recovery.Execute(product, word, doc, table, null, new List<string>(), true);
                var partial = Recovery.Snapshot(table);
                var failures = (IList)result.GetType().GetProperty("Failures").GetValue(result);
                Recovery.Assert(Recovery.Count(result, "Attempted") == 2 && Recovery.Count(result, "Succeeded") == 1 && failures.Count == 1, "Merged-cell partial failure accounting changed.");
                Recovery.Assert((string)Recovery.Cell(partial, 2, 2)["text"] == "2. beta" && !(bool)Recovery.Cell(partial, 2, 3)["readable"], "Merged-cell failure changed unrelated effects.");
                Recovery.Assert(word.ScreenUpdating == screenUpdating, "ScreenUpdating was not restored after failure.");
                var partialPath = Recovery.NewPath(paths);
                doc.SaveAs2(partialPath);
                doc.Undo();
                Recovery.Assert(SimpleJson.Serialize(baseline) == SimpleJson.Serialize(Recovery.Snapshot(table)), "Single Undo failed to restore partial numbering failure.");
                var restoredPath = Recovery.NewPath(paths);
                doc.SaveAs2(restoredPath);
                Recovery.Close(ref doc);
                Recovery.VerifyReopened(word, partialPath, partial);
                Recovery.VerifyReopened(word, restoredPath, baseline);

                doc = word.Documents.Open(partialPath);
                table = doc.Tables[1];
                table.Cell(2, 2).Split(1, 2);
                table.Cell(2, 2).Range.Text = "beta";
                table.Cell(2, 3).Range.Text = "gamma";
                table.Cell(1, 1).Range.Select();
                word.ScreenUpdating = screenUpdating;
                var resumed = Recovery.Execute(product, word, doc, table, null, new List<string>(), true);
                Recovery.Assert(Recovery.Count(resumed, "Attempted") == 2 && Recovery.Count(resumed, "Succeeded") == 2 && ((IList)resumed.GetType().GetProperty("Failures").GetValue(resumed)).Count == 0, "Retry after fixing fixture structure failed.");
                var completed = Recovery.Snapshot(table);
                for (var column = 1; column <= 3; column++) Recovery.Assert((int)Recovery.Cell(completed, 2, column)["number"] == column, "Retry numbering was not sequential.");
                Recovery.Assert(word.ScreenUpdating == screenUpdating, "ScreenUpdating was not restored after retry.");
                doc.Save();
                Recovery.Close(ref doc);
                Recovery.VerifyReopened(word, partialPath, completed);
                return new Dictionary<string, object>
                {
                    ["pass"] = true, ["initial_screen_updating"] = screenUpdating,
                    ["screen_updating_restored"] = true, ["failure_attempted"] = Recovery.Count(result, "Attempted"),
                    ["failure_succeeded"] = Recovery.Count(result, "Succeeded"), ["failure_count"] = failures.Count,
                    ["failure_message"] = Convert.ToString(failures[0]), ["baseline"] = baseline, ["failed_state"] = partial,
                    ["single_undo_restored"] = true, ["failed_state_saved_reopened"] = true,
                    ["restored_state_saved_reopened"] = true, ["fixture_merge_split_before_retry"] = true,
                    ["resume_attempted"] = Recovery.Count(resumed, "Attempted"), ["resume_succeeded"] = Recovery.Count(resumed, "Succeeded"),
                    ["completed_state"] = completed, ["completed_state_saved_reopened"] = true,
                };
            }
            finally
            {
                Recovery.Close(ref doc);
                var tempRoot = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
                foreach (var path in paths)
                {
                    var resolved = Path.GetFullPath(path);
                    if (!resolved.StartsWith(tempRoot, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected failure recovery cleanup path.");
                    if (File.Exists(resolved)) File.Delete(resolved);
                }
            }
        }
    }
}
