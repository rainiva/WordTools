using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace TableStructureGateE2E
{
    /// <summary>
    /// Independent real-Word COM gate for the two table-structure capabilities the batch-insert
    /// continuation feature depends on. This program intentionally never references WordTools.dll:
    /// the implementation under test must not be used as evidence for itself.
    ///
    /// TSG-15/TSG-16 are the deliberate exception: what they gate IS the production column-shape
    /// verdict, so they load WordTools/bin/Release/WordTools.dll and invoke the real internal
    /// TableColumnShapeService.TryCaptureTrustedRow through reflection (never a copy of the
    /// algorithm inside this harness), and every report binds the verdict to the loaded assembly's
    /// SHA-256 via product_assembly_sha256.
    /// </summary>
    internal static class Program
    {
        private const string InjectedFailureMessage = "INJECTED_GATE_FAILURE";
        private const string UndoRecordName = "WordTools TableStructureGateE2E";

        /// <summary>
        /// Progress trace to stderr. Enabled with WORDTOOLS_TSG_TRACE=1 so a COM hang can be
        /// localized to the exact probe that stopped responding.
        /// </summary>
        private static void Trace(string message)
        {
            if (!string.Equals(
                Environment.GetEnvironmentVariable("WORDTOOLS_TSG_TRACE"),
                "1",
                StringComparison.Ordinal))
            {
                return;
            }

            Console.Error.WriteLine("[tsg] " + message);
            Console.Error.Flush();
        }

        // 2026-09-16 column boundary: automatic column expansion is gone, so the gate groups are now
        // "strict column validation" (the reject paths) and "owned row normalization" (the single
        // structural exception that remains).
        private static readonly string[] StrictColumnCases = { "TSG-13", "TSG-14" };
        private static readonly string[] OwnedRowCases = { "TSG-10", "TSG-11", "TSG-12", "TSG-17" };
        private static readonly string[] ContinuationCases = { "TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09" };
        private static readonly string[] SingleCellTopologyCases = { "TSG-15", "TSG-16" };

        private static int Main(string[] args)
        {
            var options = ParseArgs(args);
            if (options == null)
            {
                Console.Error.WriteLine(
                    "Usage: TableStructureGateE2E -CaseId TSG-01 -RepoRoot <path> [-Visible false]");
                Console.Error.WriteLine(
                    "   or: TableStructureGateE2E -CaseIds TSG-01;TSG-02 -RepoRoot <path> [-Visible false]");
                return 2;
            }

            var requested = options.ResolveCaseIds();
            if (requested.Length == 1
                && string.Equals(requested[0].Trim(), "TSG-DIAG", StringComparison.OrdinalIgnoreCase))
            {
                return RunDiagnostics(options);
            }

            var exitCode = 0;
            foreach (var caseId in requested)
            {
                var report = RunCase(caseId.Trim(), options);
                WriteReportJson(report);
                WriteReportFile(report, options.RepoRoot);
                if (!string.Equals(GetString(report, "status"), "PASS", StringComparison.Ordinal))
                {
                    exitCode = 1;
                }
            }

            return exitCode;
        }

        // ---- per-case driver -------------------------------------------------

        private static SortedDictionary<string, object> RunCase(string caseId, Options options)
        {
            var report = new SortedDictionary<string, object>(StringComparer.Ordinal)
            {
                ["case_id"] = caseId,
                ["status"] = "FAIL",
                ["before"] = null,
                ["after"] = null,
                ["rollback_verified"] = false,
                ["word_version"] = "unknown",
                ["git_commit"] = ReadGitCommit(options.RepoRoot),
                ["error"] = null,
            };

            if (IsSingleCellTopologyCase(caseId))
            {
                // The pytest expectation layer requires these keys even when the case faults before
                // the production verdict was read; the case overwrites them with real evidence.
                foreach (var pair in NewSingleCellTopologyExtra())
                {
                    report[pair.Key] = pair.Value;
                }
            }

            Application word = null;
            Document document = null;
            var createdDocument = false;

            try
            {
                var assetPath = Path.Combine(options.RepoRoot, "automation", "assets", "test-small.jpg");
                if (!File.Exists(assetPath))
                {
                    report["error"] = "missing image asset: " + assetPath;
                    return report;
                }

                Trace("creating Word application");
                word = CreateWordApplication(options.Visible);
                report["word_version"] = ReadWordVersion(word);
                Trace("word version " + report["word_version"]);

                Trace("adding document");
                document = word.Documents.Add();
                createdDocument = true;
                Trace("document added");

                var context = new GateContext
                {
                    Word = word,
                    Document = document,
                    ImagePath = assetPath,
                    CaseId = caseId,
                    RepoRoot = options.RepoRoot,
                };

                Trace("executing case " + caseId);
                var outcome = ExecuteCase(caseId, context);
                Trace("case finished with status " + outcome.Status);
                report["status"] = outcome.Status;
                report["before"] = outcome.Before == null ? null : outcome.Before.ToEvidence();
                report["after"] = outcome.After == null ? null : outcome.After.ToEvidence();
                report["rollback_verified"] = outcome.RollbackVerified;
                report["error"] = outcome.Error;
                if (outcome.Extra != null)
                {
                    foreach (var pair in outcome.Extra)
                    {
                        report[pair.Key] = pair.Value;
                    }
                }
            }
            catch (FingerprintBlockedException blocked)
            {
                // A cell that throws can never be treated as empty/zero: the case is BLOCKED.
                report["status"] = "BLOCKED";
                report["rollback_verified"] = false;
                report["error"] = blocked.Message;
            }
            catch (Exception ex)
            {
                if (IsWordProcessDeath(ex))
                {
                    // Word died mid-case (0x800706BA / 0x800706BE). No verdict about the capability
                    // can be derived from that, so the case is BLOCKED instead of FAIL.
                    report["status"] = "BLOCKED";
                    report["rollback_verified"] = false;
                    report["error"] = "Word process died during the case (no verdict possible): "
                        + ex.GetType().Name + ": " + ex.Message;
                    Trace("word process died: " + ex);
                    return report;
                }

                report["status"] = "FAIL";
                report["rollback_verified"] = false;
                report["error"] = ex.GetType().Name + ": " + ex.Message;
                Trace("unhandled case failure: " + ex);
            }
            finally
            {
                if (document != null)
                {
                    try
                    {
                        document.Close(false);
                    }
                    catch
                    {
                        // The report is already populated; a stuck document must not mask it.
                    }

                    ReleaseComObject(document);
                }

                if (word != null)
                {
                    try
                    {
                        if (createdDocument)
                        {
                            // Never leave a WINWORD.EXE behind: we only created documents in this
                            // session, so quitting here cannot discard a user's unsaved work.
                            word.Quit(false);
                        }
                    }
                    catch
                    {
                        // Ignore quit failures; the PowerShell entry cleans up owned processes.
                    }

                    ReleaseComObject(word);
                }
            }

            return report;
        }

        /// <summary>
        /// True when the exception means the Word process itself died mid-case (RPC server
        /// unavailable / call failed). No capability verdict can be derived from that.
        /// </summary>
        private static bool IsWordProcessDeath(Exception ex)
        {
            for (var current = ex; current != null; current = current.InnerException)
            {
                if (current is System.Runtime.InteropServices.COMException comException)
                {
                    var code = comException.HResult & 0xFFFF;
                    // 0x06BA RPC_S_SERVER_UNAVAILABLE, 0x06BE RPC_S_CALL_FAILED
                    if (code == 0x06BA || code == 0x06BE)
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private static CaseOutcome ExecuteCase(string caseId, GateContext ctx)
        {            switch (caseId)
            {
                case "TSG-05":
                    return CaseTsg05(ctx);
                case "TSG-06":
                    return CaseTsg06(ctx);
                case "TSG-07":
                    return CaseTsg07(ctx);
                case "TSG-08":
                    return CaseTsg08(ctx);
                case "TSG-09":
                    return CaseTsg09(ctx);
                case "TSG-10":
                    return CaseTsg10(ctx);
                case "TSG-11":
                    return CaseTsg11(ctx);
                case "TSG-12":
                    return CaseTsg12(ctx);
                case "TSG-13":
                    return CaseTsg13(ctx);
                case "TSG-14":
                    return CaseTsg14(ctx);
                case "TSG-15":
                    return CaseTsg15(ctx);
                case "TSG-16":
                    return CaseTsg16(ctx);
                case "TSG-17":
                    return CaseTsg17(ctx);
                default:
                    return CaseOutcome.Failure(
                        null,
                        null,
                        "unknown case_id '" + caseId + "'; expected one of TSG-05..TSG-17");
            }
        }

        // ---- TSG-01 .. TSG-04 : SUPERSEDED historical column-expansion cases --
        //
        // 已被 2026-09-16 严格列校验边界取代，**不参与当前判定**，也不再注册进 ExecuteCase：
        // 它们验证的是「自动加列」这项已经整体删除的能力。
        // 保留代码是为了让历史收据可追溯（Phase 9.1 允许自动化目录保留这类历史字符串，
        // 前提是它们不在当前矩阵注册）；当前列策略由 TSG-10..TSG-14 覆盖。

        /// <summary>
        /// Uniform Nx2 table; append a column inside one custom UndoRecord; assert exactly 3 columns
        /// and that every pre-existing cell keeps its content and its position.
        /// </summary>
        private static CaseOutcome CaseTsg01(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 4, 2, "R");
            var before = TableFingerprint.Capture(table, ctx.Document);

            using (CustomUndoRecord(ctx))
            {
                AddTableColumn(table);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);

            if (after.ColumnCount != 3)
            {
                return CaseOutcome.Failure(before, after,
                    "expected exactly 3 columns after add-column, got " + after.ColumnCount);
            }

            if (after.RowCount != before.RowCount)
            {
                return CaseOutcome.Failure(before, after,
                    "row count changed during add-column: " + before.RowCount + " -> " + after.RowCount);
            }

            // Every pre-existing cell must keep its text and its inline content.
            for (var row = 1; row <= before.RowCount; row++)
            {
                for (var column = 1; column <= before.ColumnCount; column++)
                {
                    if (CellText(before, row, column) != CellText(after, row, column))
                    {
                        return CaseOutcome.Failure(before, after, string.Format(
                            CultureInfo.InvariantCulture,
                            "existing cell text changed at row {0} column {1}: [{2}] -> [{3}]",
                            row,
                            column,
                            CellText(before, row, column),
                            CellText(after, row, column)));
                    }
                }
            }

            // Content/position comparison of the pre-existing columns. The comparison is geometry
            // free: appending a column legitimately re-fits an auto-fit table, so cell widths are not
            // part of "the existing cells kept their content".
            var preexistingDiff = before
                .SliceColumns(1, before.ColumnCount)
                .DiffSlice(after.SliceColumns(1, before.ColumnCount));
            if (preexistingDiff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "pre-existing columns drifted during add-column: " + preexistingDiff);
            }

            // The appended column must exist in every row and must be empty.
            for (var row = 1; row <= after.RowCount; row++)
            {
                if (CountCellsInRow(table, row) != after.ColumnCount)
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "row {0} holds {1} cells instead of the expected {2}",
                        row,
                        CountCellsInRow(table, row),
                        after.ColumnCount));
                }

                var appended = CellText(after, row, after.ColumnCount);
                if (!HasNoVisibleText(appended))
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "the appended column is not empty at row {0}: [{1}]",
                        row,
                        appended));
                }
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>Same as TSG-01 but throws after the controlled write, then one Undo must restore the fingerprint.</summary>
        private static CaseOutcome CaseTsg02(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 4, 2, "R");
            var before = TableFingerprint.Capture(table, ctx.Document);
            var injected = false;

            try
            {
                using (CustomUndoRecord(ctx))
                {
                    AddTableColumn(table);
                    if (TableFingerprint.Capture(table, ctx.Document).ColumnCount != 3)
                    {
                        return CaseOutcome.Failure(before, null,
                            "controlled add-column did not produce 3 columns before the injected failure");
                    }

                    throw new InvalidOperationException(InjectedFailureMessage);
                }
            }
            catch (InvalidOperationException ex) when (ex.Message == InjectedFailureMessage)
            {
                injected = true;
            }

            if (!injected)
            {
                return CaseOutcome.Failure(before, null, "injected failure was not raised; harness is broken");
            }

            return VerifySingleUndo(ctx, table, before, "the injected add-column failure");
        }

        /// <summary>
        /// First row is one horizontally merged title cell; add a column and prove the merged title
        /// cell survives with its content and that no pre-existing text is lost, duplicated or
        /// reordered.
        ///
        /// Columns[i] cannot be used on this table at all: Word refuses single-column access with
        /// 0x800A1768 ("mixed cell widths") as soon as a row is horizontally merged, which is why
        /// the column is appended through Columns.Add() with no BeforeColumn. Word then inserts the
        /// new grid column inside the pre-existing columns, so the safety property is the preserved
        /// per-row text order, not a fixed column index.
        /// </summary>
        private static CaseOutcome CaseTsg03(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 4, 2, "R");
            var titleCell = table.Cell(1, 1);
            titleCell.Range.Text = "MERGED TITLE";
            titleCell.Merge(table.Cell(1, 2));

            var titleTextBefore = TableFingerprint.NormalizeText(titleCell.Range.Text);

            // Sanity: the setup must really have produced a single horizontally merged title cell.
            if (CountCellsInRow(table, 1) != 1)
            {
                return CaseOutcome.Failure(null, null, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-03 setup invalid: row 1 holds {0} cells instead of the expected single merged title cell",
                    CountCellsInRow(table, 1)));
            }

            var rowTextsBefore = CaptureRowTextSequences(table);
            var rowCellsBefore = CaptureRowCellCounts(table);
            var before = TableFingerprint.Capture(table, ctx.Document);

            using (CustomUndoRecord(ctx))
            {
                AddTableColumn(table);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);

            if (after.ColumnCount != before.ColumnCount + 1)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "expected {0} columns after merged-title add-column, got {1}",
                    before.ColumnCount + 1,
                    after.ColumnCount));
            }

            if (after.RowCount != before.RowCount)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "row count changed during merged-title add-column: {0} -> {1}",
                    before.RowCount,
                    after.RowCount));
            }

            var rowTextsAfter = CaptureRowTextSequences(table);
            var rowCellsAfter = CaptureRowCellCounts(table);

            for (var row = 1; row <= before.RowCount; row++)
            {
                if (!string.Equals(rowTextsBefore[row - 1], rowTextsAfter[row - 1], StringComparison.Ordinal))
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "pre-existing text lost, reordered or duplicated in row {0}: [{1}] -> [{2}]",
                        row,
                        rowTextsBefore[row - 1],
                        rowTextsAfter[row - 1]));
                }

                if (rowCellsAfter[row - 1] != rowCellsBefore[row - 1] + 1)
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "row {0} holds {1} cells after the add instead of {2}: exactly one appended cell was expected",
                        row,
                        rowCellsAfter[row - 1],
                        rowCellsBefore[row - 1] + 1));
                }
            }

            // The title row must still collapse one grid column into one merged cell. A destroyed
            // merge would leave the title row with as many cells as the table has columns.
            if (rowCellsAfter[0] != after.ColumnCount - 1)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "merged title row integrity lost: row 1 holds {0} cells while the table has {1} columns "
                    + "(a single merged title cell over one grid column would leave {2})",
                    rowCellsAfter[0],
                    after.ColumnCount,
                    after.ColumnCount - 1));
            }

            // Re-read the title cell from the table: Word invalidates the Cell object captured before
            // the column was added (its Range then reports an unrelated cell), so the stale handle
            // would compare against the wrong cell.
            var titleTextAfter = TableFingerprint.NormalizeText(table.Cell(1, 1).Range.Text);
            if (!string.Equals(titleTextBefore, titleTextAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "title cell text changed: [{0}] -> [{1}]",
                    titleTextBefore,
                    titleTextAfter));
            }

            if (!titleTextAfter.Contains("MERGED TITLE"))
            {
                return CaseOutcome.Failure(before, after,
                    "title cell lost its content: [" + titleTextAfter + "]");
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>A table containing a vertical merge must be rejected without any write.</summary>
        private static CaseOutcome CaseTsg04(GateContext ctx)
        {
            var table = BuildVerticalMergeTable(ctx);
            var before = TableFingerprint.Capture(table, ctx.Document);

            if (!HasVerticalMerge(table))
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-04 setup invalid: no vertical merge detected in the constructed table");
            }

            var decision = EvaluateColumnAddition(table);

            // No write may happen at all: the document must be identical to the pre-state.
            var after = TableFingerprint.Capture(table, ctx.Document);
            var diff = before.Diff(after);

            if (diff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "merge guard performed a write; fingerprint changed: " + diff);
            }

            if (decision.Rejected)
            {
                // Rejected without writing: this is the expected TSG-04 outcome.
                return CaseOutcome.Success(before, after, false);
            }

            return CaseOutcome.Failure(before, after,
                "expected the merge guard to reject the column addition without writing, but it allowed it: "
                + decision.Reason);
        }

        // ---- TSG-10 .. TSG-14 : strict column validation + owned new-row shape ----
        //
        // These cases carry the 2026-09-16 column boundary. The program never adds or deletes columns,
        // so the only structural exception left is "restore the column shape of a row this very call
        // inserted". The algorithm under test is minimal on purpose:
        //
        //   1. the trusted template row is captured BEFORE any write (per-cell widths, never
        //      table.Columns[i].Width, which throws 0x800A1768 on any table with mixed cell widths);
        //   2. rows are inserted, and only the rows inside the range this call just created are
        //      considered;
        //   3. a new row that already spans N columns is only verified;
        //   4. a new row holding exactly one blank, unprotected cell is split to N columns and its
        //      per-cell widths are re-applied from the template;
        //   5. any other shape fails, and the caller rolls the whole operation back.
        //
        // Every step is backed by a measurement from `-CaseId TSG-DIAG` section J on this machine:
        // J3 appending right after a horizontally merged row inherits its single merged cell;
        // J5 Cell.Split(1,N) restores N cells and leaves the template and neighbour widths untouched;
        // J6 re-applying the template widths lands within 0 pt.
        //
        // Width tolerance contract: 0.5 pt per cell, 1.0 pt for the row total.

        private const float PerCellWidthTolerancePoints = 0.5f;
        private const float RowWidthTolerancePoints = 1.0f;

        /// <summary>
        /// Merged title above an untouched template row: the inserted row already spans N columns,
        /// the title stays merged, and every pre-existing row keeps its text, cell count and widths.
        /// </summary>
        private static CaseOutcome CaseTsg10(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 4, 4, "R");
            table.Cell(1, 1).Range.Text = "MERGED TITLE";
            table.Cell(1, 1).Merge(table.Cell(1, 4));

            const int templateRowIndex = 2;
            const int expectedColumns = 4;
            const int insertBeforeRow = 2;

            var before = TableFingerprint.Capture(table, ctx.Document);
            var beforeCellCounts = CaptureRowCellCounts(table);
            var templateWidths = ReadRowCellWidthValues(table, templateRowIndex);

            var owned = InsertOwnedRowsWithShape(
                ctx, table, insertBeforeRow, count: 1, expectedColumns, templateRowIndex, templateWidths);
            if (!owned.Success)
            {
                return CaseOutcome.Failure(before, null, "TSG-10: " + owned.Error);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);

            if (after.RowCount != before.RowCount + 1)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-10: expected exactly one new row, rows went {0} -> {1}",
                    before.RowCount, after.RowCount));
            }

            // The title row must still collapse N grid columns into one merged cell.
            if (CountCellsInRow(table, 1) != 1)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-10: merged title row lost its merge, it now holds {0} cells",
                    CountCellsInRow(table, 1)));
            }

            // The new row must span N columns and be blank.
            var newRowIndex = owned.RowIndices[0];
            if (CountCellsInRow(table, newRowIndex) != expectedColumns)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-10: new row {0} holds {1} cells instead of {2}",
                    newRowIndex, CountCellsInRow(table, newRowIndex), expectedColumns));
            }

            if (!RowHasNoVisibleText(after, newRowIndex))
            {
                return CaseOutcome.Failure(before, after,
                    "TSG-10: new row is not blank: [" + RowText(after, newRowIndex) + "]");
            }

            // Every pre-existing row below the insertion point shifts down by one and must be intact.
            var preserved = VerifyRowsShiftedDown(table, before, after, beforeCellCounts, insertBeforeRow, 1);
            if (preserved != null)
            {
                return CaseOutcome.Failure(before, after, "TSG-10: " + preserved);
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>
        /// Non-equal width template row followed by a horizontally merged row. Appending lands
        /// directly after the merged row, so the new row inherits a single merged cell and the
        /// recovery path must split it and restore the template's per-cell widths.
        /// </summary>
        private static CaseOutcome CaseTsg11(GateContext ctx)
        {
            const int expectedColumns = 4;
            var table = BuildUniformTable(ctx, 3, expectedColumns, "W");

            // Non-equal widths must be pinned while the table is still uniform: single-column access
            // throws 0x800A1768 as soon as any row is merged.
            var widths = new[] { 150f, 110f, 80f, 60f };
            for (var column = 1; column <= expectedColumns; column++)
            {
                table.Columns[column].Width = widths[column - 1];
            }

            // Row 3 becomes the horizontally merged row; row 1 stays the trusted template.
            table.Cell(3, 1).Range.Text = "MERGED TAIL";
            table.Cell(3, 1).Merge(table.Cell(3, expectedColumns));

            const int templateRowIndex = 1;
            var before = TableFingerprint.Capture(table, ctx.Document);
            var templateWidths = ReadRowCellWidthValues(table, templateRowIndex);

            if (templateWidths.Count != expectedColumns)
            {
                return CaseOutcome.Failure(before, null, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-11 setup invalid: template row exposes {0} readable cell widths instead of {1}",
                    templateWidths.Count, expectedColumns));
            }

            var owned = InsertOwnedRowsWithShape(
                ctx, table, beforeRowIndex: table.Rows.Count + 1, count: 1, expectedColumns, templateRowIndex, templateWidths);
            if (!owned.Success)
            {
                return CaseOutcome.Failure(before, null, "TSG-11: " + owned.Error);
            }

            if (owned.Disposition != OwnedRowDisposition.NormalizedOwnedRow)
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-11: an append directly after a merged row must inherit one cell and need "
                    + "normalization, but the disposition was " + owned.Disposition);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);
            var newRowIndex = owned.RowIndices[0];

            if (CountCellsInRow(table, newRowIndex) != expectedColumns)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-11: normalized row {0} holds {1} cells instead of {2}",
                    newRowIndex, CountCellsInRow(table, newRowIndex), expectedColumns));
            }

            if (!RowHasNoVisibleText(after, newRowIndex))
            {
                return CaseOutcome.Failure(before, after,
                    "TSG-11: normalized row is not blank: [" + RowText(after, newRowIndex) + "]");
            }

            var widthViolation = WidthToleranceViolation(
                templateWidths, ReadRowCellWidthValues(table, newRowIndex));
            if (widthViolation != null)
            {
                return CaseOutcome.Failure(before, after, "TSG-11: " + widthViolation);
            }

            // The template row and the merged tail must be untouched, in widths and in cell count.
            var restoredTemplate = ReadRowCellWidthValues(table, templateRowIndex);
            widthViolation = WidthToleranceViolation(templateWidths, restoredTemplate);
            if (widthViolation != null)
            {
                return CaseOutcome.Failure(before, after,
                    "TSG-11: the template row was disturbed by the recovery: " + widthViolation);
            }

            if (CountCellsInRow(table, 3) != 1)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-11: the merged tail row now holds {0} cells instead of 1",
                    CountCellsInRow(table, 3)));
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>
        /// The recovery path fails mid-way: the operation-level UndoRecord must restore rows, content
        /// and widths to the exact pre-execution state.
        /// </summary>
        private static CaseOutcome CaseTsg12(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 3, 4, "F");

            // Pin the width policy explicitly BEFORE merging (single-column access is illegal once a
            // row is merged).
            //
            // Measured with -CaseId TSG-DIAG section J7: PreferredWidth is lazily resolved. When it was
            // never set explicitly, the pre-capture reads 0 and the first structural write resolves it
            // to the auto sentinel 9999999, which a later Undo does not revert. That is a measurement
            // artifact of an unset property, not lost user data, so the case pins the policy the same
            // way TSG-08 does and then requires the rollback to restore it exactly.
            table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed);
            var pinnedWidths = new[] { 150f, 110f, 80f, 60f };
            for (var column = 1; column <= 4; column++)
            {
                table.Columns[column].Width = pinnedWidths[column - 1];
            }

            table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
            table.PreferredWidth = 400f;

            table.Cell(3, 1).Range.Text = "MERGED TAIL";
            table.Cell(3, 1).Merge(table.Cell(3, 4));

            const int expectedColumns = 4;
            const int templateRowIndex = 1;
            var before = TableFingerprint.Capture(table, ctx.Document);
            var templateWidths = ReadRowCellWidthValues(table, templateRowIndex);
            var injected = false;

            try
            {
                using (CustomUndoRecord(ctx))
                {
                    var owned = InsertOwnedRowsWithShape(
                        ctx, table, beforeRowIndex: table.Rows.Count + 1, count: 1, expectedColumns, templateRowIndex, templateWidths);
                    if (!owned.Success)
                    {
                        return CaseOutcome.Failure(before, null,
                            "TSG-12: the controlled recovery did not succeed before the injected failure: " + owned.Error);
                    }

                    var mutated = TableFingerprint.Capture(table, ctx.Document);
                    if (mutated.RowCount != before.RowCount + 1)
                    {
                        return CaseOutcome.Failure(before, null,
                            "TSG-12: the controlled insert did not grow the table before the injected failure");
                    }

                    throw new InvalidOperationException(InjectedFailureMessage);
                }
            }
            catch (InvalidOperationException ex) when (ex.Message == InjectedFailureMessage)
            {
                injected = true;
            }

            if (!injected)
            {
                return CaseOutcome.Failure(before, null, "TSG-12: injected failure was not raised; harness is broken");
            }

            return VerifySingleUndo(ctx, table, before, "the injected owned-row recovery failure");
        }

        /// <summary>
        /// Three rows inserted at one position in the middle of the table: the row count must grow
        /// by exactly 3, the ownership range must be three unique, strictly increasing, contiguous
        /// indices derived from the pre-insert row count (never the transient Index read inside the
        /// insert loop), every owned row must be re-checked cell by cell, and every pre-existing row
        /// must shift down by exactly 3 with its text and cell count unchanged.
        /// </summary>
        private static CaseOutcome CaseTsg17(GateContext ctx)
        {
            const int expectedColumns = 4;
            const int templateRowIndex = 1;
            const int insertBeforeRow = 3;
            const int insertCount = 3;

            var table = BuildUniformTable(ctx, 5, expectedColumns, "M");

            var before = TableFingerprint.Capture(table, ctx.Document);
            var beforeCellCounts = CaptureRowCellCounts(table);
            var templateWidths = ReadRowCellWidthValues(table, templateRowIndex);

            var owned = InsertOwnedRowsWithShape(
                ctx, table, insertBeforeRow, insertCount, expectedColumns, templateRowIndex, templateWidths);
            if (!owned.Success)
            {
                return CaseOutcome.Failure(before, null, "TSG-17: " + owned.Error);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);

            if (after.RowCount != before.RowCount + insertCount)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-17: expected exactly {0} new rows, rows went {1} -> {2}",
                    insertCount, before.RowCount, after.RowCount));
            }

            // Ownership: exactly three unique, strictly increasing, contiguous indices starting at
            // the insertion point. Equality with the expected sequence proves all three properties
            // at once; anything else means a pre-existing row could be reached by the recovery.
            if (owned.RowIndices.Count != insertCount)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-17: the ownership range holds {0} indices instead of {1}",
                    owned.RowIndices.Count, insertCount));
            }

            for (var index = 0; index < insertCount; index++)
            {
                var expected = insertBeforeRow + index;
                if (owned.RowIndices[index] != expected)
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "TSG-17: owned index #{0} is {1} instead of {2}; the range must be unique, "
                        + "strictly increasing and contiguous",
                        index + 1, owned.RowIndices[index], expected));
                }
            }

            // Every owned row was re-checked: it must span N columns and be blank.
            foreach (var rowIndex in owned.RowIndices)
            {
                if (CountCellsInRow(table, rowIndex) != expectedColumns)
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "TSG-17: owned row {0} holds {1} cells instead of {2}",
                        rowIndex, CountCellsInRow(table, rowIndex), expectedColumns));
                }

                if (!RowHasNoVisibleText(after, rowIndex))
                {
                    return CaseOutcome.Failure(before, after,
                        "TSG-17: owned row " + rowIndex + " is not blank: [" + RowText(after, rowIndex) + "]");
                }
            }

            // Rows above the insertion point keep their position and content.
            for (var row = 1; row < insertBeforeRow; row++)
            {
                if (!string.Equals(RowText(before, row), RowText(after, row), StringComparison.Ordinal))
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "TSG-17: row {0} above the insertion point changed: [{1}] -> [{2}]",
                        row, RowText(before, row), RowText(after, row)));
                }

                if (beforeCellCounts[row - 1] != CountCellsInRow(table, row))
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "TSG-17: row {0} above the insertion point changed cell count: {1} -> {2}",
                        row, beforeCellCounts[row - 1], CountCellsInRow(table, row)));
                }
            }

            // Every pre-existing row at or below the insertion point shifts down by exactly 3.
            var preserved = VerifyRowsShiftedDown(table, before, after, beforeCellCounts, insertBeforeRow, insertCount);
            if (preserved != null)
            {
                return CaseOutcome.Failure(before, after, "TSG-17: " + preserved);
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>
        /// Only merged rows and no trusted template: the guard must reject before any write and the
        /// document fingerprint must be untouched.
        /// </summary>
        private static CaseOutcome CaseTsg13(GateContext ctx)
        {
            const int expectedColumns = 4;
            var table = BuildUniformTable(ctx, 2, expectedColumns, "G");
            table.Cell(1, 1).Range.Text = "MERGED ONLY";
            table.Cell(1, 1).Merge(table.Cell(1, expectedColumns));
            table.Cell(2, 1).Range.Text = "SECOND MERGED";
            table.Cell(2, 1).Merge(table.Cell(2, expectedColumns));

            var before = TableFingerprint.Capture(table, ctx.Document);

            var template = TryCaptureTrustedRow(table, rowIndex: 1, expectedColumns);
            if (template.Ok)
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-13: a single merged cell row was accepted as a trusted template");
            }

            var after = TableFingerprint.Capture(table, ctx.Document);
            var diff = before.Diff(after);
            if (diff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "TSG-13: the guard performed a write; fingerprint changed: " + diff);
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>
        /// A vertical merge makes ownership and blankness unprovable, so the shape must be rejected
        /// without any write.
        /// </summary>
        private static CaseOutcome CaseTsg14(GateContext ctx)
        {
            const int expectedColumns = 2;
            var table = BuildVerticalMergeTable(ctx);
            var before = TableFingerprint.Capture(table, ctx.Document);

            if (!HasVerticalMerge(table))
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-14 setup invalid: no vertical merge detected in the constructed table");
            }

            // The vertically merged row is not a trusted template: its first cell reports a different
            // (row, column) than the one requested, which is exactly the merge signal.
            var template = TryCaptureTrustedRow(table, rowIndex: 2, expectedColumns);
            if (template.Ok)
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-14: a vertically merged row was accepted as a trusted template");
            }

            var after = TableFingerprint.Capture(table, ctx.Document);
            var diff = before.Diff(after);
            if (diff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "TSG-14: the guard performed a write; fingerprint changed: " + diff);
            }

            return CaseOutcome.Success(before, after, false);
        }

        // ---- TSG-15 .. TSG-16 : single-cell topology vs the production verdict ----
        //
        // A horizontally merged row covering every grid column and a genuine single-column row are
        // topologically identical at the row level: both report Row.Cells.Count == 1 and their only
        // cell reports matching (row, column) coordinates. The batch caller's only write gate is
        // TableColumnShapeService.TryCaptureTrustedRow (WordBatchInsertPlanPreparationSource aborts
        // before any write when it returns false), so these cases must judge the REAL production
        // algorithm — they load WordTools/bin/Release/WordTools.dll and invoke the internal method
        // through reflection, never a copy inside this harness. A case FAILs when the assembly
        // cannot be loaded or its SHA-256 cannot be reported.
        //
        // Report field semantics (all required by the pytest expectation layer):
        //   column_shape_status / column_shape_reason
        //     snapshot.Status / snapshot.ReasonCode of the production verdict;
        //   write_started
        //     true when the production verdict let the caller continue (TryCaptureTrustedRow
        //     returned true), i.e. the batch would have proceeded towards writing on this row;
        //   document_unchanged
        //     the table fingerprint is identical before/after the (read-only) capture;
        //   product_assembly_sha256
        //     SHA-256 of the exact WordTools.dll bits that produced the verdict;
        //   pass
        //     true only when every assertion of the case held.

        private const string ProductAssemblyRelativePath = "WordTools\\bin\\Release\\WordTools.dll";
        private const string ProductShapeServiceTypeName = "WordTools.Services.Tables.TableColumnShapeService";
        private const string ProductShapeMethodName = "TryCaptureTrustedRow";

        private static bool IsSingleCellTopologyCase(string caseId)
        {
            return Array.IndexOf(SingleCellTopologyCases, caseId) >= 0;
        }

        /// <summary>
        /// Merged header row + request 1 column must be rejected. A 4-column table whose first row
        /// is one horizontally merged title cell (row 2 keeps 4 normal cells); the target row is
        /// the merged row 1. The production column-shape read must answer Undetermined with reason
        /// MERGED or SINGLE_CELL_TOPOLOGY_AMBIGUOUS, and the verdict must not let a write start.
        /// </summary>
        private static CaseOutcome CaseTsg15(GateContext ctx)
        {
            var extra = NewSingleCellTopologyExtra();
            var table = BuildUniformTable(ctx, 4, 4, "R");
            table.Cell(1, 1).Range.Text = "MERGED TITLE";
            table.Cell(1, 1).Merge(table.Cell(1, 4));

            // The control sample is only valid when row 1 really collapsed to a single merged cell
            // while row 2 kept the 4 normal cells; anything else means Word could not construct
            // the distinguishable sample this case depends on.
            if (CountCellsInRow(table, 1) != 1 || CountCellsInRow(table, 2) != 4)
            {
                return SingleCellTopologyFailure(extra, null, null, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-15 setup invalid: expected row 1 to hold 1 merged cell and row 2 to hold 4 normal cells, got {0} and {1}",
                    CountCellsInRow(table, 1),
                    CountCellsInRow(table, 2)));
            }

            var before = TableFingerprint.Capture(table, ctx.Document);
            var verdict = CaptureProductColumnShape(ctx.RepoRoot, table, rowIndex: 1, requestedColumns: 1);
            var after = TableFingerprint.Capture(table, ctx.Document);
            FillSingleCellTopologyExtra(extra, verdict, before, after);

            if (verdict.Error != null)
            {
                return SingleCellTopologyFailure(extra, before, after, "TSG-15: " + verdict.Error);
            }

            var diff = before.Diff(after);
            if (diff != null)
            {
                return SingleCellTopologyFailure(extra, before, after,
                    "TSG-15: the read-only column-shape capture changed the document; fingerprint changed: " + diff);
            }

            if (!string.Equals(verdict.Status, "Undetermined", StringComparison.Ordinal))
            {
                return SingleCellTopologyFailure(extra, before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-15: a merged single-cell title row must be rejected as Undetermined, but the production verdict was {0} "
                    + "(trusted={1}, reason=[{2}]): the batch would start writing on a row whose column count is unprovable",
                    verdict.Status,
                    verdict.Trusted,
                    verdict.Reason));
            }

            if (!string.Equals(verdict.Reason, "MERGED", StringComparison.Ordinal)
                && !string.Equals(verdict.Reason, "SINGLE_CELL_TOPOLOGY_AMBIGUOUS", StringComparison.Ordinal))
            {
                return SingleCellTopologyFailure(extra, before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-15: the rejection reason must be MERGED or SINGLE_CELL_TOPOLOGY_AMBIGUOUS, got [{0}]",
                    verdict.Reason));
            }

            if (verdict.Trusted)
            {
                return SingleCellTopologyFailure(extra, before, after,
                    "TSG-15: the production verdict let the write start (TryCaptureTrustedRow returned true) on a merged title row");
            }

            return SingleCellTopologySuccess(extra, before, after);
        }

        /// <summary>
        /// Genuine single-column table + request 1 column must be accepted: the production verdict
        /// is ExactMatch, the actual column count and the cell width are readable, and the
        /// read-only capture leaves the document fingerprint untouched.
        /// </summary>
        private static CaseOutcome CaseTsg16(GateContext ctx)
        {
            var extra = NewSingleCellTopologyExtra();
            var table = BuildUniformTable(ctx, 3, 1, "S");

            // The control sample is only valid when this is a real single-column table: the grid
            // column count is readable (it throws on mixed-width merged tables) and equals 1, and
            // every row holds exactly one normal cell.
            int columnCount;
            try
            {
                columnCount = table.Columns.Count;
            }
            catch (Exception ex)
            {
                return SingleCellTopologyFailure(extra, null, null,
                    "TSG-16 setup invalid: the single-column table's column count is unreadable: " + Describe(ex));
            }

            if (columnCount != 1
                || CountCellsInRow(table, 1) != 1
                || CountCellsInRow(table, 2) != 1
                || CountCellsInRow(table, 3) != 1)
            {
                return SingleCellTopologyFailure(extra, null, null, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-16 setup invalid: expected a 1-column table whose 3 rows each hold 1 cell, got columns={0} cells=[{1},{2},{3}]",
                    columnCount,
                    CountCellsInRow(table, 1),
                    CountCellsInRow(table, 2),
                    CountCellsInRow(table, 3)));
            }

            var before = TableFingerprint.Capture(table, ctx.Document);
            var verdict = CaptureProductColumnShape(ctx.RepoRoot, table, rowIndex: 1, requestedColumns: 1);
            var after = TableFingerprint.Capture(table, ctx.Document);
            FillSingleCellTopologyExtra(extra, verdict, before, after);

            if (verdict.Error != null)
            {
                return SingleCellTopologyFailure(extra, before, after, "TSG-16: " + verdict.Error);
            }

            var diff = before.Diff(after);
            if (diff != null)
            {
                return SingleCellTopologyFailure(extra, before, after,
                    "TSG-16: the read-only column-shape capture changed the document; fingerprint changed: " + diff);
            }

            if (!verdict.Trusted || !string.Equals(verdict.Status, "ExactMatch", StringComparison.Ordinal))
            {
                return SingleCellTopologyFailure(extra, before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-16: a genuine single-column row with 1 column requested must be accepted as ExactMatch, "
                    + "but the production verdict was {0} (trusted={1}, reason=[{2}])",
                    verdict.Status,
                    verdict.Trusted,
                    verdict.Reason));
            }

            if (verdict.ActualColumnCount != 1)
            {
                return SingleCellTopologyFailure(extra, before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-16: the trusted row must report exactly 1 column, got {0}",
                    verdict.ActualColumnCount));
            }

            if (verdict.CellWidthCount != 1)
            {
                return SingleCellTopologyFailure(extra, before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "TSG-16: the trusted row's cell width must be readable (1 width), got {0}",
                    verdict.CellWidthCount));
            }

            return SingleCellTopologySuccess(extra, before, after);
        }

        // ---- production assembly binding (reflection, never a copied algorithm) ---------------

        private sealed class ProductColumnShapeVerdict
        {
            public bool Loaded { get; set; }
            public bool Trusted { get; set; }
            public string AssemblySha256 { get; set; }
            public string Status { get; set; }
            public int? ActualColumnCount { get; set; }
            public int CellWidthCount { get; set; }
            public string Reason { get; set; }
            public string Error { get; set; }
        }

        /// <summary>
        /// Invokes the real production WordTools.Services.Tables.TableColumnShapeService's
        /// TryCaptureTrustedRow (internal static) through reflection. There is deliberately no
        /// fallback to a harness-side copy of the algorithm: any missing assembly, unreadable
        /// SHA-256, load failure or missing member is returned as <see cref="ProductColumnShapeVerdict.Error"/>
        /// and the case FAILs.
        /// </summary>
        private static ProductColumnShapeVerdict CaptureProductColumnShape(
            string repoRoot,
            Table table,
            int rowIndex,
            int requestedColumns)
        {
            var verdict = new ProductColumnShapeVerdict();
            var assemblyPath = Path.Combine(repoRoot, ProductAssemblyRelativePath);

            if (!File.Exists(assemblyPath))
            {
                verdict.Error = "product assembly missing: " + assemblyPath;
                return verdict;
            }

            try
            {
                verdict.AssemblySha256 = ComputeSha256Hex(assemblyPath);
            }
            catch (Exception ex)
            {
                verdict.Error = "product assembly SHA-256 unreadable for " + assemblyPath + ": " + Describe(ex);
                return verdict;
            }

            Assembly assembly;
            try
            {
                assembly = Assembly.LoadFrom(assemblyPath);
            }
            catch (Exception ex)
            {
                verdict.Error = "product assembly failed to load from " + assemblyPath + ": " + Describe(ex);
                return verdict;
            }

            var serviceType = assembly.GetType(ProductShapeServiceTypeName, throwOnError: false);
            if (serviceType == null)
            {
                verdict.Error = "type " + ProductShapeServiceTypeName + " not found in " + assemblyPath;
                return verdict;
            }

            var method = serviceType.GetMethod(
                ProductShapeMethodName,
                BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic);
            if (method == null)
            {
                verdict.Error = "method " + ProductShapeMethodName + " not found on " + ProductShapeServiceTypeName;
                return verdict;
            }

            // Signature: bool TryCaptureTrustedRow(Table, int rowIndex, int requestedColumns,
            // out TableColumnShapeSnapshot, out string). The harness never references WordTools.dll,
            // so the Table argument crosses as the live COM RCW and the out values are read back
            // from the argument array.
            object[] arguments = { table, rowIndex, requestedColumns, null, null };
            object invoked;
            try
            {
                invoked = method.Invoke(null, arguments);
            }
            catch (Exception ex)
            {
                verdict.Error = "invoking the production " + ProductShapeMethodName + " failed: " + Describe(ex);
                return verdict;
            }

            verdict.Loaded = true;
            verdict.Trusted = invoked is bool trusted && trusted;

            var snapshot = arguments[3];
            if (snapshot == null)
            {
                verdict.Error = "the production call returned no column-shape snapshot; error out-parameter: "
                    + (arguments[4] as string ?? "<null>");
                return verdict;
            }

            verdict.Status = Convert.ToString(ReadSnapshotMember(snapshot, "Status"), CultureInfo.InvariantCulture);
            verdict.Reason = ReadSnapshotMember(snapshot, "ReasonCode") as string;
            verdict.ActualColumnCount = ReadSnapshotMember(snapshot, "ActualColumnCount") as int?;
            var widths = ReadSnapshotMember(snapshot, "CellWidths") as System.Collections.ICollection;
            verdict.CellWidthCount = widths == null ? 0 : widths.Count;
            return verdict;
        }

        /// <summary>Reads an internal property of the production snapshot type through reflection.</summary>
        private static object ReadSnapshotMember(object snapshot, string propertyName)
        {
            var property = snapshot.GetType().GetProperty(
                propertyName,
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic);
            return property == null ? null : property.GetValue(snapshot, null);
        }

        private static string ComputeSha256Hex(string path)
        {
            using (var sha256 = System.Security.Cryptography.SHA256.Create())
            using (var stream = File.OpenRead(path))
            {
                var hash = sha256.ComputeHash(stream);
                var builder = new StringBuilder(hash.Length * 2);
                foreach (var value in hash)
                {
                    builder.Append(value.ToString("x2", CultureInfo.InvariantCulture));
                }

                return builder.ToString();
            }
        }

        private static SortedDictionary<string, object> NewSingleCellTopologyExtra()
        {
            return new SortedDictionary<string, object>(StringComparer.Ordinal)
            {
                ["pass"] = false,
                ["document_unchanged"] = false,
                ["write_started"] = false,
                ["column_shape_status"] = null,
                ["column_shape_reason"] = null,
                ["product_assembly_sha256"] = null,
            };
        }

        private static void FillSingleCellTopologyExtra(
            SortedDictionary<string, object> extra,
            ProductColumnShapeVerdict verdict,
            TableFingerprint before,
            TableFingerprint after)
        {
            extra["product_assembly_sha256"] = verdict.AssemblySha256;
            extra["column_shape_status"] = verdict.Status;
            extra["column_shape_reason"] = verdict.Reason;
            extra["write_started"] = verdict.Loaded && verdict.Trusted;
            extra["document_unchanged"] = before != null && after != null && before.Diff(after) == null;
        }

        private static CaseOutcome SingleCellTopologySuccess(
            SortedDictionary<string, object> extra,
            TableFingerprint before,
            TableFingerprint after)
        {
            extra["pass"] = true;
            var outcome = CaseOutcome.Success(before, after, rollbackVerified: false);
            outcome.Extra = extra;
            return outcome;
        }

        private static CaseOutcome SingleCellTopologyFailure(
            SortedDictionary<string, object> extra,
            TableFingerprint before,
            TableFingerprint after,
            string error)
        {
            extra["pass"] = false;
            var outcome = CaseOutcome.Failure(before, after, error);
            outcome.Extra = extra;
            return outcome;
        }

        // ---- owned new-row helpers -------------------------------------------

        private enum OwnedRowDisposition
        {
            InheritedMatch,
            NormalizedOwnedRow,
        }

        private sealed class OwnedRowShapeOutcome
        {
            public bool Success { get; set; }
            public OwnedRowDisposition Disposition { get; set; }
            public List<int> RowIndices { get; } = new List<int>();
            public string Error { get; set; }
        }

        private sealed class TrustedRowCheck
        {
            public bool Ok { get; set; }
            public string Reason { get; set; }
        }

        /// <summary>
        /// Reads one row and decides whether it is a trusted, unmerged normal row of exactly
        /// <paramref name="expectedColumns"/> cells with readable per-cell widths.
        ///
        /// A merged row is never trusted: this reads the physical cell count and each cell's
        /// reported (row, column), never table.Columns.Count (which throws 0x800A1768 on mixed
        /// widths) and never a "looks close enough" row somewhere else in the table.
        /// </summary>
        private static TrustedRowCheck TryCaptureTrustedRow(Table table, int rowIndex, int expectedColumns)
        {
            try
            {
                if (rowIndex < 1 || rowIndex > table.Rows.Count)
                {
                    return new TrustedRowCheck { Ok = false, Reason = "row " + rowIndex + " is outside the table" };
                }

                var row = table.Rows[rowIndex];
                var cells = new List<Cell>();
                foreach (var item in row.Cells)
                {
                    cells.Add((Cell)item);
                }

                if (cells.Count != expectedColumns)
                {
                    return new TrustedRowCheck
                    {
                        Ok = false,
                        Reason = string.Format(
                            CultureInfo.InvariantCulture,
                            "row {0} holds {1} cells instead of {2} (merged or mixed shape)",
                            rowIndex, cells.Count, expectedColumns),
                    };
                }

                for (var index = 0; index < cells.Count; index++)
                {
                    var cell = cells[index];
                    if (cell.RowIndex != rowIndex || cell.ColumnIndex != index + 1)
                    {
                        return new TrustedRowCheck
                        {
                            Ok = false,
                            Reason = string.Format(
                                CultureInfo.InvariantCulture,
                                "row {0} cell {1} reports ({2},{3}); a merge or span makes ownership unprovable",
                                rowIndex, index + 1, cell.RowIndex, cell.ColumnIndex),
                        };
                    }

                    _ = cell.Width;
                }

                return new TrustedRowCheck { Ok = true, Reason = null };
            }
            catch (Exception ex)
            {
                return new TrustedRowCheck { Ok = false, Reason = "row " + rowIndex + " is unreadable: " + Describe(ex) };
            }
        }

        /// <summary>
        /// Inserts <paramref name="count"/> rows and verifies or restores ONLY the rows this call
        /// created. The ownership range is derived from the pre-insert row count and is only
        /// produced AFTER the post-insert row count proves the delta; the transient Index read
        /// inside the insert loop is never the ownership source, and nothing is written into a new
        /// row before it has proven itself blank and unprotected.
        /// </summary>
        private static OwnedRowShapeOutcome InsertOwnedRowsWithShape(
            GateContext ctx,
            Table table,
            int beforeRowIndex,
            int count,
            int expectedColumns,
            int templateRowIndex,
            List<float> templateWidths)
        {
            var outcome = new OwnedRowShapeOutcome { Success = false };

            if (templateWidths == null || templateWidths.Count != expectedColumns)
            {
                outcome.Error = string.Format(
                    CultureInfo.InvariantCulture,
                    "the trusted template row exposes {0} readable widths instead of {1}",
                    templateWidths == null ? 0 : templateWidths.Count,
                    expectedColumns);
                return outcome;
            }

            var rowsBefore = table.Rows.Count;
            var appendAtEnd = beforeRowIndex > rowsBefore;

            // Ownership range: Rows.Add(BeforeRow) inserts *before* that row, so the rows this call
            // created occupy [beforeRowIndex, beforeRowIndex + count - 1]; an append puts them at
            // [rowsBefore + 1, rowsBefore + count]. Anything outside that range existed before this
            // call and is therefore never a legal recovery target.
            var firstOwnedRow = appendAtEnd ? rowsBefore + 1 : beforeRowIndex;

            try
            {
                for (var i = 0; i < count; i++)
                {
                    if (appendAtEnd)
                    {
                        table.Rows.Add();
                    }
                    else
                    {
                        table.Rows.Add(table.Rows[beforeRowIndex]);
                    }
                }
            }
            catch (Exception ex)
            {
                outcome.Error = "inserting the owned rows failed: " + Describe(ex);
                return outcome;
            }

            // The row-count delta is the only proof of what the insert did; the ownership range is
            // derived from the pre-insert row count only after this check passes.
            var rowsAfter = table.Rows.Count;
            if (rowsAfter != rowsBefore + count)
            {
                outcome.Error = string.Format(
                    CultureInfo.InvariantCulture,
                    "the insert added {0} rows instead of {1} ({2} -> {3}); no ownership range can be derived",
                    rowsAfter - rowsBefore, count, rowsBefore, rowsAfter);
                return outcome;
            }

            for (var i = 0; i < count; i++)
            {
                outcome.RowIndices.Add(firstOwnedRow + i);
            }

            try
            {
                var normalized = false;
                foreach (var rowIndex in outcome.RowIndices)
                {
                    var cellCount = CountCellsInRow(table, rowIndex);

                    // Every owned row is re-checked cell by cell BEFORE any write: a row that is
                    // not provably blank and unprotected is rejected, never "cleaned up".
                    if (!IsOwnedRowBlankAndUnprotected(table, rowIndex, out var reason))
                    {
                        outcome.Error = string.Format(
                            CultureInfo.InvariantCulture,
                            "row {0} is not provably blank and unprotected: {1}", rowIndex, reason);
                        return outcome;
                    }

                    if (cellCount == expectedColumns)
                    {
                        continue;
                    }

                    if (cellCount != 1)
                    {
                        outcome.Error = string.Format(
                            CultureInfo.InvariantCulture,
                            "row {0} holds {1} cells; only \"already N columns\" or \"one safe blank cell\" may be recovered",
                            rowIndex, cellCount);
                        return outcome;
                    }

                    var cell = table.Rows[rowIndex].Cells[1];
                    object numRows = 1;
                    object numColumns = expectedColumns;
                    cell.Split(ref numRows, ref numColumns);

                    if (CountCellsInRow(table, rowIndex) != expectedColumns)
                    {
                        outcome.Error = string.Format(
                            CultureInfo.InvariantCulture,
                            "splitting row {0} produced {1} cells instead of {2}",
                            rowIndex, CountCellsInRow(table, rowIndex), expectedColumns);
                        return outcome;
                    }

                    for (var column = 1; column <= expectedColumns; column++)
                    {
                        table.Rows[rowIndex].Cells[column].Width = templateWidths[column - 1];
                    }

                    normalized = true;
                }

                outcome.Disposition = normalized
                    ? OwnedRowDisposition.NormalizedOwnedRow
                    : OwnedRowDisposition.InheritedMatch;
                outcome.Success = true;
                return outcome;
            }
            catch (Exception ex)
            {
                outcome.Error = "normalizing the owned rows failed: " + Describe(ex);
                return outcome;
            }
        }

        /// <summary>
        /// A row may only be split when it is provably blank and free of anything the split could
        /// destroy or reinterpret: no visible text, field, image, bookmark, content control, comment,
        /// revision or nested table.
        /// </summary>
        private static bool IsOwnedRowBlankAndUnprotected(Table table, int rowIndex, out string reason)
        {
            reason = null;
            foreach (var item in table.Rows[rowIndex].Cells)
            {
                var cell = (Cell)item;
                // Blankness uses the same rule as the rest of the gate: a cell that only holds the
                // cell/paragraph markers ("|^") has no visible text and is safe to split. Requiring an
                // empty raw string would reject every blank Word cell.
                var text = TableFingerprint.NormalizeText(cell.Range.Text);
                if (!HasNoVisibleText(text))
                {
                    reason = "cell text is not blank: [" + text + "]";
                    return false;
                }

                if (CountOrZero(() => cell.Range.InlineShapes.Count) > 0
                    || CountOrZero(() => cell.Range.ShapeRange.Count) > 0
                    || CountOrZero(() => cell.Range.Fields.Count) > 0
                    || CountOrZero(() => cell.Range.Bookmarks.Count) > 0
                    || CountOrZero(() => cell.Range.ContentControls.Count) > 0
                    || CountOrZero(() => cell.Range.Comments.Count) > 0
                    || CountOrZero(() => cell.Range.Revisions.Count) > 0
                    || CountOrZero(() => cell.Tables.Count) > 0)
                {
                    reason = "cell holds an image, field, bookmark, content control, comment, revision or nested table";
                    return false;
                }
            }

            return true;
        }

        private static int CountOrZero(Func<int> read)
        {
            try
            {
                return read();
            }
            catch
            {
                // An unreadable count is treated as absent; the blankness check above already
                // rejected anything whose text could not be read.
                return 0;
            }
        }

        /// <summary>
        /// Every pre-existing row at or below <paramref name="firstShiftedRow"/> must move down by
        /// <paramref name="shift"/> rows with identical text and cell counts.
        ///
        /// Cell counts come from the live table (the fingerprint flattens every row to the same
        /// stride, so it cannot express a merged row's physical cell count).
        /// </summary>
        private static string VerifyRowsShiftedDown(
            Table table,
            TableFingerprint before,
            TableFingerprint after,
            IReadOnlyList<int> beforeCellCounts,            int firstShiftedRow,
            int shift)
        {
            for (var row = firstShiftedRow; row <= before.RowCount; row++)
            {
                var beforeText = RowText(before, row);
                var afterText = RowText(after, row + shift);
                if (!string.Equals(beforeText, afterText, StringComparison.Ordinal))
                {
                    return string.Format(
                        CultureInfo.InvariantCulture,
                        "pre-existing row {0} changed while shifting down: [{1}] -> [{2}]",
                        row, beforeText, afterText);
                }

                var beforeCells = beforeCellCounts[row - 1];
                var afterCells = CountCellsInRow(table, row + shift);
                if (beforeCells != afterCells)
                {
                    return string.Format(
                        CultureInfo.InvariantCulture,
                        "pre-existing row {0} changed cell count while shifting down: {1} -> {2}",
                        row, beforeCells, afterCells);
                }
            }

            return null;
        }

        /// <summary>Enforces the documented width tolerance: 0.5 pt per cell, 1.0 pt for the row total.</summary>
        private static string WidthToleranceViolation(IReadOnlyList<float> expected, IReadOnlyList<float> actual)
        {
            if (actual.Count != expected.Count)
            {
                return string.Format(
                    CultureInfo.InvariantCulture,
                    "expected {0} cell widths but read {1}", expected.Count, actual.Count);
            }

            float totalDelta = 0f;
            for (var index = 0; index < expected.Count; index++)
            {
                var delta = Math.Abs(expected[index] - actual[index]);
                totalDelta += delta;
                if (delta > PerCellWidthTolerancePoints)
                {
                    return string.Format(
                        CultureInfo.InvariantCulture,
                        "cell {0} width drifted by {1:0.###} pt (limit {2}) : expected {3:0.###}, actual {4:0.###}",
                        index + 1, delta, PerCellWidthTolerancePoints, expected[index], actual[index]);
                }
            }

            if (totalDelta > RowWidthTolerancePoints)
            {
                return string.Format(
                    CultureInfo.InvariantCulture,
                    "total row width drifted by {0:0.###} pt (limit {1})",
                    totalDelta, RowWidthTolerancePoints);
            }

            return null;
        }

        // ---- TSG-05 .. TSG-09 : continuation recovery -------------------------

        /// <summary>Insert rows immediately before the first downstream content row and preserve everything downstream.</summary>
        private static CaseOutcome CaseTsg05(GateContext ctx)
        {
            var table = BuildContinuationTable(ctx, out var downstreamFirstRow, out var downstreamRowCount);
            var before = TableFingerprint.Capture(table, ctx.Document);
            const int insertedRows = 2;

            InsertBlankRowsBefore(table, downstreamFirstRow, insertedRows);

            var after = TableFingerprint.Capture(table, ctx.Document);

            if (after.RowCount != before.RowCount + insertedRows)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "expected {0} rows after inserting {1} rows, got {2}",
                    before.RowCount + insertedRows,
                    insertedRows,
                    after.RowCount));
            }

            // The new rows must sit between the title row and the original downstream content.
            if (downstreamFirstRow != 2)
            {
                return CaseOutcome.Failure(before, after,
                    "insertion point was not the first downstream content row (expected row 2, got row "
                    + downstreamFirstRow + ")");
            }

            var expectedShift = downstreamFirstRow + insertedRows;
            var expectedDownstream = before.Slice(downstreamFirstRow, downstreamFirstRow + downstreamRowCount - 1);
            var actualDownstream = after.Slice(expectedShift, expectedShift + downstreamRowCount - 1);

            // Geometry-free comparison: the table's own range end legitimately moves when rows are
            // inserted inside it, so only the downstream slice's content, inline/floating content,
            // fields and per-row height policy are compared.
            var downstreamDiff = expectedDownstream.DiffSlice(actualDownstream);
            if (downstreamDiff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "downstream content/format/order changed after row insertion: " + downstreamDiff);
            }

            // New rows must be the inserted blank ones, ahead of the original downstream content.
            for (var offset = 0; offset < insertedRows; offset++)
            {
                var row = downstreamFirstRow + offset;
                if (CountCellsInRow(table, row) != after.ColumnCount)
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "new row {0} does not span all {1} columns",
                        row,
                        after.ColumnCount));
                }

                if (!RowHasNoVisibleText(after, row))
                {
                    return CaseOutcome.Failure(before, after, string.Format(
                        CultureInfo.InvariantCulture,
                        "inserted row {0} is not blank: [{1}]",
                        row,
                        RowText(after, row)));
                }
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>Like TSG-05 but with an injected failure after the insert, then one Undo must restore everything.</summary>
        private static CaseOutcome CaseTsg06(GateContext ctx)
        {
            var table = BuildContinuationTable(ctx, out var downstreamFirstRow, out _);
            var before = TableFingerprint.Capture(table, ctx.Document);
            var injected = false;

            try
            {
                using (CustomUndoRecord(ctx))
                {
                    InsertBlankRowsBefore(table, downstreamFirstRow, 2);
                    if (TableFingerprint.Capture(table, ctx.Document).RowCount != before.RowCount + 2)
                    {
                        return CaseOutcome.Failure(before, null,
                            "controlled row insert did not grow the table before the injected failure");
                    }

                    throw new InvalidOperationException(InjectedFailureMessage);
                }
            }
            catch (InvalidOperationException ex) when (ex.Message == InjectedFailureMessage)
            {
                injected = true;
            }

            if (!injected)
            {
                return CaseOutcome.Failure(before, null, "injected failure was not raised; harness is broken");
            }

            return VerifySingleUndo(ctx, table, before, "the injected row-insert failure");
        }

        /// <summary>
        /// A complete structural operation inside one custom UndoRecord; a single Undo must restore it.
        ///
        /// 2026-09-16: the composite operation used to be "add column + insert rows". Adding columns
        /// no longer exists, so the composite is now "insert rows at two different places", which
        /// keeps the property under test (one UndoRecord covers every structural change of the run).
        /// </summary>
        private static CaseOutcome CaseTsg07(GateContext ctx)
        {
            var table = BuildContinuationTable(ctx, out var downstreamFirstRow, out _);
            var before = TableFingerprint.Capture(table, ctx.Document);

            using (CustomUndoRecord(ctx))
            {
                InsertBlankRowsBefore(table, downstreamFirstRow, 2);
                table.Rows.Add();
            }

            var mutated = TableFingerprint.Capture(table, ctx.Document);
            if (mutated.RowCount != before.RowCount + 3)
            {
                return CaseOutcome.Failure(before, mutated, string.Format(
                    CultureInfo.InvariantCulture,
                    "composite structural operation did not apply: rows {0} -> {1}, columns {2} -> {3}",
                    before.RowCount,
                    mutated.RowCount,
                    before.ColumnCount,
                    mutated.ColumnCount));
            }

            return VerifySingleUndo(ctx, table, before, "the composite row-insert operation");
        }

        /// <summary>Continuation-style insertion must not disturb the existing width/height policy.</summary>
        private static CaseOutcome CaseTsg08(GateContext ctx)
        {
            var table = BuildContinuationTable(ctx, out var downstreamFirstRow, out _);

            // Pin an explicit observable width policy: fixed layout, exact column widths, exact
            // row height rule. AutoFit off makes the width read-back deterministic.
            table.AutoFitBehavior(WdAutoFitBehavior.wdAutoFitFixed);
            table.Columns[1].Width = 150f;
            table.Columns[2].Width = 220f;
            table.Rows.HeightRule = WdRowHeightRule.wdRowHeightAtLeast;
            table.Rows.Height = 30f;
            table.PreferredWidthType = WdPreferredWidthType.wdPreferredWidthPoints;
            table.PreferredWidth = 370f;

            var before = TableFingerprint.Capture(table, ctx.Document);
            var policyBefore = before.WidthPolicy;
            var titleWidthsBefore = JoinValues(before.RowCellWidths(1));

            if (string.IsNullOrEmpty(policyBefore))
            {
                return CaseOutcome.Failure(before, null, "width policy before insertion was not readable");
            }

            InsertBlankRowsBefore(table, downstreamFirstRow, 3);

            var after = TableFingerprint.Capture(table, ctx.Document);
            var policyAfter = after.WidthPolicy;

            if (after.RowCount != before.RowCount + 3)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "content was not added: rows {0} -> {1}",
                    before.RowCount,
                    after.RowCount));
            }

            if (after.ColumnCount != before.ColumnCount)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "column count changed during continuation insert: {0} -> {1}",
                    before.ColumnCount,
                    after.ColumnCount));
            }

            // The policy string is row-count invariant (per-row arrays are reduced to their value
            // sets), so any difference here is a real policy change: column widths, preferred width,
            // AutoFit-observable flags, the row height rule/value, or a height that does not appear
            // anywhere in the table before the insert.
            if (!string.Equals(policyBefore, policyAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after,
                    "width policy changed during continuation insert.\n  before: " + policyBefore
                    + "\n  after:  " + policyAfter);
            }

            // The policy string is set based; the rows that already existed must additionally keep
            // their exact height policy, and the added rows must stay inside the pinned policy.
            var existingHeightsBefore = JoinValues(PrefixOf(before.RowHeights, before.RowCount));
            var existingHeightsAfter = JoinValues(PrefixOf(after.RowHeights, before.RowCount));
            if (!string.Equals(existingHeightsBefore, existingHeightsAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after, "pre-existing row heights changed during continuation insert.\n  before: "
                    + existingHeightsBefore + "\n  after:  " + existingHeightsAfter);
            }

            var existingRulesBefore = JoinValues(PrefixOf(before.RowHeightRules, before.RowCount));
            var existingRulesAfter = JoinValues(PrefixOf(after.RowHeightRules, before.RowCount));
            if (!string.Equals(existingRulesBefore, existingRulesAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after, "pre-existing row height rules changed during continuation insert.\n  before: "
                    + existingRulesBefore + "\n  after:  " + existingRulesAfter);
            }

            // The title row must keep its exact per-cell width policy too.
            var titleWidthsAfter = JoinValues(after.RowCellWidths(1));
            if (!string.Equals(titleWidthsBefore, titleWidthsAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after, "title row cell widths changed during continuation insert.\n  before: "
                    + titleWidthsBefore + "\n  after:  " + titleWidthsAfter);
            }

            return CaseOutcome.Success(before, after, false);
        }

        /// <summary>
        /// Insert image + description rows from an explicit template row; only the allowed format
        /// properties are copied and the original title row format must not be touched.
        /// </summary>
        private static CaseOutcome CaseTsg09(GateContext ctx)
        {
            // Layout: row 1 = title (insertion point directly after it), rows 2..3 = existing
            // downstream content, last row = the explicit format template row.
            var table = BuildUniformTable(ctx, 4, 2, "D");
            table.Cell(1, 1).Range.Text = "TPL TITLE";
            table.Cell(1, 2).Range.Text = string.Empty;
            table.Cell(1, 1).Range.Paragraphs[1].Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
            table.Cell(1, 2).Range.Paragraphs[1].Alignment = WdParagraphAlignment.wdAlignParagraphCenter;
            table.Cell(1, 1).Shading.BackgroundPatternColor = WdColor.wdColorLightBlue;

            // The template row is kept as a live Row reference: after the first insertion the row
            // index shifts, and re-reading "row 4" then lands on a different row whose Height carries
            // Word's 9999999 auto sentinel.
            var templateRow = table.Rows[4];
            var templateRowIndexBefore = templateRow.Index;
            templateRow.HeightRule = WdRowHeightRule.wdRowHeightExactly;
            templateRow.Height = 42f;
            foreach (var item in templateRow.Cells)
            {
                var cell = (Cell)item;
                cell.Range.Paragraphs[1].Alignment = WdParagraphAlignment.wdAlignParagraphRight;
                cell.Shading.BackgroundPatternColor = WdColor.wdColorLightYellow;
                cell.TopPadding = 3f;
                cell.BottomPadding = 3f;
                cell.LeftPadding = 6f;
                cell.RightPadding = 6f;
                ApplyTemplateBorders(cell);
            }

            var titleSnapshotBefore = CaptureRowFormat(table, 1);
            var titleFormatBefore = titleSnapshotBefore.Describe();
            var templateSnapshot = CaptureRowFormat(templateRow);
            var templateFormat = templateSnapshot.Describe();
            var before = TableFingerprint.Capture(table, ctx.Document);

            if (templateFormat == null || titleFormatBefore == null)
            {
                return CaseOutcome.Failure(before, null, "row format capture was not readable");
            }

            if (string.Equals(titleFormatBefore, templateFormat, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, null,
                    "TSG-09 setup invalid: title row and template row formatting are identical, "
                    + "so 'template applied / title not inherited' cannot be distinguished");
            }

            var titleContentBefore = TableFingerprint.NormalizeText(table.Cell(1, 1).Range.Text);
            const int insertAt = 2;

            // Image row from the explicit template row.
            var imageRowIndex = InsertTemplateRow(ctx, table, insertAt, templateRow);
            var imageRow = table.Rows[imageRowIndex];
            var imageCell = imageRow.Cells[1];
            imageCell.Range.Text = string.Empty;
            ctx.Document.InlineShapes.AddPicture(ctx.ImagePath, false, true, imageCell.Range);
            imageRow.Cells[2].Range.Text = "插入图片";

            // Description row from the same explicit template row (no text/image/field copy).
            var descriptionRowIndex = InsertTemplateRow(ctx, table, imageRowIndex + 1, templateRow);
            var descriptionRow = table.Rows[descriptionRowIndex];
            descriptionRow.Cells[1].Range.Text = "描述";
            descriptionRow.Cells[2].Range.Text = "图片说明";

            var after = TableFingerprint.Capture(table, ctx.Document);
            var titleSnapshotAfter = CaptureRowFormat(table, 1);
            var titleFormatAfter = titleSnapshotAfter.Describe();
            var imageFormat = CaptureRowFormat(table.Rows[imageRowIndex]);
            var descriptionFormat = CaptureRowFormat(table.Rows[descriptionRowIndex]);

            if (after.RowCount != before.RowCount + 2)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "expected 2 inserted rows, row count {0} -> {1}",
                    before.RowCount,
                    after.RowCount));
            }

            // The template row reference must have followed the insertions; otherwise the format
            // assertions below would be comparing against a row that is no longer the template.
            if (templateRow.Index != templateRowIndexBefore + 2)
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "harness error: the template row moved from index {0} to {1} but 2 rows were inserted before it",
                    templateRowIndexBefore,
                    templateRow.Index));
            }

            // The template row must not have been consumed or mutated.
            var templateAfter = CaptureRowFormat(templateRow).Describe();
            if (!string.Equals(templateFormat, templateAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after,
                    "the designated template row was modified.\n  before: " + templateFormat
                    + "\n  after:  " + templateAfter);
            }

            // New rows must use the template's allowed format values.
            var imageTemplateDiff = CompareInsertedRowToTemplate(
                templateSnapshot,
                imageFormat,
                CaptureRowFormat(table.Rows[imageRowIndex + 1]),
                "inserted image row");
            if (imageTemplateDiff != null)
            {
                return CaseOutcome.Failure(before, after, imageTemplateDiff);
            }

            var descriptionTemplateDiff = CompareInsertedRowToTemplate(
                templateSnapshot,
                descriptionFormat,
                CaptureRowFormat(table.Rows[descriptionRowIndex + 1]),
                "inserted description row");
            if (descriptionTemplateDiff != null)
            {
                return CaseOutcome.Failure(before, after, descriptionTemplateDiff);
            }

            // The original title row must be neither inherited nor modified. Only the horizontal
            // edge shared with the inserted image row is allowed to change, and only into that row's
            // top border.
            var titleDiff = CompareRowFormatExceptSharedBottomEdge(
                titleSnapshotBefore,
                titleSnapshotAfter,
                imageFormat,
                "title row");
            if (titleDiff != null)
            {
                return CaseOutcome.Failure(before, after, titleDiff);
            }

            if (string.Equals(titleFormatAfter, imageFormat.Describe(), StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after,
                    "inserted row inherited the title row format instead of the explicit template row: "
                    + imageFormat.Describe());
            }

            var titleContentAfter = TableFingerprint.NormalizeText(table.Cell(1, 1).Range.Text);
            if (!string.Equals(titleContentBefore, titleContentAfter, StringComparison.Ordinal))
            {
                return CaseOutcome.Failure(before, after, string.Format(
                    CultureInfo.InvariantCulture,
                    "title content changed: [{0}] -> [{1}]",
                    titleContentBefore,
                    titleContentAfter));
            }

            // The image row must really contain the image and the description row must not.
            if (after.InlineShapeCounts[(imageRowIndex - 1) * after.ColumnCount] != 1)
            {
                return CaseOutcome.Failure(before, after, "inserted image row does not contain exactly one inline shape");
            }

            if (after.InlineShapeCounts[(descriptionRowIndex - 1) * after.ColumnCount] != 0)
            {
                return CaseOutcome.Failure(before, after, "inserted description row unexpectedly contains an inline shape");
            }

            // Downstream content must be preserved and shifted by exactly two rows. The comparison
            // runs over every pre-existing row from the insertion point (including the template row
            // that ends up last) and is geometry free, so the shifted table range and document
            // offsets cannot be mistaken for downstream content changes.
            var downstreamExpected = before.Slice(insertAt, before.RowCount);
            var downstreamActual = after.Slice(insertAt + 2, after.RowCount);
            var downstreamDiff = downstreamExpected.DiffSlice(downstreamActual);
            if (downstreamDiff != null)
            {
                return CaseOutcome.Failure(before, after,
                    "downstream content drifted after template insertion: " + downstreamDiff);
            }

            return CaseOutcome.Success(before, after, false);
        }

        // ---- diagnostics ------------------------------------------------------
        //
        // `-CaseId TSG-DIAG` is not part of the gate and never writes a report file. It prints the
        // raw Word evidence the gate cases depend on, so every behavioural claim in the gate can be
        // reproduced by hand: Columns.Add insertion position, Undo binding paths, reads that are
        // illegal on merged tables, and row-height assignment order.

        private static int RunDiagnostics(Options options)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Application word = null;
            try
            {
                word = CreateWordApplication(options.Visible);
                Console.WriteLine("== application binding ==");
                Console.WriteLine("word.GetType()=" + word.GetType().FullName);
                Console.WriteLine("typeof(Word.Application): isInterface=" + typeof(Application).IsInterface
                    + " assembly=" + typeof(Application).Assembly.GetName().Name);
                foreach (var method in typeof(Application)
                    .GetMethods(BindingFlags.Public | BindingFlags.Instance)
                    .Where(m => m.Name.IndexOf("Undo", StringComparison.OrdinalIgnoreCase) >= 0)
                    .OrderBy(m => m.Name, StringComparer.Ordinal))
                {
                    Console.WriteLine("  method " + method.Name + "(" + string.Join(
                        ", ",
                        method.GetParameters().Select(p => p.ParameterType.Name + " " + p.Name).ToArray()) + ")");
                }

                foreach (var property in typeof(Application)
                    .GetProperties(BindingFlags.Public | BindingFlags.Instance)
                    .Where(p => p.Name.IndexOf("Undo", StringComparison.OrdinalIgnoreCase) >= 0)
                    .OrderBy(p => p.Name, StringComparer.Ordinal))
                {
                    Console.WriteLine("  property " + property.Name + " : " + property.PropertyType.Name);
                }

                DiagColumnInsertion(word, "A: Columns.Add() with no argument",
                    "C", table => table.Columns.Add());
                DiagColumnInsertion(word, "B: Columns.Add(BeforeColumn: last column)",
                    "C", table => table.Columns.Add(table.Columns[table.Columns.Count]));
                DiagMergedTableReads(word);
                DiagHorizontalMerge(word);
                DiagOwnedRowShape(word);
                DiagRowPolicyAvailability(word);
                DiagInlinePicture(word, Path.Combine(options.RepoRoot, "automation", "assets", "test-small.jpg"));
                DiagFieldAccessors(word);
                DiagColumnInsertionSelection(word, options.Visible);
                DiagRowHeightAssignment(word);
                DiagUndo(word);
            }
            catch (Exception ex)
            {
                Console.WriteLine("DIAGNOSTIC FAILURE: " + Describe(ex));
                return 1;
            }
            finally
            {
                if (word != null)
                {
                    try
                    {
                        word.Quit(false);
                    }
                    catch
                    {
                        // Diagnostics only.
                    }

                    ReleaseComObject(word);
                }
            }

            return 0;
        }

        private static Document DiagNewDocument(Application word)
        {
            return word.Documents.Add();
        }

        private static void DiagCloseDocument(Document document)
        {
            if (document == null)
            {
                return;
            }

            try
            {
                document.Close(false);
            }
            catch
            {
                // Diagnostics only.
            }

            ReleaseComObject(document);
        }

        private static void DiagColumnInsertion(Application word, string label, string prefix, Action<Table> addColumn)
        {
            Console.WriteLine();
            Console.WriteLine("== " + label + " ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 3, 2, prefix);
                Console.WriteLine("-- before --");
                DiagDumpCells(table);
                try
                {
                    addColumn(table);
                    Console.WriteLine("call result: returned normally");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("call result: " + Describe(ex));
                }

                Console.WriteLine("-- after --");
                DiagDumpCells(table);
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static void DiagDumpCells(Table table)
        {
            Console.WriteLine("   table.Range.Cells order (document order):");
            foreach (var item in table.Range.Cells)
            {
                var cell = (Cell)item;
                Console.WriteLine(string.Format(
                    CultureInfo.InvariantCulture,
                    "     r{0} c{1} text=[{2}]",
                    cell.RowIndex,
                    cell.ColumnIndex,
                    TableFingerprint.NormalizeText(cell.Range.Text)));
            }

            Console.WriteLine("   table.Rows count=" + SafeCountOf(() => table.Rows.Count)
                + " table.Columns count=" + SafeCountOf(() => table.Columns.Count));
            Console.WriteLine("   table.Range.Start=" + table.Range.Start + " table.Range.End=" + table.Range.End);
        }

        private static int SafeCountOf(Func<int> read)
        {
            try
            {
                return read();
            }
            catch (Exception ex)
            {
                Console.WriteLine("   count read failed: " + Describe(ex));
                return -1;
            }
        }

        private static void DiagMergedTableReads(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== C: reads on a vertically merged table ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 5, 2, "V");
                table.Cell(2, 1).Merge(table.Cell(4, 1));

                Console.WriteLine("-- via table.Range.Cells --");
                DiagDumpCells(table);

                Console.WriteLine("-- table.Rows[2] --");
                try
                {
                    var row = table.Rows[2];
                    Console.WriteLine("   ok: HeightRule=" + (int)row.HeightRule + " Height=" + row.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("-- table.Columns[1] --");
                try
                {
                    var column = table.Columns[1];
                    Console.WriteLine("   ok: Width=" + column.Width);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("-- Cell.Row per cell --");
                foreach (var item in table.Range.Cells)
                {
                    var cell = (Cell)item;
                    try
                    {
                        var row = cell.Row;
                        Console.WriteLine(string.Format(
                            CultureInfo.InvariantCulture,
                            "   r{0} c{1}: cell.Row.Index={2} HeightRule={3} Height={4}",
                            cell.RowIndex,
                            cell.ColumnIndex,
                            row.Index,
                            (int)row.HeightRule,
                            row.Height));
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine(string.Format(
                            CultureInfo.InvariantCulture,
                            "   r{0} c{1}: " + Describe(ex),
                            cell.RowIndex,
                            cell.ColumnIndex));
                    }
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static void DiagHorizontalMerge(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== F: horizontally merged title row + Columns.Add() ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 4, 2, "M");
                table.Cell(1, 1).Range.Text = "MERGED TITLE";
                table.Cell(1, 1).Merge(table.Cell(1, 2));

                Console.WriteLine("-- before --");
                DiagDumpCells(table);
                DiagRowPolicyProbe(table);

                Console.WriteLine("-- table.Rows[1] --");
                try
                {
                    var row = table.Rows[1];
                    Console.WriteLine("   ok: HeightRule=" + (int)row.HeightRule + " Height=" + row.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("-- table.Columns[1] --");
                try
                {
                    Console.WriteLine("   ok: Width=" + table.Columns[1].Width);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("-- Columns.Add() with no argument --");
                try
                {
                    table.Columns.Add();
                    Console.WriteLine("   call returned normally");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("-- after --");
                DiagDumpCells(table);
                Console.WriteLine("-- row 1 structure after --");
                Console.WriteLine("   CountCellsInRow(1)=" + CountCellsInRow(table, 1));
                for (var column = 1; column <= 3; column++)
                {
                    var index = column;
                    try
                    {
                        var cell = table.Cell(1, index);
                        Console.WriteLine(string.Format(
                            CultureInfo.InvariantCulture,
                            "   Cell(1,{0}): Range.Start={1} Range.End={2} reportedColumnIndex={3} text=[{4}]",
                            index,
                            cell.Range.Start,
                            cell.Range.End,
                            cell.ColumnIndex,
                            TableFingerprint.NormalizeText(cell.Range.Text)));
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("   Cell(1," + index + "): " + Describe(ex));
                    }
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        // ---- J: owned row shape after a merged title row ----------------------
        //
        // Phase 6 removed automatic column expansion, so the only remaining structural exception is
        // "restore the column shape of a row this very call just inserted". Before writing that
        // algorithm into a gate case, measure what Word actually produces around a merged row:
        // which insertion call inherits which shape, and whether Cell.Split can restore N cells
        // without disturbing the neighbouring rows' widths.

        private static void DiagOwnedRowShape(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== J: new row shape around a merged title row ==");

            // J1/J2: merged title on top, uniform 4-column rows below.
            DiagOwnedRowInsertion(word, "J1", mergeTitleAtTop: true, appendAtEnd: false, insertBeforeRow: 2);
            DiagOwnedRowInsertion(word, "J2", mergeTitleAtTop: true, appendAtEnd: true, insertBeforeRow: 0);

            // J3/J4: merged title at the bottom, so an append lands directly after the merged row.
            DiagOwnedRowInsertion(word, "J3", mergeTitleAtTop: false, appendAtEnd: true, insertBeforeRow: 0);
            DiagOwnedRowInsertion(word, "J4", mergeTitleAtTop: false, appendAtEnd: false, insertBeforeRow: 3);

            // J5/J6: can a single blank cell be split back to N cells, and at what width cost?
            DiagOwnedRowSplit(word);

            // J7: which insertion route perturbs the table-level width policy, and does Undo revert it?
            DiagAppendWidthEffect(word);
        }

        /// <summary>
        /// Phase 7 finding: TSG-12 reported PreferredWidth 0 -> 9999999 after the injected failure,
        /// i.e. the rollback did not restore the table-level width policy. This isolates which call
        /// causes it and whether Document.Undo reverts it.
        /// </summary>
        private static void DiagAppendWidthEffect(Application word)
        {
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 3, 4, "X");
                table.Cell(3, 1).Range.Text = "MERGED TAIL";
                table.Cell(3, 1).Merge(table.Cell(3, 4));

                Console.WriteLine();
                Console.WriteLine("-- J7: width policy vs insertion route --");
                Console.WriteLine("   baseline: " + DescribeWidthPolicy(table));

                Console.WriteLine("   -> Rows.Add(Rows[2]) (insert before row 2)");
                table.Rows.Add(table.Rows[2]);
                Console.WriteLine("      after:  " + DescribeWidthPolicy(table));
                UndoOnce(document);
                Console.WriteLine("      undo:   " + DescribeWidthPolicy(table));

                Console.WriteLine("   -> Rows.Add() (append at end, after the merged row)");
                table.Rows.Add();
                Console.WriteLine("      after:  " + DescribeWidthPolicy(table));
                Console.WriteLine("      new row cells: " + CountCellsInRow(table, table.Rows.Count));
                UndoOnce(document);
                Console.WriteLine("      undo:   " + DescribeWidthPolicy(table));
                Console.WriteLine("      rows after undo: " + table.Rows.Count);
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string DescribeWidthPolicy(Table table)
        {
            try
            {
                return string.Format(
                    CultureInfo.InvariantCulture,
                    "PreferredWidthType={0} PreferredWidth={1} Rows.Count={2}",
                    (int)table.PreferredWidthType,
                    table.PreferredWidth,
                    table.Rows.Count);
            }
            catch (Exception ex)
            {
                return "<unreadable: " + Describe(ex) + ">";
            }
        }

        /// <summary>
        /// Builds [merged title][4-col rows] (or the mirror layout), inserts one row through the
        /// requested route, and prints the resulting per-row cell counts plus the first-row widths.
        /// </summary>
        private static void DiagOwnedRowInsertion(
            Application word, string label, bool mergeTitleAtTop, bool appendAtEnd, int insertBeforeRow)
        {
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 4, 4, "N");
                var titleRowIndex = mergeTitleAtTop ? 1 : table.Rows.Count;
                table.Cell(titleRowIndex, 1).Range.Text = "MERGED TITLE";
                table.Cell(titleRowIndex, 1).Merge(table.Cell(titleRowIndex, 4));

                Console.WriteLine("-- " + label + " (titleRow=" + titleRowIndex
                    + ", appendAtEnd=" + appendAtEnd
                    + ", insertBeforeRow=" + insertBeforeRow + ") --");
                Console.WriteLine("   setup cell counts: " + DescribeRowCellCounts(table));

                try
                {
                    if (appendAtEnd)
                    {
                        table.Rows.Add();
                    }
                    else
                    {
                        table.Rows.Add(table.Rows[insertBeforeRow]);
                    }

                    Console.WriteLine("   after insert cell counts: " + DescribeRowCellCounts(table));
                    Console.WriteLine("   column widths: " + DescribeColumnWidths(table));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        /// <summary>
        /// Splits a single blank cell into 1x4 and reports the row/column geometry before and after,
        /// which is what decides whether the "one safe blank cell" recovery is width-neutral.
        ///
        /// Measured fact this fixture relies on (diagnostic J3): appending a row directly after a
        /// horizontally merged row inherits that merged shape, so the appended row really does hold
        /// a single cell while the rest of the table holds N.
        /// </summary>
        private static void DiagOwnedRowSplit(Application word)
        {
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 4, 4, "S");
                var titleRowIndex = table.Rows.Count;
                table.Cell(titleRowIndex, 1).Range.Text = "MERGED TITLE";
                table.Cell(titleRowIndex, 1).Merge(table.Cell(titleRowIndex, 4));

                // Split the template row's widths are read per cell: table.Columns[i].Width throws
                // 0x800A1768 on any table with mixed cell widths, which a merged row creates.
                var templateWidths = ReadRowCellWidthValues(table, 1);

                // Append directly after the merged row: this is the shape that needs recovery.
                table.Rows.Add();
                var ownedRowIndex = table.Rows.Count;

                Console.WriteLine();
                Console.WriteLine("-- J5/J6: Cell.Split on the owned blank row " + ownedRowIndex + " --");
                Console.WriteLine("   before cell counts: " + DescribeRowCellCounts(table));
                Console.WriteLine("   template row widths: [" + string.Join(", ", ReadRowCellWidths(table, 1)) + "]");
                Console.WriteLine("   neighbour row widths: [" + string.Join(", ", ReadRowCellWidths(table, 2)) + "]");
                Console.WriteLine("   owned row cells=" + CountCellsInRow(table, ownedRowIndex));

                if (CountCellsInRow(table, ownedRowIndex) != 1)
                {
                    Console.WriteLine("   measurement invalid: the appended row already has N cells, "
                        + "so Split cannot be observed");
                    return;
                }

                Console.WriteLine("   owned row BEFORE split widths: [" + string.Join(", ", ReadRowCellWidths(table, ownedRowIndex)) + "]");

                try
                {
                    var cell = table.Rows[ownedRowIndex].Cells[1];
                    object numRows = 1;
                    object numColumns = 4;
                    cell.Split(ref numRows, ref numColumns);
                    Console.WriteLine("   Split(1,4) returned normally");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   Split(1,4) " + Describe(ex));
                }

                Console.WriteLine("   after split cell counts: " + DescribeRowCellCounts(table));
                Console.WriteLine("   owned row AFTER split widths: [" + string.Join(", ", ReadRowCellWidths(table, ownedRowIndex)) + "]");
                Console.WriteLine("   template row widths after split: [" + string.Join(", ", ReadRowCellWidths(table, 1)) + "]");
                Console.WriteLine("   neighbour row widths after split: [" + string.Join(", ", ReadRowCellWidths(table, 2)) + "]");
                Console.WriteLine("   merged title row cells after split: " + CountCellsInRow(table, titleRowIndex));

                // Restore each cell width from the trusted template row and re-read.
                try
                {
                    var restoredRow = table.Rows[ownedRowIndex];
                    var count = CountCellsInRow(table, ownedRowIndex);
                    for (var column = 1; column <= count && column <= templateWidths.Count; column++)
                    {
                        restoredRow.Cells[column].Width = templateWidths[column - 1];
                    }

                    Console.WriteLine("   owned row AFTER width restore: [" + string.Join(", ", ReadRowCellWidths(table, ownedRowIndex)) + "]");
                    Console.WriteLine("   template row AFTER width restore: [" + string.Join(", ", ReadRowCellWidths(table, 1)) + "]");
                    Console.WriteLine("   neighbour row AFTER width restore: [" + string.Join(", ", ReadRowCellWidths(table, 2)) + "]");
                    Console.WriteLine("   final cell counts: " + DescribeRowCellCounts(table));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   width restore " + Describe(ex));
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string DescribeRowCellCounts(Table table)
        {
            var counts = new List<string>();
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                counts.Add(row + ":" + CountCellsInRow(table, row));
            }

            return "[" + string.Join(", ", counts) + "]";
        }

        private static string DescribeColumnWidths(Table table)
        {
            var widths = new List<string>();
            var count = table.Columns.Count;
            for (var column = 1; column <= count; column++)
            {
                try
                {
                    widths.Add(column + ":" + table.Columns[column].Width.ToString("0.##", CultureInfo.InvariantCulture));
                }
                catch (Exception ex)
                {
                    widths.Add(column + ":<" + Describe(ex) + ">");
                }
            }

            return "[" + string.Join(", ", widths) + "]";
        }

        private static string DescribeRowCellWidths(Table table, int rowIndex)
        {
            return "[" + string.Join(", ", ReadRowCellWidths(table, rowIndex)) + "]";
        }

        private static List<string> ReadRowCellWidths(Table table, int rowIndex)
        {
            var widths = new List<string>();
            foreach (var value in ReadRowCellWidthValues(table, rowIndex))
            {
                widths.Add(value.ToString("0.##", CultureInfo.InvariantCulture));
            }

            if (widths.Count == 0)
            {
                widths.Add("<unreadable>");
            }

            return widths;
        }

        private static List<float> ReadRowCellWidthValues(Table table, int rowIndex)
        {
            var widths = new List<float>();
            try
            {
                foreach (var item in table.Rows[rowIndex].Cells)
                {
                    widths.Add(((Cell)item).Width);
                }
            }
            catch
            {
                // Unreadable rows yield whatever was read; the caller prints "<unreadable>" when empty.
            }

            return widths;
        }

        private static void DiagRowPolicyAvailability(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== G: row-policy availability ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 5, 2, "P");
                Console.WriteLine("-- unmerged table --");
                DiagRowPolicyProbe(table);

                table.Cell(2, 1).Merge(table.Cell(4, 1));
                Console.WriteLine("-- vertically merged table --");
                DiagRowPolicyProbe(table);

                Console.WriteLine("-- Columns.Add() on the vertically merged table --");
                try
                {
                    table.Columns.Add();
                    Console.WriteLine("   call returned normally; columns now "
                        + SafeCountOf(() => table.Columns.Count));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static void DiagRowPolicyProbe(Table table)
        {
            Console.WriteLine("   table.Rows.Count=" + SafeCountOf(() => table.Rows.Count)
                + " table.Range.Rows.Count=" + SafeCountOf(() => table.Range.Rows.Count));
            Console.WriteLine("   table.Rows.HeightRule=" + SafeCountOf(() => (int)table.Rows.HeightRule)
                + " table.Rows.Height=" + SafeCountOf(() => (int)table.Rows.Height)
                + " table.Rows.HeadingFormat=" + SafeCountOf(() => table.Rows.HeadingFormat)
                + " table.Rows.AllowBreakAcrossPages=" + SafeCountOf(() => table.Rows.AllowBreakAcrossPages));
            Console.WriteLine("   table.Columns.Count=" + SafeCountOf(() => table.Columns.Count)
                + " table.PreferredWidthType=" + SafeCountOf(() => (int)table.PreferredWidthType)
                + " table.PreferredWidth=" + SafeCountOf(() => (int)table.PreferredWidth));
            for (var row = 1; row <= 5; row++)
            {
                var index = row;
                try
                {
                    var tableRow = table.Rows[index];
                    Console.WriteLine("   Rows[" + index + "]: HeightRule=" + (int)tableRow.HeightRule
                        + " Height=" + tableRow.Height + " HeadingFormat=" + tableRow.HeadingFormat);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   Rows[" + index + "]: " + Describe(ex));
                }

                try
                {
                    Console.WriteLine("   Columns[" + index + "].Width=" + table.Columns[index].Width);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   Columns[" + index + "]: " + Describe(ex));
                }
            }
        }

        private static void DiagInlinePicture(Application word, string imagePath)
        {
            Console.WriteLine();
            Console.WriteLine("== H: inline picture insertion into a table cell ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 2, 2, "I");

                Console.WriteLine("-- pattern 1: cell.Range.InlineShapes.AddPicture (production pattern) --");
                var cell1 = table.Cell(1, 1);
                cell1.Range.Text = string.Empty;
                try
                {
                    var shape = cell1.Range.InlineShapes.AddPicture(imagePath, false, true);
                    Console.WriteLine("   returned shape Width=" + shape.Width + " Height=" + shape.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("   document.InlineShapes.Count=" + SafeCountOf(() => document.InlineShapes.Count)
                    + " cell.Range.InlineShapes.Count=" + SafeCountOf(() => cell1.Range.InlineShapes.Count));
                Console.WriteLine("   runtime type of cell.Range.InlineShapes=" + cell1.Range.InlineShapes.GetType().FullName
                    + " GetProperty(Count)=" + (cell1.Range.InlineShapes.GetType().GetProperty(
                        "Count",
                        BindingFlags.Public | BindingFlags.Instance) != null));
                Console.WriteLine("   cell text codes: " + DescribeCharCodes(cell1.Range.Text));

                Console.WriteLine("-- pattern 2: document.InlineShapes.AddPicture(..., range) (gate pattern) --");
                var cell2 = table.Cell(2, 2);
                cell2.Range.Text = string.Empty;
                try
                {
                    var shape = document.InlineShapes.AddPicture(imagePath, false, true, cell2.Range);
                    Console.WriteLine("   returned shape Width=" + shape.Width + " Height=" + shape.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }

                Console.WriteLine("   document.InlineShapes.Count=" + SafeCountOf(() => document.InlineShapes.Count)
                    + " cell.Range.InlineShapes.Count=" + SafeCountOf(() => cell2.Range.InlineShapes.Count));
                Console.WriteLine("   cell text codes: " + DescribeCharCodes(cell2.Range.Text));
                Console.WriteLine("   document.Content.Text codes: "
                    + DescribeCharCodes(document.Content.Text));
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string DescribeCharCodes(string text)
        {
            var builder = new StringBuilder();
            foreach (var ch in text ?? string.Empty)
            {
                builder.Append(((int)ch).ToString(CultureInfo.InvariantCulture)).Append(' ');
            }

            return builder.ToString();
        }

        /// <summary>
        /// Column-insertion position as a function of the current selection.
        ///
        /// Word's Columns.Add(BeforeColumn) is documented to depend on the selection when
        /// BeforeColumn is omitted, so every selection state the production code can encounter is
        /// measured here: inside the first cell, inside the last cell of row 1, a whole-column
        /// selection, and a cursor outside the table.
        /// </summary>
        private static void DiagColumnInsertionSelection(Application word, bool visible)
        {
            Console.WriteLine();
            Console.WriteLine("== I: Columns.Add position vs selection (visible=" + visible + ") ==");

            DiagSelectionVariant(word, "I1 selection in cell(1,1), Columns.Add()", "S",
                table => table.Cell(1, 1).Range.Select(),
                table => table.Columns.Add());
            DiagSelectionVariant(word, "I2 selection in last cell of row 1, Columns.Add()", "S",
                table => table.Cell(1, table.Columns.Count).Range.Select(),
                table => table.Columns.Add());
            DiagSelectionVariant(word, "I3 whole first column selected, Columns.Add()", "S",
                table => table.Columns[1].Select(),
                table => table.Columns.Add());
            DiagSelectionVariant(word, "I4 cursor after the table, Columns.Add()", "S",
                table =>
                {
                    // The table starts at document offset 0, so "outside" means the trailing paragraph
                    // after the table, not the collapsed document start.
                    var after = table.Range.Document.Content;
                    after.Collapse(WdCollapseDirection.wdCollapseEnd);
                    after.Select();
                },
                table => table.Columns.Add());
            DiagSelectionVariant(word, "I5 selection in cell(1,1), Columns.Add(BeforeColumn: last column)", "S",
                table => table.Cell(1, 1).Range.Select(),
                table => table.Columns.Add(table.Columns[table.Columns.Count]));
            DiagSelectionVariant(word, "I6 cursor after the table, Columns.Add(BeforeColumn: last column)", "S",
                table =>
                {
                    var after = table.Range.Document.Content;
                    after.Collapse(WdCollapseDirection.wdCollapseEnd);
                    after.Select();
                },
                table => table.Columns.Add(table.Columns[table.Columns.Count]));
        }

        private static void DiagSelectionVariant(
            Application word,
            string label,
            string prefix,
            Action<Table> placeSelection,
            Action<Table> addColumn)
        {
            Console.WriteLine("-- " + label + " --");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 3, 2, prefix);
                placeSelection(table);

                string selectionBefore;
                try
                {
                    selectionBefore = DiagSelectionPosition(document);
                }
                catch (Exception ex)
                {
                    selectionBefore = Describe(ex);
                }

                Console.WriteLine("   selection before: " + selectionBefore);
                Console.WriteLine("   before: " + DiagCellSummary(table));

                try
                {
                    addColumn(table);
                    Console.WriteLine("   call returned normally");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   call threw: " + Describe(ex));
                }

                Console.WriteLine("   after:  " + DiagCellSummary(table));
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string DiagSelectionPosition(Document document)
        {
            var selection = document.Application.Selection;
            var inTable = Convert.ToInt32(
                selection.Range.Information[WdInformation.wdWithInTable],
                CultureInfo.InvariantCulture) != 0;
            return "start=" + selection.Range.Start + " end=" + selection.Range.End
                + " inTable=" + (inTable ? "yes" : "no")
                + " text=[" + TableFingerprint.NormalizeText(selection.Range.Text) + "]";
        }

        private static string DiagCellSummary(Table table)
        {
            var builder = new StringBuilder();
            builder.Append("rows=").Append(SafeCountOf(() => table.Rows.Count));
            builder.Append(" columns=").Append(SafeCountOf(() => table.Columns.Count));
            builder.Append(" cells=[");
            var first = true;
            foreach (var item in table.Range.Cells)
            {
                var cell = (Cell)item;
                if (!first)
                {
                    builder.Append(", ");
                }

                first = false;
                builder.Append(string.Format(
                    CultureInfo.InvariantCulture,
                    "r{0}c{1}={2}",
                    cell.RowIndex,
                    cell.ColumnIndex,
                    TableFingerprint.NormalizeText(cell.Range.Text).Replace("|^", string.Empty)));
            }

            builder.Append(']');
            return builder.ToString();
        }

        private static void DiagFieldAccessors(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== J: field accessors inside a table cell ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 2, 2, "F");
                var cell = table.Cell(2, 2);
                var range = cell.Range;
                range.Text = string.Empty;
                range.Collapse(WdCollapseDirection.wdCollapseStart);
                document.Fields.Add(range, WdFieldType.wdFieldEmpty, "SEQ Figure \\* ARABIC", false);

                Console.WriteLine("   cell.Range.Text codes: " + DescribeCharCodes(cell.Range.Text));
                Console.WriteLine("   cell.Range.Fields.Count=" + SafeCountOf(() => cell.Range.Fields.Count));
                foreach (var item in cell.Range.Fields)
                {
                    // Fields enumeration yields object in this PIA, so every member is read
                    // late-bound, which is also how the fingerprint reads them.
                    Console.WriteLine("   field runtime type=" + item.GetType().FullName);
                    Console.WriteLine("   Type=" + GetDiagProperty(item, "Type"));
                    foreach (var member in new[] { "Range", "Code", "Result" })
                    {
                        try
                        {
                            var value = item.GetType().InvokeMember(
                                member,
                                BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                                null,
                                item,
                                null);
                            Console.WriteLine("   " + member + " -> " + DescribeRange(value));
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine("   " + member + " -> " + Describe(ex));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("   " + Describe(ex));
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string DescribeRange(object range)
        {
            if (range == null)
            {
                return "null";
            }

            var start = GetDiagProperty(range, "Start");
            var end = GetDiagProperty(range, "End");
            var text = GetDiagProperty(range, "Text");
            return "type=" + range.GetType().FullName + " Start=" + start + " End=" + end
                + " Text=[" + TableFingerprint.NormalizeText(text as string) + "]";
        }

        private static object GetDiagProperty(object target, string name)
        {
            try
            {
                return target.GetType().InvokeMember(
                    name,
                    BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                    null,
                    target,
                    null);
            }
            catch (Exception ex)
            {
                return "<" + Describe(ex) + ">";
            }
        }

        private static void DiagRowHeightAssignment(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== D: row height assignment order ==");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 4, 2, "H");
                var templateRow = table.Rows[4];
                templateRow.HeightRule = WdRowHeightRule.wdRowHeightExactly;
                templateRow.Height = 42f;
                Console.WriteLine("template row: HeightRule=" + (int)templateRow.HeightRule
                    + " Height=" + templateRow.Height);

                Console.WriteLine("-- new row state before formatting --");
                var newRow = table.Rows.Add(table.Rows[4]);
                Console.WriteLine("   HeightRule=" + (int)newRow.HeightRule + " Height=" + newRow.Height);

                Console.WriteLine("-- order 1: HeightRule then Height --");
                try
                {
                    newRow.HeightRule = WdRowHeightRule.wdRowHeightExactly;
                    newRow.Height = 42f;
                    Console.WriteLine("   ok: HeightRule=" + (int)newRow.HeightRule + " Height=" + newRow.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                    try
                    {
                        Console.WriteLine("   row state now: HeightRule=" + (int)newRow.HeightRule
                            + " Height=" + newRow.Height);
                    }
                    catch (Exception inner)
                    {
                        Console.WriteLine("   row unreadable: " + Describe(inner));
                    }
                }

                Console.WriteLine("-- order 2: Height then HeightRule on a second new row --");
                var secondRow = table.Rows.Add(table.Rows[2]);
                try
                {
                    secondRow.Height = 42f;
                    secondRow.HeightRule = WdRowHeightRule.wdRowHeightExactly;
                    Console.WriteLine("   ok: HeightRule=" + (int)secondRow.HeightRule + " Height=" + secondRow.Height);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   " + Describe(ex));
                }
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static void DiagUndo(Application word)
        {
            Console.WriteLine();
            Console.WriteLine("== E: undo binding ==");
            Console.WriteLine("-- reflection over the Word PIA --");
            Console.WriteLine("typeof(Document) isInterface=" + typeof(Document).IsInterface);
            foreach (var member in typeof(Document)
                .GetMembers(BindingFlags.Public | BindingFlags.Instance)
                .Where(m => m.Name.IndexOf("Undo", StringComparison.OrdinalIgnoreCase) >= 0)
                .OrderBy(m => m.Name, StringComparer.Ordinal))
            {
                Console.WriteLine("  Document." + member.MemberType + " " + member.Name);
            }

            foreach (var contract in typeof(Application).GetInterfaces())
            {
                var members = contract
                    .GetMembers(BindingFlags.Public | BindingFlags.Instance)
                    .Where(m => m.Name.IndexOf("Undo", StringComparison.OrdinalIgnoreCase) >= 0)
                    .Select(m => m.MemberType + " " + m.Name)
                    .OrderBy(m => m, StringComparer.Ordinal)
                    .ToArray();
                Console.WriteLine("  interface " + contract.Name + ": "
                    + (members.Length == 0 ? "(no Undo member)" : string.Join(", ", members)));
            }

            var documentUndo = typeof(Document).GetMethod(
                "Undo",
                BindingFlags.Public | BindingFlags.Instance,
                null,
                Type.EmptyTypes,
                null);
            var documentUndoWithTimes = typeof(Document).GetMethod(
                "Undo",
                BindingFlags.Public | BindingFlags.Instance);
            Console.WriteLine("  Document.Undo() parameterless reflection hit: " + (documentUndo != null));
            Console.WriteLine("  Document.Undo(...) reflection hit: " + (documentUndoWithTimes != null)
                + (documentUndoWithTimes == null
                    ? string.Empty
                    : " params=" + string.Join(
                        ", ",
                        documentUndoWithTimes.GetParameters().Select(p => p.ParameterType.Name + " " + p.Name).ToArray())));

            DiagUndoStrategy(word, "E1: ComInvoke(word, \"Undo\")  [current harness path]",
                (target, document) => ComInvoke(target, "Undo"));
            DiagUndoStrategy(word, "E2: ComInvoke(document, \"Undo\")",
                (target, document) => ComInvoke(document, "Undo"));
            DiagUndoStrategy(word, "E3: ComInvoke(document, \"Undo\", Type.Missing)",
                (target, document) => ComInvoke(document, "Undo", Type.Missing));
            DiagUndoStrategy(word, "E4: reflected Document.Undo(Type.Missing)",
                (target, document) =>
                {
                    var method = typeof(Document).GetMethod("Undo", BindingFlags.Public | BindingFlags.Instance);
                    method.Invoke(document, new object[] { Type.Missing });
                });
            DiagUndoStrategy(word, "E5: typed document.Undo()",
                (target, document) => document.Undo());
            DiagUndoStrategy(word, "E6: typed document.Undo() inside a custom UndoRecord",
                (target, document) => document.Undo(),
                useUndoRecord: true);
            DiagUndoStrategy(word, "E8: throw inside a custom UndoRecord, then document.Undo()",
                (target, document) => document.Undo(),
                useUndoRecord: true,
                throwInsideRecord: true);
            DiagUndoStrategy(word, "E9: column + rows inside a custom UndoRecord, throw, then document.Undo()",
                (target, document) => document.Undo(),
                useUndoRecord: true,
                throwInsideRecord: true,
                addColumnInsideRecord: true);
            DiagUndoStrategy(word, "E7: WordBasic EditUndo",
                (target, document) =>
                {
                    var wordBasic = ComGet(target, "WordBasic");
                    if (wordBasic == null)
                    {
                        throw new InvalidOperationException("Application.WordBasic is not reachable");
                    }

                    ComInvoke(wordBasic, "EditUndo");
                });
        }

        private static void DiagUndoStrategy(
            Application word,
            string label,
            Action<Application, Document> undo,
            bool useUndoRecord = false,
            bool throwInsideRecord = false,
            bool addColumnInsideRecord = false)
        {
            Console.WriteLine("-- " + label + " --");
            var document = DiagNewDocument(word);
            try
            {
                var context = new GateContext { Word = word, Document = document };
                var table = BuildUniformTable(context, 6, 2, "U");
                var before = TableFingerprint.Capture(table, document);

                if (useUndoRecord)
                {
                    try
                    {
                        using (CustomUndoRecord(context))
                        {
                            if (addColumnInsideRecord)
                            {
                                AddTableColumn(table);
                            }

                            InsertBlankRowsBefore(table, 2, 2);
                            if (throwInsideRecord)
                            {
                                throw new InvalidOperationException(InjectedFailureMessage);
                            }
                        }
                    }
                    catch (InvalidOperationException ex) when (ex.Message == InjectedFailureMessage)
                    {
                        Console.WriteLine("   injected failure caught after the undo record closed");
                    }
                }
                else
                {
                    InsertBlankRowsBefore(table, 2, 2);
                }

                var mutated = TableFingerprint.Capture(table, document);
                Console.WriteLine("   rows/columns after mutation: "
                    + before.RowCount + "x" + before.ColumnCount
                    + " -> " + mutated.RowCount + "x" + mutated.ColumnCount);

                try
                {
                    undo(word, document);
                    Console.WriteLine("   undo call returned normally");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("   undo call threw: " + Describe(ex));
                }

                var after = TableFingerprint.Capture(table, document);
                Console.WriteLine("   rows after undo: " + after.RowCount
                    + "; restored=" + before.Equivalent(after));
                var diff = before.Diff(after);
                if (diff != null)
                {
                    Console.WriteLine("   diff: " + diff);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("   setup failure: " + Describe(ex));
            }
            finally
            {
                DiagCloseDocument(document);
            }
        }

        private static string Describe(Exception ex)
        {
            var builder = new StringBuilder();
            builder.Append(ex.GetType().Name).Append(": ").Append(ex.Message);
            if (ex is System.Runtime.InteropServices.COMException comException)
            {
                builder.Append(" (HRESULT 0x")
                    .Append(comException.HResult.ToString("X8", CultureInfo.InvariantCulture))
                    .Append(')');
            }

            if (ex.InnerException != null)
            {
                builder.Append(" <- ").Append(ex.InnerException.GetType().Name)
                    .Append(": ").Append(ex.InnerException.Message);
            }

            return builder.ToString();
        }

        // ---- table construction helpers --------------------------------------

        private static Table BuildUniformTable(GateContext ctx, int rows, int columns, string textPrefix)
        {
            var document = ctx.Document;
            var range = document.Content;
            range.Collapse(WdCollapseDirection.wdCollapseEnd);
            Trace("adding table " + rows + "x" + columns);
            var table = document.Tables.Add(range, rows, columns);
            Trace("table added");

            for (var row = 1; row <= rows; row++)
            {
                for (var column = 1; column <= columns; column++)
                {
                    table.Cell(row, column).Range.Text = string.Format(
                        CultureInfo.InvariantCulture,
                        "{0}{1}{2}",
                        textPrefix,
                        row,
                        column);
                }
            }

            return table;
        }

        /// <summary>
        /// Title row + downstream rows (text, inline image, text with a SEQ field, plain text) +
        /// a last row for spacing. <paramref name="downstreamFirstRow"/> is the row immediately
        /// after the title row and is where continuation rows must be inserted.
        /// </summary>
        private static Table BuildContinuationTable(GateContext ctx, out int downstreamFirstRow, out int downstreamRowCount)
        {
            var document = ctx.Document;
            var table = BuildUniformTable(ctx, 6, 2, "R");
            downstreamFirstRow = 2;
            downstreamRowCount = 5;

            table.Cell(1, 1).Range.Text = "TITLE";
            table.Cell(1, 2).Range.Text = "SUBTITLE";

            table.Rows[2].Cells[1].Range.Text = "DOWNSTREAM-A";
            table.Rows[2].Cells[2].Range.Text = "DOWNSTREAM-A2";

            var imageRow = table.Rows[3];
            imageRow.Cells[1].Range.Text = string.Empty;
            document.InlineShapes.AddPicture(ctx.ImagePath, false, true, imageRow.Cells[1].Range);
            imageRow.Cells[2].Range.Text = "IMAGE ROW";

            var fieldRow = table.Rows[4];
            fieldRow.Cells[1].Range.Text = "FIELD ROW";
            var fieldRange = fieldRow.Cells[2].Range;
            fieldRange.Text = string.Empty;
            fieldRange.Collapse(WdCollapseDirection.wdCollapseStart);
            document.Fields.Add(fieldRange, WdFieldType.wdFieldEmpty, "SEQ Figure \\* ARABIC", false);

            table.Rows[5].Cells[1].Range.Text = "DOWNSTREAM-B";
            table.Rows[5].Cells[2].Range.Text = "DOWNSTREAM-B2";

            table.Rows[6].Cells[1].Range.Text = "DOWNSTREAM-C";
            table.Rows[6].Cells[2].Range.Text = "DOWNSTREAM-C2";

            return table;
        }

        /// <summary>Title column vertically merged across rows 2..4; the data column stays uniform.</summary>
        private static Table BuildVerticalMergeTable(GateContext ctx)
        {
            var table = BuildUniformTable(ctx, 5, 2, "V");
            table.Cell(1, 1).Range.Text = "HEAD";
            table.Cell(1, 2).Range.Text = "DATA";
            table.Cell(2, 1).Range.Text = "VERTICAL MERGE";
            table.Cell(2, 1).Merge(table.Cell(4, 1));
            return table;
        }

        /// <summary>
        /// Appends one column at the right edge of the table.
        ///
        /// Columns.Add with no BeforeColumn appends after the last grid column. Passing
        /// BeforeColumn = Columns[Count] instead inserts the new column *before* the last one (the
        /// existing last column's content moves right) and also throws 0x800A1768 on a table with
        /// mixed cell widths; both behaviours were measured with -CaseId TSG-DIAG sections A/B/F.
        /// </summary>
        private static void AddTableColumn(Table table)
        {
            table.Columns.Add();
        }

        /// <summary>
        /// Merge guard. Inspects only, never writes. A table with any merge (vertical or horizontal)
        /// cannot safely take an appended column in the first version, so the addition is rejected.
        /// </summary>
        private static ColumnAdditionDecision EvaluateColumnAddition(Table table)
        {
            if (HasVerticalMerge(table))
            {
                return new ColumnAdditionDecision
                {
                    Rejected = true,
                    Reason = "table contains a vertical merge",
                };
            }

            if (HasHorizontalMerge(table))
            {
                return new ColumnAdditionDecision
                {
                    Rejected = true,
                    Reason = "table contains a horizontal merge",
                };
            }

            return new ColumnAdditionDecision
            {
                Rejected = false,
                Reason = "unmerged table",
            };
        }

        private sealed class ColumnAdditionDecision
        {
            public bool Rejected { get; set; }
            public string Reason { get; set; }
        }

        /// <summary>
        /// Merge detection that does not depend on Cell.VerticalMerge/HorizontalMerge metadata
        /// (absent from this PIA).
        ///
        /// Rows are grouped from the cell enumeration instead of the Rows collection: enumerating
        /// table.Rows is refused with 0x800A1767 as soon as a vertical merge exists, while
        /// table.Range.Cells, Cell.RowIndex and Cell.ColumnIndex stay readable. Word assigns
        /// ColumnIndex monotonically inside a row and collapses a merged cell into one entry, so a
        /// gap between consecutive ColumnIndex values proves a horizontally merged cell, and a row
        /// with fewer cells than the widest row is covered by a vertically merged cell.
        ///
        /// Cell counts alone cannot distinguish a full-width horizontal merge from a vertical merge;
        /// every merge is unsafe for an appended column, so both branches reject.
        /// </summary>
        private static MergeProfile DescribeMerges(Table table)
        {
            var rows = new SortedDictionary<int, List<int>>();

            foreach (var item in table.Range.Cells)
            {
                var cell = (Cell)item;
                var rowIndex = cell.RowIndex;
                if (!rows.TryGetValue(rowIndex, out var columns))
                {
                    columns = new List<int>();
                    rows[rowIndex] = columns;
                }

                columns.Add(cell.ColumnIndex);
            }

            var profile = new MergeProfile();

            foreach (var columns in rows.Values)
            {
                columns.Sort();
                for (var position = 1; position < columns.Count; position++)
                {
                    if (columns[position] != columns[position - 1] + 1)
                    {
                        // A missing ColumnIndex inside the row means one or more columns are
                        // covered by a horizontally merged cell.
                        profile.HasHorizontalMerge = true;
                        break;
                    }
                }
            }

            var widest = rows.Count == 0 ? 0 : rows.Values.Max(columns => columns.Count);
            profile.HasVerticalMerge = rows.Values.Any(columns => columns.Count < widest);
            return profile;
        }

        private sealed class MergeProfile
        {
            public bool HasVerticalMerge { get; set; }
            public bool HasHorizontalMerge { get; set; }
        }

        private static bool HasVerticalMerge(Table table)
        {
            var profile = DescribeMerges(table);
            return profile.HasVerticalMerge || ComGetInt(FirstCell(table), "VerticalMerge", 0) == 1;
        }

        private static bool HasHorizontalMerge(Table table)
        {
            var profile = DescribeMerges(table);
            return profile.HasHorizontalMerge;
        }

        private static object FirstCell(Table table)
        {
            try
            {
                return table.Cell(1, 1);
            }
            catch
            {
                return null;
            }
        }

        private static int CountCellsInRow(Table table, int rowIndex)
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
        /// Per-row snapshot of the visible cell texts (normalized, document order, cells without
        /// visible text dropped). It is deliberately index free: Word may insert an appended column
        /// inside the pre-existing columns of a table with a horizontally merged row, so "no
        /// pre-existing text was lost, duplicated or reordered" is the checkable safety property.
        /// </summary>
        private static string[] CaptureRowTextSequences(Table table)
        {
            var rowCount = table.Rows.Count;
            var result = new string[rowCount];
            for (var row = 1; row <= rowCount; row++)
            {
                var texts = new List<string>();
                foreach (var item in table.Rows[row].Cells)
                {
                    var text = TableFingerprint.NormalizeText(((Cell)item).Range.Text);
                    if (HasNoVisibleText(text))
                    {
                        continue;
                    }

                    texts.Add(text);
                }

                result[row - 1] = string.Join(" | ", texts.ToArray());
            }

            return result;
        }

        private static int[] CaptureRowCellCounts(Table table)
        {
            var rowCount = table.Rows.Count;
            var result = new int[rowCount];
            for (var row = 1; row <= rowCount; row++)
            {
                result[row - 1] = CountCellsInRow(table, row);
            }

            return result;
        }

        /// <summary>
        /// True when normalized text carries no letters or digits, i.e. only Word's cell/paragraph
        /// terminators ("|", "^", "&amp;") remain.
        /// </summary>
        private static bool HasNoVisibleText(string normalizedText)
        {
            if (string.IsNullOrEmpty(normalizedText))
            {
                return true;
            }

            foreach (var ch in normalizedText)
            {
                if (char.IsLetterOrDigit(ch))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool RowHasNoVisibleText(TableFingerprint fingerprint, int row)
        {
            return HasNoVisibleText(RowText(fingerprint, row));
        }

        private static string RowText(TableFingerprint fingerprint, int row)
        {
            var stride = Math.Max(fingerprint.ColumnCount, 1);
            var start = (row - 1) * stride;
            var parts = new List<string>();
            for (var offset = 0; offset < stride; offset++)
            {
                var slot = start + offset;
                if (slot < 0 || fingerprint.CellTexts == null || slot >= fingerprint.CellTexts.Length)
                {
                    break;
                }

                parts.Add(fingerprint.CellTexts[slot] ?? string.Empty);
            }

            return string.Join(" | ", parts.ToArray());
        }

        private static string JoinValues<T>(T[] values)
        {
            if (values == null || values.Length == 0)
            {
                return "unavailable";
            }

            return string.Join(
                ",",
                values.Select(value => Convert.ToString(value, CultureInfo.InvariantCulture)).ToArray());
        }

        private static T[] PrefixOf<T>(T[] values, int count)
        {
            if (values == null || values.Length == 0)
            {
                return Array.Empty<T>();
            }

            count = Math.Min(count, values.Length);
            var result = new T[count];
            Array.Copy(values, 0, result, 0, count);
            return result;
        }

        /// <summary>Inserts <paramref name="count"/> blank rows directly before <paramref name="rowIndex"/>.</summary>
        private static void InsertBlankRowsBefore(Table table, int rowIndex, int count)
        {
            for (var i = 0; i < count; i++)
            {
                var row = table.Rows.Add(table.Rows[rowIndex]);
                foreach (var item in row.Cells)
                {
                    ((Cell)item).Range.Text = string.Empty;
                }
            }
        }

        /// <summary>
        /// Inserts a row before <paramref name="rowIndex"/> using only the explicitly allowed
        /// format properties of <paramref name="templateRow"/>: row height/rule, cell margins,
        /// borders and shading, and paragraph alignment. Text, images, fields, bookmarks, content
        /// controls, comments, revisions and nested tables are never copied (the new row is cleared
        /// to a single empty paragraph first).
        ///
        /// The template row is passed as a live Row reference, not as an index: inserting rows ahead
        /// of the template shifts its index, so an index would silently address a different row.
        /// </summary>
        private static int InsertTemplateRow(GateContext ctx, Table table, int rowIndex, Row templateRow)
        {
            var templateCells = new List<CellFormat>();
            foreach (var item in templateRow.Cells)
            {
                templateCells.Add(CaptureCellFormat((Cell)item));
            }

            var templateHeightRule = templateRow.HeightRule;
            var templateHeight = templateRow.Height;

            var newRow = table.Rows.Add(table.Rows[rowIndex]);
            foreach (var item in newRow.Cells)
            {
                ((Cell)item).Range.Text = string.Empty;
            }

            ApplyRowHeight(newRow, templateHeightRule, templateHeight);

            var cells = new List<Cell>();
            foreach (var item in newRow.Cells)
            {
                cells.Add((Cell)item);
            }

            for (var i = 0; i < cells.Count && i < templateCells.Count; i++)
            {
                ApplyCellFormat(cells[i], templateCells[i]);
            }

            return newRow.Index;
        }

        /// <summary>Word's documented row-height upper bound in points.</summary>
        private const float MaxRowHeightPoints = 1584f;

        /// <summary>
        /// Copies a template row's height policy onto a new row.
        ///
        /// A row whose rule is wdRowHeightAuto reports Word's 9999999 sentinel through Row.Height
        /// (-CaseId TSG-DIAG section G), and assigning that sentinel raises 0x800A141D
        /// ("度量值必须介于 0 磅 和 1584 磅 之间"), so an auto row only copies the rule. A non-auto
        /// height must be inside Word's valid range before it is assigned; an out-of-range value is
        /// reported instead of being replaced by a substitute.
        /// </summary>
        private static void ApplyRowHeight(Row row, WdRowHeightRule rule, float height)
        {
            if (rule == WdRowHeightRule.wdRowHeightAuto)
            {
                row.HeightRule = WdRowHeightRule.wdRowHeightAuto;
                return;
            }

            if (float.IsNaN(height) || float.IsInfinity(height) || height <= 0f || height > MaxRowHeightPoints)
            {
                throw new InvalidOperationException(string.Format(
                    CultureInfo.InvariantCulture,
                    "template row height {0} is outside Word's valid range of 0..{1} pt for height rule {2}",
                    height,
                    MaxRowHeightPoints,
                    (int)rule));
            }

            // Height before rule: setting an exact/at-least rule while the row still carries the auto
            // sentinel is the assignment order Word rejects.
            row.Height = height;
            row.HeightRule = rule;
        }

        private sealed class CellFormat
        {
            public int ParagraphAlignment { get; set; }
            public int ShadingBackground { get; set; }
            public int ShadingForeground { get; set; }
            public int TopPadding { get; set; }
            public int BottomPadding { get; set; }
            public int LeftPadding { get; set; }
            public int RightPadding { get; set; }
            public int BorderTopStyle { get; set; }
            public int BorderTopWidth { get; set; }
            public int BorderTopColor { get; set; }
            public int BorderBottomStyle { get; set; }
            public int BorderBottomWidth { get; set; }
            public int BorderBottomColor { get; set; }
            public int BorderLeftStyle { get; set; }
            public int BorderLeftWidth { get; set; }
            public int BorderLeftColor { get; set; }
            public int BorderRightStyle { get; set; }
            public int BorderRightWidth { get; set; }
            public int BorderRightColor { get; set; }
        }

        private static CellFormat CaptureCellFormat(Cell cell)
        {
            return new CellFormat
            {
                ParagraphAlignment = (int)cell.Range.Paragraphs[1].Alignment,
                ShadingBackground = (int)cell.Shading.BackgroundPatternColor,
                ShadingForeground = (int)cell.Shading.ForegroundPatternColor,
                TopPadding = (int)Math.Round(cell.TopPadding, MidpointRounding.AwayFromZero),
                BottomPadding = (int)Math.Round(cell.BottomPadding, MidpointRounding.AwayFromZero),
                LeftPadding = (int)Math.Round(cell.LeftPadding, MidpointRounding.AwayFromZero),
                RightPadding = (int)Math.Round(cell.RightPadding, MidpointRounding.AwayFromZero),
                BorderTopStyle = (int)cell.Borders[WdBorderType.wdBorderTop].LineStyle,
                BorderTopWidth = (int)cell.Borders[WdBorderType.wdBorderTop].LineWidth,
                BorderTopColor = (int)cell.Borders[WdBorderType.wdBorderTop].Color,
                BorderBottomStyle = (int)cell.Borders[WdBorderType.wdBorderBottom].LineStyle,
                BorderBottomWidth = (int)cell.Borders[WdBorderType.wdBorderBottom].LineWidth,
                BorderBottomColor = (int)cell.Borders[WdBorderType.wdBorderBottom].Color,
                BorderLeftStyle = (int)cell.Borders[WdBorderType.wdBorderLeft].LineStyle,
                BorderLeftWidth = (int)cell.Borders[WdBorderType.wdBorderLeft].LineWidth,
                BorderLeftColor = (int)cell.Borders[WdBorderType.wdBorderLeft].Color,
                BorderRightStyle = (int)cell.Borders[WdBorderType.wdBorderRight].LineStyle,
                BorderRightWidth = (int)cell.Borders[WdBorderType.wdBorderRight].LineWidth,
                BorderRightColor = (int)cell.Borders[WdBorderType.wdBorderRight].Color,
            };
        }

        private static void ApplyCellFormat(Cell cell, CellFormat format)
        {
            cell.Range.Paragraphs[1].Alignment = (WdParagraphAlignment)format.ParagraphAlignment;
            cell.Shading.BackgroundPatternColor = (WdColor)format.ShadingBackground;
            cell.Shading.ForegroundPatternColor = (WdColor)format.ShadingForeground;
            cell.TopPadding = format.TopPadding;
            cell.BottomPadding = format.BottomPadding;
            cell.LeftPadding = format.LeftPadding;
            cell.RightPadding = format.RightPadding;
            ApplyBorder(cell.Borders[WdBorderType.wdBorderTop], format.BorderTopStyle, format.BorderTopWidth, format.BorderTopColor);
            ApplyBorder(cell.Borders[WdBorderType.wdBorderBottom], format.BorderBottomStyle, format.BorderBottomWidth, format.BorderBottomColor);
            ApplyBorder(cell.Borders[WdBorderType.wdBorderLeft], format.BorderLeftStyle, format.BorderLeftWidth, format.BorderLeftColor);
            ApplyBorder(cell.Borders[WdBorderType.wdBorderRight], format.BorderRightStyle, format.BorderRightWidth, format.BorderRightColor);
        }

        /// <summary>
        /// Compares an inserted row with the designated template row.
        ///
        /// Word stores a horizontal border edge on both neighbours, so an inserted row that sits
        /// above another row has its *bottom* border overwritten by the top border of the row below
        /// (measured: the template's "no bottom border" reads back as the neighbour's single 100 pt
        /// edge). Every other format property, and the row height policy, must equal the template
        /// exactly, and the shared bottom edge must equal the top edge of the row underneath, which
        /// proves the overwrite came from the neighbouring row rather than from a stray value.
        /// </summary>
        private static string CompareInsertedRowToTemplate(
            RowFormatSnapshot template,
            RowFormatSnapshot inserted,
            RowFormatSnapshot rowBelow,
            string label)
        {
            if (inserted.HeightRule != template.HeightRule
                || !string.Equals(inserted.Height, template.Height, StringComparison.Ordinal))
            {
                return label + " height policy differs from the template: template=[heightRule="
                    + template.HeightRule + ";height=" + template.Height + "] inserted=[heightRule="
                    + inserted.HeightRule + ";height=" + inserted.Height + "]";
            }

            if (inserted.Cells.Count != template.Cells.Count)
            {
                return label + " holds " + inserted.Cells.Count + " formatted cells while the template holds "
                    + template.Cells.Count;
            }

            for (var index = 0; index < inserted.Cells.Count; index++)
            {
                var actual = DescribeCellFormat(inserted.Cells[index], includeBottomBorder: false);
                var expected = DescribeCellFormat(template.Cells[index], includeBottomBorder: false);
                if (!string.Equals(actual, expected, StringComparison.Ordinal))
                {
                    return label + " cell " + (index + 1)
                        + " does not use the explicit template format (bottom border excluded because "
                        + "Word shares that edge with the row below).\n  template: " + expected
                        + "\n  inserted: " + actual;
                }

                if (rowBelow == null || index >= rowBelow.Cells.Count)
                {
                    continue;
                }

                var below = rowBelow.Cells[index];
                if (inserted.Cells[index].BorderBottomStyle != below.BorderTopStyle
                    || inserted.Cells[index].BorderBottomWidth != below.BorderTopWidth
                    || inserted.Cells[index].BorderBottomColor != below.BorderTopColor)
                {
                    return label + " cell " + (index + 1)
                        + " bottom border is neither the template's value nor the shared edge of the row below:"
                        + "\n  inserted bottom: " + inserted.Cells[index].BorderBottomStyle + "/"
                        + inserted.Cells[index].BorderBottomWidth + "/" + inserted.Cells[index].BorderBottomColor
                        + "\n  row below top:   " + below.BorderTopStyle + "/" + below.BorderTopWidth + "/"
                        + below.BorderTopColor;
                }
            }

            return null;
        }

        /// <summary>
        /// Compares a row with its earlier snapshot while excluding the horizontal edge it shares
        /// with the row below, and requires the new bottom border to be exactly the top border of
        /// that neighbouring row.
        ///
        /// Word stores a horizontal border edge on both neighbours, so inserting a row under the
        /// title row rewrites the title row's bottom border with the inserted row's top border
        /// (measured in TSG-09). That is a change of the shared edge, not a change of the row's own
        /// format, so it is attributed to the neighbour instead of being reported as title drift.
        /// </summary>
        private static string CompareRowFormatExceptSharedBottomEdge(
            RowFormatSnapshot before,
            RowFormatSnapshot after,
            RowFormatSnapshot rowBelow,
            string label)
        {
            if (before.HeightRule != after.HeightRule
                || !string.Equals(before.Height, after.Height, StringComparison.Ordinal))
            {
                return label + " height policy changed: before=[heightRule=" + before.HeightRule
                    + ";height=" + before.Height + "] after=[heightRule=" + after.HeightRule
                    + ";height=" + after.Height + "]";
            }

            if (before.Cells.Count != after.Cells.Count)
            {
                return label + " cell count changed: " + before.Cells.Count + " -> " + after.Cells.Count;
            }

            for (var index = 0; index < before.Cells.Count; index++)
            {
                var expected = DescribeCellFormat(before.Cells[index], includeBottomBorder: false);
                var actual = DescribeCellFormat(after.Cells[index], includeBottomBorder: false);
                if (!string.Equals(expected, actual, StringComparison.Ordinal))
                {
                    return label + " cell " + (index + 1)
                        + " format changed (bottom border excluded because Word shares that edge)."
                        + "\n  before: " + expected + "\n  after:  " + actual;
                }

                if (rowBelow == null || index >= rowBelow.Cells.Count)
                {
                    continue;
                }

                var below = rowBelow.Cells[index];
                if (after.Cells[index].BorderBottomStyle != below.BorderTopStyle
                    || after.Cells[index].BorderBottomWidth != below.BorderTopWidth
                    || after.Cells[index].BorderBottomColor != below.BorderTopColor)
                {
                    return label + " cell " + (index + 1)
                        + " bottom border is neither its previous value nor the shared edge of the row below:"
                        + "\n  before bottom:   " + before.Cells[index].BorderBottomStyle + "/"
                        + before.Cells[index].BorderBottomWidth + "/" + before.Cells[index].BorderBottomColor
                        + "\n  after bottom:    " + after.Cells[index].BorderBottomStyle + "/"
                        + after.Cells[index].BorderBottomWidth + "/" + after.Cells[index].BorderBottomColor
                        + "\n  row below top:   " + below.BorderTopStyle + "/" + below.BorderTopWidth + "/"
                        + below.BorderTopColor;
                }
            }

            return null;
        }

        private static void ApplyTemplateBorders(Cell cell)
        {
            var border = cell.Borders[WdBorderType.wdBorderTop];
            border.LineStyle = WdLineStyle.wdLineStyleSingle;
            border.LineWidth = WdLineWidth.wdLineWidth100pt;
            border.Color = WdColor.wdColorBlack;
        }

        /// <summary>
        /// Applies one captured border exactly. LineStyle first, because Word resets width and colour
        /// when the style changes; an absent border (wdLineStyleNone) has no width or colour to copy.
        /// Copying only the style left the inserted rows with Word's default border width, so the
        /// "inserted rows use the template format" assertion compared against a format the harness
        /// had never actually copied.
        /// </summary>
        private static void ApplyBorder(Border border, int lineStyle, int lineWidth, int color)
        {
            border.LineStyle = (WdLineStyle)lineStyle;
            if (lineStyle == (int)WdLineStyle.wdLineStyleNone)
            {
                return;
            }

            border.LineWidth = (WdLineWidth)lineWidth;
            border.Color = (WdColor)color;
        }

        /// <summary>Exact format-value snapshot for one row, used by the TSG-09 format assertions.</summary>
        private static RowFormatSnapshot CaptureRowFormat(Table table, int rowIndex)
        {
            return CaptureRowFormat(table.Rows[rowIndex]);
        }

        /// <summary>Exact format-value snapshot for one row object, safe against index shifts.</summary>
        private static RowFormatSnapshot CaptureRowFormat(Row row)
        {
            var snapshot = new RowFormatSnapshot
            {
                HeightRule = (int)row.HeightRule,
                Height = row.Height.ToString("0.###", CultureInfo.InvariantCulture),
                Cells = new List<CellFormat>(),
            };

            foreach (var item in row.Cells)
            {
                snapshot.Cells.Add(CaptureCellFormat((Cell)item));
            }

            return snapshot;
        }

        /// <summary>Structured row format, so a comparison can exclude one shared edge field.</summary>
        private sealed class RowFormatSnapshot
        {
            public int HeightRule { get; set; }
            public string Height { get; set; }
            public List<CellFormat> Cells { get; set; }

            public string Describe()
            {
                var builder = new StringBuilder();
                builder.Append("heightRule=").Append(HeightRule);
                builder.Append(";height=").Append(Height);
                builder.Append(";cells=");
                foreach (var format in Cells)
                {
                    builder.Append('{').Append(DescribeCellFormat(format)).Append('}');
                }

                return builder.ToString();
            }
        }

        private static string DescribeCellFormat(CellFormat format)
        {
            return DescribeCellFormat(format, includeBottomBorder: true);
        }

        private static string DescribeCellFormat(CellFormat format, bool includeBottomBorder)
        {
            var builder = new StringBuilder();
            builder.Append("align=").Append(format.ParagraphAlignment);
            builder.Append(",shadeBg=").Append(format.ShadingBackground);
            builder.Append(",shadeFg=").Append(format.ShadingForeground);
            builder.Append(",pad=").Append(format.TopPadding).Append('/').Append(format.BottomPadding)
                .Append('/').Append(format.LeftPadding).Append('/').Append(format.RightPadding);
            builder.Append(",borderT=").Append(format.BorderTopStyle).Append('/')
                .Append(format.BorderTopWidth).Append('/').Append(format.BorderTopColor);
            if (includeBottomBorder)
            {
                builder.Append(",borderB=").Append(format.BorderBottomStyle).Append('/')
                    .Append(format.BorderBottomWidth).Append('/').Append(format.BorderBottomColor);
            }

            builder.Append(",borderL=").Append(format.BorderLeftStyle).Append('/')
                .Append(format.BorderLeftWidth).Append('/').Append(format.BorderLeftColor);
            builder.Append(",borderR=").Append(format.BorderRightStyle).Append('/')
                .Append(format.BorderRightWidth).Append('/').Append(format.BorderRightColor);
            return builder.ToString();
        }

        // ---- undo record / Word plumbing -------------------------------------

        /// <summary>Wraps a block in one custom Word UndoRecord so it collapses to a single Undo unit.</summary>
        private static IDisposable CustomUndoRecord(GateContext ctx)
        {
            return new UndoRecordScope(ctx.Word);
        }

        private sealed class UndoRecordScope : IDisposable
        {
            private readonly Application _word;
            private readonly bool _started;

            public UndoRecordScope(Application word)
            {
                _word = word;
                _word.UndoRecord.StartCustomRecord(UndoRecordName);
                _started = true;
            }

            public void Dispose()
            {
                if (!_started)
                {
                    return;
                }

                try
                {
                    _word.UndoRecord.EndCustomRecord();
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException(
                        "EndCustomRecord failed; the custom UndoRecord could not be closed: " + ex.Message,
                        ex);
                }
            }
        }

        private static Application CreateWordApplication(bool visible)
        {
            Trace("CreateWordApplication: instantiating");
            var word = new Application();
            Trace("CreateWordApplication: instance created");
            word.Visible = visible;
            Trace("CreateWordApplication: visible=" + visible);
            word.DisplayAlerts = WdAlertLevel.wdAlertsNone;
            Trace("CreateWordApplication: alerts set");
            word.ScreenUpdating = false;
            Trace("CreateWordApplication: screenupdating set");

            try
            {
                // Proofing options are late-bound: the interop surface does not guarantee them and
                // they are not part of the gate.
                Trace("CreateWordApplication: proofing options");
                ComSet(word.Options, "CheckSpellingAsType", false);
                ComSet(word.Options, "CheckGrammarAsYouType", false);
                Trace("CreateWordApplication: proofing options set");
            }
            catch
            {
                // Optional: proofing options are not part of the gate and some builds lock them.
            }

            Trace("CreateWordApplication: done");
            return word;
        }

        private static string ReadWordVersion(Application word)
        {
            try
            {
                return word.Version ?? "unknown";
            }
            catch
            {
                return "unknown";
            }
        }

        private static void ReleaseComObject(object value)
        {
            if (value == null)
            {
                return;
            }

            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(value);
            }
            catch
            {
                // Best effort only.
            }
        }

        // ---- late-bound COM access ------------------------------------------
        //
        // The NuGet Microsoft.Office.Interop.Word PIA used by the sibling E2E projects does not
        // carry metadata for a few members that Word 16.0 exposes at runtime (notably
        // Application.Undo, Cell.VerticalMerge/HorizontalMerge, Field.Range and
        // Options.CheckSpellingAsType). Production code that embeds interop types can call them,
        // but a direct compile against this PIA cannot, so those members are reached through
        // IDispatch late binding instead. Every other call keeps using the typed model.

        /// <summary>Late-bound property read; returns null when the member does not exist.</summary>
        private static object ComGet(object target, string name)
        {
            if (target == null)
            {
                return null;
            }

            try
            {
                return target.GetType().InvokeMember(
                    name,
                    BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                    null,
                    target,
                    null);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>Late-bound property write; ignored when the member does not exist.</summary>
        private static void ComSet(object target, string name, object value)
        {
            if (target == null)
            {
                return;
            }

            try
            {
                target.GetType().InvokeMember(
                    name,
                    BindingFlags.SetProperty | BindingFlags.Public | BindingFlags.Instance,
                    null,
                    target,
                    new[] { value });
            }
            catch
            {
                // Member not present on this Word build: nothing to set.
            }
        }

        /// <summary>Late-bound method call; throws when the member does not exist.</summary>
        private static object ComInvoke(object target, string name, params object[] arguments)
        {
            if (target == null)
            {
                throw new ArgumentNullException(nameof(target));
            }

            return target.GetType().InvokeMember(
                name,
                BindingFlags.InvokeMethod | BindingFlags.Public | BindingFlags.Instance,
                null,
                target,
                arguments ?? Array.Empty<object>());
        }

        private static int ComGetInt(object target, string name, int fallback)
        {
            var value = ComGet(target, name);
            if (value == null)
            {
                return fallback;
            }

            try
            {
                return Convert.ToInt32(value, CultureInfo.InvariantCulture);
            }
            catch
            {
                return fallback;
            }
        }

        /// <summary>
        /// Performs exactly one Word undo.
        ///
        /// Word has no Application.Undo member: the PIA's _Application exposes only UndoRecord
        /// (verified by reflection over Microsoft.Office.Interop.Word, both via typeof(Application)
        /// and its base interfaces) and the live IDispatch name lookup for "Undo" fails with
        /// DISP_E_UNKNOWNNAME. Undo is Document-scoped ("Document.Undo method (Word)",
        /// _Document.Undo). Measured with -CaseId TSG-DIAG section E: one Document.Undo() reverts a
        /// whole custom UndoRecord (rows + columns) started on Application.UndoRecord, while without
        /// a custom record it reverts only the last primitive change. Every rollback case therefore
        /// mutates inside CustomUndoRecord and then performs this single undo.
        /// </summary>
        private static void UndoOnce(Document document)
        {
            document.Undo();
        }

        /// <summary>
        /// Performs one undo and verifies that the whole pre-change fingerprint came back. Both a
        /// failing undo call and a fingerprint that did not return are reported as FAIL with
        /// rollback_verified=false.
        /// </summary>
        private static CaseOutcome VerifySingleUndo(
            GateContext ctx,
            Table table,
            TableFingerprint before,
            string operation)
        {
            string undoError = null;
            try
            {
                UndoOnce(ctx.Document);
            }
            catch (Exception ex)
            {
                undoError = Describe(ex);
            }

            var after = TableFingerprint.Capture(table, ctx.Document);
            if (undoError != null)
            {
                return new CaseOutcome
                {
                    Status = "FAIL",
                    Before = before,
                    After = after,
                    RollbackVerified = false,
                    Error = "one Document.Undo() failed for " + operation + ": " + undoError,
                };
            }

            var diff = before.Diff(after);
            if (diff != null)
            {
                return new CaseOutcome
                {
                    Status = "FAIL",
                    Before = before,
                    After = after,
                    RollbackVerified = false,
                    Error = "one Document.Undo() did not restore the pre-change fingerprint after "
                        + operation + "; " + diff,
                };
            }

            return new CaseOutcome
            {
                Status = "PASS",
                Before = before,
                After = after,
                RollbackVerified = true,
                Error = null,
            };
        }

        // ---- report plumbing --------------------------------------------------

        private static void WriteReportJson(SortedDictionary<string, object> report)
        {
            var json = SimpleJson.Serialize(report);
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine(json);
        }

        private static void WriteReportFile(SortedDictionary<string, object> report, string repoRoot)
        {
            var caseId = GetString(report, "case_id");
            if (string.IsNullOrWhiteSpace(caseId))
            {
                return;
            }

            // Only the contracted gate cases produce per-case reports; diagnostic runs must
            // never add files to reports/.
            if (!StrictColumnCases.Contains(caseId)
                && !OwnedRowCases.Contains(caseId)
                && !ContinuationCases.Contains(caseId)
                && !SingleCellTopologyCases.Contains(caseId))
            {
                return;
            }

            var directory = Path.Combine(repoRoot, "reports");
            Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, "table-structure-gate-" + caseId.ToLowerInvariant() + ".json");
            File.WriteAllText(path, SimpleJson.Serialize(report) + Environment.NewLine, new UTF8Encoding(false));
        }

        private static string GetString(IDictionary<string, object> report, string key)
        {
            return report.TryGetValue(key, out var value) ? value as string : null;
        }

        private static string ReadGitCommit(string repoRoot)
        {
            try
            {
                var startInfo = new ProcessStartInfo
                {
                    FileName = "git",
                    Arguments = "rev-parse HEAD",
                    WorkingDirectory = repoRoot,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };

                using (var process = Process.Start(startInfo))
                {
                    if (process == null)
                    {
                        return null;
                    }

                    var output = process.StandardOutput.ReadToEnd();
                    process.StandardError.ReadToEnd();
                    process.WaitForExit(15000);
                    if (process.ExitCode != 0)
                    {
                        return null;
                    }

                    return output.Trim();
                }
            }
            catch
            {
                return null;
            }
        }

        private static string CellText(TableFingerprint fingerprint, int row, int column)
        {
            var slot = (row - 1) * fingerprint.ColumnCount + (column - 1);
            if (slot < 0 || slot >= fingerprint.CellTexts.Length)
            {
                return null;
            }

            return fingerprint.CellTexts[slot];
        }

        // ---- argument parsing -------------------------------------------------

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

            map.TryGetValue("CaseId", out var caseId);
            map.TryGetValue("CaseIds", out var caseIds);
            if (string.IsNullOrWhiteSpace(caseId) && string.IsNullOrWhiteSpace(caseIds))
            {
                return null;
            }

            var visible = false;
            if (map.TryGetValue("Visible", out var visibleText))
            {
                visible = string.Equals(visibleText, "true", StringComparison.OrdinalIgnoreCase);
            }

            return new Options
            {
                CaseId = caseId,
                CaseIds = caseIds,
                RepoRoot = Path.GetFullPath(repoRoot),
                Visible = visible,
            };
        }

        private sealed class Options
        {
            public string CaseId { get; set; }
            public string CaseIds { get; set; }
            public string RepoRoot { get; set; }
            public bool Visible { get; set; }

            public string[] ResolveCaseIds()
            {
                if (!string.IsNullOrWhiteSpace(CaseIds))
                {
                    return CaseIds.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries)
                        .Where(item => !string.IsNullOrWhiteSpace(item))
                        .ToArray();
                }

                return new[] { CaseId };
            }
        }

        // ---- result types -----------------------------------------------------

        private sealed class GateContext
        {
            public Application Word { get; set; }
            public Document Document { get; set; }
            public string ImagePath { get; set; }
            public string CaseId { get; set; }
            public string RepoRoot { get; set; }
        }

        private sealed class CaseOutcome
        {
            public string Status { get; set; }
            public TableFingerprint Before { get; set; }
            public TableFingerprint After { get; set; }
            public bool RollbackVerified { get; set; }
            public string Error { get; set; }

            /// <summary>Additional report fields (TSG-15/TSG-16 production-verdict evidence).</summary>
            public SortedDictionary<string, object> Extra { get; set; }

            public static CaseOutcome Success(TableFingerprint before, TableFingerprint after, bool rollbackVerified)
            {
                return new CaseOutcome
                {
                    Status = "PASS",
                    Before = before,
                    After = after,
                    RollbackVerified = rollbackVerified,
                    Error = null,
                };
            }

            public static CaseOutcome Failure(TableFingerprint before, TableFingerprint after, string error)
            {
                return new CaseOutcome
                {
                    Status = "FAIL",
                    Before = before,
                    After = after,
                    RollbackVerified = false,
                    Error = error,
                };
            }
        }
    }
}
