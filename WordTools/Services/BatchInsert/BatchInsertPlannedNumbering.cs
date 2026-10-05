using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services
{
    /// <summary>Writes and verifies only the numbering targets retained by actual image execution.</summary>
    internal static class BatchInsertPlannedNumbering
    {
        internal static string GetPlannedDescription(BatchInsertPlan plan, int row, int column)
        {
            foreach (var write in plan.Descriptions)
                if (write.RowIndex == row && write.ColumnIndex == column) return write.Value;
            return string.Empty;
        }

        internal static string PlannedNumberText(string description, int number, int position)
        {
            description = TableCellInspector.CleanCellText(description ?? string.Empty);
            if (position == NumberingOptionsPolicy.PositionAfter && description.Length > 0)
                return description + "-" + number;
            return number + "." + (description.Length > 0 ? " " + description : string.Empty);
        }

        /// <summary>Fresh planned descriptions are authoritative: model numbers are never parsed as old numbering.</summary>
        internal static bool ApplyPlannedCellNumbering(Table table, int row, int col, Document document,
            bool native, WdParagraphAlignment alignment, int number, int position, string description, out string error, Action beforeMutation = null)
        {
            error = null;
            try
            {
                Cell cell = table.Cell(row, col);
                string originalText;
                if (!BatchInsertNumberingBoundary.TryValidateTargetCell(cell, PlannedNumberingCellRole.Description, out originalText, out error)) return false;
                if (!TableNumberingService.TryRemoveListNumberingFromCell(cell, out error, beforeMutation)) return false;
                if (native)
                {
                    if (document == null) { error = "文档为空，无法插入原生编号"; return false; }
                    var session = new NativeNumberingWriteSession(document, number, beforeMutation);
                    int expected;
                    if (!session.TryApply(cell, alignment, out expected, out error, preservePlannedText: true, beforeMutation: beforeMutation)) return false;
                }
                else
                {
                    WordRange range = cell.Range.Duplicate;
                    range.SetRange(range.Start, range.End - 1);
                    string value = PlannedNumberText(description, number, position);
                    beforeMutation?.Invoke();
                    range.Text = value;
                    range = cell.Range.Duplicate;
                    range.SetRange(range.Start, range.End - 1);
                    var paragraphFormat = range.ParagraphFormat;
                    beforeMutation?.Invoke();
                    paragraphFormat.Alignment = alignment;
                }
                return VerifyNumberedCell(cell, native, alignment, number, position, description, out error);
            }
            catch (Exception ex) { error = string.Format("R{0}C{1}: {2}", row, col, ex.Message); return false; }
        }

        internal static bool VerifyNumberedCell(Cell cell, bool native, WdParagraphAlignment alignment,
            int number, int position, string description, out string error)
        {
            error = null;
            WordRange range = cell.Range.Duplicate;
            range.SetRange(range.Start, range.End - 1);
            string actual = TableCellInspector.CleanCellText(range.Text);
            string expected = native ? TableCellInspector.CleanCellText(description) : PlannedNumberText(description, number, position);
            var type = range.ListFormat.ListType;
            bool format = native
                ? (type == WdListType.wdListSimpleNumbering || type == WdListType.wdListOutlineNumbering)
                    && range.ListFormat.ListValue == number
                : type == WdListType.wdListNoNumbering;
            if (format && actual == expected && range.ParagraphFormat.Alignment == alignment && range.Fields.Count == 0) return true;
            error = string.Format("R{0}C{1}: expected text [{2}], number {3}, native {4}, alignment {5}; actual [{6}], list {7}/{8}/{9}, alignment {10}, fields {11}",
                cell.RowIndex, cell.ColumnIndex, expected, number, native, alignment, actual, type,
                range.ListFormat.ListString, range.ListFormat.ListValue, range.ParagraphFormat.Alignment, range.Fields.Count);
            return false;
        }

        internal static bool VerifyPlannedNumbering(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            try
            {
                // The cursor advances only after successful, verified writes, so it also gives the retained sequence start.
                int count = 0;
                foreach (var write in plan.Numberings)
                    if (context.ImageExecution.ShouldWriteDescription(write.RowIndex, write.ColumnIndex)) count++;
                int number = context.CurrentNumber - count;
                var numbered = new HashSet<string>();
                foreach (var write in plan.Numberings)
                {
                    if (!context.ImageExecution.ShouldWriteDescription(write.RowIndex, write.ColumnIndex)) continue;
                    numbered.Add(write.RowIndex + ":" + write.ColumnIndex);
                    if (!VerifyNumberedCell(context.Table.Cell(write.RowIndex, write.ColumnIndex),
                        context.Request.Options.UseNativeNumbering, context.NumberAlignment, number++,
                        context.Request.Options.NumberPosition, GetPlannedDescription(plan, write.RowIndex, write.ColumnIndex), out error)) return false;
                }
                foreach (var target in plan.NumberingCleanupTargets)
                {
                    if (target.Role == PlannedNumberingCellRole.Title && target.ColumnIndex > 1) continue;
                    if (numbered.Contains(target.RowIndex + ":" + target.ColumnIndex)) continue;
                    var range = context.Table.Cell(target.RowIndex, target.ColumnIndex).Range.Duplicate;
                    range.SetRange(range.Start, range.End - 1);
                    if (range.ListFormat.ListType != WdListType.wdListNoNumbering)
                    { error = string.Format("R{0}C{1}: unnumbered role retains list numbering", target.RowIndex, target.ColumnIndex); return false; }
                }
                foreach (int row in context.OwnedRowIndices)
                    for (int col = 1; col <= plan.RequiredColumnCount; col++)
                    {
                        bool title = false;
                        foreach (var target in plan.NumberingCleanupTargets)
                            if (target.RowIndex == row && target.Role == PlannedNumberingCellRole.Title) { title = true; break; }
                        if (title) break;
                        Cell cell = context.Table.Cell(row, col);
                        if (BatchInsertNumberingBoundary.IsProvenEmpty(context.Table, cell)
                            && cell.Range.ListFormat.ListType != WdListType.wdListNoNumbering)
                        { error = string.Format("R{0}C{1}: owned empty cell retains list numbering", row, col); return false; }
                    }
                return true;
            }
            catch (Exception ex) { error = "Numbering postcondition unreadable: " + ex.Message; return false; }
        }

    }
}
