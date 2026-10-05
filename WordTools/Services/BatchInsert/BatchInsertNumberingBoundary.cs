using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
using WordRange = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services
{
    /// <summary>Tracks live Word ranges so inserted rows cannot turn new targets into old protected items.</summary>
    internal sealed class BatchInsertNumberingBoundary
    {
        private sealed class Item
        {
            internal WordRange Range;
            internal WdListType Type;
            internal string Label;
            internal int Value;
            internal bool PassiveTemplate;
            internal string Location;
        }
        private readonly List<Item> _items = new List<Item>();
        internal List<string> PassiveChanges { get; } = new List<string>();

        internal static bool TryCapture(BatchInsertContext context, BatchInsertPlan plan, out string error)
        {
            error = null;
            try
            {
                var boundary = new BatchInsertNumberingBoundary();
                var targets = new List<Tuple<int, int>>();
                int inserted = 0;
                int insertionPoint = int.MaxValue;
                foreach (var insertion in plan.RowInsertions)
                {
                    inserted += insertion.Count;
                    insertionPoint = Math.Min(insertionPoint, insertion.BeforeRowIndex);
                }
                // Plan coordinates are final coordinates. Only bind targets which existed before insertion.
                foreach (var target in plan.NumberingCleanupTargets)
                {
                    int oldRow = target.RowIndex;
                    if (oldRow >= insertionPoint && oldRow < insertionPoint + inserted) continue;
                    if (oldRow >= insertionPoint + inserted) oldRow -= inserted;
                    if (oldRow > context.Table.Rows.Count) continue;
                    if (target.Role == PlannedNumberingCellRole.Title)
                    {
                        // All physical title cells are owned. Logical columns disappear after an earlier merge.
                        if (target.ColumnIndex == 1)
                            foreach (Cell cell in context.Table.Rows[oldRow].Cells)
                            {
                                string text;
                                if (!TryValidateTargetCell(cell, target.Role, out text, out error)) return false;
                                var ownedRange = cell.Range;
                                targets.Add(Tuple.Create(ownedRange.Start, ownedRange.End));
                            }
                        continue;
                    }
                    var targetCell = context.Table.Cell(oldRow, target.ColumnIndex);
                    string targetText;
                    if (!TryValidateTargetCell(targetCell, target.Role, out targetText, out error)) return false;
                    var targetRange = targetCell.Range;
                    targets.Add(Tuple.Create(targetRange.Start, targetRange.End));
                }
                var document = context.Table.Range.Document;
                foreach (Paragraph paragraph in document.Paragraphs)
                {
                    WordRange range = paragraph.Range.Duplicate;
                    int paragraphStart = range.Start;
                    bool owned = false;
                    // Target extents are immutable numbers during this read-only capture. Avoid a COM
                    // property round-trip for every paragraph/target pair on large photo batches.
                    foreach (var target in targets)
                        if (paragraphStart >= target.Item1 && paragraphStart < target.Item2) { owned = true; break; }
                    if (owned || range.ListFormat.ListType == WdListType.wdListNoNumbering) continue;
                    bool passive = false;
                    string location = "position " + range.Start;
                    if (range.Start >= context.Table.Range.Start && range.Start < context.Table.Range.End)
                    {
                        Cell cell = range.Cells[1];
                        location = "R" + cell.RowIndex + "C" + cell.ColumnIndex;
                        passive = IsProvenEmpty(context.Table, cell);
                    }
                    // Exclude the final marker. Word keeps this range attached to the old paragraph as rows move.
                    range.SetRange(range.Start, Math.Max(range.Start, range.End - 1));
                    boundary._items.Add(new Item { Range = range, Type = range.ListFormat.ListType,
                        Label = range.ListFormat.ListString, Value = range.ListFormat.ListValue,
                        PassiveTemplate = passive, Location = location });
                }
                context.NumberingBoundary = boundary;
                return true;
            }
            catch (Exception ex) { error = "Cannot capture protected numbering: " + ex.Message; return false; }
        }

        internal bool TryVerify(out string error)
        {
            error = null;
            try
            {
                foreach (var item in _items)
                {
                    var list = item.Range.ListFormat;
                    if (list.ListType == item.Type && list.ListValue == item.Value && list.ListString == item.Label) continue;
                    string change = string.Format("{0}: expected {1}/{2}/{3}; actual {4}/{5}/{6}",
                        item.Location, item.Type, item.Label, item.Value, list.ListType, list.ListString, list.ListValue);
                    if (item.PassiveTemplate) { PassiveChanges.Add(change); continue; }
                    error = "Protected outside numbering changed: " + change;
                    return false;
                }
                return true;
            }
            catch (Exception ex) { error = "Cannot verify protected numbering: " + ex.Message; return false; }
        }

        // Empty is a positive proof. Unknown object counts or a paired image make this a protected item.
        internal static bool IsProvenEmpty(Table table, Cell cell)
        {
            if (!IsPhysicallyEmpty(cell)) return false;
            if (cell.RowIndex > 1)
            {
                Cell preceding = table.Cell(cell.RowIndex - 1, cell.ColumnIndex);
                if (preceding.Range.InlineShapes.Count != 0) return false;
                foreach (Shape shape in preceding.Range.Document.Shapes)
                    if (shape.Anchor.Start >= preceding.Range.Start && shape.Anchor.Start < preceding.Range.End) return false;
            }
            return true;
        }

        private static bool IsPhysicallyEmpty(Cell cell)
        {
            WordRange range = cell.Range;
            if (TableCellInspector.NormalizeText(range.Text).Length != 0 || range.InlineShapes.Count != 0
                || range.Fields.Count != 0 || range.ContentControls.Count != 0 || range.Bookmarks.Count != 0
                || range.Comments.Count != 0 || range.Revisions.Count != 0 || cell.Tables.Count != 0) return false;
            foreach (Shape shape in range.Document.Shapes)
                if (shape.Anchor.Start >= range.Start && shape.Anchor.Start < range.End) return false;
            return true;
        }

        private static bool IsProvenEmptyTitle(BatchInsertContext context, Cell cell)
        {
            if (!IsPhysicallyEmpty(cell)) return false;
            // Photo adjacency protects an existing native caption label, not every blank title target.
            // Newly appended rows may inherit list formatting; their empty cells belong to this operation.
            return context.OwnedRowIndices.Contains(cell.RowIndex)
                || cell.Range.ListFormat.ListType == WdListType.wdListNoNumbering
                || IsProvenEmpty(context.Table, cell);
        }

        internal static bool TryCleanup(BatchInsertContext context, BatchInsertPlan plan, bool titlesOnly, out string error, Action beforeMutation = null)
        {
            error = null;
            try
            {
                var explicitTargets = new HashSet<string>();
                foreach (var target in plan.NumberingCleanupTargets)
                {
                    explicitTargets.Add(target.RowIndex + ":" + target.ColumnIndex);
                    if ((target.Role == PlannedNumberingCellRole.Title) != titlesOnly) continue;
                    if (titlesOnly)
                    {
                        if (target.ColumnIndex != 1) continue;
                        foreach (Cell cell in context.Table.Rows[target.RowIndex].Cells)
                        {
                            string titleText;
                            if (!TryValidateTargetCell(cell, target.Role, out titleText, out error)) return false;
                            if (!IsProvenEmptyTitle(context, cell))
                            { error = "Title target is not a proven empty physical cell."; return false; }
                            if (!TableNumberingService.TryRemoveListNumberingFromCell(cell, out error, beforeMutation)) return false;
                        }
                        continue;
                    }
                    var snapshot = TableCellInspector.InspectCell(context.Table, target.RowIndex, target.ColumnIndex);
                    var targetCell = context.Table.Cell(target.RowIndex, target.ColumnIndex);
                    string targetText;
                    if (!TryValidateTargetCell(targetCell, target.Role, out targetText, out error)) return false;
                    if (snapshot.IsProtectedObject)
                    {
                        error = string.Format("R{0}C{1}: protected cleanup target ({2})", target.RowIndex, target.ColumnIndex, snapshot.Kind);
                        return false;
                    }
                    if (!TableNumberingService.TryRemoveListNumberingFromCell(
                        targetCell, out error, beforeMutation))
                    {
                        error = string.Format("R{0}C{1}: {2}", target.RowIndex, target.ColumnIndex, error);
                        return false;
                    }
                }
                if (!titlesOnly)
                    foreach (int row in context.OwnedRowIndices)
                        for (int col = 1; col <= plan.RequiredColumnCount; col++)
                        {
                            if (explicitTargets.Contains(row + ":" + col)) continue;
                            Cell cell = context.Table.Cell(row, col);
                            string unusedText;
                            if (!TryValidateTargetCell(cell, PlannedNumberingCellRole.UnusedOwnedCell, out unusedText, out error)) return false;
                            if (!IsProvenEmpty(context.Table, cell)) continue;
                            if (!TableNumberingService.TryRemoveListNumberingFromCell(cell, out error, beforeMutation)) return false;
                        }
                return true;
            }
            catch (Exception ex) { error = "Numbering cleanup failed: " + ex.Message; return false; }
        }

        /// <summary>Operation-scoped strict guard. Legacy inspector's best-effort zero counts cannot authorize writes.
        /// No field ownership provenance is carried by a batch plan, so even SEQ is conservatively refused.
        /// This leaves arbitrary fields and their visible results intact instead of guessing that they are photo captions.</summary>
        internal static bool TryValidateTargetCell(Cell cell, PlannedNumberingCellRole role, out string text, out string error)
        {
            text = null;
            error = null;
            string location = "target";
            try
            {
                if (cell == null) { error = "Target cell is null."; return false; }
                location = "R" + cell.RowIndex + "C" + cell.ColumnIndex;
                WordRange range = cell.Range;
                // Read every required property directly. A failure in any read refuses the target;
                // never substitute empty text or zero for inaccessible objects.
                text = TableCellInspector.NormalizeText(range.Text);
                int bookmarks = range.Bookmarks.Count;
                int controls = range.ContentControls.Count;
                int comments = range.Comments.Count;
                int revisions = range.Revisions.Count;
                int fields = range.Fields.Count;
                int nested = cell.Tables.Count;
                int images = range.InlineShapes.Count;
                bool floating = false;
                int start = range.Start;
                int end = range.End;
                // ShapeRange throws for a normal cell without shapes. Document Shapes and readable
                // anchor positions provide positive evidence instead of catch-and-assume-zero.
                foreach (Shape shape in range.Document.Shapes)
                {
                    int anchor = shape.Anchor.Start;
                    if (anchor >= start && anchor < end) floating = true;
                }
                if (bookmarks != 0 || controls != 0 || comments != 0 || revisions != 0 || nested != 0)
                { error = location + ": protected object in planned target."; return false; }
                if (fields != 0)
                { error = location + ": field ownership is unproven; planned overwrite refused."; return false; }
                if (role != PlannedNumberingCellRole.Image && (images != 0 || floating))
                { error = location + ": image or anchored shape in non-image planned target."; return false; }
                return true;
            }
            catch (Exception ex) { error = location + ": strict target read failed: " + ex.Message; return false; }
        }
    }
}
