using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.Office.Interop.Word;

namespace TableStructureGateE2E
{
    /// <summary>
    /// Raised when a table cell cannot be traversed. A cell that throws must never be
    /// reported as empty/zero, so the whole gate case is downgraded to BLOCKED.
    /// </summary>
    internal sealed class FingerprintBlockedException : Exception
    {
        public FingerprintBlockedException(int rowIndex, int columnIndex, string stage, Exception inner)
            : base(string.Format(
                CultureInfo.InvariantCulture,
                "cell traversal blocked at row {0} column {1} during {2}: {3}: {4}",
                rowIndex,
                columnIndex,
                stage,
                inner.GetType().Name,
                inner.Message),
                inner)
        {
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            Stage = stage;
        }

        public int RowIndex { get; }

        public int ColumnIndex { get; }

        public string Stage { get; }
    }

    /// <summary>
    /// Structural + content fingerprint of a Word table, plus the readable width policy.
    /// One JSON-serializable object; compared field by field by <see cref="Diff"/>.
    /// </summary>
    internal sealed class TableFingerprint
    {
        // ---- identity -------------------------------------------------------
        public int TableIndex { get; set; }
        public int RowCount { get; set; }
        public int ColumnCount { get; set; }
        public int RangeStart { get; set; }
        public int RangeEnd { get; set; }
        public string RangeTextSample { get; set; }
        public int RowCountWidth { get; set; }
        public int MaxCellsInRow { get; set; }
        public int MinCellsInRow { get; set; }

        // ---- per-cell content (indexed by (row-1)*ColumnCount + (col-1)) -----
        public string[] CellTexts { get; set; }
        public string[] CellFieldCodes { get; set; }
        public int[] CellRowIndices { get; set; }
        public int[] CellColumnIndices { get; set; }
        public int[] CellWidths { get; set; }
        public int[] InlineShapeCounts { get; set; }
        public int[] FieldCounts { get; set; }
        public int[] BookmarkCounts { get; set; }
        public int[] ContentControlCounts { get; set; }
        public int[] CommentCounts { get; set; }
        public int[] RevisionCounts { get; set; }
        public int[] NestedTableCounts { get; set; }
        public int[] FloatingShapeAnchorStarts { get; set; }

        // ---- whole-table observations ---------------------------------------
        public int DocumentInlineShapeCount { get; set; }
        public int DocumentFieldCount { get; set; }
        public int DocumentBookmarkCount { get; set; }
        public int DocumentContentControlCount { get; set; }
        public int DocumentCommentCount { get; set; }
        public int DocumentRevisionCount { get; set; }
        public int DocumentFloatingShapeCount { get; set; }
        public int[] FloatingShapeAnchorStartsCreated { get; set; }
        public float[] RowHeights { get; set; }
        public string[] RowHeightRules { get; set; }
        public int[] RowHeadings { get; set; }
        public int[] ColumnWidths { get; set; }
        public int PreferredWidthType { get; set; }
        public int PreferredWidth { get; set; }
        public int RowsAllowBreakAcrossPages { get; set; }
        public int RowsAlignment { get; set; }
        public string WidthPolicy { get; set; }

        // ---- readability of the whole-table policy ---------------------------
        //
        // Word refuses per-row access through both Rows[i] and Cell.Row as soon as a vertical merge
        // exists (0x800A1767), and refuses Columns[i] as soon as a table has mixed cell widths
        // (0x800A1768, i.e. a horizontally merged row). Those refusals are recorded as explicit
        // unreadability: the readable collection-level/derived values are still captured and the
        // per-row arrays stay empty. An exception is never turned into a fabricated zero.

        /// <summary>False when Word refuses per-row height/rule/heading access for this table.</summary>
        public bool PerRowPolicyReadable { get; set; }

        /// <summary>Why the per-row policy is unavailable, when it is.</summary>
        public string RowPolicyNote { get; set; }

        /// <summary>Collection-level row height rule (readable even on a vertically merged table).</summary>
        public int TableRowHeightRule { get; set; }

        /// <summary>Collection-level row height (readable even on a vertically merged table).</summary>
        public int TableRowHeight { get; set; }

        /// <summary>Collection-level heading-format flag.</summary>
        public int TableRowHeadingFormat { get; set; }

        /// <summary>"columns" when Columns[i].Width was readable, "cells" when it was derived from cells.</summary>
        public string ColumnWidthSource { get; set; }

        /// <summary>True for slice/single-column views: whole-table geometry is not part of the view.</summary>
        public bool IsPartialView { get; set; }

        // ---- comparison ------------------------------------------------------

        /// <summary>
        /// Full comparison between two whole-table fingerprints: structure, content, formatting,
        /// geometry and document-level counts.
        ///
        /// Geometry is dropped automatically when either side is a slice view: a slice copy keeps
        /// the whole-table values it was taken from, and those legitimately move when rows or
        /// columns are inserted (the previous behaviour compared the table's own RangeEnd as if it
        /// were downstream content and produced false differences).
        /// </summary>
        public string Diff(TableFingerprint other)
        {
            return Compare(other, includeGeometry: !IsPartialView && !other.IsPartialView);
        }

        /// <summary>
        /// Content/format comparison used for slice views: structure, cell content, inline and
        /// floating content markers, relative cell positions and the per-row height policy.
        /// Whole-table geometry (table index/range, document offsets, column and cell widths,
        /// document-level collection counts) is excluded because it shifts by design when content is
        /// inserted ahead of the compared slice.
        /// </summary>
        public string DiffSlice(TableFingerprint other)
        {
            return Compare(other, includeGeometry: false);
        }

        public bool Equivalent(TableFingerprint other)
        {
            return Diff(other) == null;
        }

        private string Compare(TableFingerprint other, bool includeGeometry)
        {
            if (other == null)
            {
                return "other fingerprint is null";
            }

            var fields = new List<(string Name, object Left, object Right)>
            {
                ("RowCount", RowCount, other.RowCount),
                ("ColumnCount", ColumnCount, other.ColumnCount),
                ("CellTexts", CellTexts, other.CellTexts),
                ("CellFieldCodes", CellFieldCodes, other.CellFieldCodes),
                ("CellRowIndices", CellRowIndices, other.CellRowIndices),
                ("CellColumnIndices", CellColumnIndices, other.CellColumnIndices),
                ("InlineShapeCounts", InlineShapeCounts, other.InlineShapeCounts),
                ("FieldCounts", FieldCounts, other.FieldCounts),
                ("BookmarkCounts", BookmarkCounts, other.BookmarkCounts),
                ("ContentControlCounts", ContentControlCounts, other.ContentControlCounts),
                ("CommentCounts", CommentCounts, other.CommentCounts),
                ("RevisionCounts", RevisionCounts, other.RevisionCounts),
                ("NestedTableCounts", NestedTableCounts, other.NestedTableCounts),
                ("FloatingShapeAnchorStarts", FloatingShapeAnchorStarts, other.FloatingShapeAnchorStarts),
                ("PerRowPolicyReadable", PerRowPolicyReadable, other.PerRowPolicyReadable),
                ("RowHeights", RowHeights, other.RowHeights),
                ("RowHeightRules", RowHeightRules, other.RowHeightRules),
                ("RowHeadings", RowHeadings, other.RowHeadings),
            };

            if (includeGeometry)
            {
                fields.Add(("TablesCount", TableIndex, other.TableIndex));
                fields.Add(("TableRangeStart", RangeStart, other.RangeStart));
                fields.Add(("TableRangeEnd", RangeEnd, other.RangeEnd));
                fields.Add(("EqualityUnit", RowCountWidth, other.RowCountWidth));
                fields.Add(("CellWidths", CellWidths, other.CellWidths));
                fields.Add(("DocumentInlineShapeCount", DocumentInlineShapeCount, other.DocumentInlineShapeCount));
                fields.Add(("DocumentFieldCount", DocumentFieldCount, other.DocumentFieldCount));
                fields.Add(("DocumentBookmarkCount", DocumentBookmarkCount, other.DocumentBookmarkCount));
                fields.Add(("DocumentContentControlCount", DocumentContentControlCount, other.DocumentContentControlCount));
                fields.Add(("DocumentCommentCount", DocumentCommentCount, other.DocumentCommentCount));
                fields.Add(("DocumentRevisionCount", DocumentRevisionCount, other.DocumentRevisionCount));
                fields.Add(("DocumentShapeCount", DocumentFloatingShapeCount, other.DocumentFloatingShapeCount));
                fields.Add(("ShapeAnchorStartsCreated", FloatingShapeAnchorStartsCreated, other.FloatingShapeAnchorStartsCreated));
                fields.Add(("ColumnWidths", ColumnWidths, other.ColumnWidths));
                fields.Add(("ColumnWidthSource", ColumnWidthSource, other.ColumnWidthSource));
                fields.Add(("PreferredWidthType", PreferredWidthType, other.PreferredWidthType));
                fields.Add(("PreferredWidth", PreferredWidth, other.PreferredWidth));
                fields.Add(("RowsAllowBreakAcrossPages", RowsAllowBreakAcrossPages, other.RowsAllowBreakAcrossPages));
                fields.Add(("RowsAlignment", RowsAlignment, other.RowsAlignment));
                fields.Add(("TableRowHeightRule", TableRowHeightRule, other.TableRowHeightRule));
                fields.Add(("TableRowHeight", TableRowHeight, other.TableRowHeight));
                fields.Add(("TableRowHeadingFormat", TableRowHeadingFormat, other.TableRowHeadingFormat));
            }

            foreach (var field in fields)
            {
                if (!ValueEquals(field.Left, field.Right))
                {
                    return string.Format(
                        CultureInfo.InvariantCulture,
                        "first difference: {0} before=[{1}] after=[{2}]",
                        field.Name,
                        Describe(field.Left),
                        Describe(field.Right));
                }
            }

            return null;
        }

        /// <summary>Slice comparison helper: compares only rows [fromRow, toRow] (1-based, inclusive).</summary>
        public string DiffRows(TableFingerprint other, int fromRow, int toRow)
        {
            return Slice(fromRow, toRow).DiffSlice(other.Slice(fromRow, toRow));
        }

        /// <summary>Slice comparison helper for a single column across all rows.</summary>
        public string DiffColumn(TableFingerprint other, int column)
        {
            return SliceColumn(column).DiffSlice(other.SliceColumn(column));
        }

        public TableFingerprint SliceColumn(int column)
        {
            var stride = Math.Max(ColumnCount, 1);
            var copy = ShallowCopy();
            copy.IsPartialView = true;
            copy.ColumnCount = 1;
            copy.RowCountWidth = 1;
            copy.CellTexts = SelectColumn(CellTexts, column, stride);
            copy.CellFieldCodes = SelectColumn(CellFieldCodes, column, stride);
            copy.CellRowIndices = SelectColumn(CellRowIndices, column, stride);
            copy.CellWidths = SelectColumn(CellWidths, column, stride);
            copy.InlineShapeCounts = SelectColumn(InlineShapeCounts, column, stride);
            copy.FieldCounts = SelectColumn(FieldCounts, column, stride);
            copy.BookmarkCounts = SelectColumn(BookmarkCounts, column, stride);
            copy.ContentControlCounts = SelectColumn(ContentControlCounts, column, stride);
            copy.CommentCounts = SelectColumn(CommentCounts, column, stride);
            copy.RevisionCounts = SelectColumn(RevisionCounts, column, stride);
            copy.NestedTableCounts = SelectColumn(NestedTableCounts, column, stride);
            copy.FloatingShapeAnchorStarts = SelectColumn(FloatingShapeAnchorStarts, column, stride);

            // A single-column view has exactly one column, so every occupied cell sits in it.
            copy.CellColumnIndices = FillOccupied(CellColumnIndices, 1, column, stride);
            return copy;
        }

        /// <summary>
        /// Row slice [fromRow, toRow]. Per-cell arrays are cut with the column stride, per-row
        /// arrays with stride 1 (mixing the two strides silently returned whole arrays and produced
        /// false differences), and absolute row indices are re-based onto the slice.
        /// </summary>
        public TableFingerprint Slice(int fromRow, int toRow)
        {
            if (fromRow < 1 || toRow < fromRow)
            {
                throw new ArgumentOutOfRangeException(nameof(fromRow), "invalid row slice");
            }

            var width = ColumnCount;
            var rows = toRow - fromRow + 1;
            var copy = ShallowCopy();
            copy.IsPartialView = true;
            copy.RowCount = rows;
            copy.CellTexts = SelectCellRows(CellTexts, fromRow, toRow, width);
            copy.CellFieldCodes = SelectCellRows(CellFieldCodes, fromRow, toRow, width);
            copy.CellWidths = SelectCellRows(CellWidths, fromRow, toRow, width);
            copy.InlineShapeCounts = SelectCellRows(InlineShapeCounts, fromRow, toRow, width);
            copy.FieldCounts = SelectCellRows(FieldCounts, fromRow, toRow, width);
            copy.BookmarkCounts = SelectCellRows(BookmarkCounts, fromRow, toRow, width);
            copy.ContentControlCounts = SelectCellRows(ContentControlCounts, fromRow, toRow, width);
            copy.CommentCounts = SelectCellRows(CommentCounts, fromRow, toRow, width);
            copy.RevisionCounts = SelectCellRows(RevisionCounts, fromRow, toRow, width);
            copy.NestedTableCounts = SelectCellRows(NestedTableCounts, fromRow, toRow, width);
            copy.FloatingShapeAnchorStarts = SelectCellRows(FloatingShapeAnchorStarts, fromRow, toRow, width);
            copy.CellRowIndices = RebaseRows(SelectCellRows(CellRowIndices, fromRow, toRow, width), fromRow);
            copy.CellColumnIndices = SelectCellRows(CellColumnIndices, fromRow, toRow, width);
            copy.RowHeights = SelectValueRows(RowHeights, fromRow, toRow);
            copy.RowHeightRules = SelectValueRows(RowHeightRules, fromRow, toRow);
            copy.RowHeadings = SelectValueRows(RowHeadings, fromRow, toRow);
            return copy;
        }

        /// <summary>
        /// Column sub-range view [fromColumn, toColumn] with every row. Used to compare the
        /// pre-existing columns of a table after a column was appended, where a whole-row slice
        /// would compare grids of different widths.
        /// </summary>
        public TableFingerprint SliceColumns(int fromColumn, int toColumn)
        {
            if (fromColumn < 1 || toColumn < fromColumn)
            {
                throw new ArgumentOutOfRangeException(nameof(fromColumn), "invalid column slice");
            }

            var stride = Math.Max(ColumnCount, 1);
            var copy = ShallowCopy();
            copy.IsPartialView = true;
            copy.ColumnCount = toColumn - fromColumn + 1;
            copy.RowCountWidth = copy.ColumnCount;
            copy.CellTexts = SelectCellColumns(CellTexts, fromColumn, toColumn, stride);
            copy.CellFieldCodes = SelectCellColumns(CellFieldCodes, fromColumn, toColumn, stride);
            copy.CellWidths = SelectCellColumns(CellWidths, fromColumn, toColumn, stride);
            copy.InlineShapeCounts = SelectCellColumns(InlineShapeCounts, fromColumn, toColumn, stride);
            copy.FieldCounts = SelectCellColumns(FieldCounts, fromColumn, toColumn, stride);
            copy.BookmarkCounts = SelectCellColumns(BookmarkCounts, fromColumn, toColumn, stride);
            copy.ContentControlCounts = SelectCellColumns(ContentControlCounts, fromColumn, toColumn, stride);
            copy.CommentCounts = SelectCellColumns(CommentCounts, fromColumn, toColumn, stride);
            copy.RevisionCounts = SelectCellColumns(RevisionCounts, fromColumn, toColumn, stride);
            copy.NestedTableCounts = SelectCellColumns(NestedTableCounts, fromColumn, toColumn, stride);
            copy.FloatingShapeAnchorStarts = SelectCellColumns(FloatingShapeAnchorStarts, fromColumn, toColumn, stride);
            copy.CellRowIndices = SelectCellColumns(CellRowIndices, fromColumn, toColumn, stride);
            copy.CellColumnIndices = RebaseColumns(
                SelectCellColumns(CellColumnIndices, fromColumn, toColumn, stride), fromColumn);
            return copy;
        }

        /// <summary>Per-cell widths of one row, or an empty array when the row is outside the grid.</summary>
        public int[] RowCellWidths(int row)
        {
            var stride = Math.Max(ColumnCount, 1);
            var start = (row - 1) * stride;
            if (CellWidths == null || start < 0 || start + stride > CellWidths.Length)
            {
                return Array.Empty<int>();
            }

            var result = new int[stride];
            Array.Copy(CellWidths, start, result, 0, stride);
            return result;
        }

        private TableFingerprint ShallowCopy()
        {
            return (TableFingerprint)MemberwiseClone();
        }

        private static T[] SelectColumn<T>(T[] values, int column, int stride)
        {
            if (stride <= 0 || values == null || values.Length == 0)
            {
                return values ?? Array.Empty<T>();
            }

            var result = new List<T>();
            for (var index = column - 1; index < values.Length; index += stride)
            {
                result.Add(values[index]);
            }

            return result.ToArray();
        }

        /// <summary>
        /// Values of a single-column view: every slot of the selected column keeps its value, every
        /// other slot becomes the default (empty) value.
        /// </summary>
        private static int[] FillOccupied(int[] values, int filledValue, int column, int stride)
        {
            var result = SelectColumn(values, column, stride);
            for (var index = 0; index < result.Length; index++)
            {
                if (result[index] != 0)
                {
                    result[index] = filledValue;
                }
            }

            return result;
        }

        private static T[] SelectCellRows<T>(T[] values, int fromRow, int toRow, int width)
        {
            if (values == null || values.Length == 0)
            {
                return values ?? Array.Empty<T>();
            }

            if (width <= 0)
            {
                throw new InvalidOperationException("cannot slice a cell grid without a column count");
            }

            var start = (fromRow - 1) * width;
            var count = (toRow - fromRow + 1) * width;
            if (start < 0 || start + count > values.Length)
            {
                throw new InvalidOperationException(string.Format(
                    CultureInfo.InvariantCulture,
                    "row slice [{0},{1}] does not fit the {2}-value fingerprint grid",
                    fromRow,
                    toRow,
                    values.Length));
            }

            var result = new T[count];
            Array.Copy(values, start, result, 0, count);
            return result;
        }

        private static T[] SelectValueRows<T>(T[] values, int fromRow, int toRow)
        {
            if (values == null || values.Length == 0)
            {
                return values ?? Array.Empty<T>();
            }

            var start = fromRow - 1;
            if (start < 0 || start >= values.Length)
            {
                return Array.Empty<T>();
            }

            var count = Math.Min(toRow - fromRow + 1, values.Length - start);
            var result = new T[count];
            Array.Copy(values, start, result, 0, count);
            return result;
        }

        private static T[] SelectCellColumns<T>(T[] values, int fromColumn, int toColumn, int stride)
        {
            if (values == null || values.Length == 0)
            {
                return values ?? Array.Empty<T>();
            }

            if (stride <= 0)
            {
                throw new InvalidOperationException("cannot slice a cell grid without a column count");
            }

            var rows = values.Length / stride;
            var count = toColumn - fromColumn + 1;
            var result = new List<T>(rows * count);
            for (var row = 0; row < rows; row++)
            {
                for (var column = fromColumn; column <= toColumn; column++)
                {
                    result.Add(values[row * stride + (column - 1)]);
                }
            }

            return result.ToArray();
        }

        private static int[] RebaseRows(int[] rowIndices, int fromRow)
        {
            var result = new int[rowIndices.Length];
            for (var index = 0; index < rowIndices.Length; index++)
            {
                result[index] = rowIndices[index] > 0 ? rowIndices[index] - fromRow + 1 : 0;
            }

            return result;
        }

        private static int[] RebaseColumns(int[] columnIndices, int fromColumn)
        {
            var result = new int[columnIndices.Length];
            for (var index = 0; index < columnIndices.Length; index++)
            {
                result[index] = columnIndices[index] >= fromColumn
                    ? columnIndices[index] - fromColumn + 1
                    : 0;
            }

            return result;
        }

        private static bool ValueEquals(object left, object right)
        {
            if (ReferenceEquals(left, right))
            {
                return true;
            }

            if (left == null || right == null)
            {
                return false;
            }

            if (left is Array leftArray && right is Array rightArray)
            {
                if (leftArray.Length != rightArray.Length)
                {
                    return false;
                }

                for (var i = 0; i < leftArray.Length; i++)
                {
                    if (!ValueEquals(leftArray.GetValue(i), rightArray.GetValue(i)))
                    {
                        return false;
                    }
                }

                return true;
            }

            return left.Equals(right);
        }

        private static string Describe(object value)
        {
            if (value == null)
            {
                return "null";
            }

            if (value is Array array)
            {
                var builder = new StringBuilder();
                for (var i = 0; i < array.Length; i++)
                {
                    if (i > 0)
                    {
                        builder.Append(", ");
                    }

                    if (i >= 24)
                    {
                        builder.Append("... (total ").Append(array.Length).Append(')');
                        break;
                    }

                    builder.Append(Convert.ToString(array.GetValue(i), CultureInfo.InvariantCulture));
                }

                return builder.ToString();
            }

            return Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        // ---- capture ---------------------------------------------------------

        /// <summary>
        /// Progress trace to stderr. Enabled with WORDTOOLS_TSG_TRACE=1 so a COM hang inside the
        /// fingerprint traversal can be localized to the exact probe that stopped responding.
        /// </summary>
        internal static void Trace(string message)
        {
            if (!string.Equals(
                Environment.GetEnvironmentVariable("WORDTOOLS_TSG_TRACE"),
                "1",
                StringComparison.Ordinal))
            {
                return;
            }

            Console.Error.WriteLine("[tsg-fp] " + message);
            Console.Error.Flush();
        }

        /// <summary>
        /// Captures every observable structure/content fact about <paramref name="table"/>.
        /// Text normalization: Word terminates each cell with "\r\a" (and paragraph breaks are
        /// also "\r"). Normalizing those away would make the fingerprint blind to real content
        /// changes, so instead every control character is replaced by a stable visible marker:
        /// "\r" -> "|", "\n" -> "|", "\a"/"\x07" -> "^", "\x01" (inline-shape anchor) -> "&amp;",
        /// "\v" -> "/", "\t" -> "\t". Real text changes remain visible while Word's structural
        /// terminators stay comparable across inserts and Undo.
        /// </summary>
        public static TableFingerprint Capture(Table table, Document document)
        {
            if (table == null)
            {
                throw new FingerprintBlockedException(0, 0, "Capture", new ArgumentNullException(nameof(table)));
            }

            if (document == null)
            {
                throw new FingerprintBlockedException(0, 0, "Capture", new ArgumentNullException(nameof(document)));
            }

            var fingerprint = new TableFingerprint();

            // Table-level structural facts.
            Trace("table-index");
            fingerprint.TableIndex = SafeTableIndex(table, document);
            Trace("range");
            fingerprint.RangeStart = SafeRangeStart(table.Range);
            fingerprint.RangeEnd = SafeRangeEnd(table.Range);
            fingerprint.RangeTextSample = NormalizeText(SafeRangeText(table.Range));
            Trace("document-collections");
            fingerprint.DocumentInlineShapeCount = SafeCount(document.InlineShapes);
            fingerprint.DocumentFieldCount = SafeCount(document.Fields);
            fingerprint.DocumentBookmarkCount = SafeCount(document.Bookmarks);
            fingerprint.DocumentContentControlCount = SafeCount(document.ContentControls);
            Trace("document-comments");
            fingerprint.DocumentCommentCount = CountComments(document.Content as Range);
            Trace("document-revisions");
            fingerprint.DocumentRevisionCount = SafeCount(document.Revisions);
            Trace("document-shapes");
            fingerprint.DocumentFloatingShapeCount = SafeCount(document.Shapes);
            Trace("document-collections-done");

            // Enumerate the table's cells once. Merged cells collapse into a single entry, so
            // this is the only enumeration that does not throw on vertically merged tables.
            var cells = new List<Cell>();
            var cellRange = table.Range;
            Trace("enumerating cells");
            foreach (var item in cellRange.Cells)
            {
                cells.Add((Cell)item);
            }

            Trace("cells enumerated: " + cells.Count);

            var rowCount = SafeCount(table.Rows);
            var maxColumn = 1;
            var rowsObserved = new Dictionary<int, int>();
            var rowOrder = new List<int>();

            foreach (var cell in cells)
            {
                var row = SafeRowIndex(cell);
                var column = SafeColumnIndex(cell);
                if (column > maxColumn)
                {
                    maxColumn = column;
                }

                if (!rowsObserved.ContainsKey(row))
                {
                    rowsObserved[row] = 0;
                    rowOrder.Add(row);
                }

                rowsObserved[row] = rowsObserved[row] + 1;

                if (row > rowCount)
                {
                    rowCount = row;
                }
            }

            rowCount = Math.Max(rowCount, rowOrder.Count);
            fingerprint.RowCount = rowCount;
            fingerprint.ColumnCount = maxColumn;
            fingerprint.RowCountWidth = maxColumn;
            fingerprint.MaxCellsInRow = 0;
            fingerprint.MinCellsInRow = rowCount == 0 ? 0 : int.MaxValue;
            foreach (var row in rowOrder)
            {
                var count = rowsObserved[row];
                if (count > fingerprint.MaxCellsInRow)
                {
                    fingerprint.MaxCellsInRow = count;
                }

                if (count < fingerprint.MinCellsInRow)
                {
                    fingerprint.MinCellsInRow = count;
                }
            }

            if (fingerprint.MinCellsInRow == int.MaxValue)
            {
                fingerprint.MinCellsInRow = 0;
            }

            var width = Math.Max(fingerprint.ColumnCount, 1) * Math.Max(rowCount, 1);
            fingerprint.CellTexts = new string[width];
            fingerprint.CellFieldCodes = new string[width];
            fingerprint.CellRowIndices = new int[width];
            fingerprint.CellColumnIndices = new int[width];
            fingerprint.CellWidths = new int[width];
            fingerprint.InlineShapeCounts = new int[width];
            fingerprint.FieldCounts = new int[width];
            fingerprint.BookmarkCounts = new int[width];
            fingerprint.ContentControlCounts = new int[width];
            fingerprint.CommentCounts = new int[width];
            fingerprint.RevisionCounts = new int[width];
            fingerprint.NestedTableCounts = new int[width];
            fingerprint.FloatingShapeAnchorStarts = new int[width];

            var tableStart = fingerprint.RangeStart;
            var tableEnd = fingerprint.RangeEnd;
            var shapeAnchorStarts = new List<int>();
            var seenBookmarks = new HashSet<string>(StringComparer.Ordinal);

            foreach (var cell in cells)
            {
                var row = SafeRowIndex(cell);
                var column = SafeColumnIndex(cell);
                Trace("cell " + row + "," + column);
                var slot = (row - 1) * fingerprint.ColumnCount + (column - 1);
                if (slot < 0 || slot >= width)
                {
                    throw new FingerprintBlockedException(row, column, "slot-mapping",
                        new InvalidOperationException("cell slot outside fingerprint grid"));
                }

                fingerprint.CellRowIndices[slot] = row;
                fingerprint.CellColumnIndices[slot] = column;

                // cellRangeValue is captured outside the try blocks so the shape-anchor pass below
                // can reuse it without a second COM round-trip that could throw in a new way.
                Range cellRangeValue;
                try
                {
                    cellRangeValue = cell.Range;
                }
                catch (Exception ex)
                {
                    throw new FingerprintBlockedException(row, column, "range-access", Unwrap(ex));
                }

                try
                {
                    fingerprint.CellTexts[slot] = NormalizeText(SafeRangeText(cellRangeValue));
                    fingerprint.CellWidths[slot] = SafeFloatAsInt(() => cell.Width);
                    fingerprint.InlineShapeCounts[slot] = SafeCount(cellRangeValue.InlineShapes);
                    fingerprint.FieldCounts[slot] = SafeCount(cellRangeValue.Fields);
                    fingerprint.CellFieldCodes[slot] = JoinFieldCodes(cellRangeValue, tableStart, tableEnd);
                    fingerprint.ContentControlCounts[slot] = SafeCount(cellRangeValue.ContentControls);
                    fingerprint.NestedTableCounts[slot] = SafeCount(cellRangeValue.Tables);
                    fingerprint.CommentCounts[slot] = CountComments(cellRangeValue);
                    fingerprint.RevisionCounts[slot] = CountRevisions(cellRangeValue, document, tableStart, tableEnd);

                    var cellBookmarks = 0;
                    foreach (var item in cellRangeValue.Bookmarks)
                    {
                        var name = SafeBookmarkName((Bookmark)item);
                        if (seenBookmarks.Add(name))
                        {
                            cellBookmarks++;
                        }
                    }

                    fingerprint.BookmarkCounts[slot] = cellBookmarks;
                }
                catch (FingerprintBlockedException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new FingerprintBlockedException(row, column, "cell-capture", Unwrap(ex));
                }

                try
                {
                    var anchors = CollectShapeAnchorStarts(cellRangeValue, document, tableStart, tableEnd);
                    fingerprint.FloatingShapeAnchorStarts[slot] = anchors.Length;
                    shapeAnchorStarts.AddRange(anchors);
                }
                catch (Exception ex)
                {
                    throw new FingerprintBlockedException(row, column, "shape-anchor-capture", Unwrap(ex));
                }
            }

            shapeAnchorStarts.Sort();
            fingerprint.FloatingShapeAnchorStartsCreated = shapeAnchorStarts.ToArray();

            // Whole-table row policy read-back. The collection-level values stay readable even on a
            // vertically merged table, but per-row access through Rows[i] (and Cell.Row) is refused
            // with 0x800A1767, so the per-row arrays are only filled when Word really exposes them
            // and are otherwise left empty with an explicit unreadable marker.
            fingerprint.TableRowHeightRule = SafeIntAsInt(() => (int)table.Rows.HeightRule);
            fingerprint.TableRowHeight = SafeFloatAsInt(() => table.Rows.Height);
            fingerprint.TableRowHeadingFormat = SafeIntAsInt(() => table.Rows.HeadingFormat);
            fingerprint.RowsAllowBreakAcrossPages = SafeIntAsInt(() => table.Rows.AllowBreakAcrossPages);
            fingerprint.RowsAlignment = SafeIntAsInt(() => (int)table.Rows.Alignment);

            var heights = new List<float>();
            var rules = new List<string>();
            var headings = new List<int>();
            string rowPolicyError = null;
            for (var row = 1; row <= rowCount; row++)
            {
                var rowIndex = row;
                try
                {
                    var tableRow = table.Rows[rowIndex];
                    heights.Add(tableRow.Height);
                    rules.Add(((int)tableRow.HeightRule).ToString(CultureInfo.InvariantCulture));
                    headings.Add(tableRow.HeadingFormat);
                }
                catch (Exception ex)
                {
                    rowPolicyError = Unwrap(ex).Message;
                    break;
                }
            }

            if (rowPolicyError == null && heights.Count == rowCount)
            {
                fingerprint.PerRowPolicyReadable = true;
                fingerprint.RowHeights = heights.ToArray();
                fingerprint.RowHeightRules = rules.ToArray();
                fingerprint.RowHeadings = headings.ToArray();
            }
            else
            {
                fingerprint.PerRowPolicyReadable = false;
                fingerprint.RowHeights = Array.Empty<float>();
                fingerprint.RowHeightRules = Array.Empty<string>();
                fingerprint.RowHeadings = Array.Empty<int>();
                fingerprint.RowPolicyNote = "per-row height/rule/heading unavailable for this table: "
                    + (rowPolicyError ?? "incomplete per-row enumeration");
            }

            // Column policy read-back. Columns[i] is refused when the table has mixed cell widths
            // (0x800A1768) while Cell.Width stays readable, so the per-column widths are then derived
            // from real cell measurements instead of being dropped or zeroed.
            var columnWidths = new List<int>();
            var columnsReadable = true;
            for (var column = 1; column <= fingerprint.ColumnCount; column++)
            {
                var localColumn = column;
                var columnWidth = SafeFloatAsInt(() => table.Columns[localColumn].Width);
                if (columnWidth == int.MinValue)
                {
                    columnsReadable = false;
                    break;
                }

                columnWidths.Add(columnWidth);
            }

            if (columnsReadable && columnWidths.Count == fingerprint.ColumnCount)
            {
                fingerprint.ColumnWidthSource = "columns";
                fingerprint.ColumnWidths = columnWidths.ToArray();
            }
            else
            {
                fingerprint.ColumnWidthSource = "cells";
                fingerprint.ColumnWidths = DeriveColumnWidthsFromCells(fingerprint);
            }

            fingerprint.PreferredWidthType = SafeIntAsInt(() => (int)table.PreferredWidthType);
            fingerprint.PreferredWidth = SafeFloatAsInt(() => table.PreferredWidth);
            fingerprint.WidthPolicy = BuildWidthPolicy(fingerprint);

            return fingerprint;
        }

        /// <summary>
        /// Per-column widths derived from the narrowest cell reported for each column. Used only when
        /// Word refuses Columns[i]; the values are real cell measurements, and the narrowest cell
        /// excludes cells widened by a horizontal merge.
        /// </summary>
        private static int[] DeriveColumnWidthsFromCells(TableFingerprint fingerprint)
        {
            var widths = new int[Math.Max(fingerprint.ColumnCount, 0)];
            for (var column = 0; column < widths.Length; column++)
            {
                widths[column] = int.MinValue;
            }

            if (fingerprint.CellColumnIndices == null || fingerprint.CellWidths == null)
            {
                return widths;
            }

            for (var slot = 0; slot < fingerprint.CellColumnIndices.Length && slot < fingerprint.CellWidths.Length; slot++)
            {
                var column = fingerprint.CellColumnIndices[slot];
                var width = fingerprint.CellWidths[slot];
                if (column < 1 || column > widths.Length || width == int.MinValue || width <= 0)
                {
                    continue;
                }

                var index = column - 1;
                widths[index] = widths[index] == int.MinValue
                    ? width
                    : Math.Min(widths[index], width);
            }

            return widths;
        }

        /// <summary>
        /// A flat, exact string fingerprint of the observable width/height policy.
        ///
        /// The policy must be invariant to how many rows the table has: inserting continuation rows
        /// adds per-row and per-cell entries, so comparing those arrays element by element reported
        /// a policy change where only the row count had grown. Each per-row array is therefore
        /// reduced to the set of distinct observed values (the policy); the pre-existing rows are
        /// compared exactly and separately by the caller.
        /// </summary>
        public static string BuildWidthPolicy(TableFingerprint fingerprint)
        {
            var builder = new StringBuilder();
            builder.Append("preferredWidthType=").Append(fingerprint.PreferredWidthType);
            builder.Append(";preferredWidth=").Append(fingerprint.PreferredWidth);
            builder.Append(";rowsAllowBreakAcrossPages=").Append(fingerprint.RowsAllowBreakAcrossPages);
            builder.Append(";rowsAlignment=").Append(fingerprint.RowsAlignment);
            builder.Append(";columnWidthSource=").Append(fingerprint.ColumnWidthSource);
            builder.Append(";columns=[");
            for (var i = 0; i < fingerprint.ColumnWidths.Length; i++)
            {
                if (i > 0)
                {
                    builder.Append(',');
                }

                builder.Append(fingerprint.ColumnWidths[i]);
            }

            builder.Append("];perRowPolicyReadable=").Append(fingerprint.PerRowPolicyReadable ? 1 : 0);
            builder.Append(";tableRowHeightRule=").Append(fingerprint.TableRowHeightRule);
            builder.Append(";tableRowHeight=").Append(fingerprint.TableRowHeight);
            builder.Append(";tableRowHeadingFormat=").Append(fingerprint.TableRowHeadingFormat);
            builder.Append(";rowHeightRuleSet=[")
                .Append(string.Join(",", DistinctSorted(fingerprint.RowHeightRules)))
                .Append(']');
            builder.Append(";rowHeightSet=[")
                .Append(string.Join(
                    ",",
                    DistinctSorted(
                        (fingerprint.RowHeights ?? Array.Empty<float>())
                        .Select(value => value.ToString("0.###", CultureInfo.InvariantCulture))
                        .ToArray())))
                .Append(']');
            return builder.ToString();
        }

        private static string[] DistinctSorted(string[] values)
        {
            if (values == null || values.Length == 0)
            {
                return Array.Empty<string>();
            }

            return values.Distinct(StringComparer.Ordinal).OrderBy(value => value, StringComparer.Ordinal).ToArray();
        }

        /// <summary>
        /// Compact, JSON-serializable evidence block for the per-case report. Without it the report
        /// only carried the type name of the fingerprint object, which is not checkable evidence.
        /// </summary>
        public SortedDictionary<string, object> ToEvidence()
        {
            var evidence = new SortedDictionary<string, object>(StringComparer.Ordinal)
            {
                ["row_count"] = RowCount,
                ["column_count"] = ColumnCount,
                ["table_index"] = TableIndex,
                ["range_start"] = RangeStart,
                ["range_end"] = RangeEnd,
                ["cell_texts"] = CellTexts ?? Array.Empty<string>(),
                ["cell_row_indices"] = CellRowIndices ?? Array.Empty<int>(),
                ["cell_column_indices"] = CellColumnIndices ?? Array.Empty<int>(),
                ["cell_widths"] = CellWidths ?? Array.Empty<int>(),
                ["inline_shape_counts"] = InlineShapeCounts ?? Array.Empty<int>(),
                ["field_codes"] = CellFieldCodes ?? Array.Empty<string>(),
                ["per_row_policy_readable"] = PerRowPolicyReadable,
                ["row_heights"] = RowHeights ?? Array.Empty<float>(),
                ["row_height_rules"] = RowHeightRules ?? Array.Empty<string>(),
                ["column_widths"] = ColumnWidths ?? Array.Empty<int>(),
                ["column_width_source"] = ColumnWidthSource,
                ["preferred_width_type"] = PreferredWidthType,
                ["preferred_width"] = PreferredWidth,
                ["width_policy"] = WidthPolicy,
                ["document_inline_shape_count"] = DocumentInlineShapeCount,
                ["document_field_count"] = DocumentFieldCount,
            };

            if (!PerRowPolicyReadable)
            {
                // Unreadable, not empty: the reason travels with the evidence.
                evidence["row_policy_note"] = RowPolicyNote;
            }

            return evidence;
        }

        /// <summary>
        /// Text normalization. See <see cref="Capture"/> for the marker rationale: markers keep
        /// the comparison sensitive to real content changes while collapsing Word's structural
        /// cell terminators into a stable form.
        /// </summary>
        public static string NormalizeText(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return value ?? string.Empty;
            }

            var builder = new StringBuilder(value.Length);
            foreach (var ch in value)
            {
                switch (ch)
                {
                    case '\u0001':
                        builder.Append('&');
                        break;
                    case '\r':
                    case '\n':
                        builder.Append('|');
                        break;
                    case '\u0007':
                        builder.Append('^');
                        break;
                    case '\v':
                        builder.Append('/');
                        break;
                    default:
                        builder.Append(ch);
                        break;
                }
            }

            return builder.ToString();
        }

        // ---- safe COM accessors ---------------------------------------------

        private static Exception Unwrap(Exception ex)
        {
            return ex is TargetInvocationException invocation && invocation.InnerException != null
                ? invocation.InnerException
                : ex;
        }

        /// <summary>
        /// Late-bound property read.
        ///
        /// COM-imported classes implement their interface members explicitly, so
        /// <c>type.GetProperty(name)</c> on the runtime type of a Word collection returns null even
        /// though the member exists (this silently reported every document/collection count as 0).
        /// IDispatch is therefore consulted first; only DISP_E_UNKNOWNNAME / DISP_E_MEMBERNOTFOUND
        /// (the member genuinely is not exposed by this object model) produce null. Any other failure
        /// means the member exists but could not be read, which is rethrown so a caller can mark the
        /// cell/case as blocked instead of treating the value as empty.
        /// </summary>
        private static object GetPropertyValue(object target, string name)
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
            catch (Exception ex)
            {
                var unwrapped = Unwrap(ex);
                if (unwrapped is MissingMemberException || IsMissingMember(unwrapped))
                {
                    return null;
                }

                throw;
            }
        }

        /// <summary>DISP_E_UNKNOWNNAME (0x80020006) / DISP_E_MEMBERNOTFOUND (0x80020003).</summary>
        private static bool IsMissingMember(Exception ex)
        {
            if (!(ex is System.Runtime.InteropServices.COMException comException))
            {
                return false;
            }

            var code = comException.HResult & 0xFFFF;
            return code == 0x0006 || code == 0x0003;
        }

        private static int SafeCount(object collection)
        {
            if (collection == null)
            {
                return 0;
            }

            if (collection is ICollection genericCollection)
            {
                return genericCollection.Count;
            }

            var count = GetPropertyValue(collection, "Count");
            if (count == null)
            {
                // The collection exists, so a missing Count means the count is unreadable: that must
                // never be reported as an empty collection.
                throw new InvalidOperationException(
                    "collection count is not readable for " + collection.GetType().FullName);
            }

            return Convert.ToInt32(count, CultureInfo.InvariantCulture);
        }

        private static int SafeTableIndex(Table table, Document document)
        {
            try
            {
                return table.Range.Tables.Count;
            }
            catch
            {
                return SafeCount(document.Tables);
            }
        }

        private static int SafeRangeStart(Range range)
        {
            try
            {
                return range.Start;
            }
            catch
            {
                return -1;
            }
        }

        private static int SafeRangeEnd(Range range)
        {
            try
            {
                return range.End;
            }
            catch
            {
                return -1;
            }
        }

        private static string SafeRangeText(Range range)
        {
            try
            {
                return range.Text ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private static int SafeRowIndex(Cell cell)
        {
            return cell.RowIndex;
        }

        // ---- generic range helpers ------------------------------------------
        //
        // Several members (Field.Range / Field.Code / Field.Result, Revision.Range, Shape.Anchor)
        // are typed as object by this interop surface or missing from it entirely, so range facts
        // are read through these helpers instead of typed accessors.

        private static int RangeStartOf(object range)
        {
            var value = GetPropertyValue(range, "Start");
            return SafeToInt(value, -1);
        }

        private static int RangeEndOf(object range)
        {
            var value = GetPropertyValue(range, "End");
            return SafeToInt(value, -1);
        }

        private static string RangeTextOf(object range)
        {
            return GetPropertyValue(range, "Text") as string ?? string.Empty;
        }

        private static int SafeToInt(object value, int fallback)
        {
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

        private static int SafeColumnIndex(Cell cell)
        {
            return cell.ColumnIndex;
        }

        private static string SafeBookmarkName(Bookmark bookmark)
        {
            try
            {
                return bookmark.Name ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private static int SafeFloatAsInt(Func<float> read)
        {
            try
            {
                return (int)Math.Round(read(), MidpointRounding.AwayFromZero);
            }
            catch
            {
                return int.MinValue;
            }
        }

        private static int SafeIntAsInt(Func<int> read)
        {
            try
            {
                return read();
            }
            catch
            {
                return int.MinValue;
            }
        }

        private static bool SafeBool(Func<bool> read)
        {
            try
            {
                return read();
            }
            catch
            {
                return false;
            }
        }

        private static string JoinFieldCodes(Range cellRange, int tableStart, int tableEnd)
        {
            try
            {
                var codes = new List<string>();
                foreach (var item in cellRange.Fields)
                {
                    // Fields enumeration yields object in this PIA, and Field.Range is not in Word's
                    // IDispatch name table at all (DISP_E_UNKNOWNNAME, measured with -CaseId TSG-DIAG
                    // section J). Field.Code and Field.Result exist and carry the field bounds, so the
                    // codes are read from them; without this every field was filtered out and the
                    // field comparison saw an empty string on both sides.
                    var codeRange = GetPropertyValue(item, "Code");
                    var resultRange = GetPropertyValue(item, "Result");
                    if (codeRange == null || resultRange == null)
                    {
                        throw new InvalidOperationException("field code/result range is not exposed");
                    }

                    var start = RangeStartOf(codeRange);
                    var end = RangeEndOf(resultRange);
                    if (start < 0 || end < 0)
                    {
                        throw new InvalidOperationException("field bounds are not readable");
                    }

                    if (end < tableStart || start > tableEnd)
                    {
                        continue;
                    }

                    var code = NormalizeText(RangeTextOf(codeRange)).Trim();
                    var result = NormalizeText(RangeTextOf(resultRange)).Trim();
                    codes.Add(code + "=>" + result);
                }

                codes.Sort(StringComparer.Ordinal);
                return string.Join(";", codes.ToArray());
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("field code capture failed: " + ex.Message, ex);
            }
        }

        private static int CountComments(Range cellRange)
        {
            if (cellRange == null)
            {
                return 0;
            }

            try
            {
                var comments = GetPropertyValue(cellRange, "Comments");
                return SafeCount(comments);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("comment capture failed: " + ex.Message, ex);
            }
        }

        private static int CountRevisions(Range cellRange, Document document, int tableStart, int tableEnd)
        {
            try
            {
                var count = 0;
                foreach (var item in document.Revisions)
                {
                    var revisionRange = GetPropertyValue(item, "Range");
                    var start = RangeStartOf(revisionRange);
                    var end = RangeEndOf(revisionRange);
                    if (end < tableStart || start > tableEnd)
                    {
                        continue;
                    }

                    var cellStart = cellRange.Start;
                    var cellEnd = cellRange.End;
                    if (end <= cellStart || start >= cellEnd)
                    {
                        continue;
                    }

                    count++;
                }

                return count;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("revision capture failed: " + ex.Message, ex);
            }
        }

        private static int[] CollectShapeAnchorStarts(Range cellRange, Document document, int tableStart, int tableEnd)
        {
            var anchors = new List<int>();
            var cellStart = cellRange.Start;
            var cellEnd = cellRange.End;

            try
            {
                foreach (var item in document.Shapes)
                {
                    var anchor = GetPropertyValue(item, "Anchor");
                    if (anchor == null)
                    {
                        continue;
                    }

                    var start = RangeStartOf(anchor);
                    var end = RangeEndOf(anchor);
                    if (end < tableStart || start > tableEnd)
                    {
                        continue;
                    }

                    if (end <= cellStart || start >= cellEnd)
                    {
                        continue;
                    }

                    anchors.Add(start);
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("floating shape anchor capture failed: " + ex.Message, ex);
            }

            anchors.Sort();
            return anchors.ToArray();
        }
    }
}
