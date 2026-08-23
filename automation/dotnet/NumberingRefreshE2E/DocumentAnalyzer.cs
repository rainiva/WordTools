using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;

namespace NumberingRefreshE2E
{
    internal sealed class NumberedCell
    {
        public int Row { get; set; }
        public int Col { get; set; }
        public int Number { get; set; }
        public string Text { get; set; }
        public bool IsNativeList { get; set; }
    }

    internal static class DocumentAnalyzer
    {
        private static readonly Regex LeadingNumberPattern = new Regex(@"^(\d+)\.", RegexOptions.Compiled);

        public static string CaptureSemanticSnapshot(Document doc)
        {
            var snapshot = new StringBuilder();
            if (doc == null)
            {
                return "DOCUMENT|null";
            }

            snapshot.Append("TABLES=").Append(doc.Tables.Count).Append('\n');
            snapshot.Append("INLINE_SHAPES=").Append(doc.InlineShapes.Count).Append('\n');
            snapshot.Append("SHAPES=").Append(doc.Shapes.Count).Append('\n');
            if (doc.Tables.Count == 0)
            {
                return snapshot.ToString();
            }

            var table = doc.Tables[1];
            snapshot.Append("ROWS=").Append(table.Rows.Count).Append('\n');
            snapshot.Append("COLUMNS=").Append(table.Columns.Count).Append('\n');
            snapshot.Append("AUTOFIT=").Append(table.AllowAutoFit).Append('\n');
            for (var column = 1; column <= table.Columns.Count; column++)
            {
                try
                {
                    var tableColumn = table.Columns[column];
                    snapshot.Append("COLUMN=").Append(column)
                        .Append('|').Append(FormatValue(tableColumn.Width))
                        .Append('|').Append(FormatValue(tableColumn.PreferredWidth))
                        .Append('\n');
                }
                catch (Exception ex)
                {
                    snapshot.Append("COLUMN_ERROR=").Append(column).Append('|')
                        .Append(ex.GetType().FullName).Append('\n');
                }
            }

            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= table.Columns.Count; col++)
                {
                    try
                    {
                        var range = table.Cell(row, col).Range;
                        range.SetRange(range.Start, range.End - 1);
                        snapshot.Append("CELL=").Append(row).Append(',').Append(col)
                            .Append('|').Append(NormalizeCellText(range.Text))
                            .Append('|').Append((int)range.ListFormat.ListType)
                            .Append('|').Append(range.ListFormat.ListValue)
                            .Append('|').Append(range.InlineShapes.Count)
                            .Append('\n');
                    }
                    catch (Exception ex)
                    {
                        snapshot.Append("CELL_ERROR=").Append(row).Append(',').Append(col).Append('|')
                            .Append(ex.GetType().FullName).Append('\n');
                    }
                }
            }

            return snapshot.ToString();
        }

        public static string ComputeSnapshotHash(string snapshot)
        {
            using (var sha256 = SHA256.Create())
            {
                var bytes = Encoding.UTF8.GetBytes(snapshot ?? string.Empty);
                return BitConverter.ToString(sha256.ComputeHash(bytes))
                    .Replace("-", string.Empty)
                    .ToLowerInvariant();
            }
        }

        private static string FormatValue<T>(T value)
        {
            return value is IFormattable formattable
                ? formattable.ToString(null, CultureInfo.InvariantCulture)
                : value?.ToString() ?? string.Empty;
        }

        public static bool HasSequentialNumberedDescriptions(Document doc, int expectedCount)
        {
            var numbers = CollectLeadingNumbers(doc);
            if (numbers.Count < expectedCount)
            {
                return false;
            }

            for (var i = 0; i < expectedCount; i++)
            {
                if (numbers[i] != i + 1)
                {
                    return false;
                }
            }

            return true;
        }

        public static bool HasGapInSequence(Document doc, int expectedCount)
        {
            return !HasSequentialNumberedDescriptions(doc, expectedCount);
        }

        public static bool TryCorruptSecondNumberedCell(Document doc, out int corruptedRow, out int corruptedCol)
        {
            return TryCorruptNumberedCellAt(doc, 1, out corruptedRow, out corruptedCol);
        }

        public static bool TryCorruptNumberedCellsAt(Document doc, params int[] zeroBasedIndices)
        {
            var cells = CollectNumberedCells(doc);
            foreach (var index in zeroBasedIndices)
            {
                if (index < 0 || index >= cells.Count)
                {
                    return false;
                }

                var target = cells[index];
                var table = doc.Tables[1];
                if (target.IsNativeList)
                {
                    var range = table.Cell(target.Row, target.Col).Range;
                    range.SetRange(range.Start, range.End - 1);
                    range.ListFormat.RemoveNumbers();
                    continue;
                }

                var wrongNumberText = LeadingNumberPattern.Replace(target.Text, (9 + index) + ".");
                table.Cell(target.Row, target.Col).Range.Text = wrongNumberText;
            }

            return true;
        }

        public static bool TryCorruptNumberedCellAt(Document doc, int zeroBasedIndex, out int corruptedRow, out int corruptedCol)
        {
            corruptedRow = 0;
            corruptedCol = 0;
            var cells = CollectNumberedCells(doc);
            if (zeroBasedIndex < 0 || zeroBasedIndex >= cells.Count)
            {
                return false;
            }

            var target = cells[zeroBasedIndex];
            corruptedRow = target.Row;
            corruptedCol = target.Col;
            var table = doc.Tables[1];
            if (target.IsNativeList)
            {
                var range = table.Cell(target.Row, target.Col).Range;
                range.SetRange(range.Start, range.End - 1);
                range.ListFormat.RemoveNumbers();
                return true;
            }

            var wrongNumberText = LeadingNumberPattern.Replace(target.Text, "9.");
            table.Cell(target.Row, target.Col).Range.Text = wrongNumberText;
            return true;
        }

        public static bool TrySelectNumberedCellImageRow(Document doc, int zeroBasedIndex, out int selectedRow)
        {
            return TrySelectInlineShapeRow(doc, zeroBasedIndex, out selectedRow);
        }

        public static bool TryClearNumberedCellAt(Document doc, int zeroBasedIndex, out int clearedRow, out int clearedCol)
        {
            clearedRow = 0;
            clearedCol = 0;
            var cells = CollectNumberedCells(doc);
            if (zeroBasedIndex < 0 || zeroBasedIndex >= cells.Count)
            {
                return false;
            }

            var target = cells[zeroBasedIndex];
            clearedRow = target.Row;
            clearedCol = target.Col;
            return TryClearNumberedCell(doc, target.Row, target.Col);
        }

        public static bool TryClearSecondNumberedCell(Document doc, out int clearedRow, out int clearedCol)
        {
            clearedCol = 0;
            if (!TryClearSecondDescriptionRowNumbers(doc, out clearedRow))
            {
                return false;
            }

            return true;
        }

        public static bool TryClearSecondDescriptionRowNumbers(Document doc, out int clearedRow)
        {
            clearedRow = 0;
            var cells = CollectNumberedCells(doc);
            if (cells.Count < 2)
            {
                return false;
            }

            clearedRow = cells[0].Row;
            for (var col = 1; col <= 2; col++)
            {
                if (!TryClearNumberedCell(doc, clearedRow, col))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool TryClearNumberedCell(Document doc, int row, int col)
        {
            try
            {
                var table = doc.Tables[1];
                var text = NormalizeCellText(table.Cell(row, col).Range.Text);
                if (!LeadingNumberPattern.IsMatch(text))
                {
                    return true;
                }

                var clearedText = LeadingNumberPattern.Replace(text, string.Empty).Trim();
                table.Cell(row, col).Range.Text = string.IsNullOrEmpty(clearedText) ? " " : clearedText;
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static bool TrySelectInlineShapeRow(Document doc, int zeroBasedShapeIndex, out int selectedRow)
        {
            selectedRow = 0;
            if (doc.InlineShapes.Count <= zeroBasedShapeIndex)
            {
                return false;
            }

            try
            {
                var shape = doc.InlineShapes[zeroBasedShapeIndex + 1];
                selectedRow = shape.Range.Cells[1].RowIndex;
                doc.Tables[1].Cell(selectedRow, 1).Range.Select();
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static int GetLeadingNumberAt(Document doc, int zeroBasedIndex)
        {
            var numbers = CollectLeadingNumbers(doc);
            if (zeroBasedIndex < 0 || zeroBasedIndex >= numbers.Count)
            {
                return -1;
            }

            return numbers[zeroBasedIndex];
        }

        public static List<int> CollectLeadingNumbers(Document doc)
        {
            var numbers = new List<int>();
            foreach (var cell in CollectNumberedCells(doc))
            {
                numbers.Add(cell.Number);
            }

            return numbers;
        }

        public static bool HasNativeListNumbering(Document doc, int expectedCount)
        {
            var nativeCount = 0;
            foreach (var cell in CollectNumberedCells(doc))
            {
                if (cell.IsNativeList)
                {
                    nativeCount++;
                }
            }

            return nativeCount >= expectedCount;
        }

        private static List<NumberedCell> CollectNumberedCells(Document doc)
        {
            var cells = new List<NumberedCell>();
            if (doc.Tables.Count == 0)
            {
                return cells;
            }

            var table = doc.Tables[1];
            for (var row = 1; row <= table.Rows.Count; row++)
            {
                for (var col = 1; col <= 2; col++)
                {
                    try
                    {
                        var cellRange = table.Cell(row, col).Range;
                        cellRange.SetRange(cellRange.Start, cellRange.End - 1);
                        if (cellRange.ListFormat.ListType != WdListType.wdListNoNumbering)
                        {
                            cells.Add(new NumberedCell
                            {
                                Row = row,
                                Col = col,
                                Number = cellRange.ListFormat.ListValue,
                                Text = NormalizeCellText(cellRange.Text),
                                IsNativeList = true,
                            });
                            continue;
                        }

                        var text = NormalizeCellText(cellRange.Text);
                        var match = LeadingNumberPattern.Match(text);
                        if (!match.Success)
                        {
                            continue;
                        }

                        cells.Add(new NumberedCell
                        {
                            Row = row,
                            Col = col,
                            Number = int.Parse(match.Groups[1].Value),
                            Text = text,
                            IsNativeList = false,
                        });
                    }
                    catch
                    {
                    }
                }
            }

            return cells;
        }

        private static string NormalizeCellText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            return text.Replace("\r", string.Empty)
                .Replace("\n", string.Empty)
                .Replace("\a", string.Empty)
                .Replace("\x01", string.Empty)
                .Trim();
        }
    }
}
