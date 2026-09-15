using System;
using System.Collections.Generic;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableRowSnapshotTests
    {
        private static TableCellSnapshot Cell(int row, int column, TableCellContentKind kind, string text = "")
        {
            return new TableCellSnapshot(row, column, kind, text);
        }

        private static TableRowSnapshot Row(int rowIndex, params TableCellContentKind[] kinds)
        {
            var cells = new List<TableCellSnapshot>();
            for (int i = 0; i < kinds.Length; i++)
            {
                cells.Add(Cell(rowIndex, i + 1, kinds[i]));
            }

            return new TableRowSnapshot(rowIndex, cells);
        }

        [Fact]
        public void CellAt_is_one_based_and_bounds_checked()
        {
            var row = Row(3,
                TableCellContentKind.Empty,
                TableCellContentKind.InlineImage,
                TableCellContentKind.Text);

            Assert.Equal(1, row.CellAt(1).ColumnIndex);
            Assert.Equal(2, row.CellAt(2).ColumnIndex);
            Assert.Equal(3, row.CellAt(3).ColumnIndex);
            Assert.Throws<ArgumentOutOfRangeException>(() => row.CellAt(0));
            Assert.Throws<ArgumentOutOfRangeException>(() => row.CellAt(4));
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Row_exposes_every_column_of_an_n_column_table(int columnCount)
        {
            var kinds = new TableCellContentKind[columnCount];
            for (int i = 0; i < columnCount; i++)
            {
                kinds[i] = TableCellContentKind.Empty;
            }

            var row = Row(2, kinds);

            Assert.Equal(columnCount, row.ColumnCount);
            Assert.True(row.IsEmptyRow);
        }

        [Fact]
        public void Empty_row_requires_every_column_empty()
        {
            Assert.True(Row(1, TableCellContentKind.Empty, TableCellContentKind.Empty).IsEmptyRow);
            Assert.False(Row(1, TableCellContentKind.Empty, TableCellContentKind.PureNaPlaceholder).IsEmptyRow);
            Assert.False(Row(1, TableCellContentKind.InlineImage, TableCellContentKind.Empty).IsEmptyRow);
        }

        [Theory]
        [InlineData((int)TableCellContentKind.Empty)]
        [InlineData((int)TableCellContentKind.PureNaPlaceholder)]
        [InlineData((int)TableCellContentKind.Text)]
        public void Pure_na_and_text_are_not_images(int kindValue)
        {
            var row = Row(1, (TableCellContentKind)kindValue, TableCellContentKind.Empty);
            Assert.False(row.HasAnyImage);
        }

        [Theory]
        [InlineData((int)TableCellContentKind.InlineImage)]
        [InlineData((int)TableCellContentKind.FloatingImage)]
        public void Image_kinds_are_reported_as_images(int kindValue)
        {
            var row = Row(1, TableCellContentKind.Empty, (TableCellContentKind)kindValue, TableCellContentKind.Empty);
            Assert.True(row.HasAnyImage);
        }

        [Theory]
        [InlineData((int)TableCellContentKind.ContentControl)]
        [InlineData((int)TableCellContentKind.Bookmark)]
        [InlineData((int)TableCellContentKind.Comment)]
        [InlineData((int)TableCellContentKind.Revision)]
        [InlineData((int)TableCellContentKind.NestedTable)]
        [InlineData((int)TableCellContentKind.Merged)]
        [InlineData((int)TableCellContentKind.Unreadable)]
        public void Protected_kinds_are_flagged(int kindValue)
        {
            var row = Row(1, TableCellContentKind.Empty, (TableCellContentKind)kindValue);
            Assert.True(row.HasProtectedObject);
        }

        [Theory]
        [InlineData((int)TableCellContentKind.Empty)]
        [InlineData((int)TableCellContentKind.PureNaPlaceholder)]
        [InlineData((int)TableCellContentKind.Text)]
        [InlineData((int)TableCellContentKind.InlineImage)]
        [InlineData((int)TableCellContentKind.Field)]
        public void Replaceable_kinds_are_not_protected(int kindValue)
        {
            var row = Row(1, (TableCellContentKind)kindValue);
            Assert.False(row.HasProtectedObject);
        }

        [Fact]
        public void Snapshot_rejects_invalid_row_index_and_null_cells()
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => new TableRowSnapshot(0, new List<TableCellSnapshot>()));
            Assert.Throws<ArgumentNullException>(
                () => new TableRowSnapshot(1, null));
        }

        [Fact]
        public void Cell_snapshot_normalizes_null_text_and_reports_flags()
        {
            var cell = new TableCellSnapshot(1, 1, TableCellContentKind.PureNaPlaceholder, null);

            Assert.Equal(string.Empty, cell.NormalizedText);
            Assert.True(cell.IsPureNaPlaceholder);
            Assert.False(cell.IsProtectedObject);
            Assert.False(cell.HasImage);
        }
    }
}
