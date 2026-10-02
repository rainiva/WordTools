using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableServiceOwnershipTests
    {
        [Theory]
        [InlineData(1, false)]
        [InlineData(2, false)]
        [InlineData(4, false)]
        [InlineData(1, true)]
        [InlineData(2, true)]
        [InlineData(4, true)]
        public void Title_prepares_structure_before_writing_and_advancing_cursor(int columns, bool occupied)
        {
            var state = new TableDouble(2, columns) { InitialText = occupied ? "existing" : "\r\a" };
            var row = 1;
            TableDescriptionWriter.CreateTitleRow(state.Table, ref row, "title", columns);
            Assert.Equal(occupied ? 3 : 2, row);
            Assert.Equal(occupied ? 2 : 1, state.RowsAdded);
            Assert.Equal("title", state.Text[1]);
            Assert.Equal(occupied ? 2 : 1, state.WrittenRow);
            Assert.Equal(columns > 1 ? 1 : 0, state.Merges);
            if (columns > 1) Assert.Equal(columns, state.MergeEndColumn);
        }

        [Fact]
        public void Title_write_failure_retains_cursor_after_structure_preparation()
        {
            var state = new TableDouble(2, 2) { InitialText = "existing", FailTextWrite = true };
            var row = 1;
            TableDescriptionWriter.CreateTitleRow(state.Table, ref row, "title", 2);
            Assert.Equal(2, row);
            Assert.Equal(2, state.RowsAdded);
            Assert.Empty(state.Text);
        }

        [Theory]
        [InlineData(null, "")]
        [InlineData("\r\n\t\a", "")]
        [InlineData(" A\u00a0B \r\a", "AB")]
        [InlineData("A B", "A B")]
        public void Legacy_text_comparison_preserves_its_normalization_contract(string input, string expected)
            => Assert.Equal(expected, TableCellInspector.CleanCellText(input));

        [Theory]
        [InlineData(1, 2, 4, false)]
        [InlineData(2, 2, 4, false)]
        [InlineData(3, 2, 4, true)]
        [InlineData(4, 4, 4, false)]
        public void Merge_count_mismatch_affects_only_columns_beyond_visible_cells(
            int requested, int visible, int total, bool expected)
            => Assert.Equal(expected, TableCellInspector.ShouldTreatCellCountMismatchAsMerged(requested, visible, total));

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(4)]
        public void Legacy_row_provisioning_adds_only_missing_rows(int imagesPerRow)
        {
            var state = new TableDouble(2, imagesPerRow);
            TableStructureService.EnsureRowExists(state.Table, 4, imagesPerRow);
            Assert.Equal(4, state.RowCount);
            Assert.Equal(2, state.RowsAdded);
            TableStructureService.EnsureRowExists(state.Table, 3, imagesPerRow);
            Assert.Equal(2, state.RowsAdded);
        }

        [Fact]
        public void Cached_row_provisioning_refreshes_count_after_append()
        {
            var state = new TableDouble(2, 2);
            var cached = 2;
            TableStructureService.EnsureRowExists(state.Table, 5, ref cached);
            Assert.Equal(5, cached);
            Assert.Equal(3, state.RowsAdded);
            TableStructureService.EnsureRowExists(state.Table, 5, ref cached);
            Assert.Equal(3, state.RowsAdded);
        }

        [Fact]
        public void Legacy_partial_append_failure_keeps_cached_count_at_its_original_value()
        {
            var state = new TableDouble(2, 2) { FailAppendAt = 2 };
            var cached = 2;
            TableStructureService.EnsureRowExists(state.Table, 5, ref cached);
            Assert.Equal(3, state.RowCount);
            Assert.Equal(2, cached);
            Assert.Equal(1, state.RowsAdded);
        }

        [Fact]
        public void Unreadable_auto_fit_is_reported_as_not_fixed()
        {
            var table = Proxy<Table>((method, args) => throw new System.Runtime.InteropServices.COMException("unreadable"));
            Assert.False(TableSelectionReader.IsTableFixedColumnWidth(table));
        }

        [Fact]
        public void Missing_table_preserves_legacy_cursor_and_cache()
        {
            var row = 2;
            var cached = 4;
            TableStructureService.EnsureRowExists(null, 5, ref cached);
            TableDescriptionWriter.CreateTitleRow(null, ref row, "title");
            TableDescriptionWriter.InsertFileNameDescriptionRow(null, ref row, new[] { "a" });
            TableDescriptionWriter.FillEmptyCellsWithNA(null, 1, 1, 2);
            TableStructureService.SetTableFixedColumnWidth(null);
            Assert.False(TableSelectionReader.IsTableFixedColumnWidth(null));
            Assert.Equal(2, row);
            Assert.Equal(4, cached);
        }

        [Theory]
        [InlineData(true, false)]
        [InlineData(false, true)]
        public void Fixed_width_query_reads_without_writing(bool autoFit, bool expected)
        {
            var state = new TableDouble(2, 2) { AutoFit = autoFit };
            Assert.Equal(expected, TableSelectionReader.IsTableFixedColumnWidth(state.Table));
            Assert.Equal(0, state.AutoFitWrites);
        }

        [Fact]
        public void Fixed_width_writer_disables_auto_fit()
        {
            var state = new TableDouble(2, 2) { AutoFit = true };
            TableStructureService.SetTableFixedColumnWidth(state.Table);
            Assert.False(state.AutoFit);
            Assert.Equal(1, state.AutoFitWrites);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(4)]
        public void Description_writes_requested_columns_and_clears_unused_columns(int columns)
        {
            var state = new TableDouble(2, columns);
            var row = 2;
            TableDescriptionWriter.InsertFileNameDescriptionRow(state.Table, ref row,
                new[] { "a" }, false, false, columns);
            Assert.Equal(3, row);
            Assert.Equal(columns, state.Text.Count);
            Assert.Equal("a", state.Text[1]);
            for (var col = 2; col <= columns; col++) Assert.Equal("", state.Text[col]);
            Assert.Equal(columns, state.HorizontalWrites);
            Assert.Equal(columns, state.VerticalWrites);
            Assert.Equal(0, state.RowsAdded);
        }

        [Fact]
        public void File_description_removes_prefix_only_when_requested()
        {
            var state = new TableDouble(2, 2);
            var row = 1;
            TableDescriptionWriter.InsertFileNameDescriptionRow(state.Table, ref row,
                new[] { @"C:\images\01-sample.png" }, true, true, 2);
            Assert.Equal("sample", state.Text[1]);
        }

        [Fact]
        public void Na_fill_changes_only_requested_columns()
        {
            var state = new TableDouble(2, 4);
            TableDescriptionWriter.FillEmptyCellsWithNA(state.Table, 2, 2, 3);
            Assert.Equal(2, state.Text.Count);
            Assert.Equal("N/A", state.Text[2]);
            Assert.Equal("N/A", state.Text[3]);
            Assert.Equal(2, state.HorizontalWrites);
            Assert.Equal(2, state.VerticalWrites);
        }

        [Theory]
        [InlineData(0, 1, 1)]
        [InlineData(3, 1, 1)]
        [InlineData(1, 0, 1)]
        [InlineData(1, 1, 5)]
        public void Invalid_na_fill_bounds_do_not_write(int row, int start, int end)
        {
            var state = new TableDouble(2, 4);
            TableDescriptionWriter.FillEmptyCellsWithNA(state.Table, row, start, end);
            Assert.Empty(state.Text);
        }

        [Fact]
        public void Description_failure_preserves_row_cursor()
        {
            var state = new TableDouble(2, 2) { FailTextWrite = true };
            var row = 1;
            TableDescriptionWriter.InsertFileNameDescriptionRow(state.Table, ref row, new[] { "a" }, false);
            Assert.Equal(1, row);
        }

        private sealed class TableDouble
        {
            internal int RowCount;
            internal int RowsAdded;
            internal int FailAppendAt;
            private int _appendAttempts;
            internal bool AutoFit;
            internal int AutoFitWrites;
            internal int HorizontalWrites;
            internal int VerticalWrites;
            internal bool FailTextWrite;
            internal string InitialText = "";
            internal int WrittenRow;
            internal int Merges;
            internal int MergeEndColumn;
            internal readonly Dictionary<int, string> Text = new Dictionary<int, string>();
            internal Table Table { get; }

            internal TableDouble(int rows, int columns)
            {
                RowCount = rows;
                var rowCollection = Proxy<Rows>((method, args) =>
                {
                    if (method == "get_Count") return RowCount;
                    if (method == "get_Item") return Proxy<Row>((rowMethod, rowArgs) =>
                    {
                        Assert.Equal("get_Range", rowMethod);
                        return Proxy<Microsoft.Office.Interop.Word.Range>((rangeMethod, rangeArgs) =>
                        {
                            Assert.Equal("get_ParagraphFormat", rangeMethod);
                            return CenteredParagraph();
                        });
                    });
                    Assert.Equal("Add", method);
                    _appendAttempts++;
                    if (_appendAttempts == FailAppendAt)
                        throw new System.Runtime.InteropServices.COMException("append failed");
                    RowCount++; RowsAdded++; return null;
                });
                var columnCollection = Proxy<Columns>((method, args) =>
                {
                    Assert.Equal("get_Count", method); return columns;
                });
                Table = Proxy<Table>((method, args) =>
                {
                    switch (method)
                    {
                        case "get_Rows": return rowCollection;
                        case "get_Columns": return columnCollection;
                        case "get_AllowAutoFit": return AutoFit;
                        case "set_AllowAutoFit": AutoFit = (bool)args[0]; AutoFitWrites++; return null;
                        case "Cell": return CreateCell((int)args[0], (int)args[1]);
                        default: throw new InvalidOperationException(method);
                    }
                });
            }

            private ParagraphFormat CenteredParagraph()
            {
                return Proxy<ParagraphFormat>((method, args) =>
                {
                    Assert.Equal("set_Alignment", method);
                    Assert.Equal(WdParagraphAlignment.wdAlignParagraphCenter, args[0]);
                    HorizontalWrites++; return null;
                });
            }

            private Cell CreateCell(int row, int column)
            {
                var paragraph = CenteredParagraph();
                var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
                {
                    if (method == "get_ParagraphFormat") return paragraph;
                    if (method == "get_Text") return InitialText;
                    if (method == "get_InlineShapes") return Proxy<InlineShapes>((shapeMethod, shapeArgs) =>
                    {
                        Assert.Equal("get_Count", shapeMethod); return 0;
                    });
                    Assert.Equal("set_Text", method);
                    if (FailTextWrite) throw new InvalidOperationException("write failed");
                    Text[column] = (string)args[0]; WrittenRow = row; return null;
                });
                return Proxy<Cell>((method, args) =>
                {
                    if (method == "get_Range") return range;
                    if (method == "get_ColumnIndex") return column;
                    if (method == "Merge")
                    {
                        Assert.Equal(1, column);
                        MergeEndColumn = ((Cell)args[0]).ColumnIndex; Merges++; return null;
                    }
                    Assert.Equal("set_VerticalAlignment", method);
                    Assert.Equal(WdCellVerticalAlignment.wdCellAlignVerticalCenter, args[0]);
                    VerticalWrites++; return null;
                });
            }
        }

        private static T Proxy<T>(Func<string, object[], object> handler) where T : class
        {
            var value = System.Reflection.DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)value).Handler =
                (method, args) => handler(method.Name, args);
            return value;
        }
    }
}
