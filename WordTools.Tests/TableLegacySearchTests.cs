using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableLegacySearchTests
    {
        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(4)]
        public void Uncached_search_provisions_missing_rows_before_inspection(int columns)
        {
            var rowCount = 1;
            var added = 0;
            var context = new ImageInsertionBatchContext();
            context.GetOrCreateFloatingShapeIndex(() => FloatingShapeIndex.Create(null));
            var fields = Proxy<Fields>((method, args) =>
            {
                Assert.Equal("GetEnumerator", method); return Array.Empty<Field>().GetEnumerator();
            });
            var inline = Proxy<InlineShapes>((method, args) =>
            {
                Assert.Equal("get_Count", method); return 0;
            });
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                switch (method)
                {
                    case "get_InlineShapes": return inline;
                    case "get_Fields": return fields;
                    case "get_Start": return 10;
                    case "get_End": return 20;
                    case "get_Text": return "\r\a";
                    case "SetRange": return null;
                    default: throw new InvalidOperationException(method);
                }
            });
            var cells = Proxy<Cells>((method, args) =>
            {
                Assert.Equal("get_Count", method); return columns;
            });
            var row = Proxy<Row>((method, args) =>
            {
                Assert.Equal("get_Cells", method); return cells;
            });
            var rows = Proxy<Rows>((method, args) =>
            {
                if (method == "get_Count") return rowCount;
                if (method == "get_Item") return row;
                Assert.Equal("Add", method); rowCount++; added++; return null;
            });
            var tableColumns = Proxy<Columns>((method, args) =>
            {
                Assert.Equal("get_Count", method); return columns;
            });
            var table = Proxy<Table>((method, args) =>
            {
                if (method == "get_Rows") return rows;
                if (method == "get_Columns") return tableColumns;
                Assert.Equal("Cell", method);
                Assert.True((int)args[0] <= rowCount);
                return Proxy<Cell>((cellMethod, cellArgs) =>
                {
                    if (cellMethod == "get_RowIndex") return args[0];
                    if (cellMethod == "get_ColumnIndex") return args[1];
                    Assert.Equal("get_Range", cellMethod); return range;
                });
            });
            Assert.True(TableStructureService.FindNextSuitableImageRow(table, 3, columns, out var found, null, context));
            Assert.Equal(3, found);
            Assert.Equal(3, rowCount);
            Assert.Equal(2, added);
        }

        [Fact]
        public void Cached_row_is_reused_without_provisioning_or_reading_word()
        {
            var context = new ImageInsertionBatchContext();
            var cached = new ImageRowAvailability(3, ImageCellAvailability.Available, ImageCellAvailability.OverwriteText);
            context.CacheRowAvailability(cached);
            var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method));
            Assert.Same(cached, TableStructureService.GetProvisionedImageRowAvailability(table, 3, context));
            Assert.Equal(ImageCellAvailability.Available, TableStructureService.GetProvisionedCellAvailability(table, 3, 1, context));
            Assert.Equal(ImageCellAvailability.OverwriteText, TableStructureService.GetProvisionedCellAvailabilityForRow(table, 3, 2, 2, context));
        }

        [Fact]
        public void Pair_search_scans_existing_rows_beyond_twenty_and_records_merged_rows_once()
        {
            var context = new ImageInsertionBatchContext();
            for (var row = 1; row <= 24; row++)
                context.CacheRowAvailability(new ImageRowAvailability(row, ImageCellAvailability.Merged, ImageCellAvailability.Merged));
            context.CacheRowAvailability(new ImageRowAvailability(25, ImageCellAvailability.Available, ImageCellAvailability.OverwriteText));
            var merged = new List<int> { 1 };
            var rows = Proxy<Rows>((method, args) =>
            {
                Assert.Equal("get_Count", method); return 25;
            });
            var table = Proxy<Table>((method, args) =>
            {
                Assert.Equal("get_Rows", method); return rows;
            });
            Assert.True(TableStructureService.FindNextSuitableImageRow(table, 1, out var found, merged, context));
            Assert.Equal(25, found);
            Assert.Equal(24, merged.Count);
            Assert.Equal(1, merged[0]);
            Assert.Equal(24, merged[23]);
        }

        [Theory]
        [InlineData(1, 25, 25)]
        [InlineData(26, 25, 26)]
        [InlineData(2, 2, 2)]
        public void Image_row_search_reaches_last_existing_row_or_requested_start(int start, int last, int expected)
            => Assert.Equal(expected, TableStructureService.GetImageRowSearchEndRow(start, last));

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(4)]
        public void Missing_table_search_preserves_start_cursor(int columns)
        {
            Assert.False(TableStructureService.FindNextSuitableImageRow(null, 3, columns, out var found, null, null));
            Assert.Equal(3, found);
            Assert.Equal(ImageCellAvailability.Blocked,
                TableStructureService.GetProvisionedCellAvailabilityForRow(null, 3, 1, columns, null));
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
