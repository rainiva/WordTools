using System;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableCellLegacyInspectionTests
    {
        [Theory]
        [InlineData("\r\a", 0, false, ImageCellAvailability.Available)]
        [InlineData("1. numbered\r\a", 0, false, ImageCellAvailability.OverwriteText)]
        [InlineData("text\r\a", 0, false, ImageCellAvailability.OverwriteText)]
        [InlineData("\r\a", 1, false, ImageCellAvailability.OverwriteImage)]
        [InlineData("\r\a", 0, true, ImageCellAvailability.OverwriteImage)]
        public void Availability_reads_without_writing(string text, int inlineImages, bool floatingImage, ImageCellAvailability expected)
        {
            var inline = Proxy<InlineShapes>((method, args) => method == "get_Count" ? (object)inlineImages : Fail(method));
            var fields = Proxy<Fields>((method, args) => method == "GetEnumerator" ? Array.Empty<Field>().GetEnumerator() : Fail(method));
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                switch (method)
                {
                    case "get_InlineShapes": return inline;
                    case "get_Fields": return fields;
                    case "get_Start": return 10;
                    case "get_End": return 20;
                    case "get_Text": return text;
                    case "SetRange": Assert.Equal(10, args[0]); Assert.Equal(19, args[1]); return null;
                    default: return Fail(method);
                }
            });
            var cell = Proxy<Cell>((method, args) =>
            {
                if (method == "get_RowIndex" || method == "get_ColumnIndex") return 1;
                if (method == "get_Range") return range;
                return Fail(method);
            });
            var context = new ImageInsertionBatchContext();
            context.GetOrCreateFloatingShapeIndex(() => FloatingShapeIndex.Create(
                floatingImage ? new[] { new FloatingShapeAnchor(11, 12) } : Array.Empty<FloatingShapeAnchor>()));
            Assert.Equal(expected, TableCellInspector.GetCellAvailability(cell, context));
        }

        [Fact]
        public void Missing_or_unreadable_cell_is_blocked()
        {
            Assert.Equal(ImageCellAvailability.Blocked, TableCellInspector.GetCellAvailability(null, null));
            var cell = Proxy<Cell>((method, args) => throw new System.Runtime.InteropServices.COMException("unreadable"));
            Assert.Equal(ImageCellAvailability.Blocked, TableCellInspector.GetCellAvailability(cell, null));
        }

        [Fact]
        public void Merged_coordinates_report_the_actual_top_left()
        {
            var cell = Proxy<Cell>((method, args) =>
            {
                if (method == "get_RowIndex") return 2;
                if (method == "get_ColumnIndex") return 1;
                return Fail(method);
            });
            var table = Proxy<Table>((method, args) => method == "Cell" ? cell : Fail(method));
            Assert.True(TableCellInspector.IsMergedCell(table, 3, 2, out var row, out var col));
            Assert.Equal(2, row);
            Assert.Equal(1, col);
        }

        [Fact]
        public void Unreadable_merge_query_is_conservative_and_preserves_requested_coordinates()
        {
            var table = Proxy<Table>((method, args) => throw new System.Runtime.InteropServices.COMException("unreadable"));
            Assert.True(TableCellInspector.IsMergedCell(table, 3, 2, out var row, out var col));
            Assert.Equal(3, row);
            Assert.Equal(2, col);
        }

        [Fact]
        public void Missing_merge_table_is_not_merged_and_span_keeps_legacy_fallback()
        {
            Assert.False(TableCellInspector.IsMergedCell(null, 3, 2, out var row, out var col));
            Assert.Equal(3, row);
            Assert.Equal(2, col);
            Assert.Equal(1, TableCellInspector.GetMergedRowSpan(null, 3, 2));
        }

        private static object Fail(string method) => throw new InvalidOperationException("Unexpected Word operation: " + method);

        private static T Proxy<T>(Func<string, object[], object> handler) where T : class
        {
            var value = System.Reflection.DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)value).Handler =
                (method, args) => handler(method.Name, args);
            return value;
        }
    }
}
