using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableCellReplacementServiceTests
    {
        [Theory]
        [InlineData(TableCellContentKind.ContentControl)]
        [InlineData(TableCellContentKind.Bookmark)]
        [InlineData(TableCellContentKind.Comment)]
        [InlineData(TableCellContentKind.Revision)]
        [InlineData(TableCellContentKind.NestedTable)]
        [InlineData(TableCellContentKind.Merged)]
        [InlineData(TableCellContentKind.Unreadable)]
        public void Protected_targets_are_refused_even_when_overwrite_is_allowed(object kind)
        {
            var cell = Proxy<Cell>((method, args) => throw new InvalidOperationException(method));
            Assert.False(TableCellReplacementService.PrepareCellForReplacement(
                cell, new TableCellSnapshot(1, 1, (TableCellContentKind)kind, ""), true, true));
        }

        [Fact]
        public void Sequence_fields_are_deleted_backwards_before_clearing_content()
        {
            var events = new List<string>();
            var fields = Proxy<Fields>((method, args) =>
            {
                if (method == "get_Count") return 2;
                if (method == "GetEnumerator")
                    return new[] { SequenceField(events, 1), SequenceField(events, 2) }.GetEnumerator();
                Assert.Equal("get_Item", method);
                return SequenceField(events, (int)args[0]);
            });
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                switch (method)
                {
                    case "get_Fields": return fields;
                    case "get_Start": return 10;
                    case "get_End": return 20;
                    case "SetRange":
                        Assert.Equal(10, args[0]); Assert.Equal(19, args[1]); return null;
                    case "set_Text": Assert.Equal("", args[0]); events.Add("clear"); return null;
                    default: throw new InvalidOperationException(method);
                }
            });
            var cell = Proxy<Cell>((method, args) =>
            {
                Assert.Equal("get_Range", method); return range;
            });
            Assert.True(TableCellReplacementService.PrepareCellForReplacement(
                cell, new TableCellSnapshot(1, 1, TableCellContentKind.Field, ""), false, true));
            Assert.Equal(new[] { "delete2", "delete1", "clear" }, events);
        }

        private static Field SequenceField(List<string> events, int index)
            => Proxy<Field>((method, args) =>
            {
                if (method == "get_Type") return WdFieldType.wdFieldSequence;
                Assert.Equal("Delete", method); events.Add("delete" + index); return null;
            });

        private static T Proxy<T>(Func<string, object[], object> handler) where T : class
        {
            var value = System.Reflection.DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)value).Handler =
                (method, args) => handler(method.Name, args);
            return value;
        }

        [Theory]
        [InlineData(TableCellContentKind.ContentControl)]
        [InlineData(TableCellContentKind.Bookmark)]
        [InlineData(TableCellContentKind.Comment)]
        [InlineData(TableCellContentKind.Revision)]
        [InlineData(TableCellContentKind.NestedTable)]
        [InlineData(TableCellContentKind.Merged)]
        [InlineData(TableCellContentKind.Unreadable)]
        [InlineData(TableCellContentKind.InlineImage)]
        [InlineData(TableCellContentKind.FloatingImage)]
        [InlineData(TableCellContentKind.Field)]
        [InlineData(TableCellContentKind.Text)]
        [InlineData(TableCellContentKind.PureNaPlaceholder)]
        public void Refused_targets_never_access_word(object kind)
        {
            var cell = System.Reflection.DispatchProxy.Create<Cell, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)cell).Handler =
                (method, args) => throw new InvalidOperationException("Unexpected COM access: " + method.Name);
            Assert.False(TableCellReplacementService.PrepareCellForReplacement(
                cell, new TableCellSnapshot(1, 1, (TableCellContentKind)kind, ""), false, false));
        }

        [Fact]
        public void Empty_target_is_accepted_without_accessing_word()
        {
            var cell = System.Reflection.DispatchProxy.Create<Cell, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)cell).Handler =
                (method, args) => throw new InvalidOperationException(method.Name);
            Assert.True(TableCellReplacementService.PrepareCellForReplacement(
                cell, new TableCellSnapshot(1, 1, TableCellContentKind.Empty, ""), false, false));
        }
    }
}
