using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    public sealed class TableSelectionReaderTests
    {
        [Fact]
        public void Missing_selection_has_no_table_or_first_column()
        {
            Assert.False(TableSelectionReader.IsSelectionInTable(null));
            Assert.False(TableSelectionReader.IsSelectionInFirstColumn(null));
            Assert.Null(TableSelectionReader.GetCurrentTable(null));
        }

        [Fact]
        public void Outside_table_never_reads_cells_or_tables()
        {
            var selection = Proxy<Selection>((method, args) =>
            {
                Assert.Equal("get_Information", method.Name);
                Assert.Equal(WdInformation.wdWithInTable, args[0]);
                return false;
            });

            Assert.False(TableSelectionReader.IsSelectionInFirstColumn(selection));
            Assert.Null(TableSelectionReader.GetCurrentTable(selection));
        }

        [Theory]
        [InlineData(1, true)]
        [InlineData(2, false)]
        public void First_column_reads_the_first_selected_cell(int column, bool expected)
        {
            var cell = Proxy<Cell>((method, args) =>
            {
                Assert.Equal("get_ColumnIndex", method.Name);
                return column;
            });
            var cells = Proxy<Cells>((method, args) =>
            {
                Assert.Equal("get_Item", method.Name);
                Assert.Equal(1, args[0]);
                return cell;
            });
            var selection = Proxy<Selection>((method, args) =>
            {
                if (method.Name == "get_Information") return true;
                Assert.Equal("get_Cells", method.Name);
                return cells;
            });

            Assert.Equal(expected, TableSelectionReader.IsSelectionInFirstColumn(selection));
        }

        [Fact]
        public void Current_table_is_the_first_selected_table()
        {
            var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method.Name));
            var tables = Proxy<Tables>((method, args) =>
            {
                Assert.Equal("get_Item", method.Name);
                Assert.Equal(1, args[0]);
                return table;
            });
            var selection = Proxy<Selection>((method, args) =>
            {
                if (method.Name == "get_Information") return true;
                Assert.Equal("get_Tables", method.Name);
                return tables;
            });

            Assert.Same(table, TableSelectionReader.GetCurrentTable(selection));
        }

        [Fact]
        public void Com_read_failure_remains_visible_to_the_callers_error_boundary()
        {
            var failure = new COMException("selection unavailable");
            var selection = Proxy<Selection>((method, args) => throw failure);

            Assert.Same(failure, Assert.Throws<COMException>(() => TableSelectionReader.GetCurrentTable(selection)));
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> handler) where T : class
        {
            var value = DispatchProxy.Create<T, ReadOnlyWordProxy>();
            ((ReadOnlyWordProxy)(object)value).Handler = handler;
            return value;
        }

        public class ReadOnlyWordProxy : DispatchProxy
        {
            internal Func<MethodInfo, object[], object> Handler;
            protected override object Invoke(MethodInfo targetMethod, object[] args) => Handler(targetMethod, args);
        }
    }
}
