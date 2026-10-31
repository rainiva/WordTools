using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Images;
using Xunit;

namespace WordTools.Tests
{
    public sealed class ImageBatchOwnershipTests
    {
        [Theory]
        [InlineData(-1f, 50f, 25f)]
        [InlineData(40f, 50f, 25f)]
        public void Batch_resize_uses_one_proportional_write_with_width_limit_precedence(float minimum, float expectedWidth, float expectedHeight)
        {
            float width = 100, height = 50;
            int locked = 0;
            var locks = new List<int>();
            var picture = Proxy<InlineShape>((method, args) =>
            {
                if (method == "get_Width") return width;
                if (method == "get_Height") return height;
                float value = (float)args[0];
                if (method == "set_Width")
                {
                    if (locked == -1) height *= value / width;
                    width = value;
                }
                else
                {
                    Assert.Equal("set_Height", method);
                    if (locked == -1) width *= value / height;
                    height = value;
                }
                return null;
            });
            var inline = Proxy<InlineShapes>((method, args) =>
                method == "get_Count" ? (object)1 : new[] { picture }.GetEnumerator());
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) => inline);
            var cell = Proxy<Cell>((method, args) => method == "get_Width" ? (object)56f
                : method == "get_Height" ? (object)106f : range);
            var columns = Proxy<Columns>((method, args) => 1);
            var table = Proxy<Table>((method, args) => method == "get_Columns" ? (object)columns : cell);
            WordImageBatchOperations.BatchResizeImages(table, 1, 1, minimum, (shape, value) =>
            {
                Assert.Same(picture, shape);
                locked = value;
                locks.Add(value);
            });
            Assert.Equal(expectedWidth, width);
            Assert.Equal(expectedHeight, height);
            Assert.Equal(new[] { -1 }, locks);
        }

        [Fact]
        public void Host_batches_are_limited_to_two_hundred_and_pump_after_each_batch()
        {
            var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method));
            var host = new BatchHost();
            WordImageBatchOperations.BatchAddRowsWithHost(table, 450, host);
            Assert.Equal(new[] { "select", "insert200", "pump", "select", "insert200", "pump", "select", "insert50", "pump" }, host.Events);
        }

        [Fact]
        public void Host_insertion_failure_falls_back_for_each_batch()
        {
            var added = 0;
            var table = AppendOnlyTable(() => added++);
            var host = new BatchHost { FailInsert = true };
            WordImageBatchOperations.BatchAddRowsWithHost(table, 205, host);
            Assert.Equal(205, added);
            Assert.Equal(new[] { "select", "insert200", "pump", "select", "insert5", "pump" }, host.Events);
        }

        [Fact]
        public void Partial_fallback_failure_retains_legacy_best_effort_next_batch_behavior()
        {
            var attempted = 0;
            var added = 0;
            var table = AppendOnlyTable(() =>
            {
                attempted++;
                if (attempted == 3) throw new System.Runtime.InteropServices.COMException("append failed");
                added++;
            });
            var host = new BatchHost { FailInsert = true };
            WordImageBatchOperations.BatchAddRowsWithHost(table, 205, host);
            Assert.Equal(8, attempted);
            Assert.Equal(7, added);
            Assert.Equal(new[] { "select", "insert200", "pump", "select", "insert5", "pump" }, host.Events);
        }

        [Fact]
        public void Pump_failure_stops_before_the_next_batch()
        {
            var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method));
            var host = new BatchHost { FailPump = true };
            WordImageBatchOperations.BatchAddRowsWithHost(table, 205, host);
            Assert.Equal(new[] { "select", "insert200", "pump" }, host.Events);
        }

        private sealed class BatchHost : IImageRowBatchHost
        {
            internal bool FailInsert;
            internal bool FailPump;
            internal readonly List<string> Events = new List<string>();
            public void SelectLastRow(Table table) => Events.Add("select");
            public void InsertRowsBelow(int count)
            {
                Events.Add("insert" + count);
                if (FailInsert) throw new System.Runtime.InteropServices.COMException("insert failed");
            }
            public void PumpMessages()
            {
                Events.Add("pump");
                if (FailPump) throw new InvalidOperationException("pump failed");
            }
        }

        [Theory]
        [InlineData(0, 2, false, 0)]
        [InlineData(5, 2, false, 3)]
        [InlineData(5, 2, true, 6)]
        [InlineData(5, 1, true, 10)]
        [InlineData(5, 4, false, 2)]
        [InlineData(5, 0, false, 3)]
        [InlineData(5, -1, false, 3)]
        [InlineData(3000, 2, false, 1000)]
        [InlineData(3000, 2, true, 1000)]
        public void Preallocation_rounds_up_applies_description_rows_and_caps_total(
            int images, int columns, bool descriptions, int expectedRows)
        {
            var added = 0;
            var table = AppendOnlyTable(() => { added++; });
            WordImageBatchOperations.PreAllocateRows(table, images, columns, descriptions);
            Assert.Equal(expectedRows, added);
        }

        [Fact]
        public void Row_append_failure_stops_fallback_at_the_first_failure()
        {
            var attempted = 0;
            var added = 0;
            var table = AppendOnlyTable(() =>
            {
                attempted++;
                if (attempted == 3) throw new System.Runtime.InteropServices.COMException("append failed");
                added++;
            });
            WordImageBatchOperations.BatchAddRows(table, 5);
            Assert.Equal(3, attempted);
            Assert.Equal(2, added);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(-1)]
        public void Nonpositive_row_count_does_not_touch_the_table(int count)
        {
            var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method));
            WordImageBatchOperations.BatchAddRows(table, count);
        }

        [Fact]
        public void A_resize_cell_read_failure_does_not_stop_other_cells()
        {
            var visited = new List<string>();
            var inline = Proxy<InlineShapes>((method, args) =>
            {
                Assert.Equal("get_Count", method); return 0;
            });
            var range = Proxy<Microsoft.Office.Interop.Word.Range>((method, args) =>
            {
                Assert.Equal("get_InlineShapes", method); return inline;
            });
            var columns = Proxy<Columns>((method, args) =>
            {
                Assert.Equal("get_Count", method); return 2;
            });
            var table = Proxy<Table>((method, args) =>
            {
                if (method == "get_Columns") return columns;
                Assert.Equal("Cell", method);
                var key = args[0] + ":" + args[1];
                visited.Add(key);
                return Proxy<Cell>((cellMethod, cellArgs) =>
                {
                    Assert.Equal("get_Range", cellMethod);
                    if (key == "1:1") throw new System.Runtime.InteropServices.COMException("cell unreadable");
                    return range;
                });
            });
            WordImageBatchOperations.BatchResizeImages(table, 1, 2);
            Assert.Equal(new[] { "1:1", "1:2", "2:1", "2:2" }, visited);
        }

        private static Table AppendOnlyTable(Action append)
        {
            var rows = Proxy<Rows>((method, args) =>
            {
                Assert.Equal("Add", method); append(); return null;
            });
            return Proxy<Table>((method, args) =>
            {
                Assert.Equal("get_Rows", method); return rows;
            });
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
