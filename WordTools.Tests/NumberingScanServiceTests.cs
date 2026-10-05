using System.Runtime.InteropServices;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingScanServiceTests
    {
        [Fact]
        public void NextNumber_skips_blank_right_cells_and_uses_last_left_number()
        {
            // test2.docx: 26/27, title, photo/N/A, 28/blank,
            // title, photo/N/A, 29/blank, title, insertion point.
            var numbers = new Dictionary<(int, int), int>
            {
                [(59, 1)] = 26, [(59, 2)] = 27,
                [(62, 1)] = 28, [(65, 1)] = 29
            };

            int actual = NumberingScanService.CalculateNextSequenceNumber(
                67, 2, (row, column) => numbers.TryGetValue((row, column), out int value)
                    ? value : (int?)null);

            Assert.Equal(30, actual);
        }

        [Theory]
        [InlineData(1, 1)]
        [InlineData(2, 1)]
        [InlineData(3, 2)]
        [InlineData(4, 3)]
        public void NextNumber_reads_last_occupied_column_for_any_supported_row_width(
            int columnCount, int occupiedColumn)
        {
            int actual = NumberingScanService.CalculateNextSequenceNumber(
                3, columnCount, (row, column) => row == 2 && column == occupiedColumn
                    ? 29 : (int?)null);

            Assert.Equal(30, actual);
        }

        [Fact]
        public void NextNumber_skips_unavailable_merged_cells_without_skipping_left_cell()
        {
            int actual = NumberingScanService.CalculateNextSequenceNumber(
                4, 2, (row, column) =>
                {
                    if (row == 3 || (row == 2 && column == 2))
                        throw new COMException("Cell unavailable");
                    return row == 2 && column == 1 ? 29 : (int?)null;
                });

            Assert.Equal(30, actual);
        }

        [Fact]
        public void NextNumber_uses_document_order_instead_of_maximum_value()
        {
            int actual = NumberingScanService.CalculateNextSequenceNumber(
                4, 2, (row, column) => row == 3 ? (column == 2 ? 7 : 99) : 100);

            Assert.Equal(8, actual);
        }

        [Fact]
        public void NextNumber_starts_at_one_when_no_prior_number_exists()
        {
            Assert.Equal(1, NumberingScanService.CalculateNextSequenceNumber(4, 2, (_, _) => null));
            Assert.Equal(1, NumberingScanService.CalculateNextSequenceNumber(
                1, 2, (_, _) => throw new InvalidOperationException("Must not read insertion row")));
        }
    }
}
