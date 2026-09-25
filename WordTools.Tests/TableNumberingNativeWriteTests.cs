using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class TableNumberingNativeWriteTests
    {
        [Theory]
        [InlineData("3. 描述", "描述")]
        [InlineData("描述", "描述")]
        public void PrepareCellTextForNativeNumbering_strips_prefix(string input, string expected)
        {
            Assert.Equal(expected, NumberingTextParser.PrepareCellTextForNativeNumbering(input));
        }

        [Fact]
        public void Native_with_number_after_is_normalized_to_before()
        {
            var result = NumberingOptionsPolicy.Normalize(
                useNativeNumbering: true, numberAlignment: 2, numberPosition: 2);
            Assert.True(result.WasNormalized);
            Assert.Equal(1, result.NumberPosition);
        }
    }
}
