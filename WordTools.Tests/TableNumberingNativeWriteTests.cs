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
        public void Resolve_rejects_native_with_number_after()
        {
            var policy = NativeNumberingPolicy.Resolve(true, 2);
            Assert.False(policy.Allowed);
        }
    }
}
