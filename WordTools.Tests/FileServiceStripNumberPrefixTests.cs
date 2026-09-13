using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class FileServiceStripNumberPrefixTests
    {
        [Theory]
        [InlineData("01. 大门", "大门")]
        [InlineData("2-车间", "车间")]
        [InlineData("1.大门", "大门")]
        [InlineData("9999. 末位", "末位")]
        [InlineData("3.15 消费者权益日", "3.15 消费者权益日")]
        [InlineData("1-2 全景", "1-2 全景")]
        [InlineData("20240315-现场", "20240315-现场")]
        [InlineData("10000. 图", "10000. 图")]
        [InlineData("大门", "大门")]
        [InlineData("1.", "1.")]
        [InlineData("01 .图", "01 .图")]
        public void StripLeadingNumberPrefix_cases(string input, string expected)
        {
            Assert.Equal(expected, FileService.StripLeadingNumberPrefix(input));
        }

        [Fact]
        public void StripLeadingNumberPrefix_null_returns_null()
        {
            Assert.Null(FileService.StripLeadingNumberPrefix(null));
        }

        [Fact]
        public void StripLeadingNumberPrefix_whitespace_returns_input()
        {
            Assert.Equal("   ", FileService.StripLeadingNumberPrefix("   "));
        }
    }
}
