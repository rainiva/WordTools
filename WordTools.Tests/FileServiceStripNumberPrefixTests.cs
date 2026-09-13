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
        [InlineData("105 Hi-pot test", "Hi-pot test")]   // 空格分隔
        [InlineData("112 3M tape test", "3M tape test")] // 空格后名称以数字开头（3M）
        [InlineData("105 106 对比测试", "106 对比测试")]   // 已知取舍：连续两段数字剥第一段
        [InlineData("105  Hi-pot", "Hi-pot")]            // 多个空格
        [InlineData("2024 年会合影", "年会合影")]         // 已知取舍：年份+空格也会被视为序号
        [InlineData("105", "105")]                       // 纯数字无分隔符 → 不匹配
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
