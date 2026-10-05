using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingTextParserTests
    {
        [Theory]
        [InlineData("1. 描述", 1, true)]
        [InlineData("12. abc", 12, true)]
        [InlineData("描述", 0, false)]
        [InlineData("", 0, false)]
        [InlineData("abc", 0, false)]
        [InlineData("1.2 型号", 0, false)]
        [InlineData("1.model", 0, false)]
        public void TryParseLeadingNumber_parses_plain_text_prefix(string text, int expected, bool shouldParse)
        {
            bool parsed = NumberingTextParser.TryParseLeadingNumber(text, out int number);

            Assert.Equal(shouldParse, parsed);
            if (shouldParse)
            {
                Assert.Equal(expected, number);
            }
        }

        [Theory]
        [InlineData("12. abc", "abc")]
        [InlineData("1. ", "")]
        [InlineData("abc", "abc")]
        [InlineData("", "")]
        [InlineData("1.2 型号", "1.2 型号")]
        public void StripPlainTextNumberPrefix_removes_leading_number_dot(string input, string expected)
        {
            Assert.Equal(expected, NumberingTextParser.StripPlainTextNumberPrefix(input));
        }

        [Theory]
        [InlineData("3. 描述", "描述")]
        [InlineData("描述", "描述")]
        public void PrepareCellTextForNativeNumbering_strips_plain_prefix(string input, string expected)
        {
            Assert.Equal(expected, NumberingTextParser.PrepareCellTextForNativeNumbering(input));
        }

        [Theory]
        [InlineData("1.", "")]
        [InlineData("12. 描述", "描述")]
        [InlineData("描述", "描述")]
        [InlineData("1.2 型号", "1.2 型号")]
        public void PrepareCellTextForPlainNumbering_removes_existing_number_only(
            string input,
            string expected)
        {
            Assert.Equal(expected, NumberingTextParser.PrepareCellTextForPlainNumbering(input));
        }
    }
}
