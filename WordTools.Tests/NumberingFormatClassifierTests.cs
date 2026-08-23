using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingFormatClassifierTests
    {
        [Theory]
        [InlineData(true, false, "1. x", NumberingFormat.Native)]
        [InlineData(false, true, "x", NumberingFormat.LegacySeq)]
        [InlineData(false, false, "2. x", NumberingFormat.PlainText)]
        [InlineData(false, false, "x", NumberingFormat.None)]
        public void Classify_returns_expected(
            bool hasListFormat,
            bool hasSeqField,
            string cellText,
            NumberingFormat expected)
        {
            var signals = new NumberingFormatSignals(hasListFormat, hasSeqField, cellText);
            Assert.Equal(expected, NumberingFormatClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_prefers_native_over_plain_text()
        {
            var signals = new NumberingFormatSignals(true, false, "2. x");
            Assert.Equal(NumberingFormat.Native, NumberingFormatClassifier.Classify(signals));
        }
    }
}
