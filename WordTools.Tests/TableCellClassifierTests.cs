using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 通过生产构造函数构造信号，避免测试绕过任何一个布尔信号。
    /// </summary>
    internal static class TableCellSignalsFixture
    {
        internal static TableCellSignals Create(
            string text = "",
            bool hasInlineImage = false,
            bool hasFloatingImage = false,
            bool hasSeqField = false,
            bool hasOtherField = false,
            bool hasContentControl = false,
            bool hasBookmark = false,
            bool hasComment = false,
            bool hasRevision = false,
            bool hasNestedTable = false,
            bool isMerged = false,
            bool isUnreadable = false)
        {
            return new TableCellSignals(
                text,
                hasInlineImage,
                hasFloatingImage,
                hasSeqField,
                hasOtherField,
                hasContentControl,
                hasBookmark,
                hasComment,
                hasRevision,
                hasNestedTable,
                isMerged,
                isUnreadable);
        }
    }

    public sealed class TableCellClassifierTests
    {
        [Theory]
        [InlineData("", false, false, false, (int)TableCellContentKind.Empty)]
        [InlineData("N/A", false, false, false, (int)TableCellContentKind.PureNaPlaceholder)]
        [InlineData(" N/A ", false, false, false, (int)TableCellContentKind.PureNaPlaceholder)]
        [InlineData(" n/a ", false, false, false, (int)TableCellContentKind.Text)]
        [InlineData("N/A", true, false, false, (int)TableCellContentKind.Field)]
        [InlineData("hello", false, false, false, (int)TableCellContentKind.Text)]
        [InlineData("   ", false, false, false, (int)TableCellContentKind.Empty)]
        public void Classify_basic_text_field_and_image_cases(
            string text, bool hasField, bool hasImage, bool unreadable, int expected)
        {
            var signals = TableCellSignalsFixture.Create(
                text: text,
                hasOtherField: hasField,
                hasInlineImage: hasImage,
                isUnreadable: unreadable);
            Assert.Equal((TableCellContentKind)expected, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_protected_object_before_visible_empty_text()
        {
            var signals = TableCellSignalsFixture.Create(text: "", hasBookmark: true);
            Assert.Equal(TableCellContentKind.Bookmark, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_unreadable_wins_over_every_other_signal()
        {
            var signals = TableCellSignalsFixture.Create(
                text: "N/A",
                hasInlineImage: true,
                hasOtherField: true,
                hasContentControl: true,
                hasBookmark: true,
                hasNestedTable: true,
                isMerged: true,
                isUnreadable: true);

            Assert.Equal(TableCellContentKind.Unreadable, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_merged_wins_over_protected_objects_and_images()
        {
            var signals = TableCellSignalsFixture.Create(
                text: "hello",
                hasInlineImage: true,
                hasBookmark: true,
                isMerged: true);

            Assert.Equal(TableCellContentKind.Merged, TableCellClassifier.Classify(signals));
        }

        [Theory]
        [InlineData((int)TableCellContentKind.NestedTable)]
        [InlineData((int)TableCellContentKind.ContentControl)]
        [InlineData((int)TableCellContentKind.Comment)]
        [InlineData((int)TableCellContentKind.Revision)]
        [InlineData((int)TableCellContentKind.Bookmark)]
        public void Classify_protected_objects_win_over_images_and_text(int expectedValue)
        {
            var expected = (TableCellContentKind)expectedValue;
            var signals = TableCellSignalsFixture.Create(
                text: "N/A",
                hasInlineImage: true,
                hasFloatingImage: true,
                hasOtherField: true,
                hasContentControl: expected == TableCellContentKind.ContentControl,
                hasBookmark: expected == TableCellContentKind.Bookmark,
                hasComment: expected == TableCellContentKind.Comment,
                hasRevision: expected == TableCellContentKind.Revision,
                hasNestedTable: expected == TableCellContentKind.NestedTable);

            Assert.Equal(expected, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_inline_image_wins_over_field_and_text()
        {
            var signals = TableCellSignalsFixture.Create(
                text: "N/A", hasInlineImage: true, hasSeqField: true, hasOtherField: true);

            Assert.Equal(TableCellContentKind.InlineImage, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_floating_image_wins_over_field_and_text()
        {
            var signals = TableCellSignalsFixture.Create(
                text: "hello", hasFloatingImage: true, hasSeqField: true);

            Assert.Equal(TableCellContentKind.FloatingImage, TableCellClassifier.Classify(signals));
        }

        [Fact]
        public void Classify_seq_field_and_other_field_both_map_to_field()
        {
            Assert.Equal(
                TableCellContentKind.Field,
                TableCellClassifier.Classify(TableCellSignalsFixture.Create(text: "1.", hasSeqField: true)));
            Assert.Equal(
                TableCellContentKind.Field,
                TableCellClassifier.Classify(TableCellSignalsFixture.Create(text: "x", hasOtherField: true)));
        }

        [Fact]
        public void Classify_null_signals_is_unreadable_not_empty()
        {
            Assert.Equal(TableCellContentKind.Unreadable, TableCellClassifier.Classify(null));
        }

        [Theory]
        [InlineData("N/A", true)]
        [InlineData(" N/A ", true)]
        [InlineData("n/a", false)]
        [InlineData("N/a", false)]
        [InlineData("N/A ", true)]
        [InlineData("N/Ax", false)]
        [InlineData("", false)]
        public void IsPureNaPlaceholder_is_whitespace_trimmed_and_case_sensitive(string text, bool expected)
        {
            Assert.Equal(expected, TableCellClassifier.IsPureNaPlaceholder(text));
        }
    }
}
