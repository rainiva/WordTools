using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertTargetIdentityTests
    {
        [Fact]
        public void Identity_matches_only_same_document_table_and_cell()
        {
            var value = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);
            Assert.True(value.Matches(new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220)));
            Assert.False(value.Matches(new BatchInsertTargetIdentity("doc-2", 100, 500, 4, 3, 220)));
            Assert.False(value.Matches(new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 2, 220)));
        }

        [Fact]
        public void Identity_rejects_null_and_reports_inequality_by_equality_contract()
        {
            var value = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);

            Assert.False(value.Matches(null));
            Assert.False(value.Equals(null));
            Assert.False(value.Equals("doc-1"));
            Assert.True(value.Equals(new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220)));
        }

        [Theory]
        [InlineData(99, 500, 4, 3, 220)]
        [InlineData(100, 501, 4, 3, 220)]
        [InlineData(100, 500, 5, 3, 220)]
        [InlineData(100, 500, 4, 3, 221)]
        public void Identity_detects_each_independent_field_drift(
            int tableStart, int tableEnd, int rowIndex, int columnIndex, int cellStart)
        {
            var value = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);
            var drifted = new BatchInsertTargetIdentity("doc-1", tableStart, tableEnd, rowIndex, columnIndex, cellStart);

            Assert.False(value.Matches(drifted));
            Assert.NotEqual(value.GetHashCode(), drifted.GetHashCode());
        }

        [Fact]
        public void Identity_hash_is_stable_for_equal_values()
        {
            var left = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);
            var right = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);

            Assert.Equal(left.GetHashCode(), right.GetHashCode());
        }

        [Fact]
        public void Identity_normalizes_null_document_key()
        {
            var value = new BatchInsertTargetIdentity(null, 1, 2, 3, 4, 5);

            Assert.Equal(string.Empty, value.DocumentKey);
            Assert.True(value.Matches(new BatchInsertTargetIdentity(string.Empty, 1, 2, 3, 4, 5)));
        }
    }
}
