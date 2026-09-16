using System;
using WordTools.Services.Tables;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 多行插入的所有权范围推导契约（发布阻断修复 Task 3）。
    ///
    /// 所有权范围只能由「插入前确认的起点 + 行数增量核对后的数量」推导，绝不信任插入循环里
    /// 读到的新行 transient Index。范围必须不重复、严格递增且连续，否则恢复可能触及操作开始前
    /// 就存在的行。
    /// </summary>
    public sealed class InsertedRowOwnershipPolicyTests
    {
        [Fact]
        public void A_single_owned_row_is_just_the_first_row()
        {
            var range = InsertedRowOwnershipPolicy.CreateOwnedRange(firstOwnedRow: 5, count: 1);

            Assert.Equal(new[] { 5 }, range);
        }

        [Fact]
        public void Multiple_owned_rows_form_a_strictly_increasing_contiguous_range()
        {
            var range = InsertedRowOwnershipPolicy.CreateOwnedRange(firstOwnedRow: 5, count: 3);

            Assert.Equal(new[] { 5, 6, 7 }, range);
        }

        [Fact]
        public void The_first_physical_row_is_a_legal_start()
        {
            var range = InsertedRowOwnershipPolicy.CreateOwnedRange(firstOwnedRow: 1, count: 2);

            Assert.Equal(new[] { 1, 2 }, range);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(-1)]
        public void A_start_before_the_first_row_is_rejected(int firstOwnedRow)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => InsertedRowOwnershipPolicy.CreateOwnedRange(firstOwnedRow, count: 1));
        }

        [Theory]
        [InlineData(0)]
        [InlineData(-2)]
        public void A_non_positive_count_is_rejected(int count)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => InsertedRowOwnershipPolicy.CreateOwnedRange(firstOwnedRow: 5, count: count));
        }
    }
}
