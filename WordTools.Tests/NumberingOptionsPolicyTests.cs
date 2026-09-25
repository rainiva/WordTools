using System;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 编号选项唯一决策点 <see cref="NumberingOptionsPolicy"/> 的行为契约（Task 7）。
    /// 取代原 <c>NativeNumberingPolicy</c> 的「允许/拒绝」语义：改为把 native+after 归一为 before，
    /// 并把 alignment/position 的范围校验收敛到此，供 UI、BatchInsertOptions、自动化共同复用。
    /// </summary>
    public class NumberingOptionsPolicyTests
    {
        [Fact]
        public void Native_numbering_with_after_is_normalized_to_before_and_flagged()
        {
            var result = NumberingOptionsPolicy.Normalize(
                useNativeNumbering: true, numberAlignment: 2, numberPosition: 2);

            Assert.Equal(1, result.NumberPosition);
            Assert.True(result.WasNormalized);
        }

        [Fact]
        public void Native_numbering_with_before_is_left_untouched()
        {
            var result = NumberingOptionsPolicy.Normalize(
                useNativeNumbering: true, numberAlignment: 1, numberPosition: 1);

            Assert.Equal(1, result.NumberPosition);
            Assert.Equal(1, result.NumberAlignment);
            Assert.False(result.WasNormalized);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        public void Plain_text_preserves_any_valid_position(int numberPosition)
        {
            var result = NumberingOptionsPolicy.Normalize(
                useNativeNumbering: false, numberAlignment: 2, numberPosition: numberPosition);

            Assert.Equal(numberPosition, result.NumberPosition);
            Assert.False(result.WasNormalized);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(4)]
        [InlineData(-1)]
        public void Out_of_range_alignment_is_rejected(int numberAlignment)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => NumberingOptionsPolicy.Normalize(false, numberAlignment, 1));
        }

        [Theory]
        [InlineData(0)]
        [InlineData(3)]
        [InlineData(-2)]
        public void Out_of_range_position_is_rejected(int numberPosition)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => NumberingOptionsPolicy.Normalize(false, 2, numberPosition));
        }
    }
}
