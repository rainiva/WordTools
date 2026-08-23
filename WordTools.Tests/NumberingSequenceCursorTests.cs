using System;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingSequenceCursorTests
    {
        [Fact]
        public void TakeNext_returns_one_through_four_without_offset()
        {
            var cursor = new NumberingSequenceCursor(1);

            Assert.Equal(1, cursor.TakeNext());
            Assert.Equal(2, cursor.TakeNext());
            Assert.Equal(3, cursor.TakeNext());
            Assert.Equal(4, cursor.TakeNext());
        }

        [Fact]
        public void TakeNext_respects_non_one_start()
        {
            var cursor = new NumberingSequenceCursor(7);

            Assert.Equal(7, cursor.TakeNext());
            Assert.Equal(8, cursor.TakeNext());
        }

        [Fact]
        public void Constructor_rejects_non_positive_start()
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => new NumberingSequenceCursor(0));
        }
    }
}
