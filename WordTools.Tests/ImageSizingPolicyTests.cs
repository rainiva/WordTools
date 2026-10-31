using WordTools.Services.Images;
using Xunit;

namespace WordTools.Tests
{
    public sealed class ImageSizingPolicyTests
    {
        [Theory]
        [InlineData(100f, 50f, 50f, 100f, -1f, 0.5f)]
        [InlineData(100f, 50f, 50f, 100f, 40f, 0.5f)]
        [InlineData(20f, 10f, 100f, 100f, 30f, 3f)]
        [InlineData(100f, 400f, 200f, 100f, -1f, 0.25f)]
        [InlineData(100f, 50f, 50f, 4f, -1f, 0.5f)]
        [InlineData(100f, 50f, 500f, 100f, -1f, 1f)]
        [InlineData(100f, 50f, 500f, 100f, 120f, 2.4f)]
        public void Final_scale_preserves_proportions_and_gives_column_width_priority(
            float width, float height, float availableWidth, float availableHeight, float minimumHeight, float expected)
        {
            float scale = ImageDimensionPolicy.GetFinalScale(width, height, availableWidth, availableHeight, minimumHeight);
            Assert.InRange(scale, expected - 0.00001f, expected + 0.00001f);
            Assert.True(width * scale <= availableWidth + 0.0001f);
        }
    }
}
