using System.Globalization;
using WordTools.Services.Images;
using Xunit;

namespace WordTools.Tests
{
    public sealed class ImageOwnershipTests
    {
        [Theory]
        [InlineData(10f, -1f, false, 1f)]
        [InlineData(10f, 0f, false, 1f)]
        [InlineData(10f, 10f, false, 1f)]
        [InlineData(20f, 10f, false, 1f)]
        [InlineData(10f, 40f, true, 4f)]
        public void Minimum_height_adjustment_only_expands(float height, float minimum, bool expected, float scale)
        {
            var adjustment = ImageDimensionPolicy.GetMinimumHeightAdjustment(height, minimum);
            Assert.Equal(expected, adjustment.ShouldApply);
            Assert.Equal(scale, adjustment.Scale);
            Assert.Equal(minimum, adjustment.TargetDimension);
            Assert.Equal(20f * scale, ImageDimensionPolicy.ScaleDimension(20f, adjustment.Scale));
        }

        [Theory]
        [InlineData(20f, 50f, false, 1f)]
        [InlineData(50f, 50f, false, 1f)]
        [InlineData(80f, 50f, true, 0.625f)]
        public void Width_limit_adjustment_only_shrinks(float width, float available, bool expected, float scale)
        {
            var adjustment = ImageDimensionPolicy.GetWidthLimitAdjustment(width, available);
            Assert.Equal(expected, adjustment.ShouldApply);
            Assert.Equal(scale, adjustment.Scale);
            Assert.Equal(available, adjustment.TargetDimension);
        }

        [Theory]
        [InlineData(0f, 1f)]
        [InlineData(6f, 1f)]
        [InlineData(7f, 1f)]
        [InlineData(100f, 94f)]
        public void Available_dimension_reserves_six_points_and_clamps_to_one(float size, float expected)
            => Assert.Equal(expected, ImageDimensionPolicy.GetAvailableDimension(size));

        [Theory]
        [InlineData(100f, 50f, 50f, 40f, false, 0.5f)]
        [InlineData(100f, 100f, 80f, 40f, false, 0.4f)]
        [InlineData(20f, 20f, 100f, 100f, false, 1f)]
        [InlineData(20f, 20f, 100f, 10f, true, 1f)]
        [InlineData(20f, 20f, 100f, 10f, false, 0.5f)]
        [InlineData(20f, 20f, 100f, 11f, true, 0.55f)]
        public void Initial_scale_preserves_fast_path_height_threshold(float width, float height,
            float availableWidth, float availableHeight, bool fast, float expected)
            => Assert.Equal(expected, ImageDimensionPolicy.GetInitialScale(width, height, availableWidth, availableHeight, fast));

        [Fact]
        public void Missing_explicit_culture_uses_invariant_format()
        {
            Assert.True(ImageDimensionPolicy.ValidateAndConvertHeight("2.5", null, out var points));
            Assert.Equal(ImageDimensionPolicy.ConvertCMToPoints(2.5f), points);
        }

        [Theory]
        [InlineData(0f)]
        [InlineData(1f)]
        [InlineData(2.5f)]
        [InlineData(100f)]
        public void Unit_conversion_round_trips_with_the_existing_factor(float centimeters)
        {
            var points = ImageDimensionPolicy.ConvertCMToPoints(centimeters);
            Assert.Equal(centimeters * 28.35f, points);
            Assert.InRange(System.Math.Abs(ImageDimensionPolicy.ConvertPointsToCM(points) - centimeters), 0f, 0.0001f);
        }

        [Theory]
        [InlineData(null, true)]
        [InlineData("", true)]
        [InlineData(" ", false)]
        [InlineData("0", false)]
        [InlineData("-1", false)]
        [InlineData("abc", false)]
        public void Empty_height_uses_sentinel_and_invalid_height_does_not_convert(string input, bool expected)
        {
            Assert.Equal(expected, ImageDimensionPolicy.ValidateAndConvertHeight(input, CultureInfo.InvariantCulture, out var points));
            Assert.Equal(-1f, points);
        }

        [Theory]
        [InlineData("en-US", "2.5")]
        [InlineData("fr-FR", "2,5")]
        public void Height_parser_uses_the_explicit_culture(string culture, string input)
        {
            Assert.True(ImageDimensionPolicy.ValidateAndConvertHeight(input, CultureInfo.GetCultureInfo(culture), out var points));
            Assert.Equal(ImageDimensionPolicy.ConvertCMToPoints(2.5f), points);
        }

        [Theory]
        [InlineData(10, 20, 10, 20, true)]
        [InlineData(11, 19, 10, 20, true)]
        [InlineData(9, 19, 10, 20, false)]
        [InlineData(11, 21, 10, 20, false)]
        public void Floating_anchor_must_fit_both_cell_boundaries(int start, int end, int cellStart, int cellEnd, bool expected)
            => Assert.Equal(expected, ImageDimensionPolicy.IsShapeAnchorWithinCell(start, end, cellStart, cellEnd));
    }
}
