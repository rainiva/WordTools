using System;
using System.Globalization;

namespace WordTools.Services.Images
{
    internal struct ImageDimensionAdjustment
    {
        internal ImageDimensionAdjustment(bool shouldApply, float targetDimension, float scale)
        {
            ShouldApply = shouldApply;
            TargetDimension = targetDimension;
            Scale = scale;
        }
        internal bool ShouldApply { get; }
        internal float TargetDimension { get; }
        internal float Scale { get; }
    }

    internal static class ImageDimensionPolicy
    {
        private const float CentimetersToPoints = 28.35f;

        internal static ImageDimensionAdjustment GetMinimumHeightAdjustment(float height, float minimum)
        {
            bool apply = minimum > 0 && height < minimum;
            return new ImageDimensionAdjustment(apply, minimum, apply ? minimum / height : 1);
        }

        internal static ImageDimensionAdjustment GetWidthLimitAdjustment(float width, float available)
        {
            bool apply = width > available;
            return new ImageDimensionAdjustment(apply, available, apply ? available / width : 1);
        }

        internal static float ScaleDimension(float dimension, float scale) => dimension * scale;

        internal static float GetAvailableDimension(float cellDimension)
        {
            float available = cellDimension - 6;
            return available < 1 ? 1 : available;
        }

        internal static float GetInitialScale(float width, float height, float availableWidth,
            float availableHeight, bool fast)
        {
            float scale = width > availableWidth ? availableWidth / width : 1;
            if ((!fast || availableHeight > 10) && height * scale > availableHeight)
                scale = availableHeight / height;
            return scale;
        }

        /// <summary>Compute from the original dimensions. Column width wins when the requested minimum
        /// height cannot fit, matching the existing no-clipping rule without repeated COM resizing.</summary>
        internal static float GetFinalScale(float width, float height, float availableWidth,
            float availableHeight, float minimumHeight)
        {
            float scale = GetInitialScale(width, height, availableWidth, availableHeight, true);
            if (minimumHeight > 0) scale = Math.Max(scale, minimumHeight / height);
            return Math.Min(scale, availableWidth / width);
        }

        internal static float ConvertCMToPoints(float centimeters) => centimeters * CentimetersToPoints;

        internal static float ConvertPointsToCM(float points) => points / CentimetersToPoints;

        internal static bool ValidateAndConvertHeight(string input, IFormatProvider formatProvider, out float heightPoints)
        {
            heightPoints = -1;
            if (string.IsNullOrEmpty(input)) return true;
            float height;
            if (!float.TryParse(input, NumberStyles.Float | NumberStyles.AllowThousands, formatProvider ?? CultureInfo.InvariantCulture, out height) || height <= 0)
                return false;
            heightPoints = ConvertCMToPoints(height);
            return true;
        }

        internal static bool IsShapeAnchorWithinCell(int anchorStart, int anchorEnd, int cellStart, int cellEnd)
            => anchorStart >= cellStart && anchorEnd <= cellEnd;
    }
}
