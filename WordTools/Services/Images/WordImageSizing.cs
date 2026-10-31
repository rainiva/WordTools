using System;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Images
{
    /// <summary>所有图片入口共用的 COM 尺寸应用器；策略仍由纯 ImageDimensionPolicy 决定。</summary>
    internal static class WordImageSizing
    {
        internal static void Apply(InlineShape picture, float availableWidth, float availableHeight,
            float minimumHeight, Action<InlineShape, int> setAspectRatio, Action beforeMutation = null)
        {
            float width = picture.Width, height = picture.Height;
            if (width <= 0 || height <= 0 || float.IsNaN(width) || float.IsNaN(height)
                || float.IsInfinity(width) || float.IsInfinity(height))
                throw new InvalidOperationException("图片原始尺寸无效，无法按比例调整。");
            float scale = ImageDimensionPolicy.GetFinalScale(width, height,
                availableWidth, availableHeight, minimumHeight);
            beforeMutation?.Invoke();
            setAspectRatio(picture, -1);
            if (scale != 1f)
            {
                // 锁定比例后 Word 会联动 Height；再次设置 Height 会把缩放应用两次。
                beforeMutation?.Invoke();
                picture.Width = ImageDimensionPolicy.ScaleDimension(width, scale);
            }
        }
    }
}
