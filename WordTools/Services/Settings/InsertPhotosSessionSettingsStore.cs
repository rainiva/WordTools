using System;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// Word 会话级每行图片数唯一持有者。仅存内存，打开/新建文档时重置，
    /// 默认 2、接受 1..4，绝不写注册表（INV-WRITER）。
    /// </summary>
    public sealed class InsertPhotosSessionSettingsStore : IInsertPhotosSessionSettingsStore
    {
        private int _imagesPerRow = InsertPhotosLayoutUiState.DefaultImagesPerRow;

        /// <summary>开始新的文档使用会话；不依赖 WINWORD 是否真正退出。</summary>
        public void Reset() => _imagesPerRow = InsertPhotosLayoutUiState.DefaultImagesPerRow;

        public InsertPhotosSessionSettings Load()
        {
            return new InsertPhotosSessionSettings { ImagesPerRow = _imagesPerRow };
        }

        public void Save(InsertPhotosSessionSettings value)
        {
            if (value == null) throw new ArgumentNullException(nameof(value));
            if (value.ImagesPerRow < 1 || value.ImagesPerRow > 4)
                throw new ArgumentOutOfRangeException(nameof(value), "每行图片数必须在 1..4 之间。");
            _imagesPerRow = value.ImagesPerRow;
        }
    }
}
