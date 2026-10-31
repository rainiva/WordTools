using System.IO;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 纯 state → 保存命令的投影：把窗体控件字段映射集中到此，
    /// 窗体只负责读取控件值并调用本 mapper；目录有效性（PersistLastFolderPath）也统一在此判定。
    /// </summary>
    public static class InsertPhotosSettingsCommandMapper
    {
        public static InsertPhotosSettingsSaveCommand Map(
            string imageHeightCm,
            string folderPath,
            bool needDescription,
            bool useFilenameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool includeRootImages,
            bool includeSubFolderImages,
            bool autoNumbering,
            bool useNativeNumbering,
            bool alignCenter,
            bool numberAfterDescription,
            int imagesPerRow,
            int folderMaxDepth = 1,
            FolderTitleFormat folderTitleFormat = FolderTitleFormat.CurrentFolderName)
        {
            return new InsertPhotosSettingsSaveCommand
            {
                LastImageHeightCm = imageHeightCm,
                PersistLastFolderPath = Directory.Exists(folderPath),
                LastFolderPath = folderPath,
                NeedDescription = needDescription,
                UseFilenameAsDescription = useFilenameAsDescription,
                UseFolderNameAsDescription = useFolderNameAsDescription,
                RemoveFilenameNumberPrefix = removeFilenameNumberPrefix,
                IncludeRootImages = includeRootImages,
                IncludeSubFolderImages = includeSubFolderImages,
                AutoNumbering = autoNumbering,
                UseNativeNumbering = useNativeNumbering,
                NumberAlignment = alignCenter ? 2 : 1,
                NumberPosition = numberAfterDescription ? 2 : 1,
                ImagesPerRow = imagesPerRow,
                FolderMaxDepth = folderMaxDepth,
                FolderTitleFormat = folderTitleFormat,
            };
        }
    }
}
