using System;
using System.Collections.Generic;
using System.IO;
using WordTools.Services.Settings;

namespace WordTools.Services
{
    /// <summary>
    /// 描述来源在窗体上是四个互斥单选，在状态里压成一个枚举：
    /// 四布尔组合能表达出「同时勾了两个」这类非法态，枚举不能。
    /// </summary>
    internal enum InsertPhotosDescriptionSource
    {
        None,
        Manual,
        Filename,
        FolderName,
    }

    /// <summary>校验失败后需要聚焦的输入框；<see cref="None"/> 表示该提示不指向具体输入框。</summary>
    internal enum InsertPhotosValidationTarget
    {
        None,
        FolderPath,
        ImageHeight,
    }

    /// <summary>
    /// 插图窗体在一次交互中的全部可选值快照：不含任何 WinForms 类型，
    /// 因此编排逻辑（<see cref="InsertPhotosPresenter"/>）可以脱离窗体被测试。
    /// </summary>
    internal sealed class InsertPhotosFormState
    {
        internal string FolderPath { get; set; } = string.Empty;
        internal string ImageHeightText { get; set; } = string.Empty;
        internal InsertPhotosDescriptionSource DescriptionSource { get; set; }
        internal bool RemoveFilenameNumberPrefix { get; set; }
        internal bool IncludeRootImages { get; set; } = true;
        internal bool IncludeSubFolderImages { get; set; } = true;
        internal int FolderMaxDepth { get; set; } = 1;
        internal FolderTitleFormat FolderTitleFormat { get; set; } = FolderTitleFormat.CurrentFolderName;
        internal bool AutoNumbering { get; set; }
        internal bool UseNativeNumbering { get; set; }
        internal int NumberPosition { get; set; } = 1;
        internal int NumberAlignment { get; set; } = 2;
        internal int ImagesPerRow { get; set; } = 2;
        internal bool ContinueFromCursor { get; set; }

        /// <summary>
        /// 设置快照 → 窗体状态。目录有效性在这里判定：存储的目录已不存在时留空，
        /// 让「选择文件夹」而不是一个死路径成为用户看到的第一件事。
        /// </summary>
        internal static InsertPhotosFormState FromSnapshot(InsertPhotosSettingsSnapshot snapshot)
        {
            string lastFolderPath = snapshot.LastFolderPath ?? string.Empty;
            return new InsertPhotosFormState
            {
                FolderPath = Directory.Exists(lastFolderPath) ? lastFolderPath : string.Empty,
                ImageHeightText = snapshot.LastImageHeightCm ?? string.Empty,
                DescriptionSource = ResolveDescriptionSource(snapshot),
                RemoveFilenameNumberPrefix = snapshot.RemoveFilenameNumberPrefix,
                IncludeRootImages = snapshot.IncludeRootImages,
                IncludeSubFolderImages = snapshot.IncludeSubFolderImages,
                FolderMaxDepth = snapshot.FolderMaxDepth,
                FolderTitleFormat = snapshot.FolderTitleFormat,
                AutoNumbering = snapshot.AutoNumbering,
                UseNativeNumbering = snapshot.UseNativeNumbering,
                NumberPosition = snapshot.NumberPosition,
                NumberAlignment = snapshot.NumberAlignment,
                ImagesPerRow = snapshot.ImagesPerRow,
                // 接续开关不持久化：每次打开窗体一律关闭。
                ContinueFromCursor = false,
            };
        }

        internal InsertPhotosNumberingUiState ToNumberingUiState()
        {
            return new InsertPhotosNumberingUiState
            {
                AutoNumbering = AutoNumbering,
                UseNativeNumbering = UseNativeNumbering,
                NumberPosition = NumberPosition,
                NumberAlignment = NumberAlignment,
            };
        }

        internal Dictionary<string, object> ToAutomationPeekSnapshot()
        {
            return new Dictionary<string, object>
            {
                ["folder_path"] = (FolderPath ?? string.Empty).Trim(),
                ["image_height_cm"] = (ImageHeightText ?? string.Empty).Trim(),
                ["need_description"] = DescriptionSource == InsertPhotosDescriptionSource.Manual,
                ["use_filename_as_description"] = DescriptionSource == InsertPhotosDescriptionSource.Filename,
                ["use_folder_name_as_description"] = DescriptionSource == InsertPhotosDescriptionSource.FolderName,
                ["include_root_images"] = IncludeRootImages,
                ["include_subfolder_images"] = IncludeSubFolderImages,
                ["folder_max_depth"] = FolderMaxDepth,
                ["folder_title_format"] = (int)FolderTitleFormat,
                ["auto_numbering"] = AutoNumbering,
                ["number_alignment_center"] = NumberAlignment == 2,
                ["number_after_description"] = NumberPosition == 2,
                ["images_per_row"] = ImagesPerRow,
                ["continue_from_cursor"] = ContinueFromCursor,
            };
        }

        internal string ToAutomationStateJson()
        {
            var parts = new List<string>();
            foreach (var entry in ToAutomationPeekSnapshot())
            {
                if (entry.Value is bool boolValue)
                {
                    parts.Add("\"" + entry.Key + "\":" + (boolValue ? "true" : "false"));
                }
                else
                {
                    parts.Add("\"" + entry.Key + "\":\"" + EscapeJsonValue(Convert.ToString(entry.Value)) + "\"");
                }
            }

            return "{" + string.Join(",", parts) + "}";
        }

        private static string EscapeJsonValue(string value)
        {
            return (value ?? string.Empty)
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"");
        }

        private static InsertPhotosDescriptionSource ResolveDescriptionSource(
            InsertPhotosSettingsSnapshot snapshot)
        {
            // 优先级唯一在此判定：窗体单选与请求字段都只是它的投影。
            if (snapshot.UseFolderNameAsDescription)
            {
                return InsertPhotosDescriptionSource.FolderName;
            }

            if (snapshot.UseFilenameAsDescription)
            {
                return InsertPhotosDescriptionSource.Filename;
            }

            if (snapshot.NeedDescription)
            {
                return InsertPhotosDescriptionSource.Manual;
            }

            return InsertPhotosDescriptionSource.None;
        }
    }
}
