using System;
using System.Collections.Generic;

namespace WordTools.Services
{
    internal static class BatchInsertPreflight
    {
        /// <summary>
        /// 文件夹模式要求「根目录」「子目录」至少勾选一项，否则扫描结果必为空。
        /// </summary>
        public static bool IsFolderScopeValid(bool includeRootImages, bool includeSubFolderImages)
        {
            return includeRootImages || includeSubFolderImages;
        }

        /// <summary>
        /// 构建「插入文件夹」请求。
        /// 接续插图会生成分组标题行，与「从当前格继续」直接冲突，因此在任何磁盘扫描之前 fail-closed。
        /// </summary>
        public static BatchInsertRequest CreateFolderRequest(
            string folderPath,
            bool includeRootImages,
            bool includeSubFolderImages,
            BatchInsertOptions options)
        {
            if (options == null)
            {
                throw new ArgumentNullException(nameof(options));
            }

            if (options.ContinueFromCursor)
            {
                throw new ArgumentException(
                    "接续插图仅支持「选择文件」；插入文件夹会创建分组标题行，无法从当前行中间安全接续。",
                    nameof(options));
            }

            var imageFiles = FileService.GetImageFiles(folderPath, includeRootImages, includeSubFolderImages);
            var groups = new List<BatchInsertGroup>();

            if (includeRootImages && imageFiles.RootFiles != null && imageFiles.RootFiles.Length > 0)
            {
                groups.Add(new BatchInsertGroup
                {
                    Title = FileService.GetFolderName(folderPath),
                    Files = imageFiles.RootFiles,
                    CreateTitleRow = true
                });
            }

            if (includeSubFolderImages && imageFiles.SubfolderFiles != null)
            {
                var subfolders = FileService.NaturalSortFolders(
                    new List<string>(imageFiles.SubfolderFiles.Keys).ToArray());
                foreach (var subfolder in subfolders)
                {
                    var files = imageFiles.SubfolderFiles[subfolder];
                    if (files == null || files.Length == 0)
                    {
                        continue;
                    }

                    groups.Add(new BatchInsertGroup
                    {
                        Title = FileService.GetFolderName(subfolder),
                        Files = files,
                        CreateTitleRow = true
                    });
                }
            }

            return new BatchInsertRequest(
                BatchInsertSourceMode.Folder,
                folderPath,
                groups,
                options);
        }

        /// <summary>
        /// 构建「选择文件」请求。空列表不抛异常，由执行入口负责给出「未选择任何图片文件」提示。
        /// </summary>
        public static BatchInsertRequest CreateSelectedRequest(
            string[] files,
            BatchInsertOptions options)
        {
            if (options == null)
            {
                throw new ArgumentNullException(nameof(options));
            }

            var selectedFiles = files ?? new string[0];
            var groups = new List<BatchInsertGroup>();
            string sourcePath = string.Empty;
            if (selectedFiles.Length > 0)
            {
                string parentFolder = FileService.GetParentFolder(selectedFiles[0]);
                sourcePath = parentFolder ?? string.Empty;
                groups.Add(new BatchInsertGroup
                {
                    Title = string.IsNullOrEmpty(parentFolder) ? string.Empty : FileService.GetFolderName(parentFolder),
                    Files = selectedFiles,
                    CreateTitleRow = false
                });
            }

            return new BatchInsertRequest(
                BatchInsertSourceMode.SelectedFiles,
                sourcePath,
                groups,
                options);
        }
    }
}
