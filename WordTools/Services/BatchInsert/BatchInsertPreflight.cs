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

        public static BatchInsertRequest CreateFolderRequest(
            string folderPath,
            bool includeRootImages,
            bool includeSubFolderImages,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering,
            int numberAlignment,
            int numberPosition)
        {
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

            return CreateRequest(
                groups,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
        }

        public static BatchInsertRequest CreateSelectedRequest(
            string[] files,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering,
            int numberAlignment,
            int numberPosition)
        {
            var selectedFiles = files ?? new string[0];
            var groups = new List<BatchInsertGroup>();
            if (selectedFiles.Length > 0)
            {
                string parentFolder = FileService.GetParentFolder(selectedFiles[0]);
                groups.Add(new BatchInsertGroup
                {
                    Title = string.IsNullOrEmpty(parentFolder) ? string.Empty : FileService.GetFolderName(parentFolder),
                    Files = selectedFiles,
                    CreateTitleRow = false
                });
            }

            return CreateRequest(
                groups,
                minHeight,
                needDescription,
                useFileNameAsDescription,
                useFolderNameAsDescription,
                removeFilenameNumberPrefix,
                needAutoNumbering,
                useNativeNumbering,
                numberAlignment,
                numberPosition);
        }

        private static BatchInsertRequest CreateRequest(
            IReadOnlyList<BatchInsertGroup> groups,
            float minHeight,
            bool needDescription,
            bool useFileNameAsDescription,
            bool useFolderNameAsDescription,
            bool removeFilenameNumberPrefix,
            bool needAutoNumbering,
            bool useNativeNumbering,
            int numberAlignment,
            int numberPosition)
        {
            return new BatchInsertRequest
            {
                Groups = groups ?? new List<BatchInsertGroup>(),
                MinHeight = minHeight,
                NeedDescription = needDescription,
                UseFileNameAsDescription = useFileNameAsDescription,
                UseFolderNameAsDescription = useFolderNameAsDescription,
                RemoveFilenameNumberPrefix = removeFilenameNumberPrefix,
                NeedAutoNumbering = needAutoNumbering,
                UseNativeNumbering = useNativeNumbering,
                NumberAlignment = numberAlignment,
                NumberPosition = numberPosition
            };
        }
    }
}
