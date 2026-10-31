using System;
using System.IO;

namespace WordTools.Services
{
    public enum FolderTitleFormat
    {
        CurrentFolderName = 0,
        RelativePath = 1
    }

    /// <summary>文件夹扫描选项；0 表示全部层级，根图片范围由独立开关控制。</summary>
    public sealed class FolderInsertOptions
    {
        public FolderInsertOptions(int maxDepth = 1,
            FolderTitleFormat titleFormat = FolderTitleFormat.CurrentFolderName)
        {
            if (maxDepth != 0 && maxDepth != 1 && maxDepth != 2 && maxDepth != 3)
                throw new ArgumentOutOfRangeException(nameof(maxDepth));
            if (titleFormat != FolderTitleFormat.CurrentFolderName && titleFormat != FolderTitleFormat.RelativePath)
                throw new ArgumentOutOfRangeException(nameof(titleFormat));
            MaxDepth = maxDepth;
            TitleFormat = titleFormat;
        }

        public int MaxDepth { get; }
        public FolderTitleFormat TitleFormat { get; }

        public string BuildTitle(string rootPath, string folderPath)
        {
            string root = Path.GetFullPath(rootPath);
            string folder = Path.GetFullPath(folderPath);
            string prefix = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            bool isRoot = string.Equals(root.TrimEnd('\\', '/'), folder.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase);
            // 目录分隔符必须参与边界判断，photos2 不能被视作 photos 的子目录。
            if (!isRoot && !folder.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("分组目录不在所选文件夹范围内。", nameof(folderPath));
            return isRoot || TitleFormat == FolderTitleFormat.CurrentFolderName
                ? FileService.GetFolderName(folder) : folder.Substring(prefix.Length);
        }

        /// <summary>解析已存入 Word 的相对标题，不访问磁盘；供严格编号识别使用。</summary>
        public static bool TryReadRelativeFolderName(string title, out string folderName)
        {
            folderName = null;
            if (string.IsNullOrEmpty(title)) return false;
            string[] parts = title.Split('\\');
            if (parts.Length < 2) return false;
            char[] invalid = Path.GetInvalidFileNameChars();
            foreach (string part in parts)
                if (part.Length == 0 || part == "." || part == ".." || part.IndexOfAny(invalid) >= 0)
                    return false;
            folderName = parts[parts.Length - 1];
            return true;
        }
    }
}
