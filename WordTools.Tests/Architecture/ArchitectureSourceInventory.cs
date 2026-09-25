using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace WordTools.Tests.Architecture
{
    /// <summary>
    /// 只读测量器：以 <c>WordTools.csproj</c> 的实际 <c>&lt;Compile Include&gt;</c> 清单为准解析生产源码，
    /// 忽略磁盘上未参与编译的孤儿文件。禁止任何写操作。
    /// </summary>
    public sealed class ArchitectureSourceFile
    {
        public ArchitectureSourceFile(string projectRelativePath, string absolutePath, string text)
        {
            ProjectRelativePath = projectRelativePath;
            AbsolutePath = absolutePath;
            Text = text;
        }

        /// <summary>相对 WordTools 项目目录，使用正斜杠，例如 <c>Services/ConfigService.cs</c>。</summary>
        public string ProjectRelativePath { get; }

        public string AbsolutePath { get; }

        public string Text { get; }

        /// <summary>物理行数，与 <c>wc -l</c>（换行符计数）一致：以换行符分隔的行数，
        /// 若文本以换行结尾则不计末尾空行。</summary>
        public int LineCount
        {
            get
            {
                int newlines = 0;
                for (int i = 0; i < Text.Length; i++)
                {
                    if (Text[i] == '\n') newlines++;
                }
                return Text.Length > 0 && !Text.EndsWith("\n") ? newlines + 1 : newlines;
            }
        }

        public string FileName => Path.GetFileName(AbsolutePath);

        /// <summary>位于 Services/Adapters 之下（正斜杠、大小写不敏感）。</summary>
        public bool IsServicesAdapter =>
            ProjectRelativePath.Replace('\\', '/').StartsWith("Services/Adapters/", StringComparison.OrdinalIgnoreCase);
    }

    public sealed class ArchitectureSourceInventory
    {
        private static readonly Regex CompileItemRegex =
            new Regex("<Compile\\s+Include=\"([^\"]+)\"", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private ArchitectureSourceInventory(IReadOnlyList<ArchitectureSourceFile> files)
        {
            Files = files;
        }

        public static string RepoRoot { get; } = Path.GetFullPath(
            Path.Combine(AppContext.BaseDirectory, "..", "..", "..", ".."));

        public IReadOnlyList<ArchitectureSourceFile> Files { get; }

        /// <summary>返回 <c>WordTools/</c> 项目目录的绝对路径。</summary>
        public static string ProductionProjectDir => Path.Combine(RepoRoot, "WordTools");

        /// <summary>
        /// 解析生产项目编译清单并读取源码。仅包含 csproj 明确列出的文件，磁盘孤儿文件不计入。
        /// </summary>
        public static ArchitectureSourceInventory LoadProduction()
        {
            return LoadFromCsproj(Path.Combine(ProductionProjectDir, "WordTools.csproj"));
        }

        public static ArchitectureSourceInventory LoadFromCsproj(string csprojPath)
        {
            csprojPath = Path.GetFullPath(csprojPath);
            string projectDir = Path.GetDirectoryName(csprojPath);
            string csprojText = File.ReadAllText(csprojPath, new UTF8Encoding(false));

            var files = new List<ArchitectureSourceFile>();
            foreach (Match match in CompileItemRegex.Matches(csprojText))
            {
                string include = match.Groups[1].Value;
                string absolute = Path.GetFullPath(Path.Combine(projectDir, include));
                if (!File.Exists(absolute))
                {
                    // 清单指向缺失文件：跳过但保留可诊断信息（调用方可对比清单数与解析数）。
                    continue;
                }

                string normalizedRelative = Path
                    .GetRelativePath(projectDir, absolute)
                    .Replace('\\', '/');
                string text = File.ReadAllText(absolute, new UTF8Encoding(false));
                files.Add(new ArchitectureSourceFile(normalizedRelative, absolute, text));
            }

            return new ArchitectureSourceInventory(files);
        }

        /// <summary>返回 csproj 中列出的全部 <c>&lt;Compile Include&gt;</c> 相对路径（正斜杠），不做存在性过滤。</summary>
        public static IReadOnlyList<string> ListCsprojCompileItems()
        {
            string csprojPath = Path.Combine(ProductionProjectDir, "WordTools.csproj");
            string csprojText = File.ReadAllText(csprojPath, new UTF8Encoding(false));
            return CompileItemRegex.Matches(csprojText)
                .Select(m => m.Groups[1].Value.Replace('\\', '/'))
                .ToList();
        }

        /// <summary>磁盘上存在但未参与编译的 <c>*.cs</c>（排除 bin/obj），用于证明测量器忽略孤儿文件。
        /// 编译集合以当前实例（即由 <see cref="LoadProduction"/> 解析的清单）为准。</summary>
        public IReadOnlyList<string> ListDiskCompiledOrphans()
        {
            var compiled = new HashSet<string>(
                Files.Select(f => f.AbsolutePath), StringComparer.OrdinalIgnoreCase);
            var diskFiles = Directory
                .EnumerateFiles(ProductionProjectDir, "*.cs", SearchOption.AllDirectories)
                .Where(p => !IsBuildArtifact(p))
                .Select(Path.GetFullPath)
                .ToList();
            return diskFiles.Where(p => !compiled.Contains(p)).ToList();
        }

        private static bool IsBuildArtifact(string path)
        {
            string normalized = path.Replace('\\', '/');
            return normalized.Contains("/bin/") || normalized.Contains("/obj/");
        }

        public ArchitectureSourceFile Single(string projectRelativePath)
        {
            string want = projectRelativePath.Replace('\\', '/');
            return Files.FirstOrDefault(f =>
                string.Equals(f.ProjectRelativePath, want, StringComparison.OrdinalIgnoreCase))
                ?? throw new FileNotFoundException("编译清单中找不到源码文件: " + want);
        }

        /// <summary>包含指定文本片段的编译文件数。</summary>
        public int CountFilesContaining(string needle)
        {
            return Files.Count(f => f.Text.Contains(needle));
        }

        /// <summary>包含指定文本片段的编译文件相对路径列表（正斜杠、排序）。</summary>
        public IReadOnlyList<string> FilesContaining(string needle)
        {
            return Files
                .Where(f => f.Text.Contains(needle))
                .Select(f => f.ProjectRelativePath)
                .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
    }
}
