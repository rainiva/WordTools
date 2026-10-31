using System;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    internal static class WordToolsLogRedirect
    {
        // 单元测试会大量走失败分支；不能把这些告警写进开发者本机的真实日志。
        [ModuleInitializer]
        internal static void RedirectToTemp()
        {
            WordToolsLog.LogPath = Path.Combine(Path.GetTempPath(), "WordTools.Tests", "wordtools.log");
        }
    }

    [Collection(nameof(WordToolsLogTests))]
    public sealed class WordToolsLogTests : IDisposable
    {
        private readonly string _originalPath = WordToolsLog.LogPath;
        private readonly string _dir = Path.Combine(Path.GetTempPath(), "WordToolsLogTests-" + Guid.NewGuid().ToString("N"));

        public WordToolsLogTests()
        {
            WordToolsLog.LogPath = Path.Combine(_dir, "sub", "wordtools.log");
        }

        public void Dispose()
        {
            WordToolsLog.LogPath = _originalPath;
            try { Directory.Delete(_dir, true); } catch (IOException) { }
        }

        [Fact]
        public void Warn_creates_the_folder_and_appends_one_utf8_line_per_call()
        {
            WordToolsLog.Warn("[WordImageCellWriter] 行高规则读取失败: boom");
            WordToolsLog.Warn("second\r\nline");

            byte[] bytes = File.ReadAllBytes(WordToolsLog.LogPath);
            Assert.False(bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF, "log must be UTF-8 without BOM");
            // 其他测试类并行运行时也可能写入同一路径，只核对本测试自己的两行。
            string[] lines = File.ReadAllLines(WordToolsLog.LogPath, Encoding.UTF8);
            Assert.Contains(lines, l => l.EndsWith(" [WordImageCellWriter] 行高规则读取失败: boom", StringComparison.Ordinal));
            Assert.Contains(lines, l => l.EndsWith(" second  line", StringComparison.Ordinal));
        }

        [Fact]
        public void Warn_rolls_the_file_once_it_reaches_the_size_cap()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(WordToolsLog.LogPath));
            File.WriteAllBytes(WordToolsLog.LogPath, new byte[1024 * 1024]);
            File.WriteAllText(WordToolsLog.LogPath + ".1", "older");

            WordToolsLog.Warn("after roll");

            Assert.Equal(1024 * 1024, new FileInfo(WordToolsLog.LogPath + ".1").Length);
            Assert.Contains(File.ReadAllLines(WordToolsLog.LogPath), l => l.EndsWith(" after roll", StringComparison.Ordinal));
        }

        [Fact]
        public void Warn_never_throws_when_the_log_cannot_be_written()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(WordToolsLog.LogPath));
            using (new FileStream(WordToolsLog.LogPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            {
                WordToolsLog.Warn("locked");
            }

            WordToolsLog.LogPath = "\0invalid";
            WordToolsLog.Warn("invalid path");
        }
    }
}
