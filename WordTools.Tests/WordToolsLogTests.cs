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

    // 其他测试类会并行调用 Warn，因此这里只用显式路径的 Write，不改全局 LogPath。
    public sealed class WordToolsLogTests : IDisposable
    {
        private readonly string _dir = Path.Combine(Path.GetTempPath(), "WordToolsLogTests-" + Guid.NewGuid().ToString("N"));
        private readonly string _path;

        public WordToolsLogTests()
        {
            _path = Path.Combine(_dir, "sub", "wordtools.log");
        }

        public void Dispose()
        {
            try { Directory.Delete(_dir, true); } catch (IOException) { }
        }

        [Fact]
        public void Write_creates_the_folder_and_appends_one_utf8_line_per_call()
        {
            WordToolsLog.Write(_path, "[WordImageCellWriter] 行高规则读取失败: boom");
            WordToolsLog.Write(_path, "second\r\nline");

            byte[] bytes = File.ReadAllBytes(_path);
            Assert.False(bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF, "log must be UTF-8 without BOM");
            string[] lines = File.ReadAllLines(_path, Encoding.UTF8);
            Assert.Equal(2, lines.Length);
            Assert.EndsWith(" [WordImageCellWriter] 行高规则读取失败: boom", lines[0]);
            Assert.EndsWith(" second  line", lines[1]);
        }

        [Fact]
        public void Write_rolls_the_file_once_it_reaches_the_size_cap()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path));
            File.WriteAllBytes(_path, new byte[1024 * 1024]);
            File.WriteAllText(_path + ".1", "older");

            WordToolsLog.Write(_path, "after roll");

            Assert.Equal(1024 * 1024, new FileInfo(_path + ".1").Length);
            string[] lines = File.ReadAllLines(_path);
            Assert.Single(lines);
            Assert.EndsWith(" after roll", lines[0]);
        }

        [Fact]
        public void Write_never_throws_when_the_log_cannot_be_written()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path));
            using (new FileStream(_path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            {
                WordToolsLog.Write(_path, "locked");
            }

            WordToolsLog.Write("\0invalid", "invalid path");
        }
    }
}
