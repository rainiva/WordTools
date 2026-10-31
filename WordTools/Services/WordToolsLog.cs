using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;

namespace WordTools.Services
{
    /// <summary>
    /// 尽力而为路径的告警日志。Debug.WriteLine 在 Release 中会被编译器移除，
    /// 用户现场出问题时什么也留不下，所以这类告警统一落到本地文件。
    /// 日志本身的任何失败都不得影响正在进行的 Word 操作。
    /// </summary>
    internal static class WordToolsLog
    {
        private const long MaxBytes = 1024 * 1024;
        private static readonly object Sync = new object();
        private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

        /// <summary>%LOCALAPPDATA%\WordTools\logs\wordtools.log；测试可改到临时目录。</summary>
        internal static string LogPath { get; set; } = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "WordTools", "logs", "wordtools.log");

        internal static void Warn(string message)
        {
            Write(LogPath, message);
        }

        internal static void Write(string path, string message)
        {
            string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
                + " " + (message ?? string.Empty).Replace("\r", " ").Replace("\n", " ");
            Trace.WriteLine(line);

            try
            {
                lock (Sync)
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    var info = new FileInfo(path);
                    if (info.Exists && info.Length >= MaxBytes)
                    {
                        // 只保留一份上一轮日志，总占用不超过约 2MB。
                        string previous = path + ".1";
                        if (File.Exists(previous)) File.Delete(previous);
                        File.Move(path, previous);
                    }

                    File.AppendAllText(path, line + Environment.NewLine, Utf8NoBom);
                }
            }
            catch (Exception)
            {
                // 磁盘满、无权限或文件被占用时放弃这一条，不能反过来打断插图。
            }
        }
    }
}
