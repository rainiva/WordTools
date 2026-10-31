using System;
using System.Diagnostics;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    internal sealed class BatchInsertStatusReporter
    {
        private const int StatusBarVisibleMilliseconds = 500;
        private readonly IProgressReporter _progressReporter;
        private DateTime _lastStatusBarUpdate = DateTime.MinValue;

        public BatchInsertStatusReporter(IProgressReporter progressReporter)
        {
            _progressReporter = progressReporter;
        }

        public void Update(
            int current,
            int total,
            string currentFile,
            DateTime startTime,
            InsertionPerformanceDiagnostics diagnostics)
        {
            var uiWatch = diagnostics != null ? Stopwatch.StartNew() : null;
            try
            {
                var now = DateTime.Now;
                var elapsedSinceLastUpdate = (now - _lastStatusBarUpdate).TotalMilliseconds;
                if (elapsedSinceLastUpdate < StatusBarVisibleMilliseconds
                    && _lastStatusBarUpdate != DateTime.MinValue)
                {
                    return;
                }

                _lastStatusBarUpdate = now;
                var elapsed = now - startTime;
                string file = currentFile ?? string.Empty;
                string shortFileName = file.Length > 30
                    ? "..." + file.Substring(file.Length - 27)
                    : file;
                _progressReporter?.UpdateProgress(current, total, shortFileName, elapsed);
                WindowActivationService.EnsureWindowTopMost(_progressReporter?.Handle ?? IntPtr.Zero);
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"更新进度窗口失败: {ex.Message}");
            }
            finally
            {
                if (uiWatch != null)
                {
                    uiWatch.Stop();
                    diagnostics.RecordTicks("detail.progress_ui", uiWatch.ElapsedTicks);
                }
            }
        }
    }
}
