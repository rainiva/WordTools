using System;
using System.Diagnostics;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    internal sealed class BatchInsertMemoryManager
    {
        private readonly IWordApplicationContext _appContext;

        public BatchInsertMemoryManager(IWordApplicationContext appContext)
        {
            _appContext = appContext ?? throw new ArgumentNullException(nameof(appContext));
        }

        public int MemoryCleanInterval { get; set; } = 50;
        public int FullGcInterval { get; set; }

        public void MaybeCollect(int processedCount)
        {
            try
            {
                _appContext.DoEvents();

                if (GC.GetTotalMemory(false) > 500 * 1024 * 1024)
                {
                    GC.Collect(2);
                    GC.WaitForPendingFinalizers();
                }
                else if (processedCount % FullGcInterval == 0)
                {
                    GC.Collect(2);
                    GC.WaitForPendingFinalizers();
                }
                else
                {
                    GC.Collect(0);
                }
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn($"清理内存失败: {ex.Message}");
            }
        }
    }
}
