using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>无界面自动化的稳定信号；取消仍可由进度报告器显式模拟。</summary>
    internal sealed class NeverCancellationSignal : ICancellationSignal
    {
        internal static readonly NeverCancellationSignal Instance = new NeverCancellationSignal();

        private NeverCancellationSignal()
        {
        }

        public bool IsCancellationRequested => false;
    }
}
