namespace WordTools.Services.Abstractions
{
    /// <summary>
    /// 批量执行可轮询的外部取消信号。实现不得自行持有运行状态；一次运行是否已经取消
    /// 仍由 <c>EscapeKeyMonitor</c> 统一记忆。
    /// </summary>
    public interface ICancellationSignal
    {
        bool IsCancellationRequested { get; }
    }
}
