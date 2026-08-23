namespace WordTools.Services.Abstractions
{
    /// <summary>
    /// Word UndoRecord 抽象，便于单元测试注入 Fake。
    /// </summary>
    public interface IUndoRecordContext
    {
        bool TryStartCustomRecord(string name, out string error);
        bool TryEndCustomRecord(out string error);
    }
}
