using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>
    /// 懒启动的编号撤销会话：首次编号写入前开启 UndoRecord，Dispose 时结束。
    /// </summary>
    internal sealed class NumberingUndoSession
    {
        private readonly IUndoRecordContext _context;
        private WordUndoScope _scope;

        public NumberingUndoSession(IUndoRecordContext context)
        {
            _context = context;
        }

        public void BeforeNumberingWrite()
        {
            if (_scope == null && _context != null)
            {
                _scope = new WordUndoScope(_context, NumberingUndoRunner.AutoNumberingRecordName);
            }
        }

        public void Dispose()
        {
            _scope?.Dispose();
            _scope = null;
        }
    }
}
