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
            BeforeNumberingWrite(out _);
        }

        public bool BeforeNumberingWrite(out string error)
        {
            error = null;
            if (_scope == null && _context != null)
            {
                _scope = new WordUndoScope(_context, NumberingUndoRunner.AutoNumberingRecordName);
            }

            if (_scope == null)
            {
                error = "无法创建编号撤销记录";
                return false;
            }

            if (!_scope.Started)
            {
                error = _scope.StartError ?? "无法开始编号撤销记录";
                return false;
            }

            return true;
        }

        public bool TryDispose(out string error)
        {
            error = null;
            if (_scope == null)
            {
                return true;
            }

            var scope = _scope;
            _scope = null;
            return scope.TryDispose(out error);
        }

        public void Dispose()
        {
            TryDispose(out _);
        }
    }
}
