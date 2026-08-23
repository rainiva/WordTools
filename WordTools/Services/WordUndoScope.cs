using System;
using WordTools.Services.Abstractions;

namespace WordTools.Services
{
    /// <summary>
    /// 将多次 COM 文档修改合并为一次 Ctrl+Z 可撤销的操作。
    /// </summary>
    public sealed class WordUndoScope : IDisposable
    {
        private readonly IUndoRecordContext _context;
        private bool _started;
        private bool _disposed;

        public WordUndoScope(IUndoRecordContext context, string recordName)
        {
            _context = context;
            if (_context != null && !string.IsNullOrEmpty(recordName))
            {
                _started = _context.TryStartCustomRecord(recordName, out var error);
                StartError = error;
            }
        }

        public bool Started => _started;
        public string StartError { get; }

        public bool TryDispose(out string error)
        {
            error = null;
            if (_disposed)
            {
                return true;
            }

            _disposed = true;
            if (!_started || _context == null)
            {
                _started = false;
                return true;
            }

            _started = false;
            return _context.TryEndCustomRecord(out error);
        }

        public void Dispose()
        {
            TryDispose(out _);
        }
    }
}
