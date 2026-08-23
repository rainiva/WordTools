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
        private readonly bool _started;

        public WordUndoScope(IUndoRecordContext context, string recordName)
        {
            _context = context;
            if (_context != null && !string.IsNullOrEmpty(recordName))
            {
                _started = _context.TryStartCustomRecord(recordName);
            }
        }

        public void Dispose()
        {
            if (_started && _context != null)
            {
                _context.EndCustomRecord();
            }
        }
    }
}
