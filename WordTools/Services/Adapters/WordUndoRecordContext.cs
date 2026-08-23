using System;
using Word = Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// IUndoRecordContext 的 Word COM 实现。
    /// </summary>
    public sealed class WordUndoRecordContext : IUndoRecordContext
    {
        private readonly Word.Application _application;

        public WordUndoRecordContext(Word.Application application)
        {
            _application = application;
        }

        public bool TryStartCustomRecord(string name)
        {
            if (_application == null || string.IsNullOrEmpty(name))
            {
                return false;
            }

            try
            {
                _application.UndoRecord.StartCustomRecord(name);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public void EndCustomRecord()
        {
            if (_application == null)
            {
                return;
            }

            try
            {
                _application.UndoRecord.EndCustomRecord();
            }
            catch
            {
                // 静默降级，不阻断操作
            }
        }
    }
}
