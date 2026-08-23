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

        public bool TryStartCustomRecord(string name, out string error)
        {
            error = null;
            if (_application == null || string.IsNullOrEmpty(name))
            {
                error = "Word 应用或撤销记录名称为空";
                return false;
            }

            try
            {
                _application.UndoRecord.StartCustomRecord(name);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public bool TryEndCustomRecord(out string error)
        {
            error = null;
            if (_application == null)
            {
                error = "Word 应用为空";
                return false;
            }

            try
            {
                _application.UndoRecord.EndCustomRecord();
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
