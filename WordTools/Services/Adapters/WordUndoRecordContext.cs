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
        private readonly Word.Document _expectedDocument;
        private Word.UndoRecord _startedRecord;
        private string _recordName;

        public WordUndoRecordContext(Word.Application application)
            : this(application, null)
        {
        }

        /// <summary>独立刷新在捕获文档上开始记录，不能嵌入其他操作的撤销记录。</summary>
        internal WordUndoRecordContext(Word.Application application, Word.Document expectedDocument)
        {
            _application = application;
            _expectedDocument = expectedDocument;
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
                if (_expectedDocument != null && !WordTools.Interop.WordDocumentIdentity.IsSame(_expectedDocument, _application.ActiveDocument))
                    throw new InvalidOperationException("活动文档已改变，已停止编号操作");
                var record = _application.UndoRecord;
                // Batch numbering may intentionally nest inside its recovery record;
                // a standalone refresh has no such owner and must reject an existing record.
                if (_expectedDocument != null && record.IsRecordingCustomRecord)
                    throw new InvalidOperationException("已有其他自定义撤销记录，已停止编号操作");
                record.StartCustomRecord(name);
                _startedRecord = record;
                _recordName = name;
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
                // UndoRecord belongs to the application. A document switch stops writes,
                // but must still close the record this context started or later operations inherit it.
                if (_startedRecord != null)
                {
                    if (_expectedDocument != null && (!_startedRecord.IsRecordingCustomRecord ||
                        _startedRecord.CustomRecordLevel != 1 ||
                        !string.Equals(_startedRecord.CustomRecordName, _recordName, StringComparison.Ordinal)))
                        throw new InvalidOperationException("自定义撤销记录已改变，不能结束其他操作的记录");
                    _startedRecord.EndCustomRecord();
                    _startedRecord = null;
                    _recordName = null;
                }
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
