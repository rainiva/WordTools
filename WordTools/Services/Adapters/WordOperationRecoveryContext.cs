using System;
using WordTools.Services.Abstractions;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// <see cref="IOperationRecoveryContext"/> 的 Word COM 实现。
    ///
    /// 关键约束（对应规格 B-02 的附加安全约束）：
    /// 只有自定义记录确实由本对象成功开始，TryRollback 才会结束记录并撤销一次；
    /// 否则绝不触碰用户原有的撤销栈。所有异常都转成明确错误返回，不吞掉。
    ///
    /// 撤销作用域（已由 Phase 0 真实 Word 闸门实测确认）：
    /// Word 15/16 的 PIA 在 <c>_Application</c> 上只暴露 <c>UndoRecord</c>，**不存在** <c>Application.Undo</c>
    /// （`InvokeMember("Undo")` 报 `DISP_E_UNKNOWNNAME 0x80020006`，`dynamic` 报 RuntimeBinderException）。
    /// 撤销是文档级操作：<c>_Document.Undo</c> 存在，实测「自定义记录 + 一次 Document.Undo()」
    /// 能完整恢复整次结构操作（含 6x2 → 8x3 → 6x2 的复合变更），而不开自定义记录时一次撤销只回退最后一个原子操作。
    /// 因此这里记录开始时所在文档，并在回滚时对该文档调用一次 Undo。
    /// </summary>
    public sealed class WordOperationRecoveryContext : IOperationRecoveryContext
    {
        private readonly Word.Application _application;
        private Word.Document _recordDocument;
        private bool _recordStarted;

        public WordOperationRecoveryContext(Word.Application application)
        {
            _application = application;
        }

        /// <summary>当前是否处于本对象开始的撤销记录中。</summary>
        public bool RecordStarted => _recordStarted;

        public bool TryBegin(out string error)
        {
            error = null;
            if (_application == null)
            {
                error = "Word 应用为空，无法开始撤销记录";
                return false;
            }

            if (_recordStarted)
            {
                // 已开始则不重复开始：嵌套自定义记录不是受支持的用法。
                return true;
            }

            try
            {
                _recordDocument = _application.ActiveDocument;
            }
            catch (Exception ex)
            {
                error = "无法读取当前文档，无法开始撤销记录：" + ex.Message;
                return false;
            }

            if (_recordDocument == null)
            {
                error = "当前没有活动文档，无法开始撤销记录";
                return false;
            }

            try
            {
                _application.UndoRecord.StartCustomRecord(BatchInsertRecoverySession.RecordName);
                _recordStarted = true;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                _recordStarted = false;
                _recordDocument = null;
                return false;
            }
        }

        public bool TryCommit(out string error)
        {
            error = null;
            if (!_recordStarted)
            {
                // 没有开始过记录就没有需要结束的东西。
                return true;
            }

            _recordStarted = false;
            if (_application == null)
            {
                error = "Word 应用为空，无法结束撤销记录";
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

        public bool TryRollback(out string error)
        {
            error = null;
            if (_application == null)
            {
                error = "Word 应用为空，无法撤销";
                return false;
            }

            if (!_recordStarted)
            {
                // 本次没有开启自定义记录：不允许 Undo，否则会撤销用户此前的操作。
                error = "本次操作未开启撤销记录，已跳过撤销以避免影响用户此前的修改";
                return false;
            }

            var document = _recordDocument;
            bool recordEnded = true;
            string endError = null;
            _recordStarted = false;
            _recordDocument = null;
            try
            {
                _application.UndoRecord.EndCustomRecord();
            }
            catch (Exception ex)
            {
                recordEnded = false;
                endError = ex.Message;
            }

            if (document == null)
            {
                error = "撤销记录开始时没有可用文档，无法撤销";
                return false;
            }

            try
            {
                if (!TryInvokeUndoOnce(document, out var undoError))
                {
                    error = recordEnded
                        ? undoError
                        : string.Format("结束撤销记录失败：{0}；撤销失败：{1}", endError, undoError);
                    return false;
                }
            }
            catch (Exception ex)
            {
                error = recordEnded
                    ? ex.Message
                    : string.Format("结束撤销记录失败：{0}；撤销失败：{1}", endError, ex.Message);
                return false;
            }

            if (!recordEnded)
            {
                error = "撤销记录未能正常结束：" + endError;
                return false;
            }

            return true;
        }

        /// <summary>
        /// 对记录开始时所在的文档执行一次撤销。
        ///
        /// 已实测：Word 15/16 的 PIA 在 <c>_Application</c> 上不生成 <c>Application.Undo</c>
        /// （VBA 里有，PIA 里没有），而 <c>_Document.Undo(ref object Times)</c> 存在且可用。
        /// 自定义记录之外的撤销只回退最后一个原子操作，因此必须与 EndCustomRecord 配合使用。
        /// </summary>
        private static bool TryInvokeUndoOnce(Word.Document document, out string error)
        {
            error = null;
            if (document == null)
            {
                error = "目标文档不可用，无法撤销";
                return false;
            }

            try
            {
                object times = Type.Missing;
                document.Undo(ref times);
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
