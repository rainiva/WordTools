using System;
using System.Reflection;
using WordTools.Services.Abstractions;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// <see cref="IOperationRecoveryContext"/> 的 Word COM 实现。
    ///
    /// 关键约束（对应规格 B-02 的附加安全约束）：
    /// 只有自定义记录确实由本对象成功开始，TryRollback 才会结束记录并调用一次
    /// <c>Application.Undo()</c>；否则绝不触碰用户原有的撤销栈。
    /// 所有异常都转成明确错误返回，不吞掉。
    /// </summary>
    public sealed class WordOperationRecoveryContext : IOperationRecoveryContext
    {
        private readonly Word.Application _application;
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
                _application.UndoRecord.StartCustomRecord(BatchInsertRecoverySession.RecordName);
                _recordStarted = true;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                _recordStarted = false;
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

            bool recordEnded = true;
            string endError = null;
            _recordStarted = false;
            try
            {
                _application.UndoRecord.EndCustomRecord();
            }
            catch (Exception ex)
            {
                recordEnded = false;
                endError = ex.Message;
            }

            try
            {
                if (!TryInvokeUndoOnce(out var undoError))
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
        /// Word 15/16 的 PIA 只在 <c>_Application</c> 上生成 <c>UndoRecord</c>，
        /// 并不生成 VBA 中存在的 <c>Application.Undo</c> 方法（已用反射核对 PIA 成员）。
        /// 因此这里通过 IDispatch 后期绑定调用，Times 传 Missing 表示撤销一次。
        /// </summary>
        private bool TryInvokeUndoOnce(out string error)
        {
            error = null;
            try
            {
                object times = Type.Missing;
                _application.GetType().InvokeMember(
                    "Undo",
                    BindingFlags.InvokeMethod,
                    null,
                    _application,
                    new object[] { times });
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
