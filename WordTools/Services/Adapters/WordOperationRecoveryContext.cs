using System;
using System.Runtime.InteropServices;
using WordTools.Services.Abstractions;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// <see cref="IOperationRecoveryContext"/> 的 Word COM 实现。
    ///
    /// 关键约束（对应规格 B-02 的附加安全约束）：
    /// 只有自定义记录由本对象成功开始、结束后栈顶确属本次记录，TryRollback 才会撤销一次；
    /// 否则绝不触碰用户原有的撤销栈。所有异常都转成明确错误返回，不吞掉。
    ///
    /// 撤销作用域（已由 Phase 0 真实 Word 闸门实测确认）：
    /// Word 15/16 的 PIA 在 <c>_Application</c> 上只暴露 <c>UndoRecord</c>，**不存在** <c>Application.Undo</c>
    /// （`InvokeMember("Undo")` 报 `DISP_E_UNKNOWNNAME 0x80020006`，`dynamic` 报 RuntimeBinderException）。
    /// 撤销是文档级操作：<c>_Document.Undo</c> 存在，实测「自定义记录 + 一次 Document.Undo()」
    /// 能完整恢复整次结构操作（含 6x2 → 8x3 → 6x2 的复合变更），而不开自定义记录时一次撤销只回退最后一个原子操作。
    /// 因此这里记录开始时所在文档，并在回滚时对该文档调用一次 Undo。
    /// </summary>
    public sealed class WordOperationRecoveryContext : IOperationRecoveryContext, IOperationRecoveryObservation
    {
        private readonly Word.Application _application;
        private readonly Func<string> _readUndoTop;
        private Word.Document _recordDocument;
        private bool _recordStarted;
        private string _priorUndoTop;
        private string _recordName;

        public WordOperationRecoveryContext(Word.Application application)
            : this(application, null)
        {
        }

        internal WordOperationRecoveryContext(Word.Application application, Func<string> readUndoTop)
        {
            _application = application;
            _readUndoTop = readUndoTop;
        }

        /// <summary>当前是否处于本对象开始的撤销记录中。</summary>
        public bool RecordStarted => _recordStarted;
        public bool RollbackAttempted { get; private set; }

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
                var record = _application.UndoRecord;
                if (record.IsRecordingCustomRecord)
                    throw new InvalidOperationException("已有其他自定义撤销记录，无法建立独立恢复边界");
                _priorUndoTop = _readUndoTop != null ? _readUndoTop() : ReadUndoTop(true);
                _recordName = OwnedUndoRecordPolicy.ChooseRecordName(BatchInsertRecoverySession.RecordName, _priorUndoTop);
                if (!IsSameDocument(_recordDocument, _application.ActiveDocument) || record.IsRecordingCustomRecord)
                    throw new InvalidOperationException("恢复边界准备期间活动文档或撤销记录发生变化");
                RollbackAttempted = false;
                record.StartCustomRecord(_recordName);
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

            if (_application == null)
            {
                error = "Word 应用为空，无法结束撤销记录";
                return false;
            }

            try
            {
                EndOwnedRecord();
                _recordDocument = null;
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
            try
            {
                EndOwnedRecord();
                if (!IsSameDocument(document, _application.ActiveDocument))
                    throw new InvalidOperationException("结束记录后活动文档发生变化，已跳过撤销");
                var actualTop = _readUndoTop != null ? _readUndoTop() : ReadUndoTop(false);
                var state = OwnedUndoRecordPolicy.Classify(_priorUndoTop, _recordName, actualTop);
                if (state == OwnedUndoRecordState.Empty) return true;
                if (state != OwnedUndoRecordState.Owned)
                    throw new InvalidOperationException("无法确认栈顶撤销记录属于本次插图，已跳过撤销");
                RollbackAttempted = true;
                return TryInvokeUndoOnce(document, out error);
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
            finally
            {
                if (!_recordStarted) _recordDocument = null;
            }
        }

        private void EndOwnedRecord()
        {
            var record = _application.UndoRecord;
            if (!IsSameDocument(_recordDocument, _application.ActiveDocument) ||
                !record.IsRecordingCustomRecord ||
                !string.Equals(record.CustomRecordName, _recordName, StringComparison.Ordinal))
                throw new InvalidOperationException("活动文档或自定义记录已改变，已停止恢复以保护其他操作");
            record.EndCustomRecord();
            // EndCustomRecord 可能抛异常；确认结束前保留所有权，供收尾重试关闭，不能补做 Undo。
            _recordStarted = false;
        }

        private static bool IsSameDocument(Word.Document expected, Word.Document actual)
        {
            if (ReferenceEquals(expected, actual)) return expected != null;
            if (expected == null || actual == null || !Marshal.IsComObject(expected) || !Marshal.IsComObject(actual)) return false;
            IntPtr left = IntPtr.Zero, right = IntPtr.Zero;
            try
            {
                left = Marshal.GetIUnknownForObject(expected);
                right = Marshal.GetIUnknownForObject(actual);
                return left == right;
            }
            finally
            {
                if (left != IntPtr.Zero) Marshal.Release(left);
                if (right != IntPtr.Zero) Marshal.Release(right);
            }
        }

        private string ReadUndoTop(bool allowDisabled)
        {
            Office.CommandBarControl control = null;
            Office.CommandBars bars = null;
            try
            {
                bars = _application.CommandBars;
                // Word 的 Undo 下拉控件在本机实测为 128。不可读取的宿主必须拒绝开启恢复边界，
                // 不能把“控件不可用”当成空栈，否则空记录可能撤销用户前次修改。
                control = bars.FindControl(Type.Missing, 128, Type.Missing, false);
                var menu = control as Office.CommandBarComboBox;
                if (menu == null) throw new InvalidOperationException("无法读取 Word 撤销列表");
                // Word 的空 Undo 控件为禁用状态，读取 ListCount 会报 E_FAIL；缺失或读取异常仍拒绝。
                // 此时记录名使用独立标识，不能假定不可用的旧栈没有同名记录。
                if (!control.Enabled)
                {
                    if (allowDisabled) return null;
                    throw new InvalidOperationException("结束记录后撤销列表仍不可用，无法确认恢复结果，已跳过撤销");
                }
                if (menu.ListCount == 0) return null;
                var top = menu.get_List(1);
                if (string.IsNullOrEmpty(top)) throw new InvalidOperationException("Word 撤销列表首项不可读");
                return top;
            }
            finally
            {
                if (control != null && Marshal.IsComObject(control)) Marshal.ReleaseComObject(control);
                if (bars != null && Marshal.IsComObject(bars)) Marshal.ReleaseComObject(bars);
            }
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
                if (document.Undo(ref times)) return true;
                error = "Word 未能撤销本次记录";
                return false;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
