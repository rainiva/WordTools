using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Numbering
{
    /// <summary>单格写入结果：NeedsNativeSession 表示需要创建（或复用）原生编号会话后重试。</summary>
    internal enum NumberingWriteOutcome
    {
        Success,
        Failed,
        NeedsNativeSession
    }

    /// <summary>
    /// 编号写入接缝：生产实现落在 <see cref="WordNumberingPlanExecutor"/>（委托
    /// <see cref="NumberingWriteService"/>），契约测试注入假实现锁定派发与记账语义。
    /// </summary>
    internal interface INumberingCellWriter
    {
        NumberingWriteOutcome Write(
            int row,
            int column,
            int number,
            WdParagraphAlignment alignment,
            object nativeSession,
            out string error);

        /// <summary>剥离孤立编号前缀（保留其余文本），幂等：已无前缀视为成功。</summary>
        bool TryClearLeadingNumber(int row, int column, out string error);
    }

    /// <summary>
    /// 唯一计划执行器（V2 计划 Task 7）：逐操作消费 planner 投影，不再有任何备用语义路径。
    ///
    /// 派发规则（Task 6 等价集锁定）：
    /// - WriteText/WriteNative/Skip/Failure 属写入类操作，行号 &lt; scanStart（光标前）不执行；
    /// - Clear（孤立编号清理）不受光标位置限制——旧 regex/slow 路径的分歧点在此收编；
    /// - Skip 不记账不落笔；Failure 同样真实尝试写入（若运行期该格已可读则编号必须落笔），
    ///   失败时以写入端返回的 COM 文案记账，而非 planner 的理由；
    /// - 原生会话以本次执行首个实际写入的编号懒创建（创建失败则每格记失败、不再重试）；
    /// - 取消在操作边界生效，剩余操作不执行。
    /// </summary>
    internal sealed class WordNumberingPlanExecutor
    {
        private readonly INumberingCellWriter _writer;
        private readonly Func<int, object> _nativeSessionFactory;
        private readonly Action _pumpUi;

        /// <param name="pumpUi">
        /// UI 消息泵接缝：由调用方（UseCase → 执行适配器）提供，执行器自身不触碰 WinForms。
        /// 每写满 50 格让出一次消息泵，避免大表刷新长时间独占 UI。
        /// </param>
        internal WordNumberingPlanExecutor(
            INumberingCellWriter writer,
            Func<int, object> nativeSessionFactory,
            Action pumpUi)
        {
            _writer = writer ?? throw new ArgumentNullException(nameof(writer));
            _nativeSessionFactory = nativeSessionFactory;
            _pumpUi = pumpUi ?? throw new ArgumentNullException(nameof(pumpUi));
        }

        public void Execute(
            IReadOnlyList<NumberingRefreshOperation> operations,
            int scanStartRow,
            WdParagraphAlignment wdAlignment,
            bool hasNativeNumbering,
            Action<string> progress,
            NumberingOperationResult result,
            Func<bool> isCancellationRequested)
        {
            if (operations == null || operations.Count == 0)
            {
                return;
            }

            bool startProgressEmitted = false;
            object nativeSession = null;
            bool nativeSessionAbandoned = false;
            string nativeSessionError = null;
            int writes = 0;
            foreach (var operation in operations)
            {
                if (isCancellationRequested != null && isCancellationRequested())
                {
                    return;
                }

                bool isClear = operation.Kind == NumberingOperationKind.Clear;
                if (!isClear && operation.RowIndex < scanStartRow)
                {
                    continue;
                }

                if (operation.Kind != NumberingOperationKind.Skip && !startProgressEmitted)
                {
                    startProgressEmitted = true;
                    progress?.Invoke("正在更新编号...");
                }

                switch (operation.Kind)
                {
                    case NumberingOperationKind.Skip:
                        continue;

                    case NumberingOperationKind.Failure:
                        // 真 Word 取证（Task 6 AC-EQ-MERGED，执行计数 2/1/1）：不可读格旧计划
                        // 路径是真实尝试写入、由 COM 异常记账。此处同样落笔尝试——若运行期
                        // 该格已可读则编号必须写入（正确性优先），失败时以真实 COM 文案记账。
                        ExecuteWrite(
                            operation,
                            wdAlignment,
                            hasNativeNumbering,
                            ref nativeSession,
                            ref nativeSessionAbandoned,
                            ref nativeSessionError,
                            result);
                        continue;

                    case NumberingOperationKind.Clear:
                    {
                        string clearError;
                        if (_writer.TryClearLeadingNumber(
                                operation.RowIndex, operation.ColumnIndex, out clearError))
                        {
                            result.RecordSuccess();
                        }
                        else
                        {
                            result.RecordFailure(string.Format("第 {0} 行第 {1} 列：{2}",
                                operation.RowIndex, operation.ColumnIndex,
                                clearError ?? "孤立编号清理失败"));
                        }

                        continue;
                    }

                    case NumberingOperationKind.WriteText:
                    case NumberingOperationKind.WriteNative:
                        ExecuteWrite(
                            operation,
                            wdAlignment,
                            hasNativeNumbering,
                            ref nativeSession,
                            ref nativeSessionAbandoned,
                            ref nativeSessionError,
                            result);
                        writes++;
                        if (writes % 50 == 0)
                        {
                            // 大表节流：经 UI 泵接缝让出消息泵，避免长时间独占
                            _pumpUi();
                        }

                        break;
                }
            }
        }

        private void ExecuteWrite(
            NumberingRefreshOperation operation,
            WdParagraphAlignment wdAlignment,
            bool hasNativeNumbering,
            ref object nativeSession,
            ref bool nativeSessionAbandoned,
            ref string nativeSessionError,
            NumberingOperationResult result)
        {
            if (hasNativeNumbering && nativeSession == null && !nativeSessionAbandoned)
            {
                if (!TryCreateNativeSession(operation.Number ?? 1, ref nativeSession, ref nativeSessionError))
                {
                    nativeSessionAbandoned = true;
                }
            }

            string error;
            NumberingWriteOutcome outcome;
            if (hasNativeNumbering && nativeSession == null)
            {
                outcome = NumberingWriteOutcome.Failed;
                error = nativeSessionError ?? "创建原生编号会话失败";
            }
            else
            {
                try
                {
                    outcome = WriteCell(operation, wdAlignment, nativeSession, out error);
                }
                catch (Exception ex)
                {
                    result.RecordFailure(FormatCellError(operation, ex.Message));
                    return;
                }

                if (outcome == NumberingWriteOutcome.NeedsNativeSession)
                {
                    if (nativeSession != null)
                    {
                        // 会话已存在仍要求创建：写入端契约被破坏，按失败处理。
                        outcome = NumberingWriteOutcome.Failed;
                        error = error ?? "原生编号会话不可用";
                    }
                    else if (!TryCreateNativeSession(
                        operation.Number ?? 1, ref nativeSession, ref nativeSessionError))
                    {
                        outcome = NumberingWriteOutcome.Failed;
                        error = error ?? nativeSessionError ?? "创建原生编号会话失败";
                    }
                    else
                    {
                        try
                        {
                            outcome = WriteCell(operation, wdAlignment, nativeSession, out error);
                        }
                        catch (Exception ex)
                        {
                            result.RecordFailure(FormatCellError(operation, ex.Message));
                            return;
                        }
                    }
                }
            }

            if (outcome == NumberingWriteOutcome.Success)
            {
                result.RecordSuccess();
            }
            else
            {
                result.RecordFailure(FormatCellError(operation, error ?? "编号更新失败"));
            }
        }

        private NumberingWriteOutcome WriteCell(
            NumberingRefreshOperation operation,
            WdParagraphAlignment wdAlignment,
            object nativeSession,
            out string error)
        {
            return _writer.Write(
                operation.RowIndex,
                operation.ColumnIndex,
                operation.Number ?? 0,
                wdAlignment,
                nativeSession,
                out error);
        }

        private bool TryCreateNativeSession(
            int startNumber,
            ref object nativeSession,
            ref string error)
        {
            if (_nativeSessionFactory == null)
            {
                error = "创建原生编号会话失败";
                return false;
            }

            try
            {
                nativeSession = _nativeSessionFactory(startNumber);
                if (nativeSession == null)
                {
                    error = "创建原生编号会话失败";
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private static string FormatCellError(
            NumberingRefreshOperation operation,
            string message)
        {
            return string.Format("第 {0} 行第 {1} 列：{2}",
                operation.RowIndex, operation.ColumnIndex, message);
        }
    }
}
