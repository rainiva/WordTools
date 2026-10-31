using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 唯一编号刷新用例：Reader（只读 COM）→ Planner（纯决策）→
    /// Executor（只执行计划）。全仓不存在第二条语义路径；旧 regex 快路径与
    /// InlineShapes 慢路径已随旧三分支实现一并删除。
    /// </summary>
    internal sealed class NumberingRefreshUseCase
    {
        private readonly INumberingRefreshExecutionAdapter _adapter;
        private readonly INumberingSnapshotReader _reader;
        private readonly INumberingCellWriter _cellWriter;
        private readonly Func<int, object> _nativeSessionFactory;

        public NumberingRefreshUseCase()
            : this(null, null, null, null)
        {
        }

        /// <summary>契约测试注入接缝；任一参数为 null 时使用对应生产实现。</summary>
        internal NumberingRefreshUseCase(
            INumberingRefreshExecutionAdapter adapter,
            INumberingSnapshotReader reader,
            INumberingCellWriter cellWriter,
            Func<int, object> nativeSessionFactory)
        {
            _adapter = adapter ?? new WordNumberingExecutionAdapter();
            _reader = reader ?? new WordNumberingSnapshotReader();
            _cellWriter = cellWriter;
            _nativeSessionFactory = nativeSessionFactory;
        }

        internal NumberingOperationResult Execute(NumberingRefreshCommand command)
        {
            var result = new NumberingOperationResult();
            if (command == null || command.Table == null || command.Document == null)
            {
                return result;
            }

            // 目标行必须在任何可能泵送消息的适配调用之前冻结。
            int scanStart = Math.Max(1, command.ScanStartRow ?? _adapter.GetScanStartRow(command.Table));
            _adapter.BeginScreenUpdating(command.Table);
            try
            {
                var startTime = DateTime.Now;
                command.Progress?.Invoke(string.Format("从第 {0} 行开始检查编号...", scanStart));
                _adapter.PumpUi(command.Table);

                NumberingSnapshotReadResult snapshot;
                try
                {
                    snapshot = _reader.ReadRows(command.Table);
                }
                catch (Exception ex)
                {
                    result.RecordFailure("无法读取表格快照: " + ex.Message);
                    return result;
                }

                if (command.IsCancellationRequested != null && command.IsCancellationRequested())
                {
                    return result;
                }

                var plan = NumberingRefreshPlanner.CreatePlan(snapshot.Rows, snapshot.ColumnCount);
                var wdAlignment = _adapter.ToAlignment(command.Alignment);
                if (plan.Operations.Count == 0)
                {
                    command.Progress?.Invoke(string.Format("编号已是最新，无需更新 (耗时 {0:F2}s)",
                        (DateTime.Now - startTime).TotalSeconds));
                    return result;
                }

                var writer = _cellWriter ?? new WordNumberingCellWriter(command.Table);
                var sessionFactory = _nativeSessionFactory ?? (startNumber =>
                    new NativeNumberingWriteSession((Document)command.Document, startNumber));

                var executor = new WordNumberingPlanExecutor(
                    writer,
                    sessionFactory,
                    () => _adapter.PumpUi(command.Table));
                executor.Execute(
                    plan.Operations,
                    scanStart,
                    wdAlignment,
                    plan.HasNativeNumbering,
                    command.Progress,
                    result,
                    command.IsCancellationRequested);

                if (result.Attempted == 0)
                {
                    command.Progress?.Invoke(string.Format("编号已是最新，无需更新 (耗时 {0:F2}s)",
                        (DateTime.Now - startTime).TotalSeconds));
                }
                else
                {
                    command.Progress?.Invoke(string.Format("编号刷新完成！(计划路径, 更新{0}个编号, 耗时{1:F2}s)",
                        result.Succeeded, (DateTime.Now - startTime).TotalSeconds));
                }
            }
            finally
            {
                _adapter.EndScreenUpdating(command.Table);
                // 让 Word 完成屏幕重绘，避免后续 UI 冻结（沿用既有收尾模式）。
                // 消息泵经适配器接缝，WinForms 依赖只留在生产宿主适配器内。
                for (int i = 0; i < 15; i++)
                {
                    _adapter.PumpUi(command.Table);
                    System.Threading.Thread.Sleep(10);
                }
            }

            return result;
        }
    }

    /// <summary>
    /// 生产宿主适配器：唯一允许在 UseCase 内触碰到 Word Application/Selection 的位置。
    /// </summary>
    internal sealed class WordNumberingExecutionAdapter : INumberingRefreshExecutionAdapter
    {
        public int GetScanStartRow(object table)
        {
            // 扫描从光标前一行开始（需判断「图片行→描述行」配对）。
            int cursorRow = 1;
            try
            {
                var tbl = (Table)table;
                var range = tbl.Range;
                var selected = range.Application.Selection.Range;
                // 显式指定的表格不能混用另一文档/表格的实时光标行号。
                if (selected.InRange(range)) cursorRow = selected.Cells[1].RowIndex;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "定位光标行失败，默认从第 1 行开始");
                cursorRow = 1;
            }

            return Math.Max(1, cursorRow - 1);
        }

        public void BeginScreenUpdating(object table)
        {
            try
            {
                var app = ((Table)table).Range.Application;
                if (!_screenUpdatingSaved)
                {
                    _originalScreenUpdating = app.ScreenUpdating;
                    _screenUpdatingSaved = true;
                }

                app.ScreenUpdating = false;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "切换 ScreenUpdating 失败");
            }
        }

        public void EndScreenUpdating(object table)
        {
            if (!_screenUpdatingSaved)
            {
                return;
            }

            // 恢复后即复位保存态：同一实例若再次 Begin，必须重新捕获当时的原值，
            // 否则第二次 End 会把 ScreenUpdating 恢复到上一次（可能已过时）的值。
            _screenUpdatingSaved = false;
            try
            {
                ((Table)table).Range.Application.ScreenUpdating = _originalScreenUpdating;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "恢复 ScreenUpdating 失败");
            }
        }

        public void PumpUi(object table)
        {
            System.Windows.Forms.Application.DoEvents();
            var range = ((Table)table).Range;
            if (!WordTools.Interop.WordDocumentIdentity.IsSame(range.Document, range.Application.ActiveDocument))
                throw new InvalidOperationException("活动文档已改变，已停止编号操作");
        }

        public WdParagraphAlignment ToAlignment(int alignment)
        {
            switch (alignment)
            {
                case 1: return WdParagraphAlignment.wdAlignParagraphLeft;
                case 3: return WdParagraphAlignment.wdAlignParagraphRight;
                default: return WdParagraphAlignment.wdAlignParagraphCenter;
            }
        }

        private bool _screenUpdatingSaved;
        private bool _originalScreenUpdating;

        private static void SafeIgnore(Exception ex, string context)
        {
            WordToolsLog.Warn($"{context}: {ex.Message}");
        }
    }
}
