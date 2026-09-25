using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 唯一快照读取器（V2 计划 Task 7）：把 COM 表格读成 planner 的纯输入，只读、不落笔。
    ///
    /// 读不到的格子（合并单元格等）不放入快照，因此不参与编号——绝不猜测。
    /// 整表读取失败直接上抛，由 <see cref="NumberingRefreshUseCase"/> 记为失败，
    /// 不再像旧 pipeline 那样返回 null 计划后「回退」到其他语义路径。
    /// </summary>
    internal sealed class WordNumberingSnapshotReader : INumberingSnapshotReader
    {
        public NumberingSnapshotReadResult ReadRows(object table)
        {
            var tbl = (Table)table;
            int totalRows = tbl.Rows.Count;
            int colCount = tbl.Columns.Count;
            var rows = new List<NumberingRefreshRowSnapshot>(totalRows);
            for (int row = 1; row <= totalRows; row++)
            {
                var cells = new List<NumberingRefreshCellSnapshot>(colCount);
                for (int col = 1; col <= colCount; col++)
                {
                    try
                    {
                        Cell cell = tbl.Cell(row, col);
                        bool hasImage = cell.Range.InlineShapes.Count > 0;
                        int? number = NumberingScanService.ExtractNumberFromCell(cell);
                        bool native = NumberingFormatClassifier.Classify(
                            NumberingScanService.CollectFormatSignals(cell)) == NumberingFormat.Native;
                        cells.Add(new NumberingRefreshCellSnapshot(col, hasImage, number, native));
                    }
                    catch (Exception ex)
                    {
                        SafeIgnore(ex, "读取编号刷新快照失败");
                    }
                }

                rows.Add(new NumberingRefreshRowSnapshot(row, cells));
            }

            return new NumberingSnapshotReadResult
            {
                Rows = rows,
                ColumnCount = colCount,
            };
        }

        private static void SafeIgnore(Exception ex, string context)
        {
            System.Diagnostics.Debug.WriteLine($"{context}: {ex.Message}");
        }
    }

    /// <summary>
    /// 生产写入器：把 executor 的 (row, col, number, alignment, session) 落到真实 COM 单元格。
    /// 语义与 Task 6 取证的计划路径逐格一致（UpdateCellNumber 内部分流文本/原生）。
    /// 对齐（台账 D4 裁决，2026-09-25）：调用方 alignment 透传给写入端，不再由刷新路径自行
    /// 硬编码居中；生产唯一调用方（Ribbon `NumberingRefreshService`）传 2 = 居中，故行为不变。
    /// 原生列表分支仍沿用单元格自身的段落对齐（改动会影响既有列表外观，不在本次收敛范围）。
    /// </summary>
    internal sealed class WordNumberingCellWriter : INumberingCellWriter
    {
        private readonly Table _tbl;

        internal WordNumberingCellWriter(object table)
        {
            _tbl = (Table)table;
        }

        public NumberingWriteOutcome Write(
            int row,
            int column,
            int number,
            WdParagraphAlignment alignment,
            object nativeSession,
            out string error)
        {
            Cell cell = _tbl.Cell(row, column);
            bool succeeded = NumberingWriteService.UpdateCellNumber(
                cell,
                number,
                alignment,
                nativeSession as NativeNumberingWriteSession,
                NumberingScanService.CollectFormatSignals,
                out error);
            return succeeded ? NumberingWriteOutcome.Success : NumberingWriteOutcome.Failed;
        }

        public bool TryClearLeadingNumber(int row, int column, out string error)
        {
            error = null;
            try
            {
                Microsoft.Office.Interop.Word.Range range = _tbl.Cell(row, column).Range;
                range.SetRange(range.Start, range.End - 1);
                string clean = (range.Text ?? string.Empty)
                    .Replace("\r", string.Empty)
                    .Replace("\n", string.Empty)
                    .Replace("\a", string.Empty)
                    .Trim();
                string stripped = Regex.Replace(clean, @"^\d+\.\s*", "");
                if (stripped == clean)
                {
                    // 幂等：无前缀可清（或本就到不了该分支）视为成功。
                    return true;
                }

                range.Text = stripped;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                System.Diagnostics.Debug.WriteLine($"清理孤立编号失败: {ex.Message}");
                return false;
            }
        }
    }
}
