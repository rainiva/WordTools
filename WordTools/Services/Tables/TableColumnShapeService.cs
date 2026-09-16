using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 行形捕获的三态结果：把「读取失败」与「读取成功但列形不可确定」分开，
    /// 让调用方能给后者保留 Undetermined 快照交给策略层，而不是混成同一条错误。
    /// </summary>
    internal enum TableRowShapeCapture
    {
        /// <summary>行本身没读出来（表不可用、行越界、单元格数不可读）：没有任何可信快照内容。</summary>
        ReadFailed,

        /// <summary>行读出来了，但列形无法可靠判定：快照是带原因码的 Undetermined。</summary>
        Undetermined,

        /// <summary>捕获到可信普通行（ExactMatch 或 Mismatch）。</summary>
        Trusted,
    }

    /// <summary>
    /// <see cref="TableColumnShapeSnapshot"/> 的唯一 COM 读取实现（发布阻断修复计划 Task 6.2）。
    ///
    /// 硬性约束：
    /// - 只读：本类型不调用任何写入、删除或格式 API；
    /// - 只读指定的那一行，绝不整表扫描「看起来差不多」的替代模板行；
    /// - 任何不确定都返回 <see cref="TableColumnShapeStatus.Undetermined"/>，不猜测、不平均。
    ///
    /// 该类型依赖 Office interop，因此不进入纯策略测试工程；
    /// 判定规则本身在 <see cref="TableColumnShapePolicy"/> 里，可脱离 Word 穷举。
    /// </summary>
    internal static class TableColumnShapeService
    {
        /// <summary>
        /// 读取 <paramref name="rowIndex"/> 行并判定列形。
        ///
        /// 返回 true 表示捕获到了可信普通行（列形为 <see cref="TableColumnShapeStatus.ExactMatch"/>
        /// 或 <see cref="TableColumnShapeStatus.Mismatch"/>，由调用方决定是否继续）；
        /// 返回 false 表示无法判定，此时 <paramref name="snapshot"/> 仍是 Undetermined 结论
        /// （带原因码），调用方必须据此在写入前终止。
        /// </summary>
        internal static bool TryCaptureTrustedRow(
            Table table,
            int rowIndex,
            int requestedColumns,
            out TableColumnShapeSnapshot snapshot,
            out string error)
        {
            return CaptureRowShape(table, rowIndex, requestedColumns, out snapshot, out error)
                == TableRowShapeCapture.Trusted;
        }

        /// <summary>
        /// 与 <see cref="TryCaptureTrustedRow"/> 相同的只读捕获，但返回三态结果，
        /// 把「读取失败」（<see cref="TableRowShapeCapture.ReadFailed"/>）与
        /// 「读取成功但列形不可确定」（<see cref="TableRowShapeCapture.Undetermined"/>）分开：
        /// 后者的 <paramref name="snapshot"/> 是带原因码的 Undetermined 结论，
        /// 调用方应把它交给策略层统一判成拒绝，而不是当作读取错误。
        /// </summary>
        internal static TableRowShapeCapture CaptureRowShape(
            Table table,
            int rowIndex,
            int requestedColumns,
            out TableColumnShapeSnapshot snapshot,
            out string error)
        {
            snapshot = TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowNotCaptured);
            error = null;

            if (table == null)
            {
                error = "目标表格不可用，未做任何修改。";
                return TableRowShapeCapture.ReadFailed;
            }

            int cellCount;
            try
            {
                if (rowIndex < 1 || rowIndex > table.Rows.Count)
                {
                    error = "目标行不在表格范围内，未做任何修改。";
                    return TableRowShapeCapture.ReadFailed;
                }

                cellCount = table.Rows[rowIndex].Cells.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[TableColumnShapeService] 读取行单元格数失败: " + ex.Message);
                snapshot = TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowUnreadable);
                error = "无法读取目标行的单元格数量，已停止且未做任何修改。";
                return TableRowShapeCapture.ReadFailed;
            }

            // 单格拓扑歧义的唯一解：整表网格列数。只在行只剩 1 个物理格时读取，
            // 作为「是否存在更宽网格」的只读证据；读不出（混合宽度表会抛）传 null，
            // 由判定层失败关闭。cellCount > 1 的行有逐格坐标/合并/宽度信号，不需要它。
            int? tableGridColumnCount = null;
            if (cellCount == 1)
            {
                try
                {
                    tableGridColumnCount = table.Columns.Count;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("[TableColumnShapeService] 读取整表网格列数失败: " + ex.Message);
                    tableGridColumnCount = null;
                }
            }

            bool hasMerge = false;
            bool hasUnreadable = false;
            for (int column = 1; column <= cellCount; column++)
            {
                var kind = TableCellInspector.InspectCell(table, rowIndex, column).Kind;
                if (kind == TableCellContentKind.Merged)
                {
                    hasMerge = true;
                }
                else if (kind == TableCellContentKind.Unreadable)
                {
                    hasUnreadable = true;
                }
            }

            var widths = new List<float>(cellCount);
            bool widthsReadable = !hasMerge && !hasUnreadable;
            if (widthsReadable)
            {
                for (int column = 1; column <= cellCount; column++)
                {
                    try
                    {
                        widths.Add(table.Cell(rowIndex, column).Width);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine(string.Format(
                            "[TableColumnShapeService] R{0}C{1} 宽度不可读: {2}", rowIndex, column, ex.Message));
                        widthsReadable = false;
                        break;
                    }
                }
            }

            snapshot = TableColumnShapePolicy.Classify(
                new TableColumnShapeRowSignals(
                    cellCount, hasMerge, hasUnreadable, widthsReadable, widths, tableGridColumnCount),
                rowIndex,
                requestedColumns);

            if (!snapshot.HasTrustedTemplate)
            {
                error = "无法安全确认目标行有几列，已停止且未做任何修改。";
                return TableRowShapeCapture.Undetermined;
            }

            return TableRowShapeCapture.Trusted;
        }
    }
}
