using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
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
            snapshot = TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowNotCaptured);
            error = null;

            if (table == null)
            {
                error = "目标表格不可用，未做任何修改。";
                return false;
            }

            int cellCount;
            try
            {
                if (rowIndex < 1 || rowIndex > table.Rows.Count)
                {
                    error = "目标行不在表格范围内，未做任何修改。";
                    return false;
                }

                cellCount = table.Rows[rowIndex].Cells.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[TableColumnShapeService] 读取行单元格数失败: " + ex.Message);
                snapshot = TableColumnShapeSnapshot.Undetermined(TableColumnShapePolicy.ReasonRowUnreadable);
                error = "无法读取目标行的单元格数量，已停止且未做任何修改。";
                return false;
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
                new TableColumnShapeRowSignals(cellCount, hasMerge, hasUnreadable, widthsReadable, widths),
                rowIndex,
                requestedColumns);

            if (!snapshot.HasTrustedTemplate)
            {
                error = "无法安全确认目标行有几列，已停止且未做任何修改。";
                return false;
            }

            return true;
        }
    }
}
