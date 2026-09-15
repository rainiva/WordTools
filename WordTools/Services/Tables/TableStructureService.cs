using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 表格结构变更服务。
    ///
    /// 硬性约束：
    /// - 只允许加列，源码中不得出现任何删除列调用。
    /// - 每一步变更后都必须读取实际列数做后置条件校验，不满足即返回失败并交给恢复边界。
    /// - 中间插行前必须确认受影响边界没有受保护对象，插入后必须核对行数增量。
    /// </summary>
    internal static class TableStructureService
    {
        /// <summary>
        /// 确保列数等于目标值。
        /// <paramref name="autoExpansionValidated"/> 为 false 时退化为严格匹配，不做任何写入。
        /// </summary>
        internal static bool TryEnsureColumns(
            Table table,
            int targetColumnCount,
            bool autoExpansionValidated,
            bool complexStructure,
            out TableStructureChangeResult result)
        {
            result = null;
            if (table == null)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ColumnCountMismatch, "表格为空。");
                return false;
            }

            int before;
            try
            {
                before = table.Columns.Count;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[TableStructureService] 读取列数失败: " + ex.Message);
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.ComplexStructure, "无法读取表格列数：" + ex.Message);
                return false;
            }

            var evaluation = TableStructurePolicy.Evaluate(
                before, targetColumnCount, autoExpansionValidated, complexStructure);

            if (!evaluation.IsSuccess)
            {
                result = evaluation;
                return false;
            }

            if (!TableStructurePolicy.RequiresExpansion(evaluation))
            {
                result = evaluation;
                return true;
            }

            // 逐列添加，每加一列都重新读取实际列数以验证后置条件。
            int expectedColumns = before;
            for (int i = before; i < targetColumnCount; i++)
            {
                try
                {
                    table.Columns.Add();
                }
                catch (Exception ex)
                {
                    result = TableStructureChangeResult.Reject(
                        TableStructureFailureCode.ColumnAddFailed,
                        string.Format("第 {0} 次加列失败：{1}", i - before + 1, ex.Message),
                        before,
                        expectedColumns);
                    return false;
                }

                int actual;
                try
                {
                    actual = table.Columns.Count;
                }
                catch (Exception ex)
                {
                    result = TableStructureChangeResult.Reject(
                        TableStructureFailureCode.PostconditionFailed,
                        "加列后无法读取列数：" + ex.Message,
                        before,
                        expectedColumns);
                    return false;
                }

                expectedColumns++;
                if (actual != expectedColumns)
                {
                    result = TableStructureChangeResult.Reject(
                        TableStructureFailureCode.PostconditionFailed,
                        string.Format("加列后置条件不满足：期望 {0} 列，实际 {1} 列。", expectedColumns, actual),
                        before,
                        actual);
                    return false;
                }
            }

            result = TableStructureChangeResult.Success(before, expectedColumns);
            return true;
        }

        /// <summary>
        /// 在 <paramref name="beforeRowIndex"/> 之前插入 <paramref name="count"/> 行。
        /// 只接受计划器给出的位置与数量；插入后核对行数增量。
        /// </summary>
        internal static bool TryInsertRowsBefore(
            Table table,
            int beforeRowIndex,
            int count,
            out TableStructureChangeResult result)
        {
            result = null;
            if (table == null || count < 1 || beforeRowIndex < 1)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.RowInsertFailed, "插行参数非法。");
                return false;
            }

            int beforeRowCount;
            try
            {
                beforeRowCount = table.Rows.Count;
            }
            catch (Exception ex)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.RowInsertFailed, "无法读取表格行数：" + ex.Message);
                return false;
            }

            // Word 允许在最后一行之后追加；插入点等于行数+1 时按追加处理。
            bool appendAtEnd = beforeRowIndex > beforeRowCount;

            try
            {
                if (appendAtEnd)
                {
                    for (int i = 0; i < count; i++)
                    {
                        table.Rows.Add();
                    }
                }
                else
                {
                    object beforeRow = table.Rows[beforeRowIndex];
                    table.Rows.Add(ref beforeRow);
                    for (int i = 1; i < count; i++)
                    {
                        beforeRow = table.Rows[beforeRowIndex + i];
                        table.Rows.Add(ref beforeRow);
                    }
                }
            }
            catch (Exception ex)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.RowInsertFailed, "插入行失败：" + ex.Message);
                return false;
            }

            int afterRowCount;
            try
            {
                afterRowCount = table.Rows.Count;
            }
            catch (Exception ex)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.PostconditionFailed, "插行后无法读取行数：" + ex.Message);
                return false;
            }

            if (afterRowCount != beforeRowCount + count)
            {
                result = TableStructureChangeResult.Reject(
                    TableStructureFailureCode.PostconditionFailed,
                    string.Format("插行后置条件不满足：期望增加 {0} 行，实际增加 {1} 行。",
                        count, afterRowCount - beforeRowCount));
                return false;
            }

            result = TableStructureChangeResult.SuccessRows(beforeRowCount, afterRowCount);
            return true;
        }
    }
}
