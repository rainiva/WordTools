using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 表格结构变更服务。
    ///
    /// 硬性约束：
    /// - 只能新增行；源码中不得出现任何增列或删列调用。
    ///   列数不匹配由写前的列形校验直接拒绝，程序不替用户改表（2026-09-16 列数边界变更）。
    /// - 每一步变更后都必须读取实际结构做后置条件校验，不满足即返回失败并交给恢复边界。
    /// - 中间插行前必须确认受影响边界没有受保护对象，插入后必须核对行数增量。
    /// </summary>
    internal static class TableStructureService
    {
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
