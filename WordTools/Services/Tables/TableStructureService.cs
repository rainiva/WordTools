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
        /// 插入 <paramref name="count"/> 行，并在**同一次调用**内把本次新增行的列形恢复成
        /// <paramref name="trustedTemplate"/> 的列形（发布阻断修复计划 Task 7.2）。
        ///
        /// 所有权约束（本方法的全部意义所在）：
        /// - 插入行的物理范围由插入前的行数推导，恢复只作用于这个范围；
        /// - 不提供 <c>NormalizeRow(table, rowIndex)</c> 这类入口，因此调用方无法把它用在
        ///   操作开始前就存在的行上；
        /// - 允许的形态只有两种（见 <see cref="InsertedRowShapePolicy"/>）：已经是 N 列只验证，
        ///   或恰好 1 个空白且无保护对象的单元格按模板拆分；其他形态一律失败。
        ///
        /// 失败时返回明确的失败码，由调用方的操作级恢复会话整次回滚。
        /// </summary>
        internal static bool TryInsertRowsWithShape(
            Table table,
            int beforeRowIndex,
            int count,
            TableColumnShapeSnapshot trustedTemplate,
            out InsertedRowShapeResult result)
        {
            result = null;

            if (table == null || count < 1 || beforeRowIndex < 1)
            {
                result = InsertedRowShapeResult.Reject(
                    InsertedRowShapePolicy.ReasonUnsupportedCellCount, "插行参数非法。");
                return false;
            }

            if (trustedTemplate == null
                || !trustedTemplate.HasTrustedTemplate
                || trustedTemplate.CellWidths.Count < 1)
            {
                result = InsertedRowShapeResult.Reject(
                    InsertedRowShapePolicy.ReasonNoTrustedTemplate,
                    "没有可信的普通行模板，无法保证新行列形；已停止且未修改文档。");
                return false;
            }

            var expectedColumns = trustedTemplate.CellWidths.Count;
            var templateWidths = trustedTemplate.CellWidths;

            int rowsBefore;
            try
            {
                rowsBefore = table.Rows.Count;
            }
            catch (Exception ex)
            {
                result = InsertedRowShapeResult.Reject(
                    TableStructureFailureCode.RowInsertFailed.ToCode(),
                    "无法读取表格行数：" + ex.Message);
                return false;
            }

            var appendAtEnd = beforeRowIndex > rowsBefore;
            var firstOwnedRow = appendAtEnd ? rowsBefore + 1 : beforeRowIndex;
            var lastOwnedRow = firstOwnedRow + count - 1;

            var ownedRowIndices = new System.Collections.Generic.List<int>(count);
            try
            {
                for (var i = 0; i < count; i++)
                {
                    Row newRow = appendAtEnd
                        ? table.Rows.Add()
                        : table.Rows.Add(table.Rows[beforeRowIndex]);

                    ClearRowText(newRow);
                    ownedRowIndices.Add(newRow.Index);
                }
            }
            catch (Exception ex)
            {
                result = InsertedRowShapeResult.Reject(
                    TableStructureFailureCode.RowInsertFailed.ToCode(),
                    "插入行失败：" + ex.Message,
                    ownedRowIndices);
                return false;
            }

            // 所有权核对：任何落在这个范围之外的行都说明推导错了，此时绝不允许继续恢复。
            for (var index = 0; index < ownedRowIndices.Count; index++)
            {
                if (ownedRowIndices[index] < firstOwnedRow || ownedRowIndices[index] > lastOwnedRow)
                {
                    result = InsertedRowShapeResult.Reject(
                        InsertedRowShapePolicy.ReasonOwnershipViolated,
                        string.Format(
                            "第 {0} 行不在本次调用创建的范围内（[{1}..{2}]），已停止以避免修改既有行。",
                            ownedRowIndices[index], firstOwnedRow, lastOwnedRow),
                        ownedRowIndices);
                    return false;
                }
            }

            int rowsAfter;
            try
            {
                rowsAfter = table.Rows.Count;
            }
            catch (Exception ex)
            {
                result = InsertedRowShapeResult.Reject(
                    TableStructureFailureCode.PostconditionFailed.ToCode(),
                    "插行后无法读取行数：" + ex.Message,
                    ownedRowIndices);
                return false;
            }

            if (rowsAfter != rowsBefore + count)
            {
                result = InsertedRowShapeResult.Reject(
                    TableStructureFailureCode.PostconditionFailed.ToCode(),
                    string.Format(
                        "插行后置条件不满足：期望增加 {0} 行，实际增加 {1} 行。",
                        count, rowsAfter - rowsBefore),
                    ownedRowIndices);
                return false;
            }

            var normalized = false;
            foreach (var rowIndex in ownedRowIndices)
            {
                int physicalCellCount;
                try
                {
                    physicalCellCount = CountPhysicalCells(table, rowIndex);
                }
                catch (Exception ex)
                {
                    result = InsertedRowShapeResult.Reject(
                        TableStructureFailureCode.PostconditionFailed.ToCode(),
                        string.Format("无法读取第 {0} 行的单元格数：{1}", rowIndex, ex.Message),
                        ownedRowIndices);
                    return false;
                }

                string blankReason;
                var blankAndUnprotected = IsRowBlankAndUnprotected(table, rowIndex, out blankReason);

                string reason;
                var decision = InsertedRowShapePolicy.Decide(
                    physicalCellCount, expectedColumns, blankAndUnprotected, out reason);

                if (decision == InsertedRowShapeDecision.Reject)
                {
                    result = InsertedRowShapeResult.Reject(
                        reason,
                        string.Format(
                            "第 {0} 行（本次新增）的列形无法安全恢复：{1}。已停止，文档将被回滚。",
                            rowIndex,
                            reason == InsertedRowShapePolicy.ReasonNotBlankOrProtected
                                ? blankReason
                                : string.Format("读到 {0} 个单元格，期望 {1} 列", physicalCellCount, expectedColumns)),
                        ownedRowIndices);
                    return false;
                }

                if (decision == InsertedRowShapeDecision.SplitAndRestore)
                {
                    try
                    {
                        var cell = table.Rows[rowIndex].Cells[1];
                        object numRows = 1;
                        object numColumns = expectedColumns;
                        cell.Split(ref numRows, ref numColumns);

                        if (CountPhysicalCells(table, rowIndex) != expectedColumns)
                        {
                            result = InsertedRowShapeResult.Reject(
                                TableStructureFailureCode.PostconditionFailed.ToCode(),
                                string.Format(
                                    "拆分第 {0} 行后得到 {1} 个单元格，期望 {2} 个。",
                                    rowIndex, CountPhysicalCells(table, rowIndex), expectedColumns),
                                ownedRowIndices);
                            return false;
                        }

                        for (var column = 1; column <= expectedColumns; column++)
                        {
                            table.Rows[rowIndex].Cells[column].Width = templateWidths[column - 1];
                        }

                        normalized = true;
                    }
                    catch (Exception ex)
                    {
                        result = InsertedRowShapeResult.Reject(
                            InsertedRowShapePolicy.ReasonWidthOutOfTolerance,
                            string.Format("恢复第 {0} 行的列形失败：{1}", rowIndex, ex.Message),
                            ownedRowIndices);
                        return false;
                    }
                }

                // 后置条件：每格坐标可读且宽度落在容差内。
                System.Collections.Generic.List<float> widths;
                try
                {
                    widths = ReadRowCellWidths(table, rowIndex, expectedColumns);
                }
                catch (Exception ex)
                {
                    result = InsertedRowShapeResult.Reject(
                        TableStructureFailureCode.PostconditionFailed.ToCode(),
                        string.Format("无法复核第 {0} 行的格宽：{1}", rowIndex, ex.Message),
                        ownedRowIndices);
                    return false;
                }

                var violation = InsertedRowShapePolicy.WidthToleranceViolation(templateWidths, widths);
                if (violation != null)
                {
                    result = InsertedRowShapeResult.Reject(
                        InsertedRowShapePolicy.ReasonWidthOutOfTolerance,
                        string.Format("第 {0} 行宽度后置条件不满足：{1}", rowIndex, violation),
                        ownedRowIndices);
                    return false;
                }
            }

            result = InsertedRowShapeResult.Success(
                normalized
                    ? InsertedRowShapeDisposition.NormalizedOwnedRow
                    : InsertedRowShapeDisposition.InheritedMatch,
                ownedRowIndices);
            return true;
        }

        private static void ClearRowText(Row row)
        {
            foreach (var item in row.Cells)
            {
                ((Cell)item).Range.Text = string.Empty;
            }
        }

        private static int CountPhysicalCells(Table table, int rowIndex)
        {
            var count = 0;
            foreach (var item in table.Rows[rowIndex].Cells)
            {
                _ = (Cell)item;
                count++;
            }

            return count;
        }

        /// <summary>
        /// 只有可证明「空白且无任何受保护对象」的新行才允许被拆分：
        /// 文本、图片、域、书签、内容控件、批注、修订、嵌套表任一存在即拒绝。
        /// </summary>
        private static bool IsRowBlankAndUnprotected(Table table, int rowIndex, out string reason)
        {
            reason = null;
            foreach (var item in table.Rows[rowIndex].Cells)
            {
                var cell = (Cell)item;

                string text;
                try
                {
                    text = TableCellInspector.NormalizeText(cell.Range.Text);
                }
                catch (Exception ex)
                {
                    reason = "无法读取单元格文本：" + ex.Message;
                    return false;
                }

                if (!string.IsNullOrEmpty(text))
                {
                    reason = "单元格已有文本 [" + text + "]";
                    return false;
                }

                var kind = TableCellInspector.InspectCell(table, rowIndex, cell.ColumnIndex).Kind;
                if (kind != TableCellContentKind.Empty && kind != TableCellContentKind.PureNaPlaceholder)
                {
                    reason = "单元格含受保护对象或非空白内容（" + kind + "）";
                    return false;
                }
            }

            return true;
        }

        private static System.Collections.Generic.List<float> ReadRowCellWidths(
            Table table, int rowIndex, int expectedColumns)
        {
            var widths = new System.Collections.Generic.List<float>(expectedColumns);
            for (var column = 1; column <= expectedColumns; column++)
            {
                widths.Add(table.Cell(rowIndex, column).Width);
            }

            return widths;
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
