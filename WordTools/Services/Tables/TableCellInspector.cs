using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using Microsoft.Office.Interop.Word;
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 单元格只读巡检。
    ///
    /// 约束（对应规格 R9：检查与修改分离）：
    /// 本类型只允许读取 COM 属性并返回快照，不得调用任何删除、文本赋值或域解除链接的 API。
    /// 候选行扫描因此不会产生任何副作用；清理只发生在最终计划确认的目标格上。
    ///
    /// 任何 COM 读取异常都返回 <see cref="TableCellContentKind.Unreadable"/>，
    /// 绝不退化为 Empty——把读不到的格子当空白格会导致覆盖用户内容。
    /// </summary>
    internal static partial class TableCellInspector
    {
        internal static TableRowSnapshot Inspect(Table table, int rowIndex, int columnCount)
        {
            if (table == null)
            {
                throw new ArgumentNullException(nameof(table));
            }

            if (rowIndex < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(rowIndex));
            }

            if (columnCount < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(columnCount));
            }

            var cells = new List<TableCellSnapshot>(columnCount);
            for (int column = 1; column <= columnCount; column++)
            {
                cells.Add(InspectCell(table, rowIndex, column));
            }

            return new TableRowSnapshot(rowIndex, cells);
        }

        internal static TableCellSnapshot InspectCell(Table table, int rowIndex, int columnIndex)
        {
            TableCellSignals signals;
            try
            {
                Cell cell = table.Cell(rowIndex, columnIndex);
                signals = ReadSignals(table, rowIndex, columnIndex, cell);
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn(string.Format(
                    "[TableCellInspector] R{0}C{1} 读取失败: {2}", rowIndex, columnIndex, ex.Message));
                return new TableCellSnapshot(rowIndex, columnIndex, TableCellContentKind.Unreadable, string.Empty);
            }

            return new TableCellSnapshot(
                rowIndex,
                columnIndex,
                TableCellClassifier.Classify(signals),
                signals.NormalizedText);
        }

        private static TableCellSignals ReadSignals(Table table, int rowIndex, int columnIndex, Cell cell)
        {
            bool isMerged = false;
            try
            {
                // 合并区域内部的 tbl.Cell(r,c) 会返回左上角同一个 Cell，坐标因此与请求不一致。
                isMerged = cell.RowIndex != rowIndex || cell.ColumnIndex != columnIndex;
            }
            catch (Exception ex)
            {
                // 连行列号都读不到，无法证明它是普通单元格。
                WordToolsLog.Warn(string.Format("[TableCellInspector] R{0}C{1} 行列号不可读: {2}", rowIndex, columnIndex, ex.Message));
                return new TableCellSignals(
                    string.Empty, false, false, false, false, false, false, false, false, false, true, false);
            }

            if (!isMerged)
            {
                isMerged = IsRowCellCountMismatch(table, rowIndex, columnIndex);
            }

            Range range;
            try
            {
                range = cell.Range;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn(string.Format("[TableCellInspector] R{0}C{1} Range 不可读: {2}", rowIndex, columnIndex, ex.Message));
                return new TableCellSignals(
                    string.Empty, false, false, false, false, false, false, false, false, false, isMerged, true);
            }

            string normalizedText = NormalizeText(ReadRangeText(range));

            bool hasInlineImage = CountOrZero(() => range.InlineShapes.Count) > 0;
            bool hasFloatingImage = CountOrZero(() => range.ShapeRange.Count) > 0;
            bool hasContentControl = CountOrZero(() => range.ContentControls.Count) > 0;
            bool hasBookmark = CountOrZero(() => range.Bookmarks.Count) > 0;
            bool hasComment = CountOrZero(() => range.Comments.Count) > 0;
            bool hasRevision = CountOrZero(() => range.Revisions.Count) > 0;

            // 嵌套表必须用 Cell.Tables 判断：Range.Tables 对普通表格单元格会返回
            // **外层**表格自身（实测 Count=1、其 Range 与外层表 Range 相同），
            // 用它会把每个普通单元格都误判成「含嵌套表」。
            bool hasNestedTable = CountOrZero(() => cell.Tables.Count) > 0;

            bool hasSeqField = false;
            bool hasOtherField = false;
            int fieldCount = CountOrZero(() => range.Fields.Count);
            for (int i = 1; i <= fieldCount; i++)
            {
                try
                {
                    if (range.Fields[i].Type == WdFieldType.wdFieldSequence)
                    {
                        hasSeqField = true;
                    }
                    else
                    {
                        hasOtherField = true;
                    }
                }
                catch (Exception ex)
                {
                    WordToolsLog.Warn(string.Format("[TableCellInspector] 读取第 {0} 个域失败: {1}", i, ex.Message));
                    hasOtherField = true;
                }
            }

            return new TableCellSignals(
                normalizedText,
                hasInlineImage,
                hasFloatingImage,
                hasSeqField,
                hasOtherField,
                hasContentControl,
                hasBookmark,
                hasComment,
                hasRevision,
                hasNestedTable,
                isMerged,
                isUnreadable: false);
        }

        /// <summary>
        /// 行内单元格数少于表格列数，说明该行存在横向合并。
        /// 读取本身失败时按「可能是合并」处理，避免误判为普通空白格。
        /// </summary>
        private static bool IsRowCellCountMismatch(Table table, int rowIndex, int columnIndex)
        {
            try
            {
                int columnCount = table.Columns.Count;
                if (columnCount <= 1)
                {
                    return false;
                }

                int rowCellCount = table.Rows[rowIndex].Cells.Count;
                return ShouldTreatCellCountMismatchAsMerged(columnIndex, rowCellCount, columnCount);
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn(string.Format("[TableCellInspector] R{0} 单元格数不可读: {1}", rowIndex, ex.Message));
                return true;
            }
        }

        private static string ReadRangeText(Range range)
        {
            try
            {
                return range.Text;
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn("[TableCellInspector] 读取文本失败: " + ex.Message);
                return string.Empty;
            }
        }

        /// <summary>
        /// 归一化可见文本：去掉单元格结束标记、段落标记、行内图片标记与制表符，
        /// 再去掉首尾空白。小写 n/a 不在此处提升为大写——大小写敏感性由分类器负责。
        /// </summary>
        internal static string NormalizeText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            var builder = new StringBuilder(text.Length);
            foreach (char ch in text)
            {
                switch (ch)
                {
                    case '\r':
                    case '\n':
                    // '\a' 与 '\x07' 是同一个字符（07），只保留一个分支。
                    case '\a':
                    case '\x01':
                    case '\t':
                        continue;
                    default:
                        builder.Append(ch);
                        break;
                }
            }

            return builder.ToString().Replace('\u00A0', ' ').Trim();
        }

        private static int CountOrZero(Func<int> read)
        {
            try
            {
                return read();
            }
            catch (Exception ex)
            {
                // 集合计数读取失败按 0 处理；该失败本身不改变「不可读」判定，
                // 因为文本与行列号读取成功时仍可给出可用分类。
                WordToolsLog.Warn("[TableCellInspector] 计数读取失败: " + ex.Message);
                return 0;
            }
        }
    }
}
