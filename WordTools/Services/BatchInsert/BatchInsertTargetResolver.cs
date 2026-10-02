using System;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace WordTools.Services
{
    /// <summary>
    /// 目标表格解析与写前复核。
    /// 解析规则 fail-closed：无法唯一确定目标时返回 false 并给出可执行的提示，
    /// 由调用方在首次写入前终止，而不是猜测一个「最接近」的单元格。
    /// </summary>
    internal static class BatchInsertTargetResolver
    {
        internal static bool TryResolve(
            Application application,
            BatchInsertOptions options,
            out BatchInsertTarget target,
            out string error)
        {
            target = null;
            error = null;

            if (application == null)
            {
                error = "Word 应用程序不可用。";
                return false;
            }

            if (options == null)
            {
                error = "批量插图选项不可用。";
                return false;
            }

            Document document;
            try
            {
                document = application.ActiveDocument;
            }
            catch (Exception ex)
            {
                error = "无法读取当前文档：" + ex.Message;
                return false;
            }

            if (document == null)
            {
                error = "当前没有活动文档。";
                return false;
            }

            Selection selection;
            try
            {
                selection = application.Selection;
            }
            catch (Exception ex)
            {
                error = "无法读取当前选择：" + ex.Message;
                return false;
            }

            if (selection == null)
            {
                error = "无法读取当前选择。";
                return false;
            }

            if (!WordTools.Services.Tables.TableSelectionReader.IsSelectionInTable(selection))
            {
                error = "请先选中一个表格！";
                return false;
            }

            // 跨多格的 Selection 无法给出唯一目标格；接续语义要求单一单元格。
            // 注意：折叠光标（插入点）在 Word 中可能报告 Cells.Count 为 0 或 1，
            // 因此只在明确多于一个格时才拒绝，避免把正常光标误判为多格选择。
            int selectedCellCount;
            try
            {
                selectedCellCount = selection.Cells.Count;
            }
            catch (Exception ex)
            {
                error = "无法读取选择范围：" + ex.Message;
                return false;
            }

            if (selectedCellCount > 1)
            {
                error = "请只选择一个单元格后再继续。";
                return false;
            }

            int rowIndex;
            int columnIndex;
            try
            {
                var cell = selection.Cells[1];
                rowIndex = cell.RowIndex;
                columnIndex = cell.ColumnIndex;
            }
            catch (Exception ex)
            {
                error = "无法读取目标单元格的行列号：" + ex.Message;
                return false;
            }

            if (rowIndex < 1 || columnIndex < 1)
            {
                error = "目标单元格的行列号不可用。";
                return false;
            }

            if (options.ContinueFromCursor)
            {
                if (columnIndex > options.ImagesPerRow)
                {
                    error = string.Format(
                        "光标位于第 {0} 列，超出本次每行 {1} 张图片的范围。请向左移动光标或调整每行数量。",
                        columnIndex,
                        options.ImagesPerRow);
                    return false;
                }
            }
            else if (columnIndex != 1)
            {
                error = "请将光标置于表格左侧单元格！";
                return false;
            }

            Table table;
            try
            {
                table = WordTools.Services.Tables.TableSelectionReader.GetCurrentTable(selection);
            }
            catch (Exception ex)
            {
                error = "无法获取当前表格：" + ex.Message;
                return false;
            }

            if (table == null)
            {
                error = "无法获取当前表格。";
                return false;
            }

            int tableStart;
            int tableEnd;
            int cellStart;
            string documentKey;
            try
            {
                var tableRange = table.Range;
                tableStart = tableRange.Start;
                tableEnd = tableRange.End;
                cellStart = table.Cell(rowIndex, columnIndex).Range.Start;
                documentKey = ReadDocumentKey(document);
            }
            catch (Exception ex)
            {
                error = "无法读取目标表格身份：" + ex.Message;
                return false;
            }

            target = new BatchInsertTarget(
                document,
                table,
                new BatchInsertTargetIdentity(
                    documentKey, tableStart, tableEnd, rowIndex, columnIndex, cellStart));
            return true;
        }

        /// <summary>
        /// 写前复核。必须在任何列调整、编号清理、插行和图片写入之前调用；
        /// 失败时调用方保持文档不变。
        /// </summary>
        internal static bool TryRevalidate(BatchInsertTarget target, out string error)
        {
            error = null;

            if (target == null || target.Table == null || target.Document == null)
            {
                error = "目标表格已不可用。";
                return false;
            }

            var identity = target.Identity;
            try
            {
                if (!string.Equals(ReadDocumentKey(target.Document), identity.DocumentKey, StringComparison.Ordinal))
                {
                    error = "目标文档已发生变化，已停止写入。";
                    return false;
                }

                var tableRange = target.Table.Range;
                if (tableRange.Start != identity.TableStart || tableRange.End != identity.TableEnd)
                {
                    error = "目标表格范围已发生变化，已停止写入。";
                    return false;
                }

                var cell = target.Table.Cell(identity.RowIndex, identity.ColumnIndex);
                if (cell.Range.Start != identity.CellStart)
                {
                    error = "目标单元格位置已发生变化，已停止写入。";
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = "复核目标表格失败：" + ex.Message;
                return false;
            }
        }

        /// <summary>
        /// 文档标识：优先完整路径；未保存的新文档没有路径，退化为名称。
        /// 两者都读不到时返回空串——空串只用于比较，不用于展示。
        /// </summary>
        internal static string ReadDocumentKey(Document document)
        {
            if (document == null)
            {
                return string.Empty;
            }

            string fullName = null;
            try
            {
                fullName = document.FullName;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "读取文档完整路径失败");
            }

            if (!string.IsNullOrEmpty(fullName))
            {
                return fullName;
            }

            try
            {
                return document.Name ?? string.Empty;
            }
            catch (Exception ex)
            {
                BatchInsertExecutorHelpers.SafeIgnore(ex, "读取文档名称失败");
                return string.Empty;
            }
        }
    }
}
