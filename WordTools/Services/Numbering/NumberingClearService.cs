using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Numbering
{
    internal static class NumberingClearService
    {
        /// <summary>Removes list formatting only; the caller must establish ownership and protect objects.</summary>
        internal static bool TryRemoveListNumberingFromCell(Cell cell, out string error, Action beforeMutation = null)
        {
            error = null;
            if (cell == null) { error = "编号清理目标为空"; return false; }
            try
            {
                Range range = cell.Range.Duplicate;
                range.SetRange(range.Start, range.End - 1);
                var list = range.ListFormat;
                if (list.ListType == WdListType.wdListNoNumbering) return true;
                beforeMutation?.Invoke();
                list.RemoveNumbers();
                if (range.ListFormat.ListType == WdListType.wdListNoNumbering) return true;
                error = "清理后目标仍带有 Word 列表编号";
                return false;
            }
            catch (Exception ex) { error = ex.Message; return false; }
        }

        private static void SafeIgnore(Exception ex, string context)
        {
            WordToolsLog.Warn($"{context}: {ex.Message}");
        }

        internal static int ClearTableNumbering(
            Table tbl,
            int startRow,
            Action<string> progressCallback,
            Func<string, int?> extractNumberFromCellText)
        {
            if (tbl == null) return 0;

            int originalAlignment = 0;
            Application app = null;
            bool wasScreenUpdating = true;
            Document doc = null;

            try
            {
                try
                {
                    app = tbl.Range.Application;
                    wasScreenUpdating = app.ScreenUpdating;
                    app.ScreenUpdating = false;
                    doc = tbl.Range.Document;
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // 计算清除范围的起始位置
                int clearStartRow = Math.Max(1, startRow);
                int totalRows = tbl.Rows.Count;
                clearStartRow = Math.Min(clearStartRow, totalRows);

                // 优化：如果表格中完全没有 InlineShapes，不需要做任何清理
                // 这处理了空表或全文本表格的情况
                try
                {
                    if (tbl.Range.InlineShapes.Count == 0)
                    {
                        return 0; // 没有图片，不需要清理描述行
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // 获取 startRow 对应的文档位置，用于判断域是否在清除范围内
                int rangeStartPos = 0;
                try
                {
                    rangeStartPos = tbl.Cell(clearStartRow, 1).Range.Start;
                }
                catch (Exception ex) { SafeIgnore(ex, "获取清除起始位置失败"); rangeStartPos = 0; }

                // === 第0步：清除 Word 原生自动编号格式（ListFormat） ===
                // 仅在全表清除时执行（startRow=1），增量模式跳过
                if (clearStartRow <= 1)
                {
                    progressCallback?.Invoke("正在清除列表编号格式...");
                    try
                    {
                        tbl.Range.ListFormat.RemoveNumbers();
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // === 第1步优化：只扫描 clearStartRow 之后的域 ===
                progressCallback?.Invoke("正在清除编号...");
                try
                {
                    // 优化3：限制域扫描范围，避免扫描整个表格
                    Range fieldScanRange;
                    if (clearStartRow > 1 && doc != null)
                    {
                        int startPos = tbl.Cell(clearStartRow, 1).Range.Start;
                        fieldScanRange = doc.Range(startPos, tbl.Range.End);
                    }
                    else
                    {
                        fieldScanRange = tbl.Range;
                    }
                    Fields allFields = fieldScanRange.Fields;
                    // 性能优化：如果 Fields 数量为 0，直接跳过遍历
                    if (allFields.Count > 0)
                    {
                        for (int i = allFields.Count; i >= 1; i--)
                        {
                            try
                            {
                                if (allFields[i].Type == WdFieldType.wdFieldSequence)
                                {
                                    // 在删除第一个域前，检测对齐方式
                                    if (originalAlignment == 0)
                                    {
                                        try
                                        {
                                            var paraAlignment = allFields[i].Result.ParagraphFormat.Alignment;
                                            switch (paraAlignment)
                                            {
                                                case WdParagraphAlignment.wdAlignParagraphCenter: originalAlignment = 2; break;
                                                case WdParagraphAlignment.wdAlignParagraphRight: originalAlignment = 3; break;
                                                default: originalAlignment = 1; break;
                                            }
                                        }
                                        catch (Exception ex) { SafeIgnore(ex, "读取段落对齐方式失败，默认居中"); originalAlignment = 2; }
                                    }
                                    allFields[i].Delete();
                                }
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // === 第2步优化：跳跃式扫描，只清理描述行（图片行+1）===
                int colCount = tbl.Columns.Count;
                int progressInterval = totalRows < 50 ? 5 : (totalRows < 200 ? 10 : 20);

                // 先找出所有图片行
                var imageRows = new HashSet<int>();
                try
                {
                    Range scanRange = tbl.Range;
                    // 如果 clearStartRow > 1，缩小扫描范围
                    if (clearStartRow > 1 && doc != null)
                    {
                        int startPos = tbl.Cell(clearStartRow, 1).Range.Start;
                        scanRange = doc.Range(startPos, tbl.Range.End);
                    }
                    foreach (InlineShape shape in scanRange.InlineShapes)
                    {
                        try { imageRows.Add(shape.Range.Cells[1].RowIndex); }
                        catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // 只清理描述行（图片行+1）
                var rowsToClean = new SortedSet<int>();
                foreach (int imgRow in imageRows)
                {
                    int descRow = imgRow + 1;
                    if (descRow >= clearStartRow && descRow <= totalRows)
                        rowsToClean.Add(descRow);
                }

                // 对标记的行执行清理
                int processedCount = 0;
                foreach (int rowIdx in rowsToClean)
                {
                    try
                    {
                        // 跳过合并单元格行（如文件夹名称标题行）
                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        for (int colIdx = 1; colIdx <= colCount; colIdx++)
                        {
                            try
                            {
                                Range cellRange = tbl.Cell(rowIdx, colIdx).Range;

                                // 跳过有图片的单元格
                                if (cellRange.InlineShapes.Count > 0) continue;

                                // 排除 end-of-cell marker 后再读取文本
                                cellRange.SetRange(cellRange.Start, cellRange.End - 1);

                                // 读取单元格纯文本
                                string cellText = (cellRange.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                                if (string.IsNullOrEmpty(cellText)) continue;

                                // 情况1：只剩 "." 或 ". " 或纯点号空格（SEQ域删除后的残留）
                                string stripped = cellText.TrimEnd('.', ' ');
                                if (string.IsNullOrEmpty(stripped) || cellText == "." || cellText == ". ")
                                {
                                    cellRange.Text = "";
                                    continue;
                                }

                                // 情况2：纯文本编号（如 "1."、"2)"、"12"）
                                int? number = extractNumberFromCellText(cellText);
                                if (number.HasValue)
                                {
                                    string trimmed = cellText.TrimEnd('.', ')', ' ');
                                    int dummy;
                                    if (int.TryParse(trimmed, out dummy))
                                    {
                                        // 纯编号，检测对齐后清空
                                        if (originalAlignment == 0)
                                        {
                                            try
                                            {
                                                var paraAlignment = cellRange.ParagraphFormat.Alignment;
                                                switch (paraAlignment)
                                                {
                                                    case WdParagraphAlignment.wdAlignParagraphCenter: originalAlignment = 2; break;
                                                    case WdParagraphAlignment.wdAlignParagraphRight: originalAlignment = 3; break;
                                                    default: originalAlignment = 1; break;
                                                }
                                            }
                                            catch (Exception ex) { SafeIgnore(ex, "读取段落对齐方式失败，默认居中"); originalAlignment = 2; }
                                        }
                                        cellRange.Text = "";
                                    }
                                    else
                                    {
                                        // 编号+文件名（如 "1. photo1"），只去掉编号前缀
                                        var match = Regex.Match(cellText, @"^\d+[.\)]\s*");
                                        if (match.Success)
                                        {
                                            cellRange.Text = cellText.Substring(match.Length);
                                        }
                                    }
                                }
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }

                        processedCount++;
                        if (progressCallback != null && processedCount % progressInterval == 0)
                        {
                            progressCallback?.Invoke($"正在清除编号... ({processedCount}/{rowsToClean.Count})");
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }
            }
            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            finally
            {
                try
                {
                    if (app != null) app.ScreenUpdating = wasScreenUpdating;
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            }

            return originalAlignment;
        }
    }
}
