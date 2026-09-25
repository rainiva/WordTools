using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
// 测试工程启用 ImplicitUsings 后 `Range` 与 System.Range 二义（主工程无此问题）；
// 与 ImageService.cs 同法固定为 Word 互操作类型，编译语义两侧一致。
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Numbering
{
    internal static class NumberingScanService
    {
        private static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }

        /// <summary>
        /// 在描述行添加自动编号（使用纯文本编号方式）。
        /// 只负责识别图片行、描述行和起始序列，实际单元格写入委托给写服务。
        /// </summary>
        internal static void AddNumberingToDescriptionRows(
            Table tbl,
            Document doc,
            int startRow = 1,
            int alignment = 1,
            bool needAutoNumbering = false,
            Action<string> progressCallback = null)
        {
            if (tbl == null || doc == null || !needAutoNumbering) return;

            try
            {
                // 计算起始编号（延续已有编号）
                int startNumber = 1;
                if (startRow > 1)
                {
                    startNumber = CalculateNextSequenceNumber(tbl, startRow);
                }

                // 对齐方式转换
                WdParagraphAlignment wdAlignment;
                switch (alignment)
                {
                    case 2:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphCenter;
                        break;
                    case 3:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphRight;
                        break;
                    default:
                        wdAlignment = WdParagraphAlignment.wdAlignParagraphLeft;
                        break;
                }

                int colCount = tbl.Columns.Count;
                int totalRows = tbl.Rows.Count;
                int totalToProcess = totalRows - startRow + 1;

                // 第一遍：预扫描所有行的图片状态
                bool[] rowHasImages = new bool[totalRows + 1];
                int scanStart = Math.Max(1, startRow - 1);
                for (int rowIdx = scanStart; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        if ((rowIdx - scanStart) % 100 == 0 && rowIdx > scanStart)
                        {
                            System.Windows.Forms.Application.DoEvents();
                        }

                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        string rowText = tbl.Rows[rowIdx].Range.Text;
                        if (rowText != null && rowText.IndexOf('\x01') >= 0)
                        {
                            rowHasImages[rowIdx] = true;
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // 第二遍：为图片后的描述行写入递增编号
                int currentNumber = startNumber;
                for (int rowIdx = startRow; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        if ((rowIdx - startRow) % 50 == 0 && rowIdx > startRow)
                        {
                            if (progressCallback != null && totalToProcess > 0)
                            {
                                int percent = (rowIdx - startRow) * 100 / totalToProcess;
                                progressCallback($"正在编号... {percent}%");
                            }
                            System.Windows.Forms.Application.DoEvents();
                        }

                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        bool currentRowHasImages = rowHasImages[rowIdx];
                        bool prevHasImages = rowIdx > 1 && rowHasImages[rowIdx - 1];
                        if (!currentRowHasImages && prevHasImages)
                        {
                            for (int colIdx = 1; colIdx <= colCount; colIdx++)
                            {
                                try
                                {
                                    NumberingWriteService.TryInsertNumberText(
                                        tbl,
                                        rowIdx,
                                        colIdx,
                                        wdAlignment,
                                        currentNumber,
                                        false,
                                        1,
                                        out _);
                                }
                                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                                currentNumber++;
                            }
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                progressCallback?.Invoke("编号完成 100%");
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "编号写入失败");
            }
        }

        internal static int CalculateNextSequenceNumber(Table tbl, int startRow, int tableColCount = 2)
        {
            if (startRow <= 1)
            {
                return 1;
            }

            for (int row = startRow - 1; row >= 1; row--)
            {
                try
                {
                    Cell cell = tbl.Cell(row, tableColCount);
                    Range range = cell.Range;
                    range.SetRange(range.Start, range.End - 1);
                    string text = (range.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                    var match = Regex.Match(text, @"^(\d+)\.");
                    if (match.Success && int.TryParse(match.Groups[1].Value, out int value))
                    {
                        return value + 1;
                    }
                }
                catch (COMException)
                {
                    // 合并单元格或边界异常时继续向上搜索
                }
            }

            return 1;
        }

        internal static int? ExtractNumberFromCell(Cell cell)
        {
            try
            {
                var signals = CollectFormatSignals(cell);
                var format = NumberingFormatClassifier.Classify(signals);

                if (format == NumberingFormat.Native)
                {
                    return ExtractNativeListValue(cell);
                }

                if (format == NumberingFormat.PlainText
                    && NumberingTextParser.TryParseLeadingNumber(signals.CellText, out int plainNumber))
                {
                    return plainNumber;
                }

                if (format == NumberingFormat.LegacySeq)
                {
                    return ExtractSeqFieldNumber(cell);
                }
            }
            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            return null;
        }

        internal static NumberingFormatSignals CollectFormatSignals(Cell cell)
        {
            bool hasListFormat = false;
            bool hasSeqField = false;
            string cellText = string.Empty;

            try
            {
                Range range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                cellText = (range.Text ?? string.Empty)
                    .Replace("\r", string.Empty)
                    .Replace("\n", string.Empty)
                    .Replace("\a", string.Empty)
                    .Trim();
                hasListFormat = range.ListFormat.ListType != WdListType.wdListNoNumbering;
            }
            catch (Exception ex) { SafeIgnore(ex, "收集编号格式信号失败"); }

            try
            {
                foreach (Field field in cell.Range.Fields)
                {
                    if (field.Type == WdFieldType.wdFieldSequence)
                    {
                        hasSeqField = true;
                        break;
                    }
                }
            }
            catch (Exception ex) { SafeIgnore(ex, "收集 SEQ 域信号失败"); }

            return new NumberingFormatSignals(hasListFormat, hasSeqField, cellText);
        }

        private static int? ExtractNativeListValue(Cell cell)
        {
            try
            {
                Range range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                if (range.ListFormat.ListType == WdListType.wdListNoNumbering)
                {
                    return null;
                }

                return range.ListFormat.ListValue;
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "读取原生列表编号失败");
                return null;
            }
        }

        private static int? ExtractSeqFieldNumber(Cell cell)
        {
            foreach (Field field in cell.Range.Fields)
            {
                if (field.Type == WdFieldType.wdFieldSequence)
                {
                    string resultText = field.Result != null ? field.Result.Text : null;
                    if (!string.IsNullOrEmpty(resultText)
                        && NumberingTextParser.TryParseLeadingNumber(resultText.Trim(), out int seqNumber))
                    {
                        return seqNumber;
                    }
                }
            }

            return null;
        }

        internal static int? ExtractNumberFromCellText(string cellText)
        {
            if (NumberingTextParser.TryParseLeadingNumber(cellText, out int number))
            {
                return number;
            }

            return null;
        }
    }
}
