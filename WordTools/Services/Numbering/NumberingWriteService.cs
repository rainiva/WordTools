using System;
using System.Diagnostics;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
// 测试工程启用 ImplicitUsings 后 `Range` 与 System.Range 二义（主工程无此问题）；
// 与 ImageService.cs 同法固定为 Word 互操作类型，编译语义两侧一致。
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Numbering
{
    internal static class NumberingWriteService
    {
        private static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }

        internal static bool UpdateCellNumber(
            Cell cell,
            int number,
            WdParagraphAlignment alignment,
            NativeNumberingWriteSession nativeSession,
            Func<Cell, NumberingFormatSignals> collectFormatSignals,
            out string error)
        {
            error = null;
            try
            {
                var format = NumberingFormatClassifier.Classify(collectFormatSignals(cell));
                if (nativeSession != null)
                {
                    Range nativeRange = cell.Range;
                    nativeRange.SetRange(nativeRange.Start, nativeRange.End - 1);
                    return SetNativeCellNumber(
                        cell,
                        number,
                        nativeRange.ParagraphFormat.Alignment,
                        nativeSession,
                        out error);
                }

                if (format == NumberingFormat.Native)
                {
                    return UpdateNativeCellNumber(cell, number, null, out error);
                }

                Range r = cell.Range;
                r.SetRange(r.Start, r.End - 1);
                string text = (r.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                if (!Regex.IsMatch(text, @"^\d+\."))
                {
                    return SetCellNumber(
                        cell,
                        number,
                        alignment,
                        null,
                        collectFormatSignals,
                        out error);
                }

                // 只替换开头的数字
                string newText = Regex.Replace(text, @"^\d+", number.ToString());
                if (newText != text)
                {
                    r.Text = newText;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "表格操作失败");
                return false;
            }
        }

        private static bool UpdateNativeCellNumber(
            Cell cell,
            int number,
            NativeNumberingWriteSession nativeSession,
            out string error)
        {
            error = null;
            try
            {
                Range range = cell.Range;
                range.SetRange(range.Start, range.End - 1);
                if (nativeSession != null
                    || range.ListFormat.ListType == WdListType.wdListNoNumbering
                    || range.ListFormat.ListValue != number)
                {
                    return SetNativeCellNumber(
                        cell,
                        number,
                        range.ParagraphFormat.Alignment,
                        nativeSession,
                        out error);
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "更新原生列表编号失败");
                return false;
            }
        }

        /// <summary>
        /// 将单元格编号设为指定值（纯文本方式）
        /// 如果有旧版SEQ域则先删除，然后写入 "N. 原文" 格式
        /// </summary>
        internal static bool SetCellNumber(
            Cell cell,
            int number,
            WdParagraphAlignment alignment,
            NativeNumberingWriteSession nativeSession,
            Func<Cell, NumberingFormatSignals> collectFormatSignals,
            out string error)
        {
            error = null;
            try
            {
                var format = NumberingFormatClassifier.Classify(collectFormatSignals(cell));
                if (nativeSession != null || format == NumberingFormat.Native)
                {
                    return SetNativeCellNumber(cell, number, alignment, nativeSession, out error);
                }

                Range r = cell.Range;
                r.SetRange(r.Start, r.End - 1);

                // 删除所有 SEQ 域（向后兼容）
                for (int i = r.Fields.Count; i >= 1; i--)
                {
                    try
                    {
                        if (r.Fields[i].Type == WdFieldType.wdFieldSequence)
                            r.Fields[i].Delete();
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // 重新获取 Range（删除域后原 Range 失效）
                r = cell.Range;
                r.SetRange(r.Start, r.End - 1);

                // 提取编号之后的文本部分
                string text = r.Text ?? "";
                text = text.Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                string suffix = Regex.Replace(text, @"^\d*\.?\s*", ""); // 去掉旧编号前缀

                // 写入新编号
                r.Text = string.IsNullOrEmpty(suffix) ? number + "." : number + ". " + suffix;

                // 重新获取 Range 设置对齐（Text赋值后Range失效）
                r = cell.Range;
                r.SetRange(r.Start, r.End - 1);
                r.ParagraphFormat.Alignment = alignment;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "表格操作失败");
                return false;
            }
        }

        private static bool SetNativeCellNumber(
            Cell cell,
            int number,
            WdParagraphAlignment alignment,
            NativeNumberingWriteSession nativeSession,
            out string error)
        {
            error = null;
            try
            {
                if (nativeSession == null)
                {
                    Range range = cell.Range;
                    range.SetRange(range.Start, range.End - 1);
                    nativeSession = new NativeNumberingWriteSession(range.Document, number);
                }

                if (!nativeSession.TryApply(cell, alignment, out int expected, out error))
                {
                    return false;
                }

                if (expected != number)
                {
                    error = string.Format(
                        "原生编号游标不一致：期望 {0}，实际 {1}",
                        number,
                        expected);
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "设置原生列表编号失败");
                return false;
            }
        }

        internal static bool TryInsertNativeNumber(
            Table tbl,
            int row,
            int col,
            Document doc,
            WdParagraphAlignment alignment,
            int number,
            out string error)
        {
            error = null;
            if (tbl == null || doc == null)
            {
                error = "表格或文档为空";
                return false;
            }

            try
            {
                Cell cell = tbl.Cell(row, col);
                if (!SetNativeCellNumber(cell, number, alignment, null, out error))
                {
                    error = error ?? "原生编号写入失败";
                    SafeIgnore(new InvalidOperationException(error), "设置原生列表编号失败");
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "插入原生列表编号失败");
                return false;
            }
        }

        internal static bool TryInsertNumberText(
            Table tbl,
            int row,
            int col,
            WdParagraphAlignment alignment,
            int number,
            bool skipFieldCheck,
            int numberPosition,
            out string error)
        {
            error = null;
            try
            {
                Cell cell = tbl.Cell(row, col);
                Range cellRange = cell.Range;
                cellRange.SetRange(cellRange.Start, cellRange.End - 1);

                // 获取现有文本内容（如果有）
                string existingText = cellRange.Text ?? "";
                existingText = existingText.Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                existingText = NumberingTextParser.PrepareCellTextForPlainNumbering(existingText);

                // 模板格可能已经带有 Word 原生列表编号。若直接写入纯文本编号，Word 会同时
                // 显示原生列表标签和文本编号（例如“1.  1.”），因此必须先移除列表格式。
                cellRange.ListFormat.RemoveNumbers();
                cellRange = cell.Range;
                cellRange.SetRange(cellRange.Start, cellRange.End - 1);

                // 删除所有旧 SEQ 域（向后兼容，但新插入的行可跳过以提升性能）
                if (!skipFieldCheck)
                {
                    for (int i = cellRange.Fields.Count; i >= 1; i--)
                    {
                        try
                        {
                            if (cellRange.Fields[i].Type == WdFieldType.wdFieldSequence)
                                cellRange.Fields[i].Delete();
                        }
                        catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    }

                    // 重新获取 Range（删除域后原 Range 可能失效）
                    cellRange = cell.Range;
                    cellRange.SetRange(cellRange.Start, cellRange.End - 1);
                }

                // 根据编号位置生成新文本
                string newText;
                if (numberPosition == 2 && !string.IsNullOrEmpty(existingText))
                {
                    // 编号在描述后面：描述-编号
                    newText = existingText + "-" + number;
                }
                else
                {
                    // 编号在描述前面（默认）：编号. 描述
                    if (!string.IsNullOrEmpty(existingText))
                        newText = number + ". " + existingText;
                    else
                        newText = number + ".";
                }

                cellRange.Text = newText;

                // 重新获取 Range 设置对齐（Text赋值后Range失效）
                cellRange = cell.Range;
                cellRange.SetRange(cellRange.Start, cellRange.End - 1);
                cellRange.ParagraphFormat.Alignment = alignment;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                SafeIgnore(ex, "表格操作失败");
                return false;
            }
        }

        internal static void InsertSeqField(
            Table tbl,
            int rowIdx,
            int colIdx,
            WdParagraphAlignment alignment,
            ref bool isFirstSeqField,
            int startNumber)
        {
            // startNumber 在旧接口中就是当前应显示的编号值
            TryInsertNumberText(
                tbl,
                rowIdx,
                colIdx,
                alignment,
                startNumber,
                false,
                1,
                out _);
            isFirstSeqField = false;
        }
    }
}
