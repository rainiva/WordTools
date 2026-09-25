using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    internal static class BatchInsertExecutorHelpers
    {
        internal static void WriteDescriptionNumbering(
            Table tbl,
            int descriptionRow,
            Document document,
            bool useNativeNumbering,
            WdParagraphAlignment numberAlignment,
            ref int currentNumber,
            int numberPosition,
            NumberingUndoSession numberingUndoSession,
            NumberingOperationResult numberingResult,
            int imagesPerRow = 2)
        {
            if (imagesPerRow < 1) imagesPerRow = 1;

            string numberingStartError = null;
            var numberingReady = numberingUndoSession != null
                && numberingUndoSession.BeforeNumberingWrite(out numberingStartError);
            // 编号列数由请求边界确定的每行图片数决定，不再固定两列。
            for (int col = 1; col <= imagesPerRow; col++)
            {
                if (!numberingReady)
                {
                    numberingResult.RecordFailure(string.Format(
                        "第 {0} 行第 {1} 列：无法开始编号撤销记录：{2}",
                        descriptionRow, col, numberingStartError ?? "未知错误"));
                }
                else
                {
                    string numberingError;
                    if (ApplyCellNumbering(
                        tbl, descriptionRow, col, document, useNativeNumbering, numberAlignment,
                        currentNumber, numberPosition, out numberingError))
                    {
                        numberingResult.RecordSuccess();
                    }
                    else
                    {
                        numberingResult.RecordFailure(string.Format(
                            "第 {0} 行第 {1} 列：{2}",
                            descriptionRow, col, numberingError ?? "插入编号失败"));
                    }
                }

                currentNumber++;
            }
        }

        internal static bool ApplyCellNumbering(Table tbl, int row, int col, Document doc,
            bool useNativeNumbering, WdParagraphAlignment alignment, int number, int numberPosition,
            out string error)
        {
            error = null;
            if (useNativeNumbering)
            {
                // 上游必经 NumberingOptionsPolicy，native 时 position 必为「在前」；
                // 原生编号无位置概念，这里断言合法输入而非静默忽略越界的 after 选项。
                Debug.Assert(
                    numberPosition == NumberingOptionsPolicy.PositionBefore,
                    "执行器收到 native 且编号在描述后的非法选项：options 未经 NumberingOptionsPolicy 归一。");
                if (doc != null)
                {
                    return NumberingWriteService.TryInsertNativeNumber(
                        tbl, row, col, doc, alignment, number, out error);
                }

                error = "文档为空，无法插入原生编号";
                return false;
            }

            return NumberingWriteService.TryInsertNumberText(
                tbl, row, col, alignment, number, true, numberPosition, out error);
        }

        internal static void AddMergedRow(List<int> mergedCellRows, int rowIndex)
        {
            if (mergedCellRows == null || rowIndex < 1)
            {
                return;
            }

            if (!mergedCellRows.Contains(rowIndex))
            {
                mergedCellRows.Add(rowIndex);
            }
        }

        internal static void AddOverwriteWarning(
            List<string> overwriteWarnings, int rowIndex, int colIndex, ImageCellAvailability availability)
        {
            if (overwriteWarnings == null || rowIndex < 1 || colIndex < 1)
            {
                return;
            }

            string contentType = availability == ImageCellAvailability.OverwriteImage
                ? "已有图片"
                : "已有文本";
            string warning = string.Format("第{0}行第{1}列{2}，已覆盖插入新图片", rowIndex, colIndex, contentType);

            if (!overwriteWarnings.Contains(warning))
            {
                overwriteWarnings.Add(warning);
            }
        }

        internal static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }
    }
}
