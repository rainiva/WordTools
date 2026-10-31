using System;
using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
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

        /// <summary>
        /// 编号对齐选项值到段落对齐枚举的唯一映射。普通与接续模式共用，
        /// 未知取值一律按居中处理（历史口径）。
        /// </summary>
        internal static WdParagraphAlignment ResolveNumberAlignment(int numberAlignment)
        {
            switch (numberAlignment)
            {
                case 1: return WdParagraphAlignment.wdAlignParagraphLeft;
                case 3: return WdParagraphAlignment.wdAlignParagraphRight;
                default: return WdParagraphAlignment.wdAlignParagraphCenter;
            }
        }

        /// <summary>
        /// 批量插图执行上下文的唯一组装点。
        ///
        /// 普通与接续模式历史上用同一套环境字段建立上下文，因此新增字段必须在这里一次落地；
        /// 模式只允许把自己独有的差异位传进来（来源标签、编号撤销会话与结果、起始编号），
        /// 否则「两模式各存一份组装」会让漏改一半变成静默行为差异。
        /// </summary>
        internal static BatchInsertContext NewBatchInsertContext(
            BatchInsertRequest request,
            BatchInsertTarget target,
            Table table,
            BatchInsertPreparedRun prepared,
            BatchInsertRunTelemetry telemetry,
            BatchInsertRecoverySession recoverySession,
            IWordApplicationContext appContext,
            IProgressReporter progressReporter,
            EscapeKeyMonitor escapeMonitor,
            string sourceLabel,
            NumberingUndoSession numberingUndoSession,
            NumberingOperationResult numberingResult,
            int currentNumber, string initialNumberSource = null)
        {
            var context = new BatchInsertContext(
                request,
                table,
                target.Document,
                sourceLabel,
                request.SourcePath,
                prepared.ValidFileCount,
                telemetry.StartTime,
                new ImageInsertionBatchContext(telemetry.Diagnostics),
                numberingUndoSession,
                numberingResult,
                telemetry.Diagnostics,
                appContext,
                progressReporter,
                escapeMonitor, currentNumber, initialNumberSource)
            {
                Target = target,
                RecoverySession = recoverySession,
                // 两条链的新行都只允许以写前捕获的可信普通行列形为恢复模板。
                ColumnShape = prepared.ColumnShape,
                RowIndex = target.RowIndex,
                NumberAlignment = ResolveNumberAlignment(request.Options.NumberAlignment),
                FailCount = prepared.InvalidFiles.Count,
            };
            context.FailedFiles.AddRange(prepared.InvalidFiles);
            return context;
        }

        internal static void SafeIgnore(Exception ex, string context)
        {
            WordToolsLog.Warn($"{context}: {ex.Message}");
        }
    }
}
