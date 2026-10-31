using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Tables
{
    /// <summary>
    /// 行格式模板的读取与应用。
    ///
    /// 只处理 <see cref="TableRowFormatSnapshot"/> 中显式列出的属性；
    /// 无法安全读取时返回未捕获快照，调用方必须拒绝自动插行（规格 B-04）。
    /// </summary>
    internal static class TableRowFormatService
    {
        internal static TableRowFormatSnapshot Capture(Row row)
        {
            if (row == null)
            {
                return TableRowFormatSnapshot.NotCaptured();
            }

            try
            {
                float topPadding = 0f;
                float bottomPadding = 0f;
                float leftPadding = 0f;
                float rightPadding = 0f;

                try
                {
                    if (row.Cells.Count > 0)
                    {
                        Cell first = row.Cells[1];
                        topPadding = first.TopPadding;
                        bottomPadding = first.BottomPadding;
                        leftPadding = first.LeftPadding;
                        rightPadding = first.RightPadding;
                    }
                }
                catch (Exception ex)
                {
                    // 单元格边距读不到时不阻塞行高与对齐的复制，但记录下来便于排查。
                    WordToolsLog.Warn("[TableRowFormatService] 读取单元格边距失败: " + ex.Message);
                }

                int shadingColor = 0;
                try
                {
                    shadingColor = (int)row.Shading.BackgroundPatternColor;
                }
                catch (Exception ex)
                {
                    WordToolsLog.Warn("[TableRowFormatService] 读取底纹失败: " + ex.Message);
                }

                return TableRowFormatSnapshot.Create(
                    row.Height,
                    row.HeightRule,
                    topPadding,
                    bottomPadding,
                    leftPadding,
                    rightPadding,
                    row.Range.ParagraphFormat.Alignment,
                    shadingColor);
            }
            catch (Exception ex)
            {
                WordToolsLog.Warn("[TableRowFormatService] 捕获行格式失败: " + ex.Message);
                return TableRowFormatSnapshot.NotCaptured();
            }
        }

        /// <summary>
        /// 把模板格式应用到目标行。返回 false 表示无法安全应用，调用方必须回滚。
        /// </summary>
        internal static bool TryApply(TableRowFormatSnapshot template, Row target, out string error)
        {
            error = null;
            if (template == null || !template.Captured)
            {
                error = "缺少可用的行格式模板";
                return false;
            }

            if (target == null)
            {
                error = "目标行为空";
                return false;
            }

            try
            {
                target.HeightRule = template.HeightRule;
                if (template.HeightRule != WdRowHeightRule.wdRowHeightAuto)
                {
                    target.Height = template.RowHeight;
                }

                try
                {
                    for (int i = 1; i <= target.Cells.Count; i++)
                    {
                        Cell cell = target.Cells[i];
                        cell.TopPadding = template.TopPadding;
                        cell.BottomPadding = template.BottomPadding;
                        cell.LeftPadding = template.LeftPadding;
                        cell.RightPadding = template.RightPadding;
                    }
                }
                catch (Exception ex)
                {
                    WordToolsLog.Warn("[TableRowFormatService] 应用单元格边距失败: " + ex.Message);
                }

                try
                {
                    target.Shading.BackgroundPatternColor = (WdColor)template.ShadingColor;
                }
                catch (Exception ex)
                {
                    WordToolsLog.Warn("[TableRowFormatService] 应用底纹失败: " + ex.Message);
                }

                target.Range.ParagraphFormat.Alignment = template.ParagraphAlignment;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
