using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Word;
// 显式消歧（与本仓库 BatchInsertRiskConfirmationDialog 里 System.Threading.Timer 的处理同理）：
// 在有隐式 using 的宿主工程（如 WordTools.Tests）里，Range 会与 System.Range 撞名。
using Range = Microsoft.Office.Interop.Word.Range;

namespace WordTools.Services.Images
{
    /// <summary>
    /// Word 单图片写入、验证、覆盖清理与重试。
    /// </summary>
    internal sealed partial class WordImageCellWriter : IWordImageCellWriter
    {
        internal static readonly WordImageCellWriter Instance = new WordImageCellWriter();
        private readonly IImagePictureInsertionHost _pictureHost;

        internal WordImageCellWriter(IImagePictureInsertionHost pictureHost = null)
        {
            _pictureHost = pictureHost ?? new WordImagePictureInsertionHost();
        }

        // 无法自动增高的行使用此保护下限（磅）。
        private const float MIN_ACCEPTABLE_ROW_HEIGHT = 10f;

        // COM 调用重试次数
        private const int COM_RETRY_COUNT = 3;

        // COM 调用重试间隔（毫秒）
        private const int COM_RETRY_DELAY_MS = 200;

        #region 单元格验证

        /// <summary>
        /// 验证单元格是否适合插入图片。
        /// 检查：文件有效性、合并单元格、行高异常、列宽异常
        /// </summary>
        public bool ValidateCellForImage(Cell targetCell, string imagePath, out string errorMessage)
        {
            return ValidateCellForImage(targetCell, imagePath, out errorMessage, null, out _, out _);
        }

        private bool ValidateCellForImage(Cell targetCell, string imagePath, out string errorMessage,
            ImageInsertionBatchContext context, out float validatedWidth, out float validatedHeight)
        {
            errorMessage = null;
            validatedWidth = float.NaN;
            validatedHeight = float.NaN;
            var validationWatch = context != null
                ? System.Diagnostics.Stopwatch.StartNew()
                : null;

            if (targetCell == null)
            {
                errorMessage = "目标单元格为空";
                return false;
            }

            try
            {
                // 1. 检查文件有效性
                if (!FileService.ValidateImageFile(imagePath, out errorMessage))
                {
                    return false;
                }

                // 2. 检查合并单元格（合并单元格的 Cell 对象行为异常）
                try
                {
                    // 尝试访问 RowIndex 和 ColumnIndex，合并单元格可能抛出异常或返回异常值
                    int rowIdx = targetCell.RowIndex;
                    int colIdx = targetCell.ColumnIndex;
                    if (rowIdx < 1 || colIdx < 1)
                    {
                        errorMessage = "单元格索引异常（可能是合并单元格）";
                        return false;
                    }
                }
                catch (COMException)
                {
                    errorMessage = "无法访问单元格（可能是合并单元格）";
                    return false;
                }

                // 3. Cell.Height 在最小值模式下返回下限，不能把它当作图片可用高度。
                try
                {
                    float rowHeight = targetCell.Height;
                    validatedHeight = rowHeight;
                    if (rowHeight > 0 && rowHeight < MIN_ACCEPTABLE_ROW_HEIGHT)
                    {
                        bool canGrow = false;
                        try
                        {
                            var rule = targetCell.HeightRule;
                            canGrow = rule == WdRowHeightRule.wdRowHeightAuto || rule == WdRowHeightRule.wdRowHeightAtLeast;
                        }
                        catch (Exception ex)
                        {
                            // 无法确认可增高时保留原有拦截，避免放行被固定高度裁切的图片。
                            System.Diagnostics.Debug.WriteLine("行高规则读取失败，保留行高检查: " + ex.Message);
                        }
                        if (!canGrow)
                        {
                            errorMessage = string.Format("表格行高异常（{0:F1}磅），请调整行高后再插入", rowHeight);
                            return false;
                        }
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("行高读取失败，继续其他检查: " + ex.Message);
                }

                // 4. 检查单元格宽度是否异常
                try
                {
                    float cellWidth = targetCell.Width;
                    validatedWidth = cellWidth;
                    if (cellWidth > 0 && cellWidth < 5)
                    {
                        errorMessage = string.Format("单元格宽度异常（{0:F1}磅），请调整列宽后再插入", cellWidth);
                        return false;
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("宽度读取失败，继续其他检查: " + ex.Message);
                }

                return true;
            }
            catch (COMException ex)
            {
                errorMessage = "COM 错误: " + ex.Message;
                return false;
            }
            catch (Exception ex)
            {
                errorMessage = "单元格验证失败: " + ex.Message;
                return false;
            }
            finally
            {
                if (validationWatch != null)
                {
                    validationWatch.Stop();
                    context.Diagnostics.RecordTicks("detail.cell_validation", validationWatch.ElapsedTicks);
                }
            }
        }

        #endregion

        #region COM 重试

        /// <summary>
        /// 带重试机制的 AddPicture 调用
        /// 处理 Word COM 繁忙时的 RPC_E_SERVERCALL_RETRYLATER 错误
        /// </summary>
        internal InlineShape TryAddPictureWithRetry(Range targetRange, string imagePath, out string errorMessage,
            Action beforeMutation = null, InsertionPerformanceDiagnostics diagnostics = null)
        {
            errorMessage = null;
            InlineShape shape = null;

            for (int attempt = 1; attempt <= COM_RETRY_COUNT; attempt++)
            {
                try
                {
                    if (beforeMutation != null) _ = targetRange.InlineShapes;
                    beforeMutation?.Invoke();
                    using (diagnostics?.Measure("detail.add_picture_api"))
                        shape = _pictureHost.AddPicture(targetRange, imagePath);

                    // 验证插入后的尺寸是否有效
                    if (shape.Width <= 0 || shape.Height <= 0)
                    {
                        errorMessage = "图片尺寸异常（Width=" + shape.Width + ", Height=" + shape.Height + "）";
                        try { beforeMutation?.Invoke(); shape.Delete(); } catch (Exception deleteEx) { System.Diagnostics.Debug.WriteLine("删除异常尺寸图片失败: " + deleteEx.Message); }
                        return null;
                    }

                    return shape;
                }
                catch (COMException ex) when (ex.HResult == unchecked((int)0x80010001) ||  // RPC_E_CALL_REJECTED
                                               ex.HResult == unchecked((int)0x8001010A) ||  // RPC_E_SERVERCALL_RETRYLATER
                                               ex.Message.IndexOf("rejected", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                               ex.Message.IndexOf("retry", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                               ex.Message.IndexOf("忙", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                               ex.Message.IndexOf("busy", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    errorMessage = "Word 正忙，无法插入图片";
                    if (attempt < COM_RETRY_COUNT)
                    {
                        using (diagnostics?.Measure("detail.retry_wait"))
                            _pictureHost.Delay(COM_RETRY_DELAY_MS * attempt);
                        using (diagnostics?.Measure("detail.message_pump")) _pictureHost.PumpMessages();
                    }
                }
                catch (COMException ex)
                {
                    errorMessage = "COM 错误: " + ex.Message;
                    break;
                }
                catch (FileNotFoundException)
                {
                    errorMessage = "图片文件未找到";
                    break;
                }
                catch (IOException ex)
                {
                    errorMessage = "文件访问错误: " + ex.Message;
                    break;
                }
                catch (Exception ex)
                {
                    errorMessage = "插入异常: " + ex.Message;
                    break;
                }
            }

            return null;
        }

        private void ClearCellContentForOverwrite(Cell targetCell, ImageInsertionBatchContext context)
        {
            var clearWatch = System.Diagnostics.Stopwatch.StartNew();

            try
            {
                if (targetCell == null)
                {
                    return;
                }

                Range cellRange = targetCell.Range;
                for (int i = cellRange.InlineShapes.Count; i >= 1; i--)
                {
                    try
                    {
                        var picture = cellRange.InlineShapes[i];
                        context?.BeforeMutation?.Invoke();
                        picture.Delete();
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("删除单元格内嵌图片失败: " + ex.Message);
                    }
                }

                bool shouldScanFloatingShapes = true;
                if (context != null)
                {
                    try
                    {
                        FloatingShapeIndex index = context.GetOrCreateFloatingShapeIndex(
                            () => FloatingShapeIndex.Create(CollectFloatingShapeAnchors(_pictureHost.GetFloatingShapes(cellRange))));
                        shouldScanFloatingShapes = index.HasShapeInRange(cellRange.Start, cellRange.End);
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("浮动图片索引构建失败，回退到全量扫描: " + ex.Message);
                        shouldScanFloatingShapes = true;
                    }
                }

                if (shouldScanFloatingShapes)
                {
                    try
                    {
                        var shapes = _pictureHost.GetFloatingShapes(cellRange);
                        for (int i = shapes.Count; i >= 1; i--)
                        {
                            try
                            {
                                var shape = shapes[i];
                                if (shape != null && shape.Anchor != null &&
                                    ImageDimensionPolicy.IsShapeAnchorWithinCell(shape.Anchor.Start, shape.Anchor.End, cellRange.Start, cellRange.End))
                                {
                                    context?.BeforeMutation?.Invoke();
                                    shape.Delete();
                                }
                            }
                            catch (Exception ex)
                            {
                                System.Diagnostics.Debug.WriteLine("删除单元格浮动图片失败: " + ex.Message);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("扫描单元格浮动图片失败: " + ex.Message);
                    }
                }

                var textRange = targetCell.Range;
                // An empty existing cell is a read-only no-op, not an undoable write.
                if (context?.BeforeMutation == null || (textRange.Text ?? string.Empty).Trim('\r', '\n', '\a').Length != 0)
                {
                    context?.BeforeMutation?.Invoke();
                    textRange.Text = "";
                }
            }
            finally
            {
                clearWatch.Stop();
                context?.Diagnostics.RecordTicks("detail.overwrite_clear", clearWatch.ElapsedTicks);
                context?.InvalidateFloatingShapeIndex();
            }
        }

        private static List<FloatingShapeAnchor> CollectFloatingShapeAnchors(Shapes shapes)
        {
            var anchors = new List<FloatingShapeAnchor>();
            if (shapes == null)
            {
                return anchors;
            }

            for (int i = 1; i <= shapes.Count; i++)
            {
                Shape shape = null;
                try
                {
                    shape = shapes[i];
                    if (shape != null && shape.Anchor != null)
                    {
                        anchors.Add(new FloatingShapeAnchor(shape.Anchor.Start, shape.Anchor.End));
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[ImageService] CollectFloatingShapeAnchors iteration error: {ex.Message}");
                }
            }

            return anchors;
        }

        #endregion

        #region 图片插入

        /// <summary>
        /// 插入图片到单元格：覆盖原内容，按单元格尺寸等比缩放。
        /// </summary>
        /// <param name="minHeightPoints">最小高度（磅），-1 表示不限制</param>
        public bool InsertImageFast(Cell targetCell, string imagePath, out string errorMessage, float minHeightPoints, ImageInsertionBatchContext context)
        {
            errorMessage = null;

            // 增强验证
            if (!ValidateCellForImage(targetCell, imagePath, out errorMessage, context, out var validatedWidth, out var validatedHeight))
            {
                return false;
            }

            try
            {
                float cellWidth, cellHeight;
                using (context?.Diagnostics.Measure("detail.cell_dimensions"))
                {
                    // These reads belong to this insertion only: no message pumping or mutation has occurred
                    // since validation. Failed best-effort reads retain the historical strict retry here.
                    cellWidth = ImageDimensionPolicy.GetAvailableDimension(float.IsNaN(validatedWidth) ? targetCell.Width : validatedWidth);
                    cellHeight = ImageDimensionPolicy.GetAvailableDimension(float.IsNaN(validatedHeight) ? targetCell.Height : validatedHeight);
                }

                // 清空单元格现有内容，覆盖旧文本/旧图片
                ClearCellContentForOverwrite(targetCell, context);

                // 插入图片（带重试）
                var addPictureWatch = System.Diagnostics.Stopwatch.StartNew();
                var p = TryAddPictureWithRetry(targetCell.Range, imagePath, out errorMessage, context?.BeforeMutation, context?.Diagnostics);
                addPictureWatch.Stop();
                if (context != null)
                {
                    context.Diagnostics.RecordTicks("detail.add_picture", addPictureWatch.ElapsedTicks);
                }
                if (p == null)
                {
                    return false;
                }

                var sizingWatch = context != null
                    ? System.Diagnostics.Stopwatch.StartNew()
                    : null;
                try
                {
                    WordImageSizing.Apply(p, cellWidth, cellHeight, minHeightPoints,
                        _pictureHost.SetAspectRatio, context?.BeforeMutation);
                }
                finally
                {
                    if (sizingWatch != null)
                    {
                        sizingWatch.Stop();
                        context.Diagnostics.RecordTicks("detail.picture_sizing", sizingWatch.ElapsedTicks);
                    }
                }

                // 释放 COM 对象引用
                _pictureHost.ReleasePicture(p);
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = "插图失败: " + ex.Message;
                return false;
            }
        }

        #endregion

    }
}
