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

        // 最小可接受行高（磅），低于此值视为异常单行
        private const float MIN_ACCEPTABLE_ROW_HEIGHT = 10f;

        // COM 调用重试次数
        private const int COM_RETRY_COUNT = 3;

        // COM 调用重试间隔（毫秒）
        private const int COM_RETRY_DELAY_MS = 200;

        #region 单元格验证

        /// <summary>
        /// 验证单元格是否适合插入图片（增强版）
        /// 检查：合并单元格、行高异常、浮动图片、文件有效性
        /// </summary>
        public bool ValidateCellForImage(Cell targetCell, string imagePath, out string errorMessage)
        {
            return ValidateCellForImage(targetCell, imagePath, out errorMessage, null);
        }

        public bool ValidateCellForImage(Cell targetCell, string imagePath, out string errorMessage, ImageInsertionBatchContext context)
        {
            errorMessage = null;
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

                // 3. 检查行高是否异常（单行压缩）
                try
                {
                    float rowHeight = targetCell.Height;
                    if (rowHeight > 0 && rowHeight < MIN_ACCEPTABLE_ROW_HEIGHT)
                    {
                        errorMessage = string.Format("表格行高异常（{0:F1}磅），请调整行高后再插入", rowHeight);
                        return false;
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
                    context.Diagnostics.RecordCellValidation(validationWatch.ElapsedMilliseconds);
                }
            }
        }

        #endregion

        #region COM 重试

        /// <summary>
        /// 带重试机制的 AddPicture 调用
        /// 处理 Word COM 繁忙时的 RPC_E_SERVERCALL_RETRYLATER 错误
        /// </summary>
        internal InlineShape TryAddPictureWithRetry(Range targetRange, string imagePath, out string errorMessage, Action beforeMutation = null)
        {
            errorMessage = null;
            InlineShape shape = null;

            for (int attempt = 1; attempt <= COM_RETRY_COUNT; attempt++)
            {
                try
                {
                    if (beforeMutation != null) _ = targetRange.InlineShapes;
                    beforeMutation?.Invoke();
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
                        _pictureHost.Delay(COM_RETRY_DELAY_MS * attempt);
                        _pictureHost.PumpMessages();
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

        private void ClearCellContentForOverwrite(Cell targetCell)
        {
            if (targetCell == null)
            {
                return;
            }

            try
            {
                Range cellRange = targetCell.Range;
                for (int i = cellRange.InlineShapes.Count; i >= 1; i--)
                {
                    try
                    {
                        cellRange.InlineShapes[i].Delete();
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("删除单元格内嵌图片失败: " + ex.Message);
                    }
                }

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
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("清空单元格内容失败: " + ex.Message);
            }

            targetCell.Range.Text = "";
        }

        private void ClearCellContentForOverwrite(Cell targetCell, ImageInsertionBatchContext context)
        {
            if (context == null)
            {
                ClearCellContentForOverwrite(targetCell);
                return;
            }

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
                        context.BeforeMutation?.Invoke();
                        picture.Delete();
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine("删除单元格内嵌图片失败: " + ex.Message);
                    }
                }

                bool shouldScanFloatingShapes = true;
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
                                    context.BeforeMutation?.Invoke();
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
                if (context.BeforeMutation == null || (textRange.Text ?? string.Empty).Trim('\r', '\n', '\a').Length != 0)
                {
                    context.BeforeMutation?.Invoke();
                    textRange.Text = "";
                }
            }
            finally
            {
                clearWatch.Stop();
                context.Diagnostics.RecordOverwriteClear(clearWatch.ElapsedMilliseconds);
                context.InvalidateFloatingShapeIndex();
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
        /// 插入图片到单元格并调整尺寸
        /// </summary>
        /// <param name="targetCell">目标单元格</param>
        /// <param name="imagePath">图片文件路径</param>
        /// <param name="errorMessage">错误信息输出</param>
        /// <param name="minHeightPoints">最小高度（磅），-1 表示不限制</param>
        /// <returns>插入的图片对象</returns>
        public InlineShape InsertImageToCell(Cell targetCell, string imagePath, out string errorMessage, float minHeightPoints = -1)
        {
            errorMessage = null;

            // 增强验证
            if (!ValidateCellForImage(targetCell, imagePath, out errorMessage))
            {
                return null;
            }

            try
            {
                // 获取单元格的宽度和高度
                float cellWidth = targetCell.Width;
                float cellHeight = targetCell.Height;

                // 计算目标尺寸（考虑边距）
                float targetWidth = ImageDimensionPolicy.GetAvailableDimension(cellWidth);
                float targetHeight = ImageDimensionPolicy.GetAvailableDimension(cellHeight);

                // 插入图片（带重试）
                var p = TryAddPictureWithRetry(targetCell.Range, imagePath, out errorMessage);
                if (p == null)
                {
                    return null;
                }

                // msoTrue = -1
                _pictureHost.SetAspectRatio(p, -1);

                // 计算缩放比例，保持宽高比
                float scaleRatio = ImageDimensionPolicy.GetInitialScale(p.Width, p.Height, targetWidth, targetHeight, false);

                // 保留历史写入顺序：锁定时 Width 写入可能联动 Height，下一次读取必须取联动后的值。
                if (scaleRatio < 1)
                {
                    p.Width = ImageDimensionPolicy.ScaleDimension(p.Width, scaleRatio);
                    p.Height = ImageDimensionPolicy.ScaleDimension(p.Height, scaleRatio);
                }

                // 如果设置了最小高度且当前高度小于最小高度，安全调整
                var minimum = ImageDimensionPolicy.GetMinimumHeightAdjustment(minHeightPoints > 0 ? p.Height : 0, minHeightPoints);
                if (minimum.ShouldApply)
                {
                    _pictureHost.SetAspectRatio(p, 0);
                    p.Height = minimum.TargetDimension;
                    p.Width = ImageDimensionPolicy.ScaleDimension(p.Width, minimum.Scale);
                    _pictureHost.SetAspectRatio(p, -1);
                }

                var widthLimit = ImageDimensionPolicy.GetWidthLimitAdjustment(p.Width, targetWidth);
                if (widthLimit.ShouldApply)
                {
                    _pictureHost.SetAspectRatio(p, 0);
                    p.Width = widthLimit.TargetDimension;
                    p.Height = ImageDimensionPolicy.ScaleDimension(p.Height, widthLimit.Scale);
                    _pictureHost.SetAspectRatio(p, -1);
                }

                return p;
            }
            catch (Exception ex)
            {
                errorMessage = "插图失败: " + ex.Message;
                System.Diagnostics.Debug.WriteLine($"InsertImageToCell error: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 快速插入图片（最小化内存使用，优化性能）
        /// </summary>
        /// <param name="targetCell">目标单元格</param>
        /// <param name="imagePath">图片文件路径</param>
        /// <param name="errorMessage">错误信息输出</param>
        /// <param name="minHeightPoints">最小高度（磅），-1 表示不限制</param>
        /// <returns>是否插入成功</returns>
        public bool InsertImageFast(Cell targetCell, string imagePath, out string errorMessage, float minHeightPoints = -1)
        {
            return InsertImageFast(targetCell, imagePath, out errorMessage, minHeightPoints, null);
        }

        public bool InsertImageFast(Cell targetCell, string imagePath, out string errorMessage, float minHeightPoints, ImageInsertionBatchContext context)
        {
            errorMessage = null;

            // 增强验证
            if (!ValidateCellForImage(targetCell, imagePath, out errorMessage, context))
            {
                return false;
            }

            try
            {
                // 缓存单元格尺寸，避免重复 COM 调用
                float cellWidth = ImageDimensionPolicy.GetAvailableDimension(targetCell.Width);
                float cellHeight = ImageDimensionPolicy.GetAvailableDimension(targetCell.Height);

                // 清空单元格现有内容，覆盖旧文本/旧图片
                ClearCellContentForOverwrite(targetCell, context);

                // 插入图片（带重试）
                var addPictureWatch = System.Diagnostics.Stopwatch.StartNew();
                var p = TryAddPictureWithRetry(targetCell.Range, imagePath, out errorMessage, context?.BeforeMutation);
                addPictureWatch.Stop();
                if (context != null)
                {
                    context.Diagnostics.RecordAddPicture(addPictureWatch.ElapsedMilliseconds);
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
                    // 设置锁定宽高比（msoTrue = -1）
                    context?.BeforeMutation?.Invoke();
                    _pictureHost.SetAspectRatio(p, -1);

                    // 一次性计算并应用缩放（减少 COM 交互次数）
                    float scaleRatio = ImageDimensionPolicy.GetInitialScale(p.Width, p.Height, cellWidth, cellHeight, true);

                    // 保留历史写入顺序：锁定时 Width 写入可能联动 Height，下一次读取必须取联动后的值。
                    if (scaleRatio < 1.0f)
                    {
                        float width = ImageDimensionPolicy.ScaleDimension(p.Width, scaleRatio);
                        context?.BeforeMutation?.Invoke();
                        p.Width = width;
                        float height = ImageDimensionPolicy.ScaleDimension(p.Height, scaleRatio);
                        context?.BeforeMutation?.Invoke();
                        p.Height = height;
                    }

                    // 最小高度限制（安全处理：临时解除锁定，按比例调整宽高）
                    var minimum = ImageDimensionPolicy.GetMinimumHeightAdjustment(minHeightPoints > 0 ? p.Height : 0, minHeightPoints);
                    if (minimum.ShouldApply)
                    {
                        context?.BeforeMutation?.Invoke();
                        _pictureHost.SetAspectRatio(p, 0);
                        context?.BeforeMutation?.Invoke();
                        p.Height = minimum.TargetDimension;
                        float width = ImageDimensionPolicy.ScaleDimension(p.Width, minimum.Scale);
                        context?.BeforeMutation?.Invoke();
                        p.Width = width;
                        context?.BeforeMutation?.Invoke();
                        _pictureHost.SetAspectRatio(p, -1);
                    }

                    // 最小高度放大后若宽于单元格，回缩至列宽内，避免窄列裁切
                    var widthLimit = ImageDimensionPolicy.GetWidthLimitAdjustment(p.Width, cellWidth);
                    if (widthLimit.ShouldApply)
                    {
                        context?.BeforeMutation?.Invoke();
                        _pictureHost.SetAspectRatio(p, 0);
                        context?.BeforeMutation?.Invoke();
                        p.Width = widthLimit.TargetDimension;
                        float height = ImageDimensionPolicy.ScaleDimension(p.Height, widthLimit.Scale);
                        context?.BeforeMutation?.Invoke();
                        p.Height = height;
                        context?.BeforeMutation?.Invoke();
                        _pictureHost.SetAspectRatio(p, -1);
                    }
                }
                finally
                {
                    if (sizingWatch != null)
                    {
                        sizingWatch.Stop();
                        context.Diagnostics.RecordPictureSizing(sizingWatch.ElapsedMilliseconds);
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
