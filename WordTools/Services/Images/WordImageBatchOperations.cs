using System;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;
using Application = Microsoft.Office.Interop.Word.Application;

namespace WordTools.Services.Images
{
    internal interface IImageRowBatchHost
    {
        void SelectLastRow(Table table);
        void InsertRowsBelow(int count);
        void PumpMessages();
    }

    internal static class WordImageBatchOperations
    {
        internal static void BatchResizeImages(Table tbl, int startRow, int endRow, float minHeightPoints = -1,
            Action<InlineShape, int> setAspectRatio = null)
        {
            if (tbl == null) return;
            setAspectRatio = setAspectRatio ?? ((shape, value) => ((dynamic)shape).LockAspectRatio = value);
            try
            {
                for (int row = startRow; row <= endRow; row++)
                {
                    for (int col = 1; col <= tbl.Columns.Count; col++)
                    {
                        try
                        {
                            var cell = tbl.Cell(row, col);
                            if (cell.Range.InlineShapes.Count > 0)
                            {
                                foreach (InlineShape shape in cell.Range.InlineShapes)
                                {
                                    setAspectRatio(shape, -1);
                                    float availableWidth = ImageDimensionPolicy.GetAvailableDimension(cell.Width);
                                    var widthLimit = ImageDimensionPolicy.GetWidthLimitAdjustment(shape.Width, availableWidth);
                                    if (widthLimit.ShouldApply)
                                    {
                                        shape.Width = widthLimit.TargetDimension;
                                        shape.Height = ImageDimensionPolicy.ScaleDimension(shape.Height, widthLimit.Scale);
                                    }
                                    var minimum = ImageDimensionPolicy.GetMinimumHeightAdjustment(minHeightPoints > 0 ? shape.Height : 0, minHeightPoints);
                                    if (minimum.ShouldApply)
                                    {
                                        setAspectRatio(shape, 0);
                                        shape.Height = minimum.TargetDimension;
                                        shape.Width = ImageDimensionPolicy.ScaleDimension(shape.Width, minimum.Scale);
                                        setAspectRatio(shape, -1);
                                    }
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"[ImageService] AdjustImageSizes single cell error: {ex.Message}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[ImageService] AdjustImageSizes batch error: {ex.Message}");
            }
        }

        internal static void BatchAddRows(Table tbl, int rowCount, Application app = null)
            => BatchAddRowsWithHost(tbl, rowCount, app == null ? null : new WordImageRowBatchHost(app));

        // The host seam keeps selection and message pumping testable without starting Office.
        // Compatibility keeps the old best-effort fallback, including partial-append failures.
        internal static void BatchAddRowsWithHost(Table tbl, int rowCount, IImageRowBatchHost host)
        {
            if (tbl == null || rowCount <= 0) return;
            if (host == null)
            {
                try
                {
                    for (int i = 1; i <= rowCount; i++) tbl.Rows.Add();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[ImageService] BatchAddRows fallback error: {ex.Message}");
                }
                return;
            }
            try
            {
                const int batchSize = 200;
                int remaining = rowCount;
                int added = 0;
                while (remaining > 0)
                {
                    int batch = Math.Min(remaining, batchSize);
                    try
                    {
                        host.SelectLastRow(tbl);
                        host.InsertRowsBelow(batch);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"[ImageService] InsertRowsBelow batch failed, falling back to row-by-row: {ex.Message}");
                        for (int i = 0; i < batch; i++)
                        {
                            try { tbl.Rows.Add(); }
                            catch (Exception rowEx) { Debug.WriteLine("逐行添加表格行失败: " + rowEx.Message); break; }
                        }
                    }
                    added += batch;
                    remaining -= batch;
                    host.PumpMessages();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[ImageService] BatchAddRows error: {ex.Message}");
            }
        }

        internal static void PreAllocateRows(Table tbl, int estimatedImageCount,
            int imagesPerRow = 2, bool needDescription = false, Application app = null)
        {
            if (tbl == null) return;
            try
            {
                if (imagesPerRow <= 0) imagesPerRow = 2;
                int neededRows = (estimatedImageCount + imagesPerRow - 1) / imagesPerRow;
                if (needDescription) neededRows *= 2;
                const int maxPreallocateRows = 1000;
                if (neededRows > maxPreallocateRows) neededRows = maxPreallocateRows;
                BatchAddRows(tbl, neededRows, app);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[ImageService] PreAllocateRows error: {ex.Message}");
            }
        }

        private sealed class WordImageRowBatchHost : IImageRowBatchHost
        {
            private readonly Application _application;
            internal WordImageRowBatchHost(Application application) { _application = application; }
            public void SelectLastRow(Table table) => table.Rows[table.Rows.Count].Select();
            public void InsertRowsBelow(int count) => _application.Selection.InsertRowsBelow(count);
            public void PumpMessages() => System.Windows.Forms.Application.DoEvents();
        }
    }
}
