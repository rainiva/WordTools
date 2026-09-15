using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;

namespace WordTools.Services
{
    /// <summary>
    /// 表格编号服务
    /// 处理表格自动编号相关操作
    /// </summary>
    internal static class NumberingRefreshPipeline
    {
        /// <summary>
        /// 把 COM 表格读成纯快照，交给 <see cref="NumberingRefreshPlanner"/>。
        /// 读不到的格子（合并单元格等）不放入快照，因此不会参与编号——绝不猜测。
        /// </summary>
        private static NumberingRefreshPlan TryCreateRefreshPlan(Table tbl, int totalRows, int colCount)
        {
            try
            {
                var rows = new List<NumberingRefreshRowSnapshot>(totalRows);
                for (int row = 1; row <= totalRows; row++)
                {
                    var cells = new List<NumberingRefreshCellSnapshot>(colCount);
                    for (int col = 1; col <= colCount; col++)
                    {
                        try
                        {
                            Cell cell = tbl.Cell(row, col);
                            bool hasImage = cell.Range.InlineShapes.Count > 0;
                            int? number = NumberingScanService.ExtractNumberFromCell(cell);
                            bool native = NumberingFormatClassifier.Classify(
                                NumberingScanService.CollectFormatSignals(cell)) == NumberingFormat.Native;
                            cells.Add(new NumberingRefreshCellSnapshot(col, hasImage, number, native));
                        }
                        catch (Exception ex)
                        {
                            SafeIgnore(ex, "读取编号刷新快照失败");
                        }
                    }

                    rows.Add(new NumberingRefreshRowSnapshot(row, cells));
                }

                return NumberingRefreshPlanner.CreatePlan(rows, colCount);
            }
            catch (Exception ex)
            {
                SafeIgnore(ex, "构建编号刷新计划失败，回退既有路径");
                return null;
            }
        }

        /// <summary>
        /// 按计划执行编号写入。光标之前的参与格只计入序号、不落笔；
        /// 文本编号已正确的格子直接跳过，原生编号则必须逐格写入以免列表值错位。
        /// </summary>
        private static void ExecuteRefreshPlan(
            Table tbl,
            Document doc,
            NumberingRefreshPlan plan,
            int scanStart,
            Application app,
            Action<string> progressCallback,
            NumberingOperationResult result,
            DateTime startTime)
        {
            var useNativeNumbering = plan.HasNativeNumbering;
            var pending = new List<NumberingRefreshTarget>();
            foreach (var target in plan.Targets)
            {
                if (target.RowIndex < scanStart)
                {
                    continue;
                }

                if (!useNativeNumbering && !target.NeedsWrite)
                {
                    continue;
                }

                pending.Add(target);
            }

            if (pending.Count == 0)
            {
                progressCallback?.Invoke(string.Format("编号已是最新，无需更新 (计划路径, 耗时 {0:F2}s)",
                    (DateTime.Now - startTime).TotalSeconds));
                return;
            }

            NativeNumberingWriteSession nativeSession = null;
            if (useNativeNumbering)
            {
                try
                {
                    nativeSession = new NativeNumberingWriteSession(doc, pending[0].Number);
                }
                catch (Exception ex)
                {
                    result.RecordFailure("创建原生编号会话失败: " + ex.Message);
                    return;
                }
            }

            try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            progressCallback?.Invoke("正在更新编号...");
            System.Windows.Forms.Application.DoEvents();
            try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

            foreach (var target in pending)
            {
                try
                {
                    string writeError;
                    if (!NumberingWriteService.UpdateCellNumber(
                        tbl.Cell(target.RowIndex, target.ColumnIndex),
                        target.Number,
                        nativeSession,
                        NumberingScanService.CollectFormatSignals,
                        out writeError))
                    {
                        result.RecordFailure(string.Format("第 {0} 行第 {1} 列：{2}",
                            target.RowIndex, target.ColumnIndex, writeError ?? "编号更新失败"));
                        continue;
                    }

                    result.RecordSuccess();
                }
                catch (Exception ex)
                {
                    result.RecordFailure(string.Format("第 {0} 行第 {1} 列：{2}",
                        target.RowIndex, target.ColumnIndex, ex.Message));
                }
            }

            progressCallback?.Invoke(string.Format("编号刷新完成！(计划路径, 更新{0}个编号, 耗时{1:F2}s)",
                result.Succeeded, (DateTime.Now - startTime).TotalSeconds));
        }

        private static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }

        #region 自动编号

        /// <summary>
        /// 刷新表格编号（从光标处开始检查更新）
        /// 自动检测光标位置，只处理光标行及之后的编号
        /// </summary>
        public static void RefreshTableNumbering(Table tbl, Document doc, int alignment = 2,
            Action<string> progressCallback = null)
        {
            RefreshTableNumberingWithResult(tbl, doc, alignment, progressCallback);
        }

        internal static NumberingOperationResult RefreshTableNumberingWithResult(Table tbl, Document doc, int alignment = 2,
            Action<string> progressCallback = null)
        {
            var result = new NumberingOperationResult();
            if (tbl == null || doc == null) return result;

            Application app = null;
            bool wasScreenUpdating = true;

            try
            {
                try
                {
                    app = tbl.Range.Application;
                    wasScreenUpdating = app.ScreenUpdating;
                    app.ScreenUpdating = false;
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                WdParagraphAlignment wdAlignment;
                switch (alignment)
                {
                    case 1: wdAlignment = WdParagraphAlignment.wdAlignParagraphLeft; break;
                    case 3: wdAlignment = WdParagraphAlignment.wdAlignParagraphRight; break;
                    default: wdAlignment = WdParagraphAlignment.wdAlignParagraphCenter; break;
                }

                int colCount = tbl.Columns.Count;
                int totalRows = tbl.Rows.Count;
                DateTime startTime = DateTime.Now;

                // === Step 1: 定位光标行，确定扫描范围 ===
                int cursorRow = 1;
                try { cursorRow = app.Selection.Range.Cells[1].RowIndex; }
                catch (Exception ex) { SafeIgnore(ex, "定位光标行失败，默认从第 1 行开始"); cursorRow = 1; }

                // 扫描从光标前一行开始（需判断"图片行→描述行"配对）
                int scanStart = Math.Max(1, cursorRow - 1);

                // 临时启用ScreenUpdating让状态栏可见
                try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                progressCallback?.Invoke(string.Format("从第 {0} 行开始检查编号...", scanStart));
                System.Windows.Forms.Application.DoEvents();
                try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // === Step 0: 纯计划器（计划 Task 2.4 Step 3）===
                // 既有逻辑以「第 1 列是否有编号」判定描述行，编号从第 2/3/4 列开始的部分描述行
                // 会被整体跳过（实测为空操作）。这里先按「图片 → 描述」配对算出待更新的行列坐标，
                // 本管线只负责执行该计划；计划无法解释的表格（没有图片行、或存在无图片的孤立编号）
                // 仍回退到下面的既有路径，保持历史清理行为。
                var refreshPlan = TryCreateRefreshPlan(tbl, totalRows, colCount);
                if (refreshPlan != null && refreshPlan.HasImageRows && !refreshPlan.HasStrayNumbering)
                {
                    ExecuteRefreshPlan(tbl, doc, refreshPlan, scanStart, app, progressCallback, result, startTime);
                    return result;
                }

                // === 快速路径尝试：跳过 InlineShapes 扫描，直接扫描编号行 ===
                // 阶段 A：直接扫描编号行（替代 InlineShapes + imageRow 方式）
                var numberedRows = new List<int>(); // 有编号的行
                var rowNumbers = new Dictionary<int, Dictionary<int, int>>(); // row -> col -> currentNumber

                for (int row = scanStart; row <= totalRows; row++)
                {
                    try
                    {
                        Range r = tbl.Cell(row, 1).Range;
                        r.SetRange(r.Start, r.End - 1);
                        string text = (r.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                        var m = Regex.Match(text, @"^(\d+)\.");
                        if (m.Success)
                        {
                            numberedRows.Add(row);
                            var colNums = new Dictionary<int, int>();
                            colNums[1] = int.Parse(m.Groups[1].Value);
                            // 检查其他列
                            for (int col = 2; col <= colCount; col++)
                            {
                                try
                                {
                                    Range r2 = tbl.Cell(row, col).Range;
                                    r2.SetRange(r2.Start, r2.End - 1);
                                    string t2 = (r2.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                                    var m2 = Regex.Match(t2, @"^(\d+)\.");
                                    if (m2.Success) colNums[col] = int.Parse(m2.Groups[1].Value);
                                }
                                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                            }
                            rowNumbers[row] = colNums;
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                    // 每50行做一次DoEvents
                    if ((row - scanStart) % 50 == 0)
                        System.Windows.Forms.Application.DoEvents();
                }

                // 如果快速路径找到了编号行，尝试快速修复
                if (numberedRows.Count > 0)
                {
                    // 阶段 B：计算 baseNumber（简化版，不验证图片行）
                    int baseNumber = 0;
                    if (scanStart > 1)
                    {
                        for (int row = scanStart - 1; row >= 1; row--)
                        {
                            try
                            {
                                int? num = NumberingScanService.ExtractNumberFromCell(tbl.Cell(row, colCount));
                                if (num.HasValue)
                                {
                                    baseNumber = num.Value;
                                    break;
                                }
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                    }

                    // 阶段 C：检查连续性（从缓存，零 COM 调用）
                    int expectedNum = baseNumber;
                    int firstBadIdx = -1;
                    bool allContinuous = true;

                    for (int i = 0; i < numberedRows.Count; i++)
                    {
                        int row = numberedRows[i];
                        for (int col = 1; col <= colCount; col++)
                        {
                            expectedNum++;
                            int actual = rowNumbers.ContainsKey(row) && rowNumbers[row].ContainsKey(col)
                                ? rowNumbers[row][col] : -1;
                            if (actual != expectedNum)
                            {
                                firstBadIdx = i;
                                allContinuous = false;
                                goto checkDone;
                            }
                        }
                    }
                    checkDone:

                    // 如果编号只是值不对（不连续），使用快速路径直接更新
                    if (!allContinuous && firstBadIdx >= 0)
                    {
                        // 阶段 D：快速更新（跳过正确的单元格）
                        int currentNum = baseNumber + firstBadIdx * colCount;
                        int cellsUpdated = 0;
                        int totalCellsToUpdate = (numberedRows.Count - firstBadIdx) * colCount;

                        // 显示进度
                        try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        progressCallback?.Invoke("正在快速更新编号...");
                        System.Windows.Forms.Application.DoEvents();
                        try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                        for (int i = firstBadIdx; i < numberedRows.Count; i++)
                        {
                            int row = numberedRows[i];
                            for (int col = 1; col <= colCount; col++)
                            {
                                currentNum++;
                                // 跳过已正确的
                                if (rowNumbers.ContainsKey(row) && rowNumbers[row].ContainsKey(col) &&
                                    rowNumbers[row][col] == currentNum)
                                    continue;
                                try
                                {
                                    string updateError;
                                    if (!NumberingWriteService.UpdateCellNumber(
                                        tbl.Cell(row, col),
                                        currentNum,
                                        null,
                                        NumberingScanService.CollectFormatSignals,
                                        out updateError))
                                    {
                                        result.RecordFailure(string.Format(
                                            "第 {0} 行第 {1} 列：{2}",
                                            row,
                                            col,
                                            updateError ?? "编号更新失败"));
                                    }
                                    else
                                    {
                                        result.RecordSuccess();
                                        cellsUpdated++;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    result.RecordFailure(string.Format(
                                        "第 {0} 行第 {1} 列：{2}", row, col, ex.Message));
                                }
                            }

                            // 每50行做一次DoEvents
                            if ((i - firstBadIdx) % 50 == 0)
                                System.Windows.Forms.Application.DoEvents();
                        }

                        progressCallback?.Invoke(string.Format("编号刷新完成！(快速路径, 更新{0}个编号, 耗时{1:F2}s)",
                            cellsUpdated, (DateTime.Now - startTime).TotalSeconds));
                        return result;
                    }

                    // 如果所有编号都正确，直接返回
                    if (allContinuous)
                    {
                        progressCallback?.Invoke(string.Format("编号已是最新，无需更新 (快速路径, 耗时 {0:F2}s)",
                            (DateTime.Now - startTime).TotalSeconds));
                        return result;
                    }
                }

                // === 快速路径失败或没有找到编号行，回退到完整流程（包含 InlineShapes 扫描） ===

                // === Step 2: 扫描描述行编号（基于图片行位置识别描述行，提取现有编号值） ===
                // 优化：全列缓存，消除后续阶段的重复COM调用
                var numbersByRowCol = new Dictionary<int, Dictionary<int, int>>(); // row -> (col -> number)
                var descriptionRows = new HashSet<int>(); // 所有描述行行号
                var numbersByRow = new Dictionary<int, int>(); // 第1列的快速查找缓存
                bool nativeNumberingDetected = false;

                // 先扫描 InlineShapes 确定图片行位置
                var imageRows = new HashSet<int>();
                int shapeCount = 0;
                try
                {
                    Range shapeScanRange = doc.Range(tbl.Cell(scanStart, 1).Range.Start, tbl.Range.End);
                    foreach (InlineShape shape in shapeScanRange.InlineShapes)
                    {
                        try { imageRows.Add(shape.Range.Cells[1].RowIndex); }
                        catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        // 每50个图片让出UI线程
                        shapeCount++;
                        if (shapeCount % 50 == 0)
                            System.Windows.Forms.Application.DoEvents();
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // 基于图片行识别描述行并提取所有列的编号值（全列缓存）
                var sortedImageRows = new List<int>(imageRows);
                sortedImageRows.Sort();
                foreach (int imgRow in sortedImageRows)
                {
                    int descRow = imgRow + 1;
                    if (descRow <= totalRows && !imageRows.Contains(descRow))
                    {
                        descriptionRows.Add(descRow);
                        var colNumbers = new Dictionary<int, int>();
                        for (int col = 1; col <= colCount; col++)
                        {
                            try
                            {
                                Cell descriptionCell = tbl.Cell(descRow, col);
                                if (NumberingFormatClassifier.Classify(NumberingScanService.CollectFormatSignals(descriptionCell))
                                    == NumberingFormat.Native)
                                {
                                    nativeNumberingDetected = true;
                                }

                                int? num = NumberingScanService.ExtractNumberFromCell(descriptionCell);
                                if (num.HasValue)
                                    colNumbers[col] = num.Value;
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                        if (colNumbers.Count > 0)
                        {
                            numbersByRowCol[descRow] = colNumbers;
                            // 保留第1列值作为快速查找
                            if (colNumbers.ContainsKey(1))
                                numbersByRow[descRow] = colNumbers[1];
                        }
                    }
                }

                // === 计算 scanStart 之前的编号基数 ===
                // 当从表格中间刷新时，需要接续之前的编号，而不是从1开始
                // 关键：必须验证找到的行是真正的描述行（上方有图片），避免命中孤立行
                int baseNumberSlow = 0;
                if (scanStart > 1)
                {
                    // 从 scanStart-1 往前找最近的有编号的行
                    for (int row = scanStart - 1; row >= 1; row--)
                    {
                        try
                        {
                            // 检查最后一列是否有编号
                            int? num = NumberingScanService.ExtractNumberFromCell(tbl.Cell(row, colCount));
                            if (num.HasValue)
                            {
                                // 验证：真正的描述行必须前一行有图片
                                // 先检查 imageRows 缓存（已扫描的范围）
                                bool prevRowHasImage = imageRows.Contains(row - 1);

                                // 如果不在缓存中（可能是 scanStart 之前的行），额外检查
                                if (!prevRowHasImage && row - 1 >= 1)
                                {
                                    try
                                    {
                                        Cell prevCell = tbl.Cell(row - 1, 1);
                                        prevRowHasImage = prevCell.Range.InlineShapes.Count > 0;
                                    }
                                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                                }

                                // 只有前一行有图片，才是真正的描述行，才能作为 baseNumber
                                if (prevRowHasImage)
                                {
                                    baseNumberSlow = num.Value;
                                    break;
                                }
                                // 如果不是真正的描述行（孤立行），继续往前找
                            }
                        }
                        catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    }
                }

                // === 快速路径：检查编号值连续性，不连续则直接批量更新 ===
                // 最常见场景：删行后值不对
                // 注意：多列表格中，每个描述行的各列应该有独立递增的编号
                // 例如2列表格：描述行1 col1=1, col2=2; 描述行2 col1=3, col2=4
                var sortedRows = new List<int>(numbersByRow.Keys);
                sortedRows.Sort();

                int firstBadIdxSlow = -1;
                int expectedNumSlow = baseNumberSlow; // 期望的下一个编号值（从baseNumber开始）
                for (int i = 0; i < sortedRows.Count; i++)
                {
                    int row = sortedRows[i];
                    bool rowOk = true;

                    // 检查该行的所有列是否连续递增（使用缓存，零COM调用）
                    for (int col = 1; col <= colCount; col++)
                    {
                        expectedNumSlow++;
                        int? actualNum = null;
                        if (numbersByRowCol.ContainsKey(row) && numbersByRowCol[row].ContainsKey(col))
                            actualNum = numbersByRowCol[row][col];

                        if (!actualNum.HasValue || actualNum.Value != expectedNumSlow)
                        {
                            rowOk = false;
                            firstBadIdxSlow = i;
                            break;
                        }
                    }

                    if (!rowOk) break;
                }

                // === 检查是否有遗漏的描述行（有图片行的下一行却没有编号）===
                bool hasMissingDescRows = false;
                foreach (int imgRow in imageRows)
                {
                    int descRow = imgRow + 1;
                    if (descRow <= totalRows && !imageRows.Contains(descRow) && !numbersByRow.ContainsKey(descRow))
                    {
                        hasMissingDescRows = true;
                        break;
                    }
                }

                if (firstBadIdxSlow >= 0 && !hasMissingDescRows)
                {
                    // 值不连续，且没有遗漏的描述行 → 直接逐个更新编号，跳过结构检查
                    // 多列表格：每个单元格独立递增编号
                    int totalDescRowsToUpdate = sortedRows.Count - firstBadIdxSlow;
                    int totalCellsToUpdate = totalDescRowsToUpdate * colCount;
                    int cellsUpdated = 0;

                    // 计算起始编号值。游标从第一个需要处理的全局编号开始，避免先递增造成偏移。
                    int currentNum = baseNumberSlow + firstBadIdxSlow * colCount + 1;
                    NativeNumberingWriteSession nativeSession = null;
                    if (nativeNumberingDetected)
                    {
                        try
                        {
                            nativeSession = new NativeNumberingWriteSession(doc, currentNum);
                        }
                        catch (Exception ex)
                        {
                            progressCallback?.Invoke("编号刷新失败: " + ex.Message);
                            result.RecordFailure("创建原生编号会话失败: " + ex.Message);
                            return result;
                        }
                    }
                    bool writeFailed = false;
                    string writeError = null;

                    // 在更新循环之前切换ScreenUpdating显示进度
                    try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    progressCallback?.Invoke("正在更新编号...");
                    System.Windows.Forms.Application.DoEvents();
                    try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                    // 执行所有更新（不再在循环内切换 ScreenUpdating）
                    for (int i = firstBadIdxSlow; i < sortedRows.Count; i++)
                    {
                        int row = sortedRows[i];

                        // 为每个列设置递增的编号
                        for (int col = 1; col <= colCount; col++)
                        {
                            // 优化3：利用缓存检查，如果单元格当前值已正确，跳过写入
                            bool alreadyCorrect = numbersByRowCol.ContainsKey(row) &&
                                numbersByRowCol[row].ContainsKey(col) &&
                                numbersByRowCol[row][col] == currentNum;
                            if (nativeSession == null && alreadyCorrect)
                            {
                                currentNum++;
                                continue; // 跳过，节省COM调用
                            }

                            try
                            {
                                if (!NumberingWriteService.UpdateCellNumber(
                                    tbl.Cell(row, col),
                                    currentNum,
                                    nativeSession,
                                    NumberingScanService.CollectFormatSignals,
                                    out writeError))
                                {
                                    result.RecordFailure(string.Format(
                                        "第 {0} 行第 {1} 列：{2}",
                                        row,
                                        col,
                                        writeError ?? "编号更新失败"));
                                    writeFailed = true;
                                    break;
                                }
                                result.RecordSuccess();
                            }
                            catch (Exception ex)
                            {
                                writeError = ex.Message;
                                result.RecordFailure(string.Format(
                                    "第 {0} 行第 {1} 列：{2}", row, col, writeError));
                                writeFailed = true;
                                break;
                            }

                            cellsUpdated++;
                            currentNum++;
                        }

                        if (writeFailed)
                        {
                            break;
                        }

                        // 只做 DoEvents 保持 UI 响应，不切换 ScreenUpdating
                        if ((i - firstBadIdxSlow) % 50 == 0)
                            System.Windows.Forms.Application.DoEvents();
                    }

                    if (writeFailed)
                    {
                        progressCallback?.Invoke("编号刷新失败: " + (writeError ?? "未知写入错误"));
                        return result;
                    }

                    progressCallback?.Invoke(string.Format("编号刷新完成！(更新{0}个编号, 耗时{1:F2}s)",
                        totalCellsToUpdate, (DateTime.Now - startTime).TotalSeconds));
                    return result;
                }

                // === 慢速路径：编号值都正确或有遗漏的描述行，检查结构是否需要增删 ===
                // 重要：结构检查必须从表格第1行开始，避免光标位置导致遍漏
                // 临时启用ScreenUpdating让状态栏可见
                try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                progressCallback?.Invoke("正在检查表格结构...");
                System.Windows.Forms.Application.DoEvents();
                try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // 补全 scanStart 前的 InlineShapes
                if (scanStart > 1)
                {
                    try
                    {
                        Range preShapeRange = doc.Range(tbl.Range.Start, tbl.Cell(scanStart, 1).Range.Start);
                        foreach (InlineShape shape in preShapeRange.InlineShapes)
                        {
                            try { imageRows.Add(shape.Range.Cells[1].RowIndex); }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                    }
                    catch (Exception ex)
                    {
                        result.RecordFailure("重新编号失败: " + ex.Message);
                    }
                }

                // 临时启用ScreenUpdating让状态栏可见
                try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                progressCallback?.Invoke(string.Format("扫描完成({0}个图片行, {1}个编号行) 已用:{2:F2}s",
                    imageRows.Count, numbersByRow.Count, (DateTime.Now - startTime).TotalSeconds));
                System.Windows.Forms.Application.DoEvents();
                try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                // === Step 3: 从第1行开始检查结构，修复增删问题 ===
                int addedCount = 0, removedCount = 0;
                bool structureChanged = false;
                int progressInterval = totalRows < 100 ? 20 : (totalRows < 500 ? 50 : 100);

                for (int row = 1; row <= totalRows; row++)
                {
                    // 定期更新进度，防止UI卡顿
                    if (row % progressInterval == 0)
                    {
                        // 临时启用ScreenUpdating让状态栏可见
                        try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        progressCallback?.Invoke(string.Format("正在检查第 {0}/{1} 行...", row, totalRows));
                        System.Windows.Forms.Application.DoEvents();
                        try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    }

                    bool hasImage = imageRows.Contains(row);
                    bool isDescRow = !hasImage && row > 1 && imageRows.Contains(row - 1);
                    // 优化2：用缓存替代 HasNumbering 的500次COM调用
                    // descriptionRows 包含所有图片行下一行的行号
                    // numbersByRowCol 包含所有有编号的描述行的列数据
                    bool hasNum = numbersByRowCol.ContainsKey(row) ||
                    (row >= scanStart && descriptionRows.Contains(row));

                    if (isDescRow && !hasNum)
                    {
                        // 缺少编号 → 插入（编号值会在后续重新编号时确定）
                        for (int col = 1; col <= colCount; col++)
                        {
                            try
                            {
                                // 先插入临时编号，后续会重新编号
                                Range r = tbl.Cell(row, col).Range;
                                r.SetRange(r.Start, r.End - 1);
                                r.Text = "0."; // 临时占位
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                        addedCount++;
                        structureChanged = true;
                    }
                    else if (!isDescRow && hasNum)
                    {
                        // 多余编号 → 移除
                        // 删除 SEQ 域（向后兼容）
                        for (int col = 1; col <= colCount; col++)
                        {
                            try
                            {
                                Range cellRange = tbl.Cell(row, col).Range;
                                for (int i = cellRange.Fields.Count; i >= 1; i--)
                                {
                                    try
                                    {
                                        if (cellRange.Fields[i].Type == WdFieldType.wdFieldSequence)
                                            cellRange.Fields[i].Delete();
                                    }
                                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                                }
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                        // 清理残留文本
                        for (int col = 1; col <= colCount; col++)
                        {
                            try
                            {
                                Range cellRange = tbl.Cell(row, col).Range;
                                cellRange.SetRange(cellRange.Start, cellRange.End - 1);
                                string cellText = TableService.CleanCellText(cellRange.Text);
                                if (!string.IsNullOrEmpty(cellText))
                                {
                                    // 去掉编号前缀，保留后面的文本
                                    string cleaned = Regex.Replace(cellText, @"^\d+\.\s*", "");
                                    if (cleaned != cellText) cellRange.Text = cleaned;
                                }
                            }
                            catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                        }
                        numbersByRow.Remove(row);
                        removedCount++;
                        structureChanged = true;
                    }
                }

                // === Step 4: 重新编号所有描述行（结构变化或值不连续时） ===
                // 删除行后即使结构没变，值也可能不连续，需要强制更新
                // 多列表格：每个单元格独立递增编号
                if (structureChanged || firstBadIdxSlow >= 0)
                {
                    // 临时启用ScreenUpdating让状态栏可见
                    try { if (app != null) app.ScreenUpdating = true; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                    progressCallback?.Invoke("正在重新编号...");
                    System.Windows.Forms.Application.DoEvents();
                    try { if (app != null) app.ScreenUpdating = false; } catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }

                    try
                    {
                        // 遍历所有行，为描述行重新编号
                        // 关键：scanStart 之前的行保持原样，从 scanStart 开始重新编号
                        // 计算 scanStart 之前应该有多少个编号，用于确定起始编号
                        int numbersBeforeScanStart = 0;
                        for (int row = 1; row < scanStart; row++)
                        {
                            bool hasImage = imageRows.Contains(row);
                            bool isDescRow = !hasImage && row > 1 && imageRows.Contains(row - 1);
                            if (isDescRow)
                                numbersBeforeScanStart += colCount; // 每行有 colCount 个编号
                        }

                        // 从 0 开始计数，scanStart 之前的编号已经计算在 numbersBeforeScanStart 中
                        // 所以当前编号应该是 numbersBeforeScanStart + 1, numbersBeforeScanStart + 2, ...
                        // 但如果 scanStart > 1，我们需要从 baseNumber+1 开始（接续之前的编号）
                        int currentNum;
                        if (scanStart <= 1)
                        {
                            // 全表刷新：从 1 开始
                            currentNum = 0;
                        }
                        else
                        {
                            // 从中间刷新：从 baseNumber 开始（后面会先 ++ 再使用）
                            currentNum = baseNumberSlow;
                        }

                        int cellsProcessed = 0;
                        NativeNumberingWriteSession nativeSession = null;
                        bool writeFailed = false;
                        string writeError = null;
                        for (int row = 1; row <= totalRows; row++)
                        {
                            bool hasImage = imageRows.Contains(row);
                            bool isDescRow = !hasImage && row > 1 && imageRows.Contains(row - 1);

                            if (isDescRow)
                            {
                                // scanStart 之前的行：保持原样，只递增计数器
                                // scanStart 及之后的行：重新编号
                                if (row >= scanStart)
                                {
                                    // 为每个列设置递增的编号
                                    for (int col = 1; col <= colCount; col++)
                                    {
                                        currentNum++;
                                        if (nativeNumberingDetected && nativeSession == null)
                                        {
                                            try
                                            {
                                                nativeSession = new NativeNumberingWriteSession(doc, currentNum);
                                            }
                                            catch (Exception ex)
                                            {
                                                writeError = ex.Message;
                                                result.RecordFailure("创建原生编号会话失败: " + writeError);
                                                writeFailed = true;
                                                break;
                                            }
                                        }

                                        try
                                        {
                                            if (!NumberingWriteService.SetCellNumber(
                                                tbl.Cell(row, col),
                                                currentNum,
                                                wdAlignment,
                                                nativeSession,
                                                NumberingScanService.CollectFormatSignals,
                                                out writeError))
                                            {
                                                result.RecordFailure(string.Format(
                                                    "第 {0} 行第 {1} 列：{2}",
                                                    row,
                                                    col,
                                                    writeError ?? "编号更新失败"));
                                                writeFailed = true;
                                                break;
                                            }
                                            result.RecordSuccess();
                                            cellsProcessed++;
                                        }
                                        catch (Exception ex)
                                        {
                                            writeError = ex.Message;
                                            result.RecordFailure(string.Format(
                                                "第 {0} 行第 {1} 列：{2}", row, col, writeError));
                                            writeFailed = true;
                                            break;
                                        }
                                    }

                                    if (writeFailed)
                                    {
                                        break;
                                    }

                                    // 每50个单元格做一次DoEvents，不切换ScreenUpdating
                                    if (cellsProcessed % 50 == 0)
                                    {
                                        System.Windows.Forms.Application.DoEvents();
                                    }
                                }
                                else
                                {
                                    // scanStart 之前的行：只递增计数器，不修改单元格
                                    for (int col = 1; col <= colCount; col++)
                                    {
                                        currentNum++;
                                    }
                                }
                            }

                            if (writeFailed)
                            {
                                break;
                            }
                        }

                        if (writeFailed)
                        {
                            progressCallback?.Invoke("编号刷新失败: " + (writeError ?? "未知写入错误"));
                            return result;
                        }

                        // 更新完成后让出UI线程
                        System.Windows.Forms.Application.DoEvents();
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // === 结果汇报 ===
                if (addedCount == 0 && removedCount == 0)
                {
                    progressCallback?.Invoke(string.Format("编号已是最新，无需更新 (耗时 {0:F2}s)", (DateTime.Now - startTime).TotalSeconds));
                }
                else
                {
                    progressCallback?.Invoke(string.Format("编号刷新完成！(添加{0}, 移除{1}, 耗时{2:F2}s)",
                        addedCount, removedCount, (DateTime.Now - startTime).TotalSeconds));
                }

                // 确保UI刷新后再返回
                System.Windows.Forms.Application.DoEvents();
            }
            finally
            {
                try
                {
                    if (app != null)
                    {
                        // 先恢复ScreenUpdating
                        app.ScreenUpdating = wasScreenUpdating;
                        // 循环DoEvents让Word有充足时间完成屏幕重绘，避免后续UI冻结
                        for (int i = 0; i < 15; i++)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            System.Threading.Thread.Sleep(10);
                        }
                    }
                }
                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
            }

            return result;
        }

        #endregion
    }
}
