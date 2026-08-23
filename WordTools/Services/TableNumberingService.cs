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
    public static class TableNumberingService
    {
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
                                int? num = ExtractNumberFromCell(tbl.Cell(row, colCount));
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
                                    if (!UpdateCellNumber(tbl.Cell(row, col), currentNum, null, out updateError))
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
                                if (NumberingFormatClassifier.Classify(CollectFormatSignals(descriptionCell))
                                    == NumberingFormat.Native)
                                {
                                    nativeNumberingDetected = true;
                                }

                                int? num = ExtractNumberFromCell(descriptionCell);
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
                            int? num = ExtractNumberFromCell(tbl.Cell(row, colCount));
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
                                if (!UpdateCellNumber(
                                    tbl.Cell(row, col),
                                    currentNum,
                                    nativeSession,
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
                                            if (!SetCellNumber(
                                                tbl.Cell(row, col),
                                                currentNum,
                                                wdAlignment,
                                                nativeSession,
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

        /// <summary>
        /// 清除表格自动编号（支持 Word 原生列表编号、SEQ 域和文本编号方式）
        /// </summary>
        public static int ClearTableNumbering(Table tbl, int startRow = 1, Action<string> progressCallback = null)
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
                                int? number = ExtractNumberFromCellText(cellText);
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
                            progressCallback($"正在清除编号... ({processedCount}/{rowsToClean.Count})");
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

        /// <summary>
        /// 在描述行添加自动编号（使用 Word SEQ 域代码方式）
        /// 核心逻辑：前一行有图片 且 当前行无图片 → 当前行是描述行，需要编号
        /// </summary>
        /// <param name="tbl">表格对象</param>
        /// <param name="doc">文档对象</param>
        /// <param name="startRow">开始行</param>
        /// <param name="alignment">对齐方式</param>
        /// <param name="needAutoNumbering">是否需要自动编号</param>
        /// <param name="progressCallback">进度回调</param>
        public static void AddNumberingToDescriptionRows(Table tbl, Document doc,
            int startRow = 1, int alignment = 1, bool needAutoNumbering = false, Action<string> progressCallback = null)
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

                // === 计算需要处理的总行数 ===
                int totalToProcess = totalRows - startRow + 1;

                // === 第一遍：预扫描所有行的图片状态 ===
                bool[] rowHasImages = new bool[totalRows + 1]; // 索引0不用

                // 需要从 startRow-1 开始扫描（因为判断描述行需要知道前一行是否有图片）
                int scanStart = Math.Max(1, startRow - 1);
                for (int rowIdx = scanStart; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        // 定期让出UI线程，防止Word无响应
                        if ((rowIdx - scanStart) % 100 == 0 && rowIdx > scanStart)
                        {
                            System.Windows.Forms.Application.DoEvents();
                        }

                        // 跳过合并行
                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        // 用行级 Range.Text 检查内联图片标记字符（\x01），比 InlineShapes.Count 快得多
                        // Word 中每个内联图片在 Range.Text 中表示为 \x01 字符
                        string rowText = tbl.Rows[rowIdx].Range.Text;
                        if (rowText != null && rowText.IndexOf('\x01') >= 0)
                        {
                            rowHasImages[rowIdx] = true;
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // === 第二遍：编号（使用纯文本编号，传入递增的编号值）===
                int currentNumber = startNumber;
                for (int rowIdx = startRow; rowIdx <= totalRows; rowIdx++)
                {
                    try
                    {
                        // 定期让出UI线程并更新进度
                        if ((rowIdx - startRow) % 50 == 0 && rowIdx > startRow)
                        {
                            if (progressCallback != null && totalToProcess > 0)
                            {
                                int percent = (rowIdx - startRow) * 100 / totalToProcess;
                                progressCallback($"正在编号... {percent}%");
                            }
                            System.Windows.Forms.Application.DoEvents();
                        }

                        // 跳过合并行
                        if (tbl.Rows[rowIdx].Cells.Count < colCount) continue;

                        bool currentRowHasImages = rowHasImages[rowIdx];
                        bool prevHasImages = rowIdx > 1 ? rowHasImages[rowIdx - 1] : false;

                        // 描述行条件：当前行无图片，前一行有图片
                        if (!currentRowHasImages && prevHasImages)
                        {
                            // 为描述行的每个单元格插入纯文本编号，每列独立递增
                            // 例如2列表格：描述行1 col1=1, col2=2; 描述行2 col1=3, col2=4
                            for (int colIdx = 1; colIdx <= colCount; colIdx++)
                            {
                                try
                                {
                                    InsertNumberText(tbl, rowIdx, colIdx, wdAlignment, currentNumber);
                                }
                                catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                                currentNumber++; // 每列递增
                            }
                        }
                    }
                    catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
                }

                // 纯文本编号无需更新域，直接完成
                progressCallback?.Invoke("编号完成 100%");
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[TableService] RefreshTableNumbering error: {ex.Message}");
            }
        }

        /// <summary>
        /// 计算下一个 SEQ 编号起始值
        /// </summary>
        public static int CalculateNextSequenceNumber(Table tbl, int startRow, int tableColCount = 2)
        {
            // 优化：如果 startRow <= 1，直接从 1 开始编号，无需搜索
            if (startRow <= 1)
            {
                return 1;
            }

            // 向上搜索整个表格，找到最近的纯文本编号。
            // 限制在单列表格列范围内扫描，避免 Fields 遍历的开销。
            for (int row = startRow - 1; row >= 1; row--)
            {
                try
                {
                    Cell cell = tbl.Cell(row, tableColCount);
                    Range r = cell.Range;
                    r.SetRange(r.Start, r.End - 1);
                    string text = (r.Text ?? "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Trim();
                    var m = Regex.Match(text, @"^(\d+)\.");
                    if (m.Success && int.TryParse(m.Groups[1].Value, out int val))
                    {
                        return val + 1;
                    }
                }
                catch (COMException)
                {
                    // 合并单元格或边界异常时继续向上搜索
                }
            }

            // 未找到前置编号，从 1 开始
            return 1;
        }

        /// <summary>
        /// 从单元格提取编号值（支持原生 ListFormat、纯文本和旧版 SEQ 域）
        /// </summary>
        private static int? ExtractNumberFromCell(Cell cell)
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

        /// <summary>
        /// 轻量级编号更新：仅替换文本中的数字前缀
        /// 适用于已确认是纯文本编号格式的单元格（快速路径使用）
        /// </summary>
        private static bool UpdateCellNumber(
            Cell cell,
            int number,
            NativeNumberingWriteSession nativeSession,
            out string error)
        {
            error = null;
            try
            {
                var format = NumberingFormatClassifier.Classify(CollectFormatSignals(cell));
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
                        WdParagraphAlignment.wdAlignParagraphCenter,
                        null,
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
        private static bool SetCellNumber(
            Cell cell,
            int number,
            WdParagraphAlignment alignment,
            NativeNumberingWriteSession nativeSession,
            out string error)
        {
            error = null;
            try
            {
                var format = NumberingFormatClassifier.Classify(CollectFormatSignals(cell));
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

        /// <summary>
        /// 在指定单元格插入 Word 原生列表编号（实验性）
        /// </summary>
        public static bool InsertNativeNumber(Table tbl, int row, int col, Document doc,
            WdParagraphAlignment alignment, int number)
        {
            return TryInsertNativeNumber(tbl, row, col, doc, alignment, number, out _);
        }

        internal static bool TryInsertNativeNumber(Table tbl, int row, int col, Document doc,
            WdParagraphAlignment alignment, int number, out string error)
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

        /// <summary>
        /// 从单元格中提取 SEQ 域的编号值（向后兼容，内部调用 ExtractNumberFromCell）
        /// </summary>
        private static int? ExtractSeqNumberFromCell(Cell cell)
        {
            return ExtractNumberFromCell(cell);
        }

        /// <summary>
        /// 在指定单元格插入纯文本编号（替代旧版 SEQ 域方式）
        /// </summary>
        /// <param name="tbl">表格对象</param>
        /// <param name="row">行索引</param>
        /// <param name="col">列索引</param>
        /// <param name="alignment">对齐方式</param>
        /// <param name="number">编号值</param>
        /// <param name="skipFieldCheck">是否跳过 SEQ 域检查（新插入的行可设为 true 以提升性能）</param>
        /// <param name="numberPosition">编号位置（1=在前，2=在后）</param>
        public static bool InsertNumberText(Table tbl, int row, int col,
            WdParagraphAlignment alignment, int number, bool skipFieldCheck = false, int numberPosition = 1)
        {
            return TryInsertNumberText(
                tbl, row, col, alignment, number, skipFieldCheck, numberPosition, out _);
        }

        internal static bool TryInsertNumberText(Table tbl, int row, int col,
            WdParagraphAlignment alignment, int number, bool skipFieldCheck, int numberPosition,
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
                // 去掉可能的旧编号前缀（格式：数字+点号+空格，如 "1. "、"12. "）
                // 注意：只匹配完整的编号格式，避免误删描述文本开头的数字
                existingText = Regex.Replace(existingText, @"^\d+\.\s+", "");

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

        /// <summary>
        /// 兼容包装：旧签名的 InsertSeqField，内部转为纯文本编号
        /// 注意：调用方需要自行维护编号计数（startNumber 参数传入当前应显示的编号值）
        /// </summary>
        public static void InsertSeqField(Table tbl, int rowIdx, int colIdx,
            WdParagraphAlignment alignment, ref bool isFirstSeqField, int startNumber)
        {
            // startNumber 在旧接口中就是当前应显示的编号值
            InsertNumberText(tbl, rowIdx, colIdx, alignment, startNumber);
            isFirstSeqField = false;
        }

        /// <summary>
        /// 从单元格文本中提取编号值（如 "1." 提取出 1）
        /// </summary>
        internal static int? ExtractNumberFromCellText(string cellText)
        {
            if (NumberingTextParser.TryParseLeadingNumber(cellText, out int number))
            {
                return number;
            }

            return null;
        }

        #endregion
    }
}
