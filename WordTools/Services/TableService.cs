using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using WordTools.Services.Numbering;
using WordTools.Services.Tables;

namespace WordTools.Services
{
    /// <summary>
    /// 旧表格 API 的兼容门面；实现由各职责所有者提供。
    /// </summary>
    public static class TableService
    {
        #region 表格验证

        /// <summary>
        /// 验证当前选择是否在表格中
        /// </summary>
        public static bool IsSelectionInTable(Selection selection)
            => TableSelectionReader.IsSelectionInTable(selection);

        /// <summary>
        /// 验证当前选择是否在第一列
        /// </summary>
        public static bool IsSelectionInFirstColumn(Selection selection)
            => TableSelectionReader.IsSelectionInFirstColumn(selection);

        /// <summary>
        /// 获取当前表格对象
        /// </summary>
        public static Table GetCurrentTable(Selection selection)
            => TableSelectionReader.GetCurrentTable(selection);

        /// <summary>
        /// 检查单元格是否适合插入图片
        /// </summary>
        public static bool IsCellSuitableForImage(Cell targetCell)
            => TableCellInspector.IsCellSuitableForImage(targetCell);

        public static ImageCellAvailability GetCellAvailability(Cell targetCell)
            => TableCellInspector.GetCellAvailability(targetCell, null);

        /// <summary>
        /// 只读的单元格可用性判定（规格 R9：检查与修改分离）。
        ///
        /// 本方法**不得修改文档**：含编号（SEQ 域或「数字.」文本）的格子只报告
        /// <see cref="ImageCellAvailability.OverwriteText"/>，不会在查询期间被清空。
        /// 清理只发生在最终计划确认的目标格上，由
        /// <see cref="PrepareCellForReplacement"/> 按模式显式放行。
        /// </summary>
        public static ImageCellAvailability GetCellAvailability(Cell targetCell, ImageInsertionBatchContext context)
            => TableCellInspector.GetCellAvailability(targetCell, context);

        /// <summary>
        /// 找到下一个适合插入图片的单元格
        /// </summary>
        public static bool FindNextSuitableCell(Table tbl, int startRow, 
            out int foundRow, out int foundCol, int preferredCol = 1)
            => TableStructureService.FindNextSuitableCell(tbl, startRow, out foundRow, out foundCol, preferredCol);

        #endregion

        #region 合并单元格检测

        /// <summary>
        /// 检测指定坐标是否落在合并单元格区域内
        /// 原理：Word COM 中，合并区域内部任意位置调用 tbl.Cell() 都会返回左上角同一个 Cell 对象
        /// </summary>
        public static bool IsMergedCell(Table tbl, int row, int col, out int mergeTopRow, out int mergeLeftCol)
            => TableCellInspector.IsMergedCell(tbl, row, col, out mergeTopRow, out mergeLeftCol);

        /// <summary>
        /// 获取合并单元格占用的总行数（纵向跨度）
        /// </summary>
        public static int GetMergedRowSpan(Table tbl, int topRow, int leftCol)
            => TableCellInspector.GetMergedRowSpan(tbl, topRow, leftCol);

        public static ImageCellAvailability GetCellAvailability(Table tbl, int row, int col)
            => TableStructureService.GetProvisionedCellAvailability(tbl, row, col, null);

        public static ImageCellAvailability GetCellAvailability(Table tbl, int row, int col, ImageInsertionBatchContext context)
            => TableStructureService.GetProvisionedCellAvailability(tbl, row, col, context);

        public static ImageRowAvailability GetImageRowAvailability(Table tbl, int row)
            => TableStructureService.GetProvisionedImageRowAvailability(tbl, row, null);

        public static ImageRowAvailability GetImageRowAvailability(Table tbl, int row, ImageInsertionBatchContext context)
            => TableStructureService.GetProvisionedImageRowAvailability(tbl, row, context);

        public static bool FindNextSuitableImageRow(Table tbl, int startRow, out int foundRow, List<int> mergedCellRows = null)
            => TableStructureService.FindNextSuitableImageRow(tbl, startRow, out foundRow, mergedCellRows, null);

        /// <summary>
        /// 按本次每行图片数寻找下一可写入的图片行。
        /// 每行 2 张时沿用既有行缓存路径，保证默认路径的行为与性能不漂移；
        /// 其余列数要求整行 1..N 列都可写入。
        /// </summary>
        public static bool FindNextSuitableImageRow(
            Table tbl,
            int startRow,
            int imagesPerRow,
            out int foundRow,
            List<int> mergedCellRows,
            ImageInsertionBatchContext context)
            => TableStructureService.FindNextSuitableImageRow(tbl, startRow, imagesPerRow, out foundRow, mergedCellRows, context);

        /// <summary>
        /// 按本次每行图片数读取任意列的可用性。
        /// 兼容旧入口：可能补齐缺失行；每行 2 张时沿用既有行缓存路径。
        /// 新的候选巡检使用 TableCellInspector，不通过本入口修改表格结构。
        /// </summary>
        public static ImageCellAvailability GetCellAvailabilityForRow(
            Table tbl,
            int row,
            int col,
            int imagesPerRow,
            ImageInsertionBatchContext context)
            => TableStructureService.GetProvisionedCellAvailabilityForRow(tbl, row, col, imagesPerRow, context);

        public static bool FindNextSuitableImageRow(Table tbl, int startRow, out int foundRow, List<int> mergedCellRows, ImageInsertionBatchContext context)
            => TableStructureService.FindNextSuitableImageRow(tbl, startRow, out foundRow, mergedCellRows, context);

        #endregion

        #region 表格操作

        public static bool ShouldTreatCellCountMismatchAsMerged(int requestedColumn, int visibleCellCount, int totalColumnCount)
            => TableCellInspector.ShouldTreatCellCountMismatchAsMerged(requestedColumn, visibleCellCount, totalColumnCount);

        public static int GetImageRowSearchEndRow(int startRow, int lastExistingRow)
            => TableStructureService.GetImageRowSearchEndRow(startRow, lastExistingRow);

        /// <summary>
        /// 确保表格行存在（轻量版，不读取列数）
        /// </summary>
        /// <param name="tbl">表格对象</param>
        /// <param name="rowIndex">需要的行索引</param>
        /// <param name="cachedRowCount">缓存的行数（ref，调用后更新为实际行数）</param>
        public static void EnsureRowExists(Table tbl, int rowIndex, ref int cachedRowCount)
            => TableStructureService.EnsureRowExists(tbl, rowIndex, ref cachedRowCount);

        /// <summary>
        /// 确保表格行存在（兼容旧版，内部查询行数）
        /// </summary>
        public static void EnsureRowExists(Table tbl, int rowIndex)
            => TableStructureService.EnsureRowExists(tbl, rowIndex);

        /// <summary>
        /// 确保表格行存在。
        ///
        /// 列数后置条件必须由调用方（准备阶段的列形校验）事先满足：
        /// 本方法不再改动列数，历史实现里的增删列分支已彻底删除。
        /// <paramref name="imagesPerRow"/> 仅保留用于兼容旧调用签名。
        /// </summary>
        public static void EnsureRowExists(Table tbl, int rowIndex, int imagesPerRow)
            => TableStructureService.EnsureRowExists(tbl, rowIndex, imagesPerRow);

        /// <summary>
        /// 检查表格是否使用固定列宽
        /// </summary>
        public static bool IsTableFixedColumnWidth(Table tbl)
            => TableSelectionReader.IsTableFixedColumnWidth(tbl);

        /// <summary>
        /// 设置表格为固定列宽
        /// </summary>
        public static void SetTableFixedColumnWidth(Table tbl)
            => TableStructureService.SetTableFixedColumnWidth(tbl);

        #endregion

        #region 标题行和描述行

        /// <summary>
        /// 创建标题行
        /// </summary>
        public static void CreateTitleRow(Table tbl, ref int rowIndex, string titleText)
            => TableDescriptionWriter.CreateTitleRow(tbl, ref rowIndex, titleText);

        /// <summary>
        /// 创建标题行；标题横向合并范围适配为 1..N 列。
        /// 每行 1 张时不存在「与自身合并」，直接跳过合并。
        ///
        /// 列数后置条件必须由调用方事先满足（准备阶段的列形校验已经要求精确匹配），
        /// 本方法不再改动列数。
        /// </summary>
        public static void CreateTitleRow(Table tbl, ref int rowIndex, string titleText, int imagesPerRow)
            => TableDescriptionWriter.CreateTitleRow(tbl, ref rowIndex, titleText, imagesPerRow);

        /// <summary>
        /// 插入描述行。列数后置条件必须由调用方事先满足，本方法不再改动列数。
        /// </summary>
        public static void InsertDescriptionRow(Table tbl, ref int rowIndex, int imagesPerRow = 2)
            => TableStructureService.EnsureRowExists(tbl, rowIndex, imagesPerRow);

        /// <summary>
        /// 插入文件名描述行。列数后置条件必须由调用方事先满足，本方法不再改动列数。
        /// </summary>
        /// <param name="tbl">表格对象</param>
        /// <param name="rowIndex">行索引（引用，方法内会递增）</param>
        /// <param name="descriptions">描述文本数组（可以是文件路径或纯文本）</param>
        /// <param name="isFilePath">描述是否为文件路径（true=提取文件名，false=直接使用）</param>
        /// <param name="removeNumberPrefix">是否去除文件名前导序号（仅 isFilePath 为 true 时生效）</param>
        public static void InsertFileNameDescriptionRow(Table tbl, ref int rowIndex, string[] descriptions, bool isFilePath = true, bool removeNumberPrefix = false, int imagesPerRow = 2)
            => TableDescriptionWriter.InsertFileNameDescriptionRow(tbl, ref rowIndex, descriptions, isFilePath, removeNumberPrefix, imagesPerRow);

        /// <summary>
        /// 填充空单元格为 N/A
        /// </summary>
        public static void FillEmptyCellsWithNA(Table tbl, int rowIndex, int startCol, int endCol)
            => TableDescriptionWriter.FillEmptyCellsWithNA(tbl, rowIndex, startCol, endCol);

        #endregion

        /// <summary>
        /// 显式准备目标格：只有已经进入最终放置计划的格子才允许调用本方法。
        ///
        /// 与只读巡检分离的原因是规格 R9：候选行扫描不得修改文档。
        /// <paramref name="allowNaPlaceholder"/> 只在接续模式为 true，用于替换纯文本 N/A 占位；
        /// <paramref name="allowLegacyOverwrite"/> 只在普通模式的历史覆盖语义下为 true。
        /// 返回 false 表示该格按当前模式不允许被替换，调用方必须放弃而不是继续写入。
        /// </summary>
        internal static bool PrepareCellForReplacement(
            Cell cell,
            TableCellSnapshot snapshot,
            bool allowNaPlaceholder,
            bool allowLegacyOverwrite)
            => TableCellReplacementService.PrepareCellForReplacement(cell, snapshot, allowNaPlaceholder, allowLegacyOverwrite);

        internal static bool HasNumbering(Cell cell)
            => TableCellReplacementService.HasNumbering(cell);

        #region 辅助方法

        /// <summary>
        /// 清理单元格文本
        /// </summary>
        internal static string CleanCellText(string text)
            => TableCellInspector.CleanCellText(text);

        #endregion
    }
}
