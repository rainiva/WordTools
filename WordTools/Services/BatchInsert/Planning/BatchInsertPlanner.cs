using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using WordTools.Services.Tables;

namespace WordTools.Services.BatchInsert.Planning
{
    /// <summary>
    /// 计划器的一个分组：标题、已通过有效性检查的文件、是否创建标题行。
    /// 文件有效性必须在调用计划器之前完成（规格：没有有效图片时不得产生任何写动作）。
    /// </summary>
    internal sealed class BatchInsertPlanningGroup
    {
        public BatchInsertPlanningGroup(string title, IReadOnlyList<string> files, bool createTitleRow)
        {
            Title = title ?? string.Empty;
            Files = files ?? new string[0];
            CreateTitleRow = createTitleRow;
        }

        public string Title { get; }

        public IReadOnlyList<string> Files { get; }

        public bool CreateTitleRow { get; }
    }

    /// <summary>
    /// 计划器输入。只包含纯数据：没有 COM 对象、没有实时 Selection。
    /// </summary>
    internal sealed class BatchInsertPlanningInput
    {
        public BatchInsertPlanningInput(
            BatchInsertOptions options,
            BatchInsertTargetIdentity target,
            IReadOnlyList<TableRowSnapshot> rows,
            IReadOnlyList<BatchInsertPlanningGroup> groups,
            int tableColumnCount,
            bool tableUsesFixedColumnWidth,
            bool autoColumnExpansionValidated,
            bool isFolderMode = false)
        {
            Options = options ?? throw new ArgumentNullException(nameof(options));
            Target = target ?? throw new ArgumentNullException(nameof(target));
            Rows = rows ?? throw new ArgumentNullException(nameof(rows));
            Groups = groups ?? throw new ArgumentNullException(nameof(groups));
            TableColumnCount = tableColumnCount;
            TableUsesFixedColumnWidth = tableUsesFixedColumnWidth;
            AutoColumnExpansionValidated = autoColumnExpansionValidated;
            IsFolderMode = isFolderMode;
        }

        public BatchInsertOptions Options { get; }

        public BatchInsertTargetIdentity Target { get; }

        /// <summary>
        /// 目标表格的只读行快照；索引 0 对应第 1 行。
        /// 快照必须覆盖目标行以及需要判断的下游行；不必覆盖整张表。
        /// </summary>
        public IReadOnlyList<TableRowSnapshot> Rows { get; }

        public IReadOnlyList<BatchInsertPlanningGroup> Groups { get; }

        /// <summary>
        /// 目标表格的真实列数。
        /// 不能从 <see cref="Rows"/> 推导：行快照按「每行图片数」截取，
        /// 少了列的行会以 Unreadable 占位补齐，用它判断列数会把 2 列表误判成 4 列。
        /// </summary>
        public int TableColumnCount { get; }

        /// <summary>表格当前是否已是固定列宽策略（决定是否需要 FixColumnWidth 动作）。</summary>
        public bool TableUsesFixedColumnWidth { get; }

        /// <summary>Phase 0 真实 Word 闸门是否已证明加列与回滚安全。</summary>
        public bool AutoColumnExpansionValidated { get; }

        /// <summary>文件夹模式（分组标题行 + 行预分配）；接续模式不会与它同时为 true。</summary>
        public bool IsFolderMode { get; }

        public int TotalFileCount
        {
            get
            {
                int total = 0;
                for (int i = 0; i < Groups.Count; i++)
                {
                    total += Groups[i].Files.Count;
                }

                return total;
            }
        }

        public bool TryGetRow(int rowIndex, out TableRowSnapshot row)
        {
            row = null;
            if (rowIndex < 1 || rowIndex > Rows.Count)
            {
                return false;
            }

            row = Rows[rowIndex - 1];
            return row != null;
        }
    }

    /// <summary>
    /// 目标图片行下方那一条行的处置方式（发布阻断修复计划 Task 2.2）。
    /// </summary>
    internal enum ContinuationDescriptionRowDisposition
    {
        /// <summary>候选行可以安全复用为本次的描述行。</summary>
        ReuseCompatible,

        /// <summary>候选行不能复用：在图片行下方新建一条默认描述行，原下游整体下移。</summary>
        InsertDefault
    }

    /// <summary>
    /// 纯放置计划器。
    ///
    /// 约束：本目录只允许引用纯数据类型。不得引用 Office interop、WinForms，
    /// 也不得引用表格服务、图片服务或全局配置。计划算法必须能脱离 Word 完整测试。
    ///
    /// 普通模式与接续模式使用各自独立的私有策略，不在同一循环里散布模式判断。
    /// </summary>
    internal static class BatchInsertPlanner
    {
        private static readonly Regex LeadingNumberPattern = new Regex(@"^\d+\s*[\.\-]?\s*", RegexOptions.Compiled);

        internal static BatchInsertPlanResult CreatePlan(BatchInsertPlanningInput input)
        {
            if (input == null)
            {
                throw new ArgumentNullException(nameof(input));
            }

            if (input.TotalFileCount == 0)
            {
                // 没有任何有效图片时不得产生结构或内容写入。
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.NoValidFiles);
            }

            return input.Options.ContinueFromCursor
                ? CreateContinuationPlan(input)
                : CreateNormalPlan(input);
        }

        // ---------------------------------------------------------------- 普通模式

        private static BatchInsertPlanResult CreateNormalPlan(BatchInsertPlanningInput input)
        {
            var options = input.Options;
            int columns = options.ImagesPerRow;

            var mutations = new List<PlannedTableMutation>();
            bool requiresExpansion = false;

            var columnResult = ResolveColumnPolicy(input, mutations, out requiresExpansion);
            if (columnResult != null)
            {
                return columnResult;
            }

            AddWidthAndCleanUpMutations(input, mutations, input.Target.RowIndex);

            int row = input.Target.RowIndex;
            var images = new List<PlannedImagePlacement>();
            var descriptions = new List<PlannedCellWrite>();
            var numberings = new List<PlannedCellWrite>();
            var naWrites = new List<PlannedCellWrite>();
            int sequence = 0;
            int estimatedRows = 0;

            for (int g = 0; g < input.Groups.Count; g++)
            {
                var group = input.Groups[g];
                if (group.Files.Count == 0)
                {
                    continue;
                }

                if (group.CreateTitleRow)
                {
                    mutations.Add(new PlannedTableMutation(
                        PlannedTableMutationKind.CreateTitleRow, row, columns));
                    row++;
                    estimatedRows++;
                }

                int imageRowCount = (group.Files.Count + columns - 1) / columns;
                estimatedRows += imageRowCount * (options.NeedDescription ? 2 : 1);

                int fileIndex = 0;
                for (int imageRow = 0; imageRow < imageRowCount; imageRow++)
                {
                    int placedInRow = 0;
                    for (int column = 1; column <= columns && fileIndex < group.Files.Count; column++, fileIndex++)
                    {
                        images.Add(new PlannedImagePlacement(row, column, group.Files[fileIndex], sequence++));
                        placedInRow++;
                    }

                    if (options.NeedDescription)
                    {
                        // 描述按「列号 → 内容」定向写入，不再是从第 1 列起的紧凑数组。
                        for (int i = 0; i < placedInRow; i++)
                        {
                            int column = i + 1;
                            descriptions.Add(new PlannedCellWrite(
                                row + 1, column, BuildDescriptionValue(input, group, imageRow * columns + i), PlannedCellWriteKind.Description));
                            if (options.NeedAutoNumbering)
                            {
                                numberings.Add(new PlannedCellWrite(
                                    row + 1, column, string.Empty, PlannedCellWriteKind.Numbering));
                            }
                        }
                    }

                    // 普通模式：每个分组的最后图片行把所有未使用尾部格写成 N/A。
                    bool isLastImageRowOfGroup = imageRow == imageRowCount - 1;
                    if (isLastImageRowOfGroup && columns > 1)
                    {
                        for (int column = placedInRow + 1; column <= columns; column++)
                        {
                            naWrites.Add(new PlannedCellWrite(row, column, "N/A", PlannedCellWriteKind.NaPlaceholder));
                        }
                    }

                    row += options.NeedDescription ? 2 : 1;
                }
            }

            if (input.IsFolderMode)
            {
                // 保留历史预分配策略：它只影响性能，不改变最终内容布局。
                mutations.Add(new PlannedTableMutation(PlannedTableMutationKind.PreAllocateRows, 0, estimatedRows));
            }

            var plan = new BatchInsertPlan(
                null, images, descriptions, numberings, naWrites, mutations, columns, requiresExpansion);
            return BatchInsertPlanResult.Success(plan);
        }

        // ---------------------------------------------------------------- 接续模式

        private static BatchInsertPlanResult CreateContinuationPlan(BatchInsertPlanningInput input)
        {
            var options = input.Options;
            int columns = options.ImagesPerRow;
            int targetRow = input.Target.RowIndex;
            int startColumn = input.Target.ColumnIndex;

            if (startColumn > columns)
            {
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.TargetColumnOutOfRange);
            }

            // 先做列数策略：结构不匹配时无需再判断单元格内容。
            var mutations = new List<PlannedTableMutation>();
            bool requiresExpansion = false;
            var columnResult = ResolveColumnPolicy(input, mutations, out requiresExpansion);
            if (columnResult != null)
            {
                return columnResult;
            }

            TableRowSnapshot rowSnapshot;
            if (!input.TryGetRow(targetRow, out rowSnapshot))
            {
                // 目标行没有快照就无法证明它是图片行，按无法识别处理。
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.TargetRowUnrecognized);
            }

            var rowCheck = ValidateContinuationRow(rowSnapshot, startColumn, columns);
            if (rowCheck != BatchInsertRejectionCode.None)
            {
                return BatchInsertPlanResult.Reject(rowCheck);
            }

            // 接续模式不得修改现有列宽、AutoFit 或整表宽度策略，因此不产生 FixColumnWidth。

            // 接续块 = 本次填充的图片行 + 它自己的描述行。
            // 新的图片行/描述行必须插在「接续块之后、原下游内容之前」，
            // 否则会把新行插到图片行与它的描述行之间，破坏行配对。
            // 例外：目标图片行下面本来就没有描述行时，默认描述行本身也属于同一批插入，
            // 插入点因此前移到 targetRow+1，新旧下游内容整体下移一行。
            int continuationBlockRows = options.NeedDescription ? 2 : 1;
            bool insertDefaultDescriptionRow = false;
            if (options.NeedDescription)
            {
                TableRowSnapshot descriptionRowSnapshot;
                input.TryGetRow(targetRow + 1, out descriptionRowSnapshot);
                insertDefaultDescriptionRow =
                    ResolveDescriptionRowDisposition(
                        rowSnapshot, descriptionRowSnapshot, startColumn, columns)
                    == ContinuationDescriptionRowDisposition.InsertDefault;
            }

            int beforeRow = insertDefaultDescriptionRow
                ? targetRow + 1
                : targetRow + continuationBlockRows;

            var images = new List<PlannedImagePlacement>();
            var descriptions = new List<PlannedCellWrite>();
            var numberings = new List<PlannedCellWrite>();
            var insertions = new List<PlannedRowInsertion>();
            int sequence = 0;

            if (insertDefaultDescriptionRow)
            {
                // 先插入这一条描述行：它同时是「目标图片行的描述行」和后续新行的插入起点。
                insertions.Add(new PlannedRowInsertion(beforeRow, PlannedRowKind.DescriptionRow));
            }

            var files = CollectContinuationFiles(input);
            int firstRowCapacity = columns - startColumn + 1;
            int placedInFirstRow = Math.Min(firstRowCapacity, files.Count);

            for (int i = 0; i < placedInFirstRow; i++)
            {
                int column = startColumn + i;
                images.Add(new PlannedImagePlacement(targetRow, column, files[i], sequence++));
                if (options.NeedDescription)
                {
                    // 接续首行只产生起始列及其右侧实际新增图片对应的描述/编号动作；
                    // 前置列（< startColumn）绝不写入。
                    descriptions.Add(new PlannedCellWrite(
                        targetRow + 1, column, BuildContinuationDescriptionValue(input, files[i]), PlannedCellWriteKind.Description));
                    if (options.NeedAutoNumbering)
                    {
                        numberings.Add(new PlannedCellWrite(
                            targetRow + 1, column, string.Empty, PlannedCellWriteKind.Numbering));
                    }
                }
            }

            int remaining = files.Count - placedInFirstRow;
            if (remaining > 0)
            {
                // 下游内容整体下移：所有新行都插在同一插入点之前。
                int rowUnit = continuationBlockRows;
                int insertedImageRows = (remaining + columns - 1) / columns;
                // 默认描述行占用插入点的第一行，后续图片行整体再下移一行。
                int rowOffset = insertDefaultDescriptionRow ? 1 : 0;

                for (int imageRow = 0; imageRow < insertedImageRows; imageRow++)
                {
                    insertions.Add(new PlannedRowInsertion(beforeRow, PlannedRowKind.ImageRow));
                    if (options.NeedDescription)
                    {
                        insertions.Add(new PlannedRowInsertion(beforeRow, PlannedRowKind.DescriptionRow));
                    }

                    int newRowIndex = beforeRow + rowOffset + imageRow * rowUnit;
                    int placedInRow = 0;
                    for (int column = 1; column <= columns && placedInFirstRow + imageRow * columns + placedInRow < files.Count; column++)
                    {
                        int fileIndex = placedInFirstRow + imageRow * columns + placedInRow;
                        images.Add(new PlannedImagePlacement(newRowIndex, column, files[fileIndex], sequence++));
                        if (options.NeedDescription)
                        {
                            descriptions.Add(new PlannedCellWrite(
                                newRowIndex + 1, column, BuildContinuationDescriptionValue(input, files[fileIndex]), PlannedCellWriteKind.Description));
                            if (options.NeedAutoNumbering)
                            {
                                numberings.Add(new PlannedCellWrite(
                                    newRowIndex + 1, column, string.Empty, PlannedCellWriteKind.Numbering));
                            }
                        }

                        placedInRow++;
                    }
                }
            }

            // 接续模式整次任务不写新的 N/A。
            var plan = new BatchInsertPlan(
                insertions, images, descriptions, numberings, null, mutations, columns, requiresExpansion);
            return BatchInsertPlanResult.Success(plan);
        }

        private static IReadOnlyList<string> CollectContinuationFiles(BatchInsertPlanningInput input)
        {
            var files = new List<string>();
            for (int g = 0; g < input.Groups.Count; g++)
            {
                files.AddRange(input.Groups[g].Files);
            }

            return files;
        }

        /// <summary>
        /// 目标图片行下方的描述行处置方式（发布阻断修复计划 Task 2.2）。
        ///
        /// 旧实现用「没有图片或受保护对象就算描述行」的宽松判断，
        /// 结果既会误判普通下游文字为描述行（随后被覆盖），
        /// 又会在真正缺少描述行时直接拒绝整次接续。
        /// </summary>
        private static ContinuationDescriptionRowDisposition ResolveDescriptionRowDisposition(
            TableRowSnapshot imageRow,
            TableRowSnapshot candidateRow,
            int startColumn,
            int columns)
        {
            if (candidateRow == null)
            {
                // 目标行下面根本没有行：必须新建默认描述行。
                return ContinuationDescriptionRowDisposition.InsertDefault;
            }

            int inspectColumns = Math.Min(columns, candidateRow.ColumnCount);
            if (inspectColumns < 1)
            {
                return ContinuationDescriptionRowDisposition.InsertDefault;
            }

            for (int column = 1; column <= inspectColumns; column++)
            {
                var kind = candidateRow.CellAt(column).Kind;

                // 含图片、合并、不可读或受保护对象的候选行一律不能当描述行。
                if (kind == TableCellContentKind.InlineImage
                    || kind == TableCellContentKind.FloatingImage
                    || kind == TableCellContentKind.Unreadable
                    || kind == TableCellContentKind.Merged
                    || kind == TableCellContentKind.ContentControl
                    || kind == TableCellContentKind.Bookmark
                    || kind == TableCellContentKind.Comment
                    || kind == TableCellContentKind.Revision
                    || kind == TableCellContentKind.NestedTable)
                {
                    return ContinuationDescriptionRowDisposition.InsertDefault;
                }

                bool hasContent = kind != TableCellContentKind.Empty;

                if (column < startColumn)
                {
                    // 前置列：只有「图片行同列确实是图片」时，这里的文本/编号才算它的描述。
                    bool imageRowHasImageHere =
                        imageRow != null
                        && column <= imageRow.ColumnCount
                        && imageRow.CellAt(column).HasImage;
                    if (hasContent && !imageRowHasImageHere)
                    {
                        return ContinuationDescriptionRowDisposition.InsertDefault;
                    }

                    continue;
                }

                // 本次将要写入的列：任何已有内容都说明这是普通下游行，必须新建描述行而不是覆盖它。
                if (hasContent)
                {
                    return ContinuationDescriptionRowDisposition.InsertDefault;
                }
            }

            // 本次要写入的列全空，且前置列没有会因下移而错位的普通内容：可以复用。
            return ContinuationDescriptionRowDisposition.ReuseCompatible;
        }

        /// <summary>
        /// 接续起始行判定。
        ///
        /// 规则：本次将要写入的列（<paramref name="startColumn"/> 到第 N 列）必须都是空白格或纯 N/A 占位；
        /// 起始列左侧如果是图片，说明这是一条已有图片行；左侧出现文字或域则说明光标落在描述行，
        /// 一律拒绝。这样既接受「已有图片行的剩余格」，也接受「整行空白的图片行」，
        /// 同时保证不会覆盖任何已有图片或文字。
        /// </summary>
        private static BatchInsertRejectionCode ValidateContinuationRow(
            TableRowSnapshot row, int startColumn, int columns)
        {
            int inspectColumns = Math.Min(columns, row.ColumnCount);

            for (int column = 1; column <= inspectColumns; column++)
            {
                var cell = row.CellAt(column);
                switch (cell.Kind)
                {
                    case TableCellContentKind.Unreadable:
                        return BatchInsertRejectionCode.TargetUnreadable;
                    case TableCellContentKind.Merged:
                        return BatchInsertRejectionCode.TargetMerged;
                    case TableCellContentKind.ContentControl:
                    case TableCellContentKind.Bookmark:
                    case TableCellContentKind.Comment:
                    case TableCellContentKind.Revision:
                    case TableCellContentKind.NestedTable:
                        return BatchInsertRejectionCode.TargetProtectedObject;
                }
            }

            // 起始列左侧：必须是已有图片，否则光标落在了描述行或标题行。
            for (int column = 1; column < startColumn && column <= inspectColumns; column++)
            {
                var kind = row.CellAt(column).Kind;
                if (kind != TableCellContentKind.InlineImage && kind != TableCellContentKind.FloatingImage)
                {
                    return BatchInsertRejectionCode.TargetRowUnrecognized;
                }
            }

            // 本次将写入的列：只接受空白格与纯文本 N/A 占位。
            for (int column = startColumn; column <= inspectColumns; column++)
            {
                var kind = row.CellAt(column).Kind;
                if (kind == TableCellContentKind.Empty || kind == TableCellContentKind.PureNaPlaceholder)
                {
                    continue;
                }

                if (column == startColumn)
                {
                    switch (kind)
                    {
                        case TableCellContentKind.InlineImage:
                        case TableCellContentKind.FloatingImage:
                            return BatchInsertRejectionCode.TargetHasImage;
                        case TableCellContentKind.Field:
                            // 含域的 N/A 不算可替换占位；接续不得清除域。
                            return BatchInsertRejectionCode.TargetFieldNotPlaceholder;
                        case TableCellContentKind.Text:
                            return BatchInsertRejectionCode.TargetTextNotPlaceholder;
                        default:
                            return BatchInsertRejectionCode.TargetRowUnrecognized;
                    }
                }

                // 起始列右侧仍有内容：写成图片行会覆盖它，因此拒绝而不是跳格。
                return BatchInsertRejectionCode.TargetRowUnrecognized;
            }

            return BatchInsertRejectionCode.None;
        }

        // ---------------------------------------------------------------- 公共部分

        /// <summary>
        /// 列数策略。禁止删列；列数不足时只有闸门通过才允许加列，否则严格匹配。
        /// 返回非 null 表示必须拒绝。
        /// </summary>
        private static BatchInsertPlanResult ResolveColumnPolicy(
            BatchInsertPlanningInput input,
            List<PlannedTableMutation> mutations,
            out bool requiresExpansion)
        {
            requiresExpansion = false;

            int required = input.Options.ImagesPerRow;
            int actual = input.TableColumnCount;
            if (actual < 1)
            {
                // 列数未知时不得猜测；按列数不匹配拒绝，绝不落入「加列」分支。
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.ColumnCountMismatch);
            }

            if (actual > required)
            {
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.ColumnDeleteForbidden);
            }

            if (actual == required)
            {
                return null;
            }

            if (!input.AutoColumnExpansionValidated)
            {
                return BatchInsertPlanResult.Reject(BatchInsertRejectionCode.ColumnCountMismatch);
            }

            requiresExpansion = true;
            mutations.Add(new PlannedTableMutation(
                PlannedTableMutationKind.AddColumns, 0, required - actual));
            return null;
        }

        private static void AddWidthAndCleanUpMutations(
            BatchInsertPlanningInput input, List<PlannedTableMutation> mutations, int targetRow)
        {
            if (!input.TableUsesFixedColumnWidth)
            {
                mutations.Add(new PlannedTableMutation(PlannedTableMutationKind.FixColumnWidth));
            }

            // 旧实现只在起始行第 1 列已有内容时才清理编号；计划保持同一判定，
            // 避免对空行做无意义的编号清理写入。
            TableRowSnapshot targetRowSnapshot;
            bool needsClear = true;
            if (input.TryGetRow(targetRow, out targetRowSnapshot) && targetRowSnapshot.ColumnCount > 0)
            {
                var kind = targetRowSnapshot.CellAt(1).Kind;
                needsClear = kind == TableCellContentKind.Text
                    || kind == TableCellContentKind.Field
                    || kind == TableCellContentKind.InlineImage
                    || kind == TableCellContentKind.FloatingImage;
            }

            if (needsClear)
            {
                mutations.Add(new PlannedTableMutation(PlannedTableMutationKind.ClearNumbering, targetRow));
            }
        }

        private static string BuildDescriptionValue(
            BatchInsertPlanningInput input, BatchInsertPlanningGroup group, int fileIndexWithinGroup)
        {
            switch (input.Options.DescriptionMode)
            {
                case BatchDescriptionMode.FileName:
                    return BuildFileNameDescription(input, group, fileIndexWithinGroup);
                case BatchDescriptionMode.FolderName:
                    return CleanGroupTitle(group != null ? group.Title : string.Empty);
                default:
                    // 手动描述只创建空描述行，由用户后续填写。
                    return string.Empty;
            }
        }

        /// <summary>
        /// 接续模式的描述值：接续只有一个「选择文件」分组，直接按文件路径生成，
        /// 不再经由分组下标查找（接续路径没有分组对象，传 null 会得到空描述）。
        /// </summary>
        private static string BuildContinuationDescriptionValue(
            BatchInsertPlanningInput input, string filePath)
        {
            switch (input.Options.DescriptionMode)
            {
                case BatchDescriptionMode.FileName:
                    return BuildFileNameDescriptionForPath(input, filePath);
                case BatchDescriptionMode.FolderName:
                    // 接续不支持文件夹模式，标题取第一个分组的标题（选择文件模式下为父目录名）。
                    return CleanGroupTitle(input.Groups.Count > 0 ? input.Groups[0].Title : string.Empty);
                default:
                    return string.Empty;
            }
        }

        private static string BuildFileNameDescriptionForPath(
            BatchInsertPlanningInput input, string filePath)
        {
            // 与历史 InsertFileNameDescriptionRow 一致：描述取「去掉扩展名的文件名」。
            string fileName = FileService.GetFileNameWithoutExtension(filePath);
            if (input.Options.RemoveFilenameNumberPrefix)
            {
                fileName = FileService.StripLeadingNumberPrefix(fileName);
            }

            return fileName;
        }

        private static string BuildFileNameDescription(
            BatchInsertPlanningInput input, BatchInsertPlanningGroup group, int fileIndexWithinGroup)
        {
            if (group == null || fileIndexWithinGroup < 0 || fileIndexWithinGroup >= group.Files.Count)
            {
                return string.Empty;
            }

            return BuildFileNameDescriptionForPath(input, group.Files[fileIndexWithinGroup]);
        }

        private static string CleanGroupTitle(string title)
        {
            if (string.IsNullOrEmpty(title))
            {
                return string.Empty;
            }

            return LeadingNumberPattern.Replace(title, string.Empty);
        }
    }
}
