using System;
using System.Collections.Generic;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;

namespace WordTools.Services.BatchInsert
{
    /// <summary>
    /// 批量插图的「写前准备」边界（发布阻断修复计划 Task 1.1）。
    ///
    /// 固定顺序（任何一步失败都返回 false 且不产生任何写入）：
    /// 1. 校验全部图片文件；
    /// 2. 只读读取目标表与计划所需行（<see cref="IBatchInsertPlanPreparationSource"/> 没有写方法）；
    /// 3. 只读判定目标图片行的列形（三态）；不匹配或无法判定即终止；
    /// 4. 构造分组与 <see cref="BatchInsertPlanningInput"/>；
    /// 5. 调用纯计划器 <see cref="BatchInsertPlanner.CreatePlan"/>。
    ///
    /// 列形策略来自 <see cref="BatchInsertExecutionPolicy"/>：调用点不得写死任何能力开关，
    /// 也不存在「允许自动扩列」这一档。
    /// </summary>
    internal sealed class BatchInsertPlanPreparationService
    {
        private readonly IBatchInsertPlanPreparationSource _source;

        internal BatchInsertPlanPreparationService(IBatchInsertPlanPreparationSource source)
        {
            _source = source ?? throw new ArgumentNullException(nameof(source));
        }

        internal bool TryPrepare(
            BatchInsertRequest request,
            BatchInsertTargetIdentity target,
            BatchInsertExecutionPolicy executionPolicy,
            out BatchInsertPreparedRun prepared,
            out string error)
        {
            BatchInsertColumnAction columnAction;
            return TryPrepare(request, target, executionPolicy, out prepared, out error, out columnAction);
        }

        /// <summary>
        /// 与上一个重载相同，但即使失败也返回本次的列形动作，
        /// 让调用方能把真实的列策略写进审计结论（拒绝路径同样要可审计）。
        /// </summary>
        internal bool TryPrepare(
            BatchInsertRequest request,
            BatchInsertTargetIdentity target,
            BatchInsertExecutionPolicy executionPolicy,
            out BatchInsertPreparedRun prepared,
            out string error,
            out BatchInsertColumnAction columnAction)
        {
            prepared = null;
            error = null;
            columnAction = BatchInsertColumnAction.Keep;

            if (request == null)
            {
                error = "请求为空，未做任何修改。";
                return false;
            }

            if (target == null)
            {
                error = "目标表格不可用，未做任何修改。";
                return false;
            }

            var options = request.Options;
            var policy = executionPolicy ?? new BatchInsertExecutionPolicy();

            // 1) 文件有效性：磁盘校验必须在任何 Word 读取之前完成。
            var invalidFiles = new List<(string fileName, string errorReason)>();
            var groups = new List<BatchInsertPlanningGroup>();
            var validFileCount = 0;
            for (var index = 0; index < request.Groups.Count; index++)
            {
                var group = request.Groups[index];
                if (group == null || group.Files == null || group.Files.Length == 0)
                {
                    continue;
                }

                var validFiles = FileService.BatchValidateImageFiles(group.Files, invalidFiles);
                validFileCount += validFiles.Count;
                groups.Add(new BatchInsertPlanningGroup(group.Title, validFiles, group.CreateTitleRow));
            }

            if (validFileCount == 0)
            {
                error = "没有可用的图片文件，未做任何修改。";
                return false;
            }

            // 2) 只读快照；失败即拒绝，绝不猜测。
            BatchInsertPreparationSnapshot snapshot;
            string readError;
            if (!_source.TryRead(target, options, out snapshot, out readError) || snapshot == null)
            {
                // 失败读取的审计绝不能默认成 Keep：拒绝路径必须写出真实的列策略结论。
                columnAction = BatchInsertColumnAction.RejectUndetermined;
                error = string.IsNullOrWhiteSpace(readError)
                    ? "无法读取目标行状态，已停止且未做任何修改。"
                    : readError;
                return false;
            }

            // 3) 列形判定：普通与接续都在 Planner 之前完成（Task 6.2 Step 3）。
            //    不匹配与无法判定都在这里终止，执行器与接续执行器都不会被调用。
            var columnShape = snapshot.ColumnShape;
            columnAction = policy.ResolveColumnAction(columnShape.Status);
            if (columnAction != BatchInsertColumnAction.Keep)
            {
                error = DescribeColumnAction(columnAction, columnShape, options.ImagesPerRow);
                return false;
            }

            // 4) 纯计划。接续模式按规格不得改变列宽，因此对计划器始终声明「已固定列宽」。
            var tableUsesFixedColumnWidth = options.ContinueFromCursor
                || snapshot.TableUsesFixedColumnWidth;

            var planningInput = new BatchInsertPlanningInput(
                options,
                target,
                snapshot.Rows,
                groups,
                columnShape.Status,
                tableUsesFixedColumnWidth);

            var planResult = BatchInsertPlanner.CreatePlan(planningInput);
            if (!planResult.IsSuccess)
            {
                error = planResult.Message;
                return false;
            }

            prepared = new BatchInsertPreparedRun(
                planResult.Plan,
                groups,
                invalidFiles,
                columnShape,
                columnAction);
            return true;
        }

        /// <summary>
        /// 列形终止提示。必须说人话：发生了什么、为什么停止、用户下一步做什么、
        /// 以及「文档未被修改」；不得出现 COM、策略、指纹、事务等内部术语。
        /// </summary>
        private static string DescribeColumnAction(
            BatchInsertColumnAction action,
            TableColumnShapeSnapshot shape,
            int requestedColumns)
        {
            if (action == BatchInsertColumnAction.RejectUndetermined)
            {
                return "无法安全确认当前图片行有几列，可能存在合并单元格或复杂表格结构。"
                    + "为避免改乱表格，本次没有插入图片。请把光标放到普通、未合并的图片行后重试。";
            }

            return string.Format(
                "当前图片行有 {0} 列，但“每行图片数”设置为 {1}。程序不会自动修改表格列数。"
                + "请先调整表格或修改“每行图片数”，然后重试。文档未被修改。",
                shape.ActualColumnCount ?? 0,
                requestedColumns);
        }
    }
}
