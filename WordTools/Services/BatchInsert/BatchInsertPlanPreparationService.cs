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
    /// 3. 构造分组与 <see cref="BatchInsertPlanningInput"/>；
    /// 4. 调用纯计划器 <see cref="BatchInsertPlanner.CreatePlan"/>。
    ///
    /// 能力开关只来自 <see cref="BatchInsertExecutionPolicy"/>：
    /// <c>autoColumnExpansionValidated</c> 不允许在调用点写死字面量。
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
            prepared = null;
            error = null;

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
            var policy = executionPolicy ?? new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: false);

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
                error = string.IsNullOrWhiteSpace(readError)
                    ? "无法读取目标行状态，已停止且未做任何修改。"
                    : readError;
                return false;
            }

            // 3) 纯计划。接续模式按规格不得改变列宽，因此对计划器始终声明「已固定列宽」。
            var tableUsesFixedColumnWidth = options.ContinueFromCursor
                || snapshot.TableUsesFixedColumnWidth;

            var planningInput = new BatchInsertPlanningInput(
                options,
                target,
                snapshot.Rows,
                groups,
                snapshot.TableColumnCount,
                tableUsesFixedColumnWidth,
                autoColumnExpansionValidated: policy.AutoColumnExpansionEnabled);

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
                snapshot.TableColumnCount,
                policy.ResolveColumnAction(snapshot.TableColumnCount, options.ImagesPerRow));
            return true;
        }
    }
}
