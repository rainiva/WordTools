using System;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services
{
    /// <summary>
    /// 普通模式计划执行器。
    ///
    /// 与接续执行器的共同点：只按 <see cref="BatchInsertPlan"/> 给出的坐标写入，
    /// 不搜索「下一个可覆盖行」、不自行决定列数、不重新校验文件。
    ///
    /// 与接续执行器的差别只留在动作实现里：普通模式保留历史覆盖语义
    /// （计划格允许覆盖已有文本/图片/域），接续模式只接受空白格与纯文本 N/A。
    ///
    /// 顺序固定为：结构 → 目标格准备 → 图片 → 描述 → 编号 → N/A 占位 → 后置条件。
    /// 任何一个返回 false 的动作都会立即短路，后续动作不再执行。
    /// </summary>
    internal sealed class BatchInsertNormalExecutor
    {
        private readonly IBatchInsertNormalPlanActions _actions;

        internal BatchInsertNormalExecutor(IBatchInsertNormalPlanActions actions)
        {
            _actions = actions ?? throw new ArgumentNullException(nameof(actions));
        }

        internal bool Execute(
            BatchInsertContext context,
            BatchInsertPreparedRun prepared,
            out string fatalError)
        {
            fatalError = null;

            if (context == null)
            {
                fatalError = "执行上下文为空";
                return false;
            }

            if (prepared == null || prepared.Plan == null)
            {
                fatalError = "放置计划为空";
                return false;
            }

            var plan = prepared.Plan;

            using (context.Diagnostics?.Measure("phase.structure"))
                if (!_actions.ExecuteStructure(context, plan, out fatalError)) return false;

            using (context.Diagnostics?.Measure("phase.prepare_targets"))
                if (!_actions.PrepareTargets(context, plan, out fatalError)) return false;

            using (context.Diagnostics?.Measure("phase.images"))
                _actions.ExecuteImages(context, plan);

            using (context.Diagnostics?.Measure("phase.descriptions"))
                if (!_actions.WriteDescriptions(context, plan, out fatalError)) return false;

            using (context.Diagnostics?.Measure("phase.numbering"))
                if (!_actions.WriteNumbering(context, plan, out fatalError)) return false;

            using (context.Diagnostics?.Measure("phase.na_placeholders"))
                if (!_actions.WriteNaPlaceholders(context, plan, out fatalError)) return false;

            using (context.Diagnostics?.Measure("phase.postconditions"))
                return _actions.VerifyPostconditions(context, prepared, out fatalError);
        }
    }
}
