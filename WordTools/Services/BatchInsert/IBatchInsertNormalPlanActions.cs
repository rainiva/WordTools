using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services
{
    /// <summary>
    /// 普通模式计划执行的动作边界（发布阻断修复计划 Task 1.2）。
    ///
    /// 存在的唯一理由是让「编排顺序」可以被真实测试：动作顺序不正确、
    /// 或某个 fatal 动作失败后仍继续写文档，都能被记录型替身直接观测到。
    /// 因此这里的每个方法都必须对应实际工作，不允许做成只返回常量顺序的包装层。
    ///
    /// 返回 false 表示 fatal（结构异常、目标漂移、坐标失效、后置条件失败），
    /// 由 Coordinator 按致命错误处理；单文件插图失败不算 fatal，只记入失败列表后继续。
    /// </summary>
    internal interface IBatchInsertNormalPlanActions
    {
        bool ExecuteStructure(BatchInsertContext context, BatchInsertPlan plan, out string error);

        bool PrepareTargets(BatchInsertContext context, BatchInsertPlan plan, out string error);

        void ExecuteImages(BatchInsertContext context, BatchInsertPlan plan);

        bool WriteDescriptions(BatchInsertContext context, BatchInsertPlan plan, out string error);

        bool WriteNumbering(BatchInsertContext context, BatchInsertPlan plan, out string error);

        bool WriteNaPlaceholders(BatchInsertContext context, BatchInsertPlan plan, out string error);

        bool VerifyPostconditions(BatchInsertContext context, BatchInsertPreparedRun prepared, out string error);
    }
}
