using WordTools.Services.Abstractions;

namespace WordTools.Services.Adapters
{
    /// <summary>
    /// 自动化用的风险确认替身：显式注入确认结果并记录「是否被询问过」与摘要。
    ///
    /// 生产默认是「服务缺失即拒绝」，因此 headless / direct 自动化必须显式注入本替身，
    /// 并且应当断言 <see cref="WasAsked"/> 与摘要内容，而不是让替身默默接受。
    /// 真实用户确认对话框由窗体实现，不走这里。
    /// </summary>
    public sealed class CapturingRiskConfirmationService : IBatchInsertRiskConfirmationService
    {
        public CapturingRiskConfirmationService()
            : this(true)
        {
        }

        public CapturingRiskConfirmationService(bool result)
        {
            Result = result;
        }

        /// <summary>本次替身返回给调用方的确认结果。</summary>
        public bool Result { get; set; }

        /// <summary>是否真的被询问过（用于证明高风险计划确实要求了二次确认）。</summary>
        public bool WasAsked { get; private set; }

        /// <summary>最近一次被询问的摘要。</summary>
        public BatchInsertRiskSummary LastSummary { get; private set; }

        public int AskCount { get; private set; }

        public bool Confirm(BatchInsertRiskSummary summary)
        {
            WasAsked = true;
            AskCount++;
            LastSummary = summary;
            return Result;
        }
    }
}
