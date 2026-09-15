namespace WordTools.Services.Abstractions
{
    /// <summary>
    /// 高风险结构变更的用户确认边界。
    ///
    /// 确认是 Coordinator 的服务边界，不是只存在于窗体的视觉逻辑：
    /// 服务缺失或返回 false 时一律拒绝执行，并保持文档不变。
    /// </summary>
    public interface IBatchInsertRiskConfirmationService
    {
        /// <summary>返回 true 表示用户确认开始；false 表示放弃本次操作。</summary>
        bool Confirm(BatchInsertRiskSummary summary);
    }
}
