using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services
{
    /// <summary>
    /// 高风险结构变更摘要。只有计划需要插入新行时才携带确认要求；
    /// 仅填充当前行剩余格不产生第二次确认。
    ///
    /// 该类型是 Coordinator 与确认服务之间的数据边界，不属于窗体视觉逻辑。
    /// </summary>
    public sealed class BatchInsertRiskSummary
    {
        internal BatchInsertRiskSummary(
            bool isContinuation,
            int startRow,
            int startColumn,
            int imageCount,
            int insertedImageRowCount,
            int insertedDescriptionRowCount)
        {
            IsContinuation = isContinuation;
            StartRow = startRow;
            StartColumn = startColumn;
            ImageCount = imageCount;
            InsertedImageRowCount = insertedImageRowCount;
            InsertedDescriptionRowCount = insertedDescriptionRowCount;
        }

        /// <summary>执行模式：接续模式与普通模式的确认文案与取消语义不同。</summary>
        public bool IsContinuation { get; }

        public int StartRow { get; }

        public int StartColumn { get; }

        public int ImageCount { get; }

        public int InsertedImageRowCount { get; }

        public int InsertedDescriptionRowCount { get; }

        public int InsertedRowCount => InsertedImageRowCount + InsertedDescriptionRowCount;

        /// <summary>只有计划需要插行时才要求二次确认；列数变化已不再是可能的结构动作。</summary>
        public bool RequiresConfirmation => RequiresConfirmationFor(InsertedRowCount);

        internal static bool RequiresConfirmationFor(int insertedRowCount)
        {
            return insertedRowCount > 0;
        }

        /// <summary>
        /// 从放置计划生成摘要。只接收标量起点，保持本类型与 COM 目标解耦，便于 headless 测试。
        /// </summary>
        internal static BatchInsertRiskSummary FromPlan(
            BatchInsertPlan plan,
            int startRow,
            int startColumn,
            bool isContinuation)
        {
            return new BatchInsertRiskSummary(
                isContinuation,
                startRow,
                startColumn,
                plan?.Images?.Count ?? 0,
                plan?.InsertedImageRowCount ?? 0,
                plan?.InsertedDescriptionRowCount ?? 0);
        }
    }
}
