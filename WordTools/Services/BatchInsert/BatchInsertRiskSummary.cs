using WordTools.Services.BatchInsert.Planning;

namespace WordTools.Services
{
    /// <summary>
    /// 高风险结构变更摘要。只有计划需要中间插行或自动加列时才携带确认要求；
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
            int insertedDescriptionRowCount,
            int addedColumnCount,
            int currentColumnCount,
            int targetColumnCount)
        {
            IsContinuation = isContinuation;
            StartRow = startRow;
            StartColumn = startColumn;
            ImageCount = imageCount;
            InsertedImageRowCount = insertedImageRowCount;
            InsertedDescriptionRowCount = insertedDescriptionRowCount;
            AddedColumnCount = addedColumnCount;
            CurrentColumnCount = currentColumnCount;
            TargetColumnCount = targetColumnCount;
        }

        /// <summary>执行模式：接续模式与普通模式的确认文案与取消语义不同。</summary>
        public bool IsContinuation { get; }

        public int StartRow { get; }

        public int StartColumn { get; }

        public int ImageCount { get; }

        public int InsertedImageRowCount { get; }

        public int InsertedDescriptionRowCount { get; }

        public int AddedColumnCount { get; }

        public int CurrentColumnCount { get; }

        public int TargetColumnCount { get; }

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
            bool isContinuation,
            int currentColumnCount)
        {
            // Phase 6 之后不存在加列动作，列差恒为 0；字段保留是因为确认框文案仍按它分支，
            // 该分支与文案的删除属于 Phase 8.2（本阶段只保证风险判定不再把列差算作风险）。
            return new BatchInsertRiskSummary(
                isContinuation,
                startRow,
                startColumn,
                plan?.Images?.Count ?? 0,
                plan?.InsertedImageRowCount ?? 0,
                plan?.InsertedDescriptionRowCount ?? 0,
                addedColumnCount: 0,
                currentColumnCount,
                plan?.RequiredColumnCount ?? currentColumnCount);
        }
    }
}
