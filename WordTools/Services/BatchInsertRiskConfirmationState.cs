using System;

namespace WordTools.Services
{
    /// <summary>
    /// 高风险结构变更确认的纯状态机。
    ///
    /// 设计要点（规格 B-05）：
    /// - 主按钮必须在确认框累计保持前台激活达到阈值后才可用；失焦期间不计入。
    /// - 时间由窗体短周期 Timer 在窗口激活时通过 <see cref="AdvanceFocusedTime"/> 推进，
    ///   测试通过推进虚拟 elapsed 验证，不使用真实 Sleep。
    /// - 「返回检查」始终可用，因此本类型只描述主按钮状态。
    /// </summary>
    public sealed class BatchInsertRiskConfirmationState
    {
        private readonly TimeSpan _requiredFocusedTime;
        private TimeSpan _focusedTime;

        public BatchInsertRiskConfirmationState(TimeSpan requiredFocusedTime)
        {
            if (requiredFocusedTime < TimeSpan.Zero)
            {
                throw new ArgumentOutOfRangeException(nameof(requiredFocusedTime));
            }

            _requiredFocusedTime = requiredFocusedTime;
        }

        public TimeSpan RequiredFocusedTime => _requiredFocusedTime;

        /// <summary>累计前台激活时间。</summary>
        public TimeSpan FocusedTime => _focusedTime;

        /// <summary>剩余需要的整秒数；0 表示已满足。</summary>
        public int SecondsRemaining
        {
            get
            {
                var remaining = _requiredFocusedTime - _focusedTime;
                if (remaining <= TimeSpan.Zero)
                {
                    return 0;
                }

                return (int)Math.Ceiling(remaining.TotalSeconds);
            }
        }

        public bool CanConfirm => SecondsRemaining == 0;

        /// <summary>主按钮文案：倒计时期间显示剩余秒数，读满后变为可确认。</summary>
        public string PrimaryButtonText
        {
            get
            {
                return CanConfirm
                    ? "确认并开始"
                    : string.Format("请阅读以上说明（{0}）", SecondsRemaining);
            }
        }

        /// <summary>次按钮始终可用。</summary>
        public string SecondaryButtonText => "返回检查";

        public bool SecondaryButtonEnabled => true;

        /// <summary>
        /// 累加一次前台激活时长。只有窗口处于激活状态时调用方才会调用本方法，
        /// 因此失焦时间天然不计入。
        /// </summary>
        public void AdvanceFocusedTime(TimeSpan elapsed)
        {
            if (elapsed <= TimeSpan.Zero)
            {
                return;
            }

            _focusedTime += elapsed;
        }

        /// <summary>
        /// 只有计划需要新增行时才要求二次确认。
        ///
        /// 2026-09-16 列数边界变更后不再存在「加列」这一结构动作，因此这里没有列数参数：
        /// 留着它会让「确认后改列数」这条已被删除的路径重新变得看起来可行。
        /// </summary>
        public static bool RequiresConfirmation(int insertedRowCount)
        {
            return insertedRowCount > 0;
        }

        public static bool RequiresConfirmation(BatchInsertRiskSummary summary)
        {
            return summary != null && summary.RequiresConfirmation;
        }
    }
}
