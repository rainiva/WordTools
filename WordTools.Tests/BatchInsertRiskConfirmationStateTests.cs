using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertRiskConfirmationStateTests
    {
        [Fact]
        public void Confirm_stays_disabled_before_three_focused_seconds()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(2999));
            Assert.False(state.CanConfirm);
            state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(1));
            Assert.True(state.CanConfirm);
        }

        [Fact]
        public void Current_row_only_plan_does_not_require_second_confirmation()
        {
            Assert.False(BatchInsertRiskConfirmationState.RequiresConfirmation(
                insertedRowCount: 0, addedColumnCount: 0));
        }

        [Theory]
        [InlineData(1, 0, true)]
        [InlineData(0, 1, true)]
        [InlineData(2, 1, true)]
        [InlineData(0, 0, false)]
        public void Confirmation_is_required_for_row_insertion_or_column_expansion(
            int insertedRowCount, int addedColumnCount, bool expected)
        {
            Assert.Equal(expected, BatchInsertRiskConfirmationState.RequiresConfirmation(
                insertedRowCount, addedColumnCount));
        }

        [Fact]
        public void Primary_button_counts_down_then_becomes_confirm()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));

            Assert.Equal("请阅读以上说明（3）", state.PrimaryButtonText);
            state.AdvanceFocusedTime(TimeSpan.FromSeconds(1));
            Assert.Equal("请阅读以上说明（2）", state.PrimaryButtonText);
            state.AdvanceFocusedTime(TimeSpan.FromSeconds(1));
            Assert.Equal("请阅读以上说明（1）", state.PrimaryButtonText);
            state.AdvanceFocusedTime(TimeSpan.FromSeconds(1));
            Assert.Equal("确认并开始", state.PrimaryButtonText);
        }

        [Fact]
        public void Secondary_button_is_always_available()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));

            Assert.True(state.SecondaryButtonEnabled);
            Assert.Equal("返回检查", state.SecondaryButtonText);
            state.AdvanceFocusedTime(TimeSpan.FromSeconds(10));
            Assert.True(state.SecondaryButtonEnabled);
        }

        [Fact]
        public void Not_advancing_time_while_deactivated_keeps_confirm_disabled()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            state.AdvanceFocusedTime(TimeSpan.FromSeconds(2));

            // 模拟失焦：窗体停止调用 AdvanceFocusedTime，累计时间不再增长。
            Assert.False(state.CanConfirm);
            Assert.Equal(TimeSpan.FromSeconds(2), state.FocusedTime);

            state.AdvanceFocusedTime(TimeSpan.FromSeconds(1));
            Assert.True(state.CanConfirm);
        }

        [Fact]
        public void Zero_or_negative_elapsed_does_not_advance_the_countdown()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            state.AdvanceFocusedTime(TimeSpan.Zero);
            state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(-500));

            Assert.Equal(TimeSpan.Zero, state.FocusedTime);
            Assert.False(state.CanConfirm);
        }

        [Fact]
        public void Zero_required_time_is_immediately_confirmable()
        {
            var state = new BatchInsertRiskConfirmationState(TimeSpan.Zero);

            Assert.True(state.CanConfirm);
            Assert.Equal("确认并开始", state.PrimaryButtonText);
        }

        [Fact]
        public void Negative_required_time_is_rejected()
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(-1)));
        }

        [Fact]
        public void Requires_confirmation_follows_the_risk_summary()
        {
            var plan = new WordTools.Services.BatchInsert.Planning.BatchInsertPlan(
                new[] { new WordTools.Services.BatchInsert.Planning.PlannedRowInsertion(5, WordTools.Services.BatchInsert.Planning.PlannedRowKind.ImageRow) },
                null, null, null, null, null, 2, false);

            var risky = BatchInsertRiskSummary.FromPlan(plan, 4, 1, true, 2);
            Assert.True(BatchInsertRiskConfirmationState.RequiresConfirmation(risky));

            var plain = BatchInsertRiskSummary.FromPlan(null, 4, 1, false, 2);
            Assert.False(BatchInsertRiskConfirmationState.RequiresConfirmation(plain));
            Assert.False(BatchInsertRiskConfirmationState.RequiresConfirmation((BatchInsertRiskSummary)null));
        }
    }
}
