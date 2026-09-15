using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 确认框的主按钮是「倒计时 → 可确认」的唯一入口：
    /// 文案、可用状态与辅助功能名称必须来自同一个状态机，
    /// 否则屏幕阅读器与 UIA 自动化读到的状态会和真实可点击状态不一致。
    /// </summary>
    public sealed class BatchInsertRiskConfirmationDialogAccessibilityTests
    {
        private static BatchInsertRiskSummary ContinuationSummary()
        {
            return BatchInsertRiskSummary.FromPlan(
                plan: null,
                startRow: 4,
                startColumn: 2,
                isContinuation: true,
                currentColumnCount: 2);
        }

        [Fact]
        public void Primary_button_starts_disabled_with_countdown_text_and_matching_accessible_name()
        {
            using (var dialog = new BatchInsertRiskConfirmationDialog(ContinuationSummary()))
            {
                var primaryControl = dialog.Controls["btnRiskConfirm"];
                var secondaryControl = dialog.Controls["btnRiskBack"];
                Assert.IsType<Button>(primaryControl);
                Assert.IsType<Button>(secondaryControl);

                var primary = (Button)primaryControl;
                var secondary = (Button)secondaryControl;

                Assert.False(primary.Enabled);
                Assert.Equal("请阅读以上说明（3）", primary.Text);
                Assert.Equal(primary.Text, primary.AccessibleName);
                Assert.Equal("风险确认主按钮", primary.AccessibleDescription);

                // 次按钮始终可用，用户随时可以返回检查。
                Assert.True(secondary.Enabled);
                Assert.Equal("返回检查", secondary.Text);
            }
        }
    }
}
