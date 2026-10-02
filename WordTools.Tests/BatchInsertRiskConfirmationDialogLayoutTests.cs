using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Services;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 高风险确认框的回归门禁。对应两个已发生的真实缺陷：
    /// 1) 倒计时卡在「请阅读以上说明（3）」永不前进；
    /// 2) 正文最后一行被标签高度裁掉、主按钮装不下倒计时文案。
    ///
    /// 这里刻意走真实窗体（Timer + 真实焦点），而不是纯状态机：
    /// 状态机单测无法发现「窗体判据写错导致 Timer 第一次 Tick 就自我停表」。
    ///
    /// 必须与其它显示顶层窗体的测试串行：并行时前台激活会被抢走，倒计时中途停表，
    /// 产生与产品无关的假失败。原因见 <see cref="WinFormsUiCollection"/>。
    ///
    /// 全部用例真实 <c>Show()</c> 对话框且依赖前台焦点/消息泵，属显式 UI 验收组
    /// （<c>WORDTOOLS_UI_TESTS=1</c> 才执行），默认套件由 <c>NoUnexpectedPluginUiTests</c> 门禁挡下；
    /// 精确时间边界由 BatchInsertRiskConfirmationClockTests 使用 fake clock 验证；
    /// 本组仍保留真实激活、焦点事件与消息泵的集成验收。
    /// </summary>
    [Collection(WinFormsUiCollection.Name)]
    public sealed class BatchInsertRiskConfirmationDialogLayoutTests
    {
        private static BatchInsertRiskSummary Summary()
        {
            return BatchInsertRiskSummary.FromPlan(
                plan: null,
                startRow: 24,
                startColumn: 2,
                isContinuation: false);
        }

        /// <summary>
        /// 真实焦点才是倒计时的驱动条件。对话框打开后焦点在主按钮上，
        /// 窗体的 <c>Focused</c> 为 false 而 <c>ContainsFocus</c> 为 true；
        /// 窗体若用 Focused 判定，Timer 会在第一次 Tick 就停表。
        /// </summary>
        [PluginUiFact]
        public void Dialog_reports_contained_focus_so_the_countdown_can_advance()
        {
            using (var dialog = new BatchInsertRiskConfirmationDialog(Summary()))
            {
                dialog.Show();
                Pump(TimeSpan.FromMilliseconds(300));

                Assert.True(dialog.ContainsFocus, "对话框打开后必须持有焦点，否则倒计时永远不会推进");

                dialog.Close();
            }
        }

        /// <summary>
        /// 真实消息循环下走完 3 秒：主按钮必须从倒计时文案翻到「确认并开始」。
        /// 这条断言在修复前必然失败（FocusedTime 恒为 0）。
        /// </summary>
        [PluginUiFact]
        public void Primary_button_becomes_confirmable_after_three_seconds_of_focus()
        {
            using (var dialog = new BatchInsertRiskConfirmationDialog(Summary()))
            {
                var primary = (Button)dialog.Controls["btnRiskConfirm"];

                dialog.Show();
                Pump(TimeSpan.FromSeconds(4), stopWhen: () => dialog.CanConfirm);

                Assert.True(
                    dialog.CanConfirm,
                    "焦点保持 4 秒后主按钮仍不可用；倒计时没有推进。FocusedTime=" + dialog.FocusedTime);
                Assert.Equal("确认并开始", primary.Text);
                Assert.True(primary.Enabled);

                dialog.Close();
            }
        }

        /// <summary>
        /// 正文必须是 AutoSize（高度由 WinForms 按当前 DPI 的真实折行算出），
        /// 且按钮要装得下最宽文案。
        ///
        /// 这里刻意不断言「正文高度 >= 手工 MeasureText 的结果」：那等于用同一套
        /// 测量逻辑再算一遍，恰恰是上一轮在高 DPI 上误判的根源。改为锁定 DPI 安全的实现方式。
        /// </summary>
        [PluginUiFact]
        public void Body_label_autosizes_and_buttons_fit_their_widest_text()
        {
            using (var dialog = new BatchInsertRiskConfirmationDialog(Summary()))
            {
                dialog.Show();
                Pump(TimeSpan.FromMilliseconds(200));

                var body = (Label)dialog.Controls["lblRiskBody"];
                var primary = (Button)dialog.Controls["btnRiskConfirm"];
                var secondary = (Button)dialog.Controls["btnRiskBack"];

                Assert.True(body.AutoSize, "正文必须 AutoSize，否则高 DPI 下会被裁成半句");
                Assert.True(body.MaximumSize.Width > 0, "正文必须限制宽度，否则窗口会被长文案横向撑开");
                Assert.True(body.Height > 0, "正文高度未落地");

                AssertButtonFits(primary);
                AssertButtonFits(secondary);

                // 所有控件都必须落在客户区内（按钮贴右边缘时最容易越界）。
                foreach (Control control in Flatten(dialog))
                {
                    if (!control.Visible || control.Height <= 2)
                    {
                        continue;
                    }

                    Assert.True(
                        control.Right <= dialog.ClientSize.Width,
                        control.Name + " 越过右边界：" + control.Right + " > " + dialog.ClientSize.Width);
                    Assert.True(
                        control.Bottom <= dialog.ClientSize.Height,
                        control.Name + " 越过下边界：" + control.Bottom + " > " + dialog.ClientSize.Height);
                }

                dialog.Close();
            }
        }

        private static void AssertButtonFits(Button button)
        {
            int neededWidth = TextRenderer.MeasureText(
                button.Text,
                button.Font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding).Width;

            // 按钮宽度 = 文案实测宽度 + 左右留白，因此必须明显宽于文案本身。
            Assert.True(
                button.Width > neededWidth + 8,
                button.Name + " 文字被截断：文案 " + neededWidth + "px，按钮只有 " + button.Width + "px");
        }

        private static IEnumerable<Control> Flatten(Control root)
        {
            foreach (Control child in root.Controls)
            {
                yield return child;

                foreach (var nested in Flatten(child))
                {
                    yield return nested;
                }
            }
        }

        private static void Pump(TimeSpan duration, Func<bool> stopWhen = null)
        {
            var deadline = DateTime.UtcNow + duration;
            while (DateTime.UtcNow < deadline)
            {
                Application.DoEvents();
                System.Threading.Thread.Sleep(10);

                if (stopWhen != null && stopWhen())
                {
                    return;
                }
            }
        }
    }
}
