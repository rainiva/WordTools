using System;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using WordTools.Services;

namespace WordTools.Forms
{
    /// <summary>
    /// 高风险表格结构变更的二次确认对话框。
    ///
    /// 行为约束（规格 B-05）：
    /// - 主按钮必须在窗口**累计保持前台激活**至少 3 秒后才可用；失焦期间暂停累计。
    /// - 次按钮「返回检查」始终可用，用户随时可以退出。
    /// - 主按钮文案依次显示剩余秒数，读满后变为「确认并开始」。
    /// - 倒计时状态由纯状态机 <see cref="BatchInsertRiskConfirmationState"/> 承载，
    ///   窗体按焦点事件采样单调时钟，Timer 只负责刷新，阻塞消息泵不会丢失已保持焦点的时长。
    /// - 接续模式与普通模式的正文语义不同：普通模式不得承诺「不覆盖」或「撤销本次接续」。
    /// - 版式（窗口尺寸、正文高度、按钮宽度）全部由实测文本尺寸推导：
    ///   固定像素 + 字体差异会把正文裁成半句、把倒计时按钮裁成「请阅读以上」。
    /// </summary>
    public sealed class BatchInsertRiskConfirmationDialog : Form
    {
        private const int TimerIntervalMs = 100;

        /// <summary>正文与标题的左右内边距。</summary>
        private const int HorizontalPadding = 20;

        /// <summary>按钮高度。</summary>
        private const int ButtonHeight = 34;

        /// <summary>按钮之间的距离，以及按钮到窗体右边距。</summary>
        private const int ButtonGap = 8;

        /// <summary>按钮文字左右留白，用于把文案宽度换算成按钮宽度。</summary>
        private const int ButtonTextPadding = 24;

        /// <summary>窗口客户区宽度。正文在此宽度内自动折行，窗口不随长文案横向膨胀。</summary>
        private const int ClientWidth = 560;

        /// <summary>标题顶边距、标题与正文、正文与按钮、按钮与底边的垂直间距。</summary>
        private const int TitleTop = 18;
        private const int TitleBodyGap = 8;
        private const int BodyButtonsGap = 14;
        private const int ButtonsBottomMargin = 20;

        /// <summary>窗体高度的保守下界；正文折行更多时自动变高，不会截断。</summary>
        private const int MinimumClientHeight = 300;

        private static readonly TimeSpan RequiredFocusedTime = TimeSpan.FromSeconds(3);

        /// <summary>
        /// 主按钮的最宽文案。倒计时文案比就绪文案长，按钮宽度必须按最宽的那个算，
        /// 否则会出现「请阅读以上…」被按钮右边界裁掉、用户只看到半句话的情况。
        /// </summary>
        private static readonly string WidestPrimaryButtonText =
            string.Format("请阅读以上说明（{0}）", (int)Math.Ceiling(RequiredFocusedTime.TotalSeconds));

        private readonly BatchInsertRiskConfirmationState _state;
        private readonly FocusedConfirmationCountdown _countdown;
        private readonly BatchInsertRiskSummary _summary;
        // 显式限定：测试工程启用了隐式 using，System.Threading.Timer 会造成二义性。
        private readonly System.Windows.Forms.Timer _timer;
        private Button _primaryButton;
        private Button _secondaryButton;
        private Font _titleFont;
        private Font _bodyFont;

        public BatchInsertRiskConfirmationDialog(BatchInsertRiskSummary summary)
            : this(summary, new StopwatchMonotonicClock())
        {
        }

        internal BatchInsertRiskConfirmationDialog(BatchInsertRiskSummary summary, IMonotonicClock clock)
        {
            _summary = summary ?? throw new ArgumentNullException(nameof(summary));
            _state = new BatchInsertRiskConfirmationState(RequiredFocusedTime);
            _countdown = new FocusedConfirmationCountdown(_state, clock);
            _timer = new System.Windows.Forms.Timer { Interval = TimerIntervalMs };

            InitializeComponent();
        }

        /// <summary>当前累计前台激活时长（供自动化断言读取）。</summary>
        public TimeSpan FocusedTime => _state.FocusedTime;

        /// <summary>主按钮当前是否可用。</summary>
        public bool CanConfirm => _state.CanConfirm;

        /// <summary>
        /// 版式交给 WinForms 自己量，不在本文件里用固定像素猜尺寸。
        ///
        /// 历史缺陷（两轮）：第一轮写死 560×300 + 固定高 150 的正文，正文第 4 行被裁成半句；
        /// 第二轮改成自行 MeasureText 推算，但在高 DPI 机器上「测量时的可用宽度」与
        /// 「实际渲染的折行宽度」不一致，正文和按钮文字依然被截断。
        ///
        /// 现在改为：正文标签 AutoSize + 固定最大宽度（由 WinForms 用当前 DPI 的真实字体折行），
        /// 按钮用 PreferredSize 定宽（按最宽文案），窗体高度在 OnShown 里按实测排版结算。
        /// 这样任何 DPI、字体回退或字体替换下都不会出现半截文字。
        /// </summary>
        private void InitializeComponent()
        {
            SuspendLayout();

            AutoScaleMode = AutoScaleMode.Font;
            Text = "请确认表格调整";
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = false;
            MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowInTaskbar = false;
            TopMost = true;

            _titleFont = new Font(Font.FontFamily, 11.5F, FontStyle.Bold);
            _bodyFont = new Font(Font.FontFamily, 9.5F, FontStyle.Regular);

            string bodyText = BuildBodyText(_summary);
            int bodyWidth = ClientWidth - HorizontalPadding * 2;

            // 高度先给保守下界，OnShown 再按实际折行结算（标签 AutoSize 后高度才是准的）。
            ClientSize = new Size(ClientWidth, MinimumClientHeight);

            var lblTitle = new Label
            {
                Name = "lblRiskTitle",
                AccessibleName = "风险提示标题",
                Text = "这次操作会调整表格",
                Location = new Point(HorizontalPadding, TitleTop),
                AutoSize = true,
                Font = _titleFont,
                ForeColor = Color.FromArgb(150, 60, 20),
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblTitle);

            var lblBody = new Label
            {
                Name = "lblRiskBody",
                AccessibleName = "风险提示正文",
                Text = bodyText,
                Location = new Point(HorizontalPadding, TitleTop + lblTitle.PreferredHeight + TitleBodyGap),
                // 关键：AutoSize 让 WinForms 按当前 DPI 的真实字体折行算高度；
                // 固定最大宽度保证正文只纵向增长，不把窗口横向撑开。
                AutoSize = true,
                MaximumSize = new Size(bodyWidth, 0),
                Font = _bodyFont,
                ForeColor = Color.FromArgb(60, 60, 60),
                TextAlign = ContentAlignment.TopLeft
            };
            Controls.Add(lblBody);

            // 按钮宽度按最宽文案定；主按钮文案在倒计时期间只会变短，不会变长，
            // 因此按最宽的那一条定宽即可，整个倒计时过程都不会被截断。
            int primaryWidth = MeasureButtonWidth(WidestPrimaryButtonText, Font);
            int secondaryWidth = MeasureButtonWidth(_state.SecondaryButtonText, Font);

            // 先加次按钮、后加主按钮：主按钮是默认焦点与主操作，应在两者重叠时压在最上层。
            _secondaryButton = new Button
            {
                Name = "btnRiskBack",
                AccessibleName = "返回检查",
                Text = _state.SecondaryButtonText,
                Size = new Size(secondaryWidth, ButtonHeight),
                Enabled = _state.SecondaryButtonEnabled,
                DialogResult = DialogResult.Cancel
            };
            Controls.Add(_secondaryButton);

            _primaryButton = new Button
            {
                Name = "btnRiskConfirm",
                // 辅助功能名称跟随主按钮文案，屏幕阅读器才能读出倒计时与可确认状态；
                // 固定语义放在 AccessibleDescription 里，避免两者互相覆盖。
                AccessibleName = _state.PrimaryButtonText,
                AccessibleDescription = "风险确认主按钮",
                Text = _state.PrimaryButtonText,
                Size = new Size(primaryWidth, ButtonHeight),
                Enabled = _state.CanConfirm,
                DialogResult = DialogResult.None
            };
            _primaryButton.Click += PrimaryButton_Click;
            Controls.Add(_primaryButton);

            // 正文在 OnShown 里才定高，这里用 Anchor 把按钮钉在右下角，
            // 正文变高时按钮自动随之下移，不需要再手工重排。
            _primaryButton.Anchor = AnchorStyles.Right | AnchorStyles.Bottom;
            _secondaryButton.Anchor = AnchorStyles.Right | AnchorStyles.Bottom;

            LayoutRiskDialog(lblBody, lblTitle);

            AcceptButton = _primaryButton;
            CancelButton = _secondaryButton;

            _timer.Tick += Timer_Tick;
            // 只在窗口真正被激活时起表、失焦即停表：这就是「累计前台时间」的实现，
            // 失焦期间的时间天然不计入倒计时。
            Activated += (sender, args) => { _countdown.SetFocused(true); _timer.Start(); };
            Deactivate += (sender, args) => { _countdown.SetFocused(false); _timer.Stop(); RefreshPrimaryButton(); };
            FormClosed += (sender, args) => { _countdown.SetFocused(false); _timer.Stop(); };

            ResumeLayout(false);
        }

        /// <summary>
        /// 按「标题实测高 + 正文实测高」结算窗体高度并把按钮摆到正文下方，
        /// 去掉固定高度留下的空白，同时保证正文一行都不被裁掉。
        /// </summary>
        private void LayoutRiskDialog(Label body, Label title)
        {
            SuspendLayout();

            int bodyTop = TitleTop + title.PreferredHeight + TitleBodyGap;
            body.Location = new Point(HorizontalPadding, bodyTop);

            int buttonsTop = bodyTop + body.Height + BodyButtonsGap;
            int buttonsBottom = buttonsTop + ButtonHeight + ButtonsBottomMargin;

            // 先定高度，让 Anchor 在尺寸变化时把按钮带到右下角，再按结算值精修位置。
            ClientSize = new Size(ClientSize.Width, Math.Max(MinimumClientHeight, buttonsBottom));

            int right = ClientSize.Width - HorizontalPadding;
            _primaryButton.Location = new Point(right - _primaryButton.Width, ClientSize.Height - ButtonsBottomMargin - ButtonHeight);
            _secondaryButton.Location = new Point(
                _primaryButton.Left - ButtonGap - _secondaryButton.Width,
                _primaryButton.Top);

            ResumeLayout(true);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            LayoutRiskDialog((Label)Controls["lblRiskBody"], (Label)Controls["lblRiskTitle"]);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_titleFont != null)
                {
                    _titleFont.Dispose();
                    _titleFont = null;
                }

                if (_bodyFont != null)
                {
                    _bodyFont.Dispose();
                    _bodyFont = null;
                }

                if (_timer != null)
                {
                    _timer.Dispose();
                }
            }

            base.Dispose(disposing);
        }

        /// <summary>
        /// 按钮宽度 = 文案实测宽度 + 左右留白。主按钮文案在倒计时期间只会变短，
        /// 因此按最宽的那一条定宽，整个倒计时过程都不会被按钮边界裁掉。
        /// </summary>
        private static int MeasureButtonWidth(string text, Font font)
        {
            int textWidth = TextRenderer.MeasureText(
                text ?? string.Empty,
                font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding).Width;

            return textWidth + ButtonTextPadding;
        }

        /// <summary>
        /// 只有窗口仍持有焦点时 Timer 才会推进，因此失焦时间天然不计入倒计时。
        ///
        /// 判据必须是 <see cref="Control.ContainsFocus"/> 而不是 <see cref="Control.Focused"/>：
        /// 对话框打开后焦点落在第一个可聚焦子控件（主按钮）上，窗体的 Focused 为 false
        /// 而 ContainsFocus 为 true。用 Focused 会让定时器在第一次 Tick 就自我停表，
        /// 主按钮永远停在「请阅读以上说明（3）」——正是用户看到的「卡在该界面」。
        /// </summary>
        private void Timer_Tick(object sender, EventArgs e)
        {
            if (!ContainsFocus)
            {
                _countdown.SetFocused(false);
                _timer.Stop();
                return;
            }

            _countdown.Poll();
            RefreshPrimaryButton();
        }

        private void RefreshPrimaryButton()
        {
            var text = _state.PrimaryButtonText;
            _primaryButton.Text = text;
            _primaryButton.AccessibleName = text;
            _primaryButton.Enabled = _state.CanConfirm;
        }

        private void PrimaryButton_Click(object sender, EventArgs e)
        {
            if (!_state.CanConfirm)
            {
                // 倒计时未读满：主按钮理论上处于禁用态，这里再挡一次以防键盘或辅助功能绕过。
                return;
            }

            _timer.Stop();
            DialogResult = DialogResult.OK;
            Close();
        }

        /// <summary>
        /// 正文按执行模式区分：接续模式承诺「不覆盖 + 撤销本次接续」；
        /// 普通模式必须沿用既有覆盖规则与「取消保留已成功图片」语义。
        ///
        /// 2026-09-16 列数边界变更：程序不再增删列，因此正文不得向用户承诺任何列数变化
        /// （无障碍契约测试会扫描本文件，确认那句已被删除的承诺不会复活）。
        /// 真正会改结构、因而最需要用户先保存的，是接续需要新增图片行这一种情况。
        /// </summary>
        internal static string BuildBodyText(BatchInsertRiskSummary summary)
        {
            if (summary == null)
            {
                return string.Empty;
            }

            var builder = new StringBuilder();
            builder.AppendFormat(
                "将从第 {0} 行、第 {1} 格开始插入 {2} 张图片。",
                summary.StartRow,
                summary.StartColumn,
                summary.ImageCount);
            builder.AppendLine();

            if (summary.IsContinuation && summary.InsertedImageRowCount > 0)
            {
                builder.Append(
                    "为了继续放下剩余图片，程序需要在当前表格中新增图片行。"
                    + "新增行会按当前普通图片行的列数和宽度创建；如果无法安全创建，将停止并恢复文档。请先保存文档。");
                builder.AppendLine();
            }
            else
            {
                builder.AppendFormat(
                    "插件将新增 {0} 个图片行和 {1} 个描述行。",
                    summary.InsertedImageRowCount,
                    summary.InsertedDescriptionRowCount);
                builder.AppendLine();
            }

            builder.AppendLine();
            builder.Append(summary.IsContinuation
                ? "原有内容不会被覆盖。执行失败或中途取消时，会撤销本次接续。如果无法保证安全撤销，插件不会开始操作。"
                : "原有图片或文字仍按当前普通插图规则处理。中途取消时，会保留已经插入成功的图片。如果无法安全调整表格，插件不会开始操作。");

            return builder.ToString();
        }
    }
}
