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
    ///   窗体只负责在窗口激活时按短周期推进虚拟 elapsed（不使用真实 Sleep）。
    /// - 接续模式与普通模式的正文语义不同：普通模式不得承诺「不覆盖」或「撤销本次接续」。
    /// </summary>
    public sealed class BatchInsertRiskConfirmationDialog : Form
    {
        private const int TimerIntervalMs = 100;

        private static readonly TimeSpan RequiredFocusedTime = TimeSpan.FromSeconds(3);

        private readonly BatchInsertRiskConfirmationState _state;
        private readonly BatchInsertRiskSummary _summary;
        // 显式限定：测试工程启用了隐式 using，System.Threading.Timer 会造成二义性。
        private readonly System.Windows.Forms.Timer _timer;
        private Button _primaryButton;
        private Button _secondaryButton;

        public BatchInsertRiskConfirmationDialog(BatchInsertRiskSummary summary)
        {
            _summary = summary ?? throw new ArgumentNullException(nameof(summary));
            _state = new BatchInsertRiskConfirmationState(RequiredFocusedTime);
            _timer = new System.Windows.Forms.Timer { Interval = TimerIntervalMs };

            InitializeComponent();
        }

        /// <summary>当前累计前台激活时长（供自动化断言读取）。</summary>
        public TimeSpan FocusedTime => _state.FocusedTime;

        /// <summary>主按钮当前是否可用。</summary>
        public bool CanConfirm => _state.CanConfirm;

        private void InitializeComponent()
        {
            SuspendLayout();

            AutoScaleMode = AutoScaleMode.Font;
            Text = "请确认表格调整";
            ClientSize = new Size(560, 300);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = false;
            MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowInTaskbar = false;
            TopMost = true;

            var lblTitle = new Label
            {
                Name = "lblRiskTitle",
                AccessibleName = "风险提示标题",
                Text = "这次操作会调整表格",
                Location = new Point(20, 18),
                Size = new Size(ClientSize.Width - 40, 28),
                Font = new Font(Font.FontFamily, 11.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(150, 60, 20),
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblTitle);

            var lblBody = new Label
            {
                Name = "lblRiskBody",
                AccessibleName = "风险提示正文",
                Text = BuildBodyText(_summary),
                Location = new Point(20, 56),
                Size = new Size(ClientSize.Width - 40, 150),
                Font = new Font(Font.FontFamily, 9.5F, FontStyle.Regular),
                ForeColor = Color.FromArgb(60, 60, 60),
                TextAlign = ContentAlignment.TopLeft
            };
            Controls.Add(lblBody);

            _secondaryButton = new Button
            {
                Name = "btnRiskBack",
                AccessibleName = "返回检查",
                Text = _state.SecondaryButtonText,
                Size = new Size(120, 34),
                Location = new Point(ClientSize.Width - 300, ClientSize.Height - 60),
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
                Size = new Size(160, 34),
                Location = new Point(ClientSize.Width - 172, ClientSize.Height - 60),
                Enabled = _state.CanConfirm,
                DialogResult = DialogResult.None
            };
            _primaryButton.Click += PrimaryButton_Click;
            Controls.Add(_primaryButton);

            AcceptButton = _primaryButton;
            CancelButton = _secondaryButton;

            _timer.Tick += Timer_Tick;
            Activated += (sender, args) => _timer.Start();
            Deactivate += (sender, args) => _timer.Stop();
            FormClosed += (sender, args) => _timer.Stop();

            ResumeLayout(false);
        }

        /// <summary>
        /// 只有窗口处于激活状态时 Timer 才会运行，因此失焦时间天然不计入倒计时。
        /// </summary>
        private void Timer_Tick(object sender, EventArgs e)
        {
            if (!Focused)
            {
                _timer.Stop();
                return;
            }

            _state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(TimerIntervalMs));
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
            builder.AppendFormat(
                "插件将新增 {0} 个图片行和 {1} 个描述行。",
                summary.InsertedImageRowCount,
                summary.InsertedDescriptionRowCount);
            builder.AppendLine();

            if (summary.AddedColumnCount > 0)
            {
                builder.AppendFormat(
                    "表格将从 {0} 列增加到 {1} 列。",
                    summary.CurrentColumnCount,
                    summary.TargetColumnCount);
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
