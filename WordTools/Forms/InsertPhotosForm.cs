using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.Adapters;
using Application = Microsoft.Office.Interop.Word.Application;
using Button = System.Windows.Forms.Button;
using CheckBox = System.Windows.Forms.CheckBox;
using DrawingPoint = System.Drawing.Point;
using Label = System.Windows.Forms.Label;
using RadioButton = System.Windows.Forms.RadioButton;
using TextBox = System.Windows.Forms.TextBox;
using Theme = WordTools.Theme;

namespace WordTools.Forms
{
    /// <summary>
    /// 批量插图工具主窗体
    /// </summary>
    public partial class InsertPhotosForm : Form
    {
        private readonly Application _application;
        private readonly INotificationService _notificationService;
        private readonly WordTools.Services.Settings.InsertPhotosSettingsService _settings;
        public InsertPhotosRequest PendingRequest { get; private set; }

        private TextBox txtFolderPath;
        private TextBox txtImageHeight;
        private Button btnBrowseFolder;
        private Button btnInsertFromFolder;
        private Button btnSelectFiles;
        private Button btnCancel;
        private RadioButton optNeedDescription;
        private RadioButton optNoDescription;
        private RadioButton optUseFilename;
        private CheckBox chkRemoveNumberPrefix;
        private RadioButton optUseFolderName;
        private CheckBox chkIncludeRoot;
        private CheckBox chkIncludeSubFolder;
        private CheckBox chkAutoNumbering;
        private CheckBox chkUseNativeNumbering;
        private RadioButton optNumberBeforeDesc;
        private RadioButton optNumberAfterDesc;
        private RadioButton optAlignLeft;
        private RadioButton optAlignCenter;
        private NumericUpDown numImagesPerRow;
        private CheckBox chkContinueFromCursor;
        private Label lblContinueHint;

        private float dpiScale;
        private int MARGIN;
        private int CTRL_HEIGHT;
        private int LINE_SPACING;
        private int FORM_WIDTH;
        private ToolTip _toolTip;
        private int _removeNumberPrefixRowTop;
        private bool _removeNumberPrefixRowVisible = true;
        private int _hintTop;
        private int _hintExpandedZoneBottom;
        private int _hintCollapsedGap;
        private int _hintExpandedGap;
        // 构造期各行是按「提示展开 + 序号行可见」排布的，因此初值必须是 true：
        // 否则 ApplyRowLayout 会以为「已经是收起态」而跳过收放，留下一整块空白。
        private bool _hintExpanded = true;
        // 建立基准时提示标签的折行高度。窗口显示后 AutoSize 算出的才是真实值，
        // 与构造期不一致时必须整体校正基准，否则提示占位与下面的行会差一个高度差。
        private int _hintBaselineHeight;
        private Dictionary<Control, int> _baseTops;
        // 「去除文件名前序号」行**下方**的控件基准：只有它们随该行的隐藏/显示上下移动，
        // 该行上方的行（最小高度、图片描述等）不受影响。
        private Dictionary<Control, int> _removePrefixBaseTops;

        private int S(int value)
        {
            return Theme.Scale(value, dpiScale);
        }

        public InsertPhotosForm(
            Application application,
            INotificationService notificationService = null,
            WordTools.Services.Settings.InsertPhotosSettingsService settingsService = null)
        {
            _application = application;
            _notificationService = notificationService ?? new MessageBoxNotificationService();
            _settings = settingsService ?? WordToolsRuntime.InsertPhotosSettings;
            InitializeComponent();
            LoadConfiguration();
            if (InsertPhotosAutomationGate.ShouldPeekFormState)
            {
                InsertPhotosAutomationGate.WriteFormPeekSnapshot(CaptureAutomationPeekSnapshot());
                Load += OnPeekFormLoad;
            }
        }

        private void OnPeekFormLoad(object sender, EventArgs e)
        {
            DialogResult = DialogResult.Cancel;
            Close();
        }

        internal System.Collections.Generic.Dictionary<string, object> CaptureAutomationPeekSnapshot()
        {
            return new System.Collections.Generic.Dictionary<string, object>
            {
                ["folder_path"] = txtFolderPath.Text.Trim(),
                ["image_height_cm"] = txtImageHeight.Text.Trim(),
                ["need_description"] = optNeedDescription.Checked,
                ["use_filename_as_description"] = optUseFilename.Checked,
                ["use_folder_name_as_description"] = optUseFolderName.Checked,
                ["include_root_images"] = chkIncludeRoot.Checked,
                ["include_subfolder_images"] = chkIncludeSubFolder.Checked,
                ["auto_numbering"] = chkAutoNumbering.Checked,
                ["number_alignment_center"] = optAlignCenter.Checked,
                ["number_after_description"] = optNumberAfterDesc.Checked,
                ["images_per_row"] = (int)numImagesPerRow.Value,
                ["continue_from_cursor"] = chkContinueFromCursor.Checked,
            };
        }

        internal string BuildAutomationStateJson()
        {
            var snapshot = CaptureAutomationPeekSnapshot();
            var parts = new System.Collections.Generic.List<string>();
            foreach (var entry in snapshot)
            {
                if (entry.Value is bool boolValue)
                {
                    parts.Add("\"" + entry.Key + "\":" + (boolValue ? "true" : "false"));
                }
                else
                {
                    parts.Add("\"" + entry.Key + "\":\"" + EscapeJsonValue(Convert.ToString(entry.Value)) + "\"");
                }
            }

            return "{" + string.Join(",", parts) + "}";
        }

        private static string EscapeJsonValue(string value)
        {
            return (value ?? string.Empty)
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"");
        }

        private void InitializeComponent()
        {
            SuspendLayout();

            dpiScale = Theme.ApplyFormDefaults(this);
            MARGIN = S(Theme.Layout.Margin);
            CTRL_HEIGHT = S(Theme.Layout.CtrlHeight);
            LINE_SPACING = S(Theme.Layout.LineSpacing);
            FORM_WIDTH = S(Theme.Layout.FormWidthSmall);

            Text = "批量插图工具";
            Name = "InsertPhotosForm";
            ClientSize = new Size(FORM_WIDTH, S(400));

            _toolTip = new ToolTip();

            int currentTop = MARGIN;
            CreateFolderPathRow(ref currentTop);
            CreateScopeRow(ref currentTop);
            CreateLayoutOptionsRow(ref currentTop);
            CreateDivider(ref currentTop);
            CreateHeightRow(ref currentTop);
            CreateDivider(ref currentTop);
            CreateDescriptionOptionsRow(ref currentTop);
            CreateRemoveNumberPrefixRow(ref currentTop);
            CreateNumberPositionRow(ref currentTop);
            CreateAlignmentOptionsRow(ref currentTop);
            CreateDivider(ref currentTop);
            CreateActionButtonsRow(ref currentTop);

            // 按钮在选项行之后才创建，因此这里再套用一次联动状态。
            UpdateContinueFromCursorState();

            AcceptButton = btnInsertFromFolder;
            CancelButton = btnCancel;

            // 此时窗体仍按「提示展开 + 序号行可见」排布，正好作为所有行收放的共同基准。
            CaptureContinueHintBaseline();

            // 一次性结算：接续提示是否展开、序号行是否隐藏都从同一份基准重算。
            ApplyRowLayout();

            // 高度不在这里按 Visible 累加：子控件在窗口显示前一律报告 Visible=false，
            // 那样会把窗体压成一条。窗体高度统一由 MeasureContentHeight 按控件坐标推出，
            // 并在 OnLoad（窗口已显示、标签折行高度已确定）再校正一次。
            ResumeLayout(false);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);

            // 窗口已可见，此时提示标签的 Height 才是当前 DPI / 字体下真实的折行高度。
            // 与构造期基准不一致时先整体校正基准，再按当前状态重新结算一次。
            int realHeight = lblContinueHint.Height;
            if (_baseTops != null && realHeight != _hintBaselineHeight)
            {
                RebaselineContinueHint(realHeight - _hintBaselineHeight);
            }

            ApplyRowLayout();
        }

        /// <summary>
        /// 行收放的统一结算：**所有**会随状态增减的行都从构造期基准重算位置。
        ///
        /// 基准 = 提示展开 + 「去除文件名前序号」行可见时的布局。两个收放状态各管一段：
        /// 提示收起时其下方的行整体收回「提示高度 + 间距差」；序号行隐藏时只有**它下方**的行
        /// 收回一整行（它上方的「最小高度」「图片描述」不动）。
        ///
        /// 不能用增量平移，也不能按控件当前的 Y 判断「谁在下面」：提示区收放已经先把行移动过，
        /// 实时 Y 判断会漏掉序号行下面的所有行，那一行的占位就永远留在窗体上
        /// （表现为「图片描述」与「自动编号」之间空出一整行）。
        /// </summary>
        private void ApplyRowLayout()
        {
            if (_baseTops == null)
            {
                return;
            }

            _hintExpanded = chkContinueFromCursor.Checked;

            int hintShift = _hintExpanded
                ? 0
                : -(lblContinueHint.Height + _hintExpandedGap - _hintCollapsedGap);
            int removePrefixShift = _removeNumberPrefixRowVisible ? 0 : -LINE_SPACING;

            SuspendLayout();

            // 提示是勾选框的附注，两个间距都要小（见 CreateLayoutOptionsRow）。
            lblContinueHint.Visible = _hintExpanded;
            lblContinueHint.Location = new DrawingPoint(
                lblContinueHint.Left,
                _hintTop + (_hintExpanded ? _hintExpandedGap : _hintCollapsedGap));

            foreach (var entry in _baseTops)
            {
                int shift = hintShift;
                if (_removePrefixBaseTops.ContainsKey(entry.Key))
                {
                    shift += removePrefixShift;
                }

                entry.Key.Top = entry.Value + shift;
            }

            int height = MeasureContentHeight();
            if (ClientSize.Height != height)
            {
                ClientSize = new Size(ClientSize.Width, height);
            }

            ResumeLayout(true);
        }

        /// <summary>
        /// 记录构造期（提示展开、「去除文件名前序号」行可见）的基准 Y 坐标。
        /// 之后每次收放都从这些基准值重算，而不是在当前位置上做增减——
        /// 增量平移只要有一处漏算就会累积漂移，最终表现为「收起后仍留一大块空白」。
        /// </summary>
        private void CaptureContinueHintBaseline()
        {
            _hintExpandedZoneBottom = _hintTop + _hintExpandedGap + lblContinueHint.Height;
            _hintBaselineHeight = lblContinueHint.Height;
            _baseTops = new Dictionary<Control, int>();
            _removePrefixBaseTops = new Dictionary<Control, int>();
            foreach (Control control in Controls)
            {
                if (ReferenceEquals(control, lblContinueHint))
                {
                    continue;
                }

                if (control.Top >= _hintExpandedZoneBottom)
                {
                    _baseTops[control] = control.Top;
                }

                // 严格在序号行下方：该行自身的勾选框留在原位（本来就不可见）。
                if (control.Top > _removeNumberPrefixRowTop)
                {
                    _removePrefixBaseTops[control] = control.Top;
                }
            }
        }

        /// <summary>
        /// 显示后标签折行高度与构造期基准不符时，把基准整体平移同样的差值。
        /// 基准里记录的控件都在「展开」态下，平移后重新收放即可保持一致。
        /// </summary>
        private void RebaselineContinueHint(int delta)
        {
            _hintExpandedZoneBottom += delta;
            _hintBaselineHeight += delta;
            _baseTops = ShiftBaselineTops(_baseTops, delta);
            _removePrefixBaseTops = ShiftBaselineTops(_removePrefixBaseTops, delta);
        }

        private static Dictionary<Control, int> ShiftBaselineTops(Dictionary<Control, int> baseline, int delta)
        {
            var shifted = new Dictionary<Control, int>(baseline.Count);
            foreach (var entry in baseline)
            {
                entry.Key.Top = entry.Value + delta;
                shifted[entry.Key] = entry.Value + delta;
            }

            return shifted;
        }

        /// <summary>
        /// 内容自适应高度：取最下面一行的行顶，留出行距与窗体边距。
        ///
        /// 不能按 Visible 累加求自然高度：窗口显示前子控件一律报告 Visible=false，会算成 0。
        /// 而隐藏「去除文件名前序号」行时它下方的行已整体上移，取最大 Top 得到的就是
        /// 当前真正的内容底边，与可见性无关。
        /// </summary>
        private int MeasureContentHeight()
        {
            int lowestRowTop = 0;
            foreach (Control control in Controls)
            {
                if (ReferenceEquals(control, lblContinueHint))
                {
                    continue;
                }

                lowestRowTop = Math.Max(lowestRowTop, control.Top);
            }

            return lowestRowTop + LINE_SPACING + MARGIN;
        }

        #region Layout

        private void CreateFolderPathRow(ref int topPos)
        {
            var lblFolder = new Label
            {
                Text = "文件夹:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblFolder);

            txtFolderPath = Theme.CreateTextBox();
            txtFolderPath.Location = new DrawingPoint(S(75), topPos);
            txtFolderPath.Size = new Size(S(300), CTRL_HEIGHT);
            txtFolderPath.TabIndex = 0;
            Theme.CenterTextVertically(txtFolderPath);
            Controls.Add(txtFolderPath);

            btnBrowseFolder = UiToolkit.CreateButton("浏览...(&B)", UiToolkit.ButtonStyle.Default);
            btnBrowseFolder.Location = new DrawingPoint(S(385), topPos);
            btnBrowseFolder.Size = new Size(S(75), CTRL_HEIGHT);
            btnBrowseFolder.TabIndex = 1;
            btnBrowseFolder.Click += BtnBrowseFolder_Click;
            Controls.Add(btnBrowseFolder);

            topPos += LINE_SPACING;
        }

        private void CreateScopeRow(ref int topPos)
        {
            var lblScope = new Label
            {
                Text = "范围:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblScope);

            chkIncludeRoot = new CheckBox
            {
                Text = "根目录",
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(75), CTRL_HEIGHT),
                Checked = true,
                TabIndex = 2,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            Controls.Add(chkIncludeRoot);

            chkIncludeSubFolder = new CheckBox
            {
                Text = "子目录",
                Location = new DrawingPoint(S(160), topPos),
                Size = new Size(S(75), CTRL_HEIGHT),
                Checked = true,
                TabIndex = 3,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            Controls.Add(chkIncludeSubFolder);

            var lblScopeNote = new Label
            {
                Text = "（仅「插入文件夹」时生效）",
                Location = new DrawingPoint(S(245), topPos),
                Size = new Size(S(200), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblScopeNote);

            topPos += LINE_SPACING;
        }

        /// <summary>
        /// 每行图片数 + 接续插图的选项行。
        /// 接续勾选后必须禁用「插入文件夹」（分组标题行与「从当前行中间继续」结构冲突），
        /// 并常驻显示通俗提示；这里不做模态提示，避免打断批量操作。
        ///
        /// 行占位由提示文案的真实排版高度决定，不能用固定 LINE_SPACING 倍数：
        /// 该文案在窗体宽度下要折成多行，占位不足会让下一个「最小高度」行与提示标签
        /// 区域重叠——提示标签背景色不透明且后加入控件集合，会盖住那一行的文字
        /// （实测只露出字符上半截，看起来像文字被截断）。
        /// </summary>
        private void CreateLayoutOptionsRow(ref int topPos)
        {
            var lblImagesPerRow = new Label
            {
                Text = "每行图片:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(75), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblImagesPerRow);

            numImagesPerRow = new NumericUpDown
            {
                Name = "numImagesPerRow",
                AccessibleName = "每行图片数量",
                Location = new DrawingPoint(S(95), topPos),
                Size = new Size(S(50), CTRL_HEIGHT),
                Minimum = 1,
                Maximum = 4,
                Value = InsertPhotosLayoutUiState.DefaultImagesPerRow,
                TabIndex = 4,
                TextAlign = HorizontalAlignment.Center,
                Font = Theme.Fonts.Default,
                BackColor = Theme.Colors.Background,
                ForeColor = Theme.Colors.Text
            };
            numImagesPerRow.ValueChanged += ImagesPerRow_ValueChanged;
            Controls.Add(numImagesPerRow);

            // UpDownBase 的高度由字体算出的 PreferredHeight 定死，不认上面写的高度，
            // 于是它比同行的标签矮一截：标签按 CTRL_HEIGHT 居中、数字框却贴着行顶，
            // 看起来数字比文字低半格。按行高把它居中，与其它行的文字对齐。
            numImagesPerRow.Top = topPos + (CTRL_HEIGHT - numImagesPerRow.Height) / 2;

            var lblImagesPerRowUnit = new Label
            {
                Text = "张（1–4）",
                Location = new DrawingPoint(S(150), topPos),
                Size = new Size(S(90), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblImagesPerRowUnit);

            chkContinueFromCursor = new CheckBox
            {
                Name = "chkContinueFromCursor",
                AccessibleName = "从光标位置接续插图",
                Text = "从光标位置接续（仅选择文件）",
                Location = new DrawingPoint(S(15), topPos + LINE_SPACING),
                Size = new Size(S(300), CTRL_HEIGHT),
                TabIndex = 5,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            chkContinueFromCursor.CheckedChanged += ContinueFromCursor_CheckedChanged;
            Controls.Add(chkContinueFromCursor);

            // 提示区相对**接续勾选框底边**排版：收起时只需一个小间距，展开时再加上提示高度。
            // 用勾选框的 topPos 当基准会把整块提示区上移一行，导致收起后仍留出一大段空白。
            _hintTop = chkContinueFromCursor.Bottom;
            // 提示是勾选框的附注，展开/收起两个间距都要小：这里用 LINE_SPACING 会在勾选框与
            // 提示之间留出一整行空白（200% DPI 下约 84px），看起来像一块无主的空洞。
            // 构造期必须先给出展开态间距，否则标签会按间距 0 摆放，
            // 之后所有基于 _hintTop 的推算全部错位。
            _hintExpandedGap = S(6);
            _hintCollapsedGap = S(4);

            // FORM_WIDTH / MARGIN 本身就是缩放后的像素值，这里不能再套 S()：
            // 否则高 DPI 下标签最大宽度会接近两倍窗体宽，文字不折行、直接被右边框裁掉。
            int hintLeft = S(28);
            int hintWidth = FORM_WIDTH - MARGIN - hintLeft;
            lblContinueHint = new Label
            {
                Name = "lblContinueHint",
                AccessibleName = "接续插图说明",
                Text = InsertPhotosLayoutUiState.ContinueHintText,
                // 展开时的行间距在 ApplyRowLayout 里按状态重算，这里先给展开态的值。
                Location = new DrawingPoint(hintLeft, _hintTop + _hintExpandedGap),
                // AutoSize + 固定最大宽度：高度由 WinForms 按**当前 DPI 下真实折行**算出，
                // 不再由本文件用固定像素猜。DPI 缩放、字体回退、字体替换下都不会截断。
                AutoSize = true,
                MaximumSize = new Size(hintWidth, 0),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                BackColor = Theme.Colors.Background,
                TextAlign = ContentAlignment.TopLeft,
                Visible = true,
                TabStop = false
            };
            Controls.Add(lblContinueHint);
            // 提示必须压在后续控件之上：它是后加入控件集合的“插入段”，
            // z 序一旦落后，展开时会被下面的分隔线/高度行覆盖。
            lblContinueHint.BringToFront();

            // 构造期先按「展开」排布；构造器尾部会做基准快照并按实际勾选状态收放。
            topPos = _hintTop + _hintExpandedGap + lblContinueHint.Height;
        }

        private void ImagesPerRow_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                _settings.SaveImagesPerRowSession((int)numImagesPerRow.Value);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[InsertPhotosForm] SaveImagesPerRow error: {ex.Message}");
            }
        }

        private void ContinueFromCursor_CheckedChanged(object sender, EventArgs e)
        {
            UpdateContinueFromCursorState();
        }

        /// <summary>
        /// 接续模式的控件联动：禁用「插入文件夹」、显示行内提示。
        /// 联动逻辑集中在 InsertPhotosLayoutUiState，窗体只负责套用结果。
        /// </summary>
        private void UpdateContinueFromCursorState()
        {
            if (chkContinueFromCursor == null)
            {
                return;
            }

            var state = InsertPhotosLayoutUiState.Create(
                chkContinueFromCursor.Checked,
                numImagesPerRow != null ? (int)numImagesPerRow.Value : InsertPhotosLayoutUiState.DefaultImagesPerRow);

            if (btnInsertFromFolder != null)
            {
                btnInsertFromFolder.Enabled = state.InsertFolderEnabled;
            }

            ApplyRowLayout();

            if (_toolTip != null && btnInsertFromFolder != null)
            {
                _toolTip.SetToolTip(
                    btnInsertFromFolder,
                    state.InsertFolderEnabled
                        ? string.Empty
                        : "接续插图仅支持「选择文件」：插入文件夹会生成分组标题行，无法从当前行中间安全接续。");
            }
        }

        private void CreateHeightRow(ref int topPos)
        {
            var lblHeight = new Label
            {
                Text = "最小高度:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblHeight);

            txtImageHeight = Theme.CreateTextBox(HorizontalAlignment.Center);
            txtImageHeight.Location = new DrawingPoint(S(75), topPos);
            txtImageHeight.Size = new Size(S(80), CTRL_HEIGHT);
            txtImageHeight.TextAlign = HorizontalAlignment.Center;
            // Tab 序号按「视觉从上到下、同一行从左到右」整体连续编号（0..15）。
            // 历史缺陷：这一行也曾写成 4，与「每行图片」数字框重复；重复的 TabIndex
            // 会让实际顺序退化成按 z 序排列，Tab 会先跳到窗体底部再跳回来。
            txtImageHeight.TabIndex = 6;
            Theme.CenterTextVertically(txtImageHeight);
            Controls.Add(txtImageHeight);

            var lblUnit = new Label
            {
                Text = "cm",
                Location = new DrawingPoint(S(160), topPos),
                Size = new Size(S(25), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblUnit);

            var lblHeightHint = new Label
            {
                Text = "留空 = 不限制高度，按原图比例显示",
                Location = new DrawingPoint(S(190), topPos),
                Size = new Size(FORM_WIDTH - MARGIN - S(190), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblHeightHint);

            topPos += LINE_SPACING;
        }

        private void CreateDivider(ref int topPos)
        {
            var divider = UiToolkit.CreateDivider(FORM_WIDTH - MARGIN * 2);
            divider.Location = new DrawingPoint(MARGIN, topPos);
            Controls.Add(divider);
            topPos += 1 + S(Theme.Layout.DividerPaddingBottom);
        }

        private void CreateDescriptionOptionsRow(ref int topPos)
        {
            var lblDesc = new Label
            {
                Text = "图片描述:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblDesc);

            var pnlDescription = new Panel
            {
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(300), CTRL_HEIGHT),
                BackColor = Theme.Colors.Background,
                // 容器本身不接收焦点，但它在父容器里的 TabIndex 决定「里面的单选项
                // 在整窗 Tab 顺序中的位置」，因此必须显式给出，不能留默认 0。
                TabIndex = 7
            };
            Controls.Add(pnlDescription);

            optNeedDescription = new RadioButton
            {
                Text = "手动",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(60), S(20)),
                Checked = true,
                TabIndex = 0,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            optNeedDescription.CheckedChanged += DescriptionOption_CheckedChanged;
            pnlDescription.Controls.Add(optNeedDescription);

            optNoDescription = new RadioButton
            {
                Text = "无",
                Location = new DrawingPoint(S(65), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(50), S(20)),
                TabIndex = 1,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            optNoDescription.CheckedChanged += DescriptionOption_CheckedChanged;
            pnlDescription.Controls.Add(optNoDescription);

            optUseFilename = new RadioButton
            {
                Text = "文件名",
                Location = new DrawingPoint(S(120), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(75), S(20)),
                TabIndex = 2,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            optUseFilename.CheckedChanged += DescriptionOption_CheckedChanged;
            pnlDescription.Controls.Add(optUseFilename);

            optUseFolderName = new RadioButton
            {
                Text = "文件夹名",
                Location = new DrawingPoint(S(200), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(90), S(20)),
                TabIndex = 3,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            optUseFolderName.CheckedChanged += DescriptionOption_CheckedChanged;
            pnlDescription.Controls.Add(optUseFolderName);

            topPos += LINE_SPACING;
        }

        private void CreateRemoveNumberPrefixRow(ref int topPos)
        {
            _removeNumberPrefixRowTop = topPos;
            chkRemoveNumberPrefix = new CheckBox
            {
                Text = "去除文件名前序号",
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(150), CTRL_HEIGHT),
                TabIndex = 8,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            Controls.Add(chkRemoveNumberPrefix);

            topPos += LINE_SPACING;
        }

        private void CreateNumberPositionRow(ref int topPos)
        {
            chkAutoNumbering = new CheckBox
            {
                Text = "自动编号",
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(90), CTRL_HEIGHT),
                TabIndex = 9,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            chkAutoNumbering.CheckedChanged += AutoNumbering_CheckedChanged;
            Controls.Add(chkAutoNumbering);

            var pnlNumberPos = new Panel
            {
                Location = new DrawingPoint(S(170), topPos),
                Size = new Size(S(200), CTRL_HEIGHT),
                BackColor = Theme.Colors.Background,
                TabIndex = 10
            };
            Controls.Add(pnlNumberPos);

            optNumberBeforeDesc = new RadioButton
            {
                Text = "编号在前",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(85), S(20)),
                Checked = true,
                TabIndex = 0,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            pnlNumberPos.Controls.Add(optNumberBeforeDesc);

            optNumberAfterDesc = new RadioButton
            {
                Text = "编号在后",
                Location = new DrawingPoint(S(90), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(85), S(20)),
                TabIndex = 1,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            pnlNumberPos.Controls.Add(optNumberAfterDesc);

            topPos += LINE_SPACING;

            chkUseNativeNumbering = new CheckBox
            {
                Text = "Word 原生编号（实验性）",
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(200), CTRL_HEIGHT),
                TabIndex = 11,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            chkUseNativeNumbering.CheckedChanged += NativeNumbering_CheckedChanged;
            Controls.Add(chkUseNativeNumbering);
            _toolTip.SetToolTip(chkUseNativeNumbering, "使用 Word 原生 SEQ 域编号。限制：编号只能位于题注文字之前。");

            topPos += LINE_SPACING;
        }

        private void CreateAlignmentOptionsRow(ref int topPos)
        {
            var lblAlign = new Label
            {
                Text = "编号对齐:",
                Location = new DrawingPoint(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblAlign);

            var pnlAlignment = new Panel
            {
                Location = new DrawingPoint(S(75), topPos),
                Size = new Size(S(200), CTRL_HEIGHT),
                BackColor = Theme.Colors.Background,
                TabIndex = 12
            };
            Controls.Add(pnlAlignment);

            optAlignLeft = new RadioButton
            {
                Text = "靠左",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(60), S(20)),
                TabIndex = 0,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            pnlAlignment.Controls.Add(optAlignLeft);

            optAlignCenter = new RadioButton
            {
                Text = "居中",
                Location = new DrawingPoint(S(65), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(60), S(20)),
                Checked = true,
                TabIndex = 1,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            pnlAlignment.Controls.Add(optAlignCenter);

            topPos += LINE_SPACING;
        }

        private void CreateActionButtonsRow(ref int topPos)
        {
            btnInsertFromFolder = UiToolkit.CreateButton("插入文件夹(&I)", UiToolkit.ButtonStyle.Primary);
            btnInsertFromFolder.Name = "btnInsertFromFolder";
            btnInsertFromFolder.AccessibleName = "btnInsertFromFolder";
            btnInsertFromFolder.Location = new DrawingPoint(S(15), topPos);
            btnInsertFromFolder.Size = new Size(S(100), CTRL_HEIGHT);
            btnInsertFromFolder.TabIndex = 13;
            btnInsertFromFolder.Click += BtnInsertFromFolder_Click;
            Controls.Add(btnInsertFromFolder);

            btnSelectFiles = UiToolkit.CreateButton("选择文件(&F)", UiToolkit.ButtonStyle.Default);
            btnSelectFiles.Name = "btnSelectFiles";
            btnSelectFiles.AccessibleName = "btnSelectFiles";
            btnSelectFiles.Location = new DrawingPoint(S(125), topPos);
            btnSelectFiles.Size = new Size(S(100), CTRL_HEIGHT);
            btnSelectFiles.TabIndex = 14;
            btnSelectFiles.Click += BtnSelectFiles_Click;
            Controls.Add(btnSelectFiles);

            btnCancel = UiToolkit.CreateButton("取消(&C)", UiToolkit.ButtonStyle.Default);
            btnCancel.Location = new DrawingPoint(S(235), topPos);
            btnCancel.Size = new Size(S(80), CTRL_HEIGHT);
            btnCancel.TabIndex = 15;
            btnCancel.DialogResult = DialogResult.Cancel;
            Controls.Add(btnCancel);

            topPos += LINE_SPACING;
        }

        #endregion

        #region Configuration

        private void LoadConfiguration()
        {
            try
            {
                var doc = _application != null ? _application.ActiveDocument : null;
                var snapshot = _settings.LoadEffective(doc);
                txtImageHeight.Text = snapshot.LastImageHeightCm;
                string lastFolderPath = snapshot.LastFolderPath;
                txtFolderPath.Text = Directory.Exists(lastFolderPath) ? lastFolderPath : string.Empty;

                bool needDesc = snapshot.NeedDescription;
                bool useFilename = snapshot.UseFilenameAsDescription;
                bool useFolderName = snapshot.UseFolderNameAsDescription;

                if (useFolderName)
                {
                    optUseFolderName.Checked = true;
                }
                else if (useFilename)
                {
                    optUseFilename.Checked = true;
                }
                else if (needDesc)
                {
                    optNeedDescription.Checked = true;
                }
                else
                {
                    optNoDescription.Checked = true;
                }

                chkRemoveNumberPrefix.Checked = snapshot.RemoveFilenameNumberPrefix;

                // 每行图片数仅在当前 Word 会话内保留；重启 Word 后恢复为 2。
                // 接续开关每次打开窗体一律默认关闭。
                numImagesPerRow.Value = snapshot.ImagesPerRow;
                chkContinueFromCursor.Checked = false;

                chkIncludeRoot.Checked = snapshot.IncludeRootImages;
                chkIncludeSubFolder.Checked = snapshot.IncludeSubFolderImages;
                chkAutoNumbering.Checked = snapshot.AutoNumbering;
                chkUseNativeNumbering.Checked = snapshot.UseNativeNumbering;
                optAlignLeft.Checked = snapshot.NumberAlignment == 1;
                optAlignCenter.Checked = !optAlignLeft.Checked;
                optNumberAfterDesc.Checked = snapshot.NumberPosition == 2;
                optNumberBeforeDesc.Checked = !optNumberAfterDesc.Checked;

                ApplyExistingNativeNumberingDefaults();

                if (InsertPhotosAutomationGate.IsEnabled)
                {
                    ApplyAutomationFormPreset(InsertPhotosAutomationGate.ResolveFormPresetFromEnvironment());
                }

                if (InsertPhotosAutomationGate.IsEnabled
                    && InsertPhotosAutomationGate.TryGetPresetFolderPath(out var presetFolder))
                {
                    txtFolderPath.Text = presetFolder;
                }

                UpdateAutoNumberingState();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[InsertPhotosForm] LoadConfiguration error: {ex.Message}");
            }
        }

        private void SaveConfiguration()
        {
            try
            {
                var doc = _application != null ? _application.ActiveDocument : null;
                var command = WordTools.Services.Settings.InsertPhotosSettingsCommandMapper.Map(
                    txtImageHeight.Text.Trim(), txtFolderPath.Text.Trim(), optNeedDescription.Checked, optUseFilename.Checked,
                    optUseFolderName.Checked, chkRemoveNumberPrefix.Checked, chkIncludeRoot.Checked, chkIncludeSubFolder.Checked,
                    chkAutoNumbering.Checked, chkUseNativeNumbering.Checked, optAlignCenter.Checked,
                    optNumberAfterDesc.Checked, (int)numImagesPerRow.Value);
                var result = _settings.SaveEffective(doc, command);
                if (!result.Ok)
                {
                    // 写失败必须经注入的 notification port 反馈（默认测试为无界面 fake），禁止静默伪成功。
                    _notificationService.ShowError(string.Join(Environment.NewLine, result.Errors), "保存失败");
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[InsertPhotosForm] SaveConfiguration error: {ex.Message}");
            }
        }

        #endregion

        #region Events

        private void DescriptionOption_CheckedChanged(object sender, EventArgs e)
        {
            UpdateAutoNumberingState();
            UpdateRemoveNumberPrefixState();
        }

        private void UpdateRemoveNumberPrefixState()
        {
            // 仅在“文件名”描述模式下可见；隐藏时清除勾选，避免隐藏状态被持久化或参与插图
            bool visible = optUseFilename.Checked;
            chkRemoveNumberPrefix.Visible = visible;
            if (!visible)
            {
                chkRemoveNumberPrefix.Checked = false;
            }

            if (visible != _removeNumberPrefixRowVisible)
            {
                _removeNumberPrefixRowVisible = visible;
                // 该行占位由 ApplyRowLayout 统一结算：这里不能做增量平移，
                // 提示区收放已经把下面的行整体上移过，按实时 Y 判断会漏掉整行。
                ApplyRowLayout();
            }
        }

        private void AutoNumbering_CheckedChanged(object sender, EventArgs e)
        {
            UpdateAutoNumberingState();
        }

        private void NativeNumbering_CheckedChanged(object sender, EventArgs e)
        {
            UpdateAutoNumberingState();
        }

        private InsertPhotosNumberingUiState BuildNumberingUiState()
        {
            return new InsertPhotosNumberingUiState
            {
                AutoNumbering = chkAutoNumbering.Checked,
                UseNativeNumbering = chkUseNativeNumbering.Checked,
                NumberPosition = optNumberAfterDesc.Checked ? 2 : 1,
                NumberAlignment = optAlignCenter.Checked ? 2 : 1
            };
        }

        private void ApplyExistingNativeNumberingDefaults()
        {
            try
            {
                int existingAlignment;
                bool found = InsertPhotosNumberingDefaultsReader.TryReadFromCurrentTable(
                    _application,
                    out existingAlignment);

                var uiState = BuildNumberingUiState();
                uiState.ApplyExistingNativeNumberingDefaults(
                    found,
                    existingAlignment);

                optNumberBeforeDesc.Checked = uiState.NumberPosition == 1;
                optNumberAfterDesc.Checked = uiState.NumberPosition == 2;
                optAlignLeft.Checked = uiState.NumberAlignment == 1;
                optAlignCenter.Checked = uiState.NumberAlignment != 1;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[InsertPhotosForm] ApplyExistingNativeNumberingDefaults error: {ex.Message}");
            }
        }

        private void UpdateAutoNumberingState()
        {
            if (optNoDescription.Checked)
            {
                chkAutoNumbering.Enabled = false;
                chkAutoNumbering.Checked = false;
                chkAutoNumbering.ForeColor = Theme.Colors.TextDisabled;
                chkUseNativeNumbering.Enabled = false;
                chkUseNativeNumbering.Checked = false;
                chkUseNativeNumbering.ForeColor = Theme.Colors.TextDisabled;
                optNumberBeforeDesc.Enabled = false;
                optNumberAfterDesc.Enabled = false;
                optNumberBeforeDesc.ForeColor = Theme.Colors.TextDisabled;
                optNumberAfterDesc.ForeColor = Theme.Colors.TextDisabled;
                optAlignLeft.Enabled = false;
                optAlignCenter.Enabled = false;
                optAlignLeft.ForeColor = Theme.Colors.TextDisabled;
                optAlignCenter.ForeColor = Theme.Colors.TextDisabled;
                return;
            }

            chkAutoNumbering.Enabled = true;
            chkAutoNumbering.ForeColor = Theme.Colors.Text;

            bool numberingEnabled = chkAutoNumbering.Checked;
            chkUseNativeNumbering.Enabled = numberingEnabled;
            chkUseNativeNumbering.ForeColor = numberingEnabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;
            if (!numberingEnabled)
            {
                chkUseNativeNumbering.Checked = false;
            }

            var uiState = BuildNumberingUiState();
            uiState.ApplyNativeNumberingConstraints();
            if (uiState.NumberPosition == 1 && optNumberAfterDesc.Checked)
            {
                optNumberBeforeDesc.Checked = true;
            }

            optNumberBeforeDesc.Enabled = numberingEnabled;
            optNumberAfterDesc.Enabled = uiState.NumberAfterDescEnabled;
            optNumberBeforeDesc.ForeColor = numberingEnabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;
            optNumberAfterDesc.ForeColor = uiState.NumberAfterDescEnabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;

            optAlignLeft.Enabled = uiState.NumberAlignmentEnabled;
            optAlignCenter.Enabled = uiState.NumberAlignmentEnabled;
            optAlignLeft.ForeColor = uiState.NumberAlignmentEnabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;
            optAlignCenter.ForeColor = uiState.NumberAlignmentEnabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;
        }

        private void ApplyAutomationFormPreset(InsertPhotosAutomationFormPreset preset)
        {
            if (preset == null)
            {
                return;
            }

            optNoDescription.Checked = false;
            optNeedDescription.Checked = false;
            optUseFolderName.Checked = false;
            optUseFilename.Checked = false;

            if (preset.UseFileNameAsDescription)
            {
                optUseFilename.Checked = true;
            }
            else if (preset.UseFolderNameAsDescription)
            {
                optUseFolderName.Checked = true;
            }
            else if (preset.NeedDescription)
            {
                optNeedDescription.Checked = true;
            }
            else
            {
                optNoDescription.Checked = true;
            }

            chkRemoveNumberPrefix.Checked = preset.RemoveFilenameNumberPrefix;

            // 每行图片数与接续开关来自预设；UI peek 与 RequestBuilder 必须输出同值。
            numImagesPerRow.Value = InsertPhotosLayoutUiState.NormalizeImagesPerRow(preset.ImagesPerRow);
            chkContinueFromCursor.Checked = preset.ContinueFromCursor;
            UpdateContinueFromCursorState();

            // 高度：默认留空自适应；特定用例可注入固定 cm
            if (preset.MinHeightCm.HasValue && preset.MinHeightCm.Value > 0)
            {
                txtImageHeight.Text = preset.MinHeightCm.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            else
            {
                txtImageHeight.Text = string.Empty;
            }

            chkIncludeRoot.Checked = preset.IncludeRootImages;
            chkIncludeSubFolder.Checked = preset.IncludeSubFolderImages;
            chkAutoNumbering.Checked = preset.NeedAutoNumbering;
            chkUseNativeNumbering.Checked = preset.UseNativeNumbering;
            optAlignLeft.Checked = preset.NumberAlignment == 1;
            optAlignCenter.Checked = preset.NumberAlignment != 1;
            optNumberBeforeDesc.Checked = preset.NumberPosition != 2;
            optNumberAfterDesc.Checked = preset.NumberPosition == 2;
            UpdateAutoNumberingState();
        }

        private void BtnBrowseFolder_Click(object sender, EventArgs e)
        {
            string lastPath = _settings.LoadLastFolderUserDefault();
            if (!string.IsNullOrEmpty(txtFolderPath.Text)) lastPath = txtFolderPath.Text;

            string folderPath = SelectFolder("请选择文件夹...", lastPath);
            if (!string.IsNullOrEmpty(folderPath))
            {
                txtFolderPath.Text = folderPath;
                SaveLastFolderUserDefaultSafe(folderPath);
            }
        }

        private void BtnInsertFromFolder_Click(object sender, EventArgs e)
        {
            try
            {
                string folderPath = txtFolderPath.Text.Trim();
                if (string.IsNullOrEmpty(folderPath))
                {
                    _notificationService.ShowWarning("请选择文件夹！", "提示");
                    return;
                }

                if (!Directory.Exists(folderPath))
                {
                    _notificationService.ShowWarning("所选文件夹不存在，可能已被移动、删除，或当前不可访问。请重新选择有效文件夹。", "提示");
                    txtFolderPath.Focus();
                    txtFolderPath.SelectAll();
                    return;
                }

                if (!BatchInsertPreflight.IsFolderScopeValid(chkIncludeRoot.Checked, chkIncludeSubFolder.Checked))
                {
                    _notificationService.ShowWarning("请至少勾选「根目录」或「子目录」之一。", "提示");
                    return;
                }

                if (chkContinueFromCursor.Checked)
                {
                    // 双保险：按钮在接续勾选时已被禁用，但键盘路径也要在扫描前拒绝。
                    _notificationService.ShowWarning("接续插图目前仅支持「选择文件」。插入文件夹会生成分组标题，无法从当前行中间安全接续。", "提示");
                    return;
                }

                float minHeight;
                if (!ImageService.ValidateAndConvertHeight(txtImageHeight.Text, out minHeight))
                {
                    _notificationService.ShowWarning("输入的高度无效，请输入大于 0 的数字。", "提示");
                    txtImageHeight.Focus();
                    txtImageHeight.SelectAll();
                    return;
                }

                SaveConfiguration();

                bool needDescription = optNeedDescription.Checked;
                bool useFileNameAsDescription = optUseFilename.Checked;
                bool useFolderNameAsDescription = optUseFolderName.Checked;
                bool includeRootImages = chkIncludeRoot.Checked;
                bool includeSubFolderImages = chkIncludeSubFolder.Checked;
                bool needAutoNumbering = chkAutoNumbering.Checked;
                bool useNativeNumbering = chkUseNativeNumbering.Checked;
                var numberingUiState = BuildNumberingUiState();
                numberingUiState.ApplyNativeNumberingConstraints();
                int numberAlignment = optAlignCenter.Checked ? 2 : 1;
                int numberPosition = numberingUiState.EffectiveNumberPosition;

                PendingRequest = new InsertPhotosRequestFactory().Create(new InsertPhotosInput
                {
                    Mode = InsertPhotosRequestMode.Folder,
                    FolderPath = folderPath,
                    MinHeight = minHeight,
                    NeedDescription = needDescription,
                    UseFileNameAsDescription = useFileNameAsDescription,
                    UseFolderNameAsDescription = useFolderNameAsDescription,
                    RemoveFilenameNumberPrefix = chkRemoveNumberPrefix.Checked,
                    IncludeRootImages = includeRootImages,
                    IncludeSubFolderImages = includeSubFolderImages,
                    NeedAutoNumbering = needAutoNumbering,
                    UseNativeNumbering = useNativeNumbering,
                    NumberAlignment = numberAlignment,
                    NumberPosition = numberPosition,
                    ImagesPerRow = (int)numImagesPerRow.Value,
                    ContinueFromCursor = false
                });

                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                _notificationService.ShowError(string.Format("操作失败: {0}", ex.Message), "错误");
            }
        }

        private void BtnSelectFiles_Click(object sender, EventArgs e)
        {
            try
            {
                string[] selectedFiles = null;
                if (InsertPhotosAutomationGate.IsEnabled
                    && InsertPhotosAutomationGate.TryGetPresetSelectedFiles(out var presetFiles))
                {
                    selectedFiles = presetFiles;
                }
                else
                {
                    string lastPath = _settings.LoadLastFolderUserDefault();
                    selectedFiles = SelectImageFiles("请选择图片文件...", lastPath);
                }

                if (selectedFiles == null || selectedFiles.Length == 0)
                {
                    return;
                }

                SaveLastFolderUserDefaultSafe(FileService.GetParentFolder(selectedFiles[0]));

                float minHeight;
                if (!ImageService.ValidateAndConvertHeight(txtImageHeight.Text, out minHeight))
                {
                    _notificationService.ShowWarning("输入的高度无效，请输入大于 0 的数字。", "提示");
                    txtImageHeight.Focus();
                    txtImageHeight.SelectAll();
                    return;
                }

                SaveConfiguration();

                bool needDescription = optNeedDescription.Checked;
                bool useFileNameAsDescription = optUseFilename.Checked;
                bool useFolderNameAsDescription = optUseFolderName.Checked;
                bool needAutoNumbering = chkAutoNumbering.Checked;
                bool useNativeNumbering = chkUseNativeNumbering.Checked;
                var numberingUiState = BuildNumberingUiState();
                numberingUiState.ApplyNativeNumberingConstraints();
                int numberAlignment = optAlignCenter.Checked ? 2 : 1;
                int numberPosition = numberingUiState.EffectiveNumberPosition;

                PendingRequest = new InsertPhotosRequestFactory().Create(new InsertPhotosInput
                {
                    Mode = InsertPhotosRequestMode.SelectedFiles,
                    SelectedFiles = selectedFiles,
                    MinHeight = minHeight,
                    NeedDescription = needDescription,
                    UseFileNameAsDescription = useFileNameAsDescription,
                    UseFolderNameAsDescription = useFolderNameAsDescription,
                    RemoveFilenameNumberPrefix = chkRemoveNumberPrefix.Checked,
                    NeedAutoNumbering = needAutoNumbering,
                    UseNativeNumbering = useNativeNumbering,
                    NumberAlignment = numberAlignment,
                    NumberPosition = numberPosition,
                    ImagesPerRow = (int)numImagesPerRow.Value,
                    ContinueFromCursor = chkContinueFromCursor.Checked
                });

                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                _notificationService.ShowError(string.Format("操作失败: {0}", ex.Message), "错误");
            }
        }

        // 对话框选定后的 last-folder 保存步骤：写失败经注入 notification port 反馈，禁止逸出事件处理器。
        private void SaveLastFolderUserDefaultSafe(string folderPath)
        {
            try { _settings.SaveLastFolderUserDefault(folderPath); }
            catch (WordTools.Services.Settings.SettingsWriteException ex) { _notificationService.ShowError(ex.Message, "保存失败"); }
        }

        private string SelectFolder(string dialogTitle = "请选择文件夹...", string initialPath = "")
        {
            using (var dialog = new FolderBrowserDialog())
            {
                dialog.Description = dialogTitle;
                dialog.ShowNewFolderButton = false;

                if (!string.IsNullOrEmpty(initialPath) && Directory.Exists(initialPath))
                {
                    dialog.SelectedPath = initialPath;
                }

                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    return dialog.SelectedPath;
                }
            }
            return string.Empty;
        }

        private string[] SelectImageFiles(string dialogTitle = "请选择图片文件...", string initialPath = "")
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = dialogTitle;
                dialog.Multiselect = true;
                dialog.Filter = "图片文件|*.jpg;*.jpeg;*.png|所有文件|*.*";
                dialog.FilterIndex = 1;

                if (!string.IsNullOrEmpty(initialPath) && Directory.Exists(initialPath))
                {
                    dialog.InitialDirectory = initialPath;
                }

                if (dialog.ShowDialog() == DialogResult.OK && dialog.FileNames.Length > 0)
                {
                    return dialog.FileNames;
                }
            }
            return null;
        }

        #endregion
    }
}

