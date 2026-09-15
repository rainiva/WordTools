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
        private List<Control> _controlsBelowRemoveNumberPrefixRow;

        private int S(int value)
        {
            return Theme.Scale(value, dpiScale);
        }

        public InsertPhotosForm(Application application, INotificationService notificationService = null)
        {
            _application = application;
            _notificationService = notificationService ?? new MessageBoxNotificationService();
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

            _controlsBelowRemoveNumberPrefixRow = Controls.Cast<Control>()
                .Where(c => c != chkRemoveNumberPrefix && c.Location.Y > _removeNumberPrefixRowTop)
                .ToList();

            AcceptButton = btnInsertFromFolder;
            CancelButton = btnCancel;

            ClientSize = new Size(FORM_WIDTH, currentTop + MARGIN);
            ResumeLayout(false);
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

            lblContinueHint = new Label
            {
                Name = "lblContinueHint",
                AccessibleName = "接续插图说明",
                Text = InsertPhotosLayoutUiState.ContinueHintText,
                Location = new DrawingPoint(S(28), topPos + LINE_SPACING * 2),
                Size = new Size(S(FORM_WIDTH - 45), LINE_SPACING * 3),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                BackColor = Theme.Colors.Background,
                TextAlign = ContentAlignment.TopLeft,
                Visible = false
            };
            Controls.Add(lblContinueHint);

            // 始终占位，避免勾选时整窗跳动；未勾选时只是隐藏文字。
            topPos += LINE_SPACING * 3;
            UpdateContinueFromCursorState();
        }

        private void ImagesPerRow_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                ConfigService.SaveImagesPerRow((int)numImagesPerRow.Value);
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

            if (lblContinueHint != null)
            {
                lblContinueHint.Visible = state.ContinueHintVisible;
            }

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
            txtImageHeight.TabIndex = 4;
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
                BackColor = Theme.Colors.Background
            };
            Controls.Add(pnlDescription);

            optNeedDescription = new RadioButton
            {
                Text = "手动",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(60), S(20)),
                Checked = true,
                TabIndex = 5,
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
                TabIndex = 6,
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
                TabIndex = 7,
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
                TabIndex = 8,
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
                TabIndex = 9,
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
                TabIndex = 10,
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
                BackColor = Theme.Colors.Background
            };
            Controls.Add(pnlNumberPos);

            optNumberBeforeDesc = new RadioButton
            {
                Text = "编号在前",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(85), S(20)),
                Checked = true,
                TabIndex = 11,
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
                TabIndex = 12,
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
                TabIndex = 13,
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
                BackColor = Theme.Colors.Background
            };
            Controls.Add(pnlAlignment);

            optAlignLeft = new RadioButton
            {
                Text = "靠左",
                Location = new DrawingPoint(S(0), (CTRL_HEIGHT - S(20)) / 2),
                Size = new Size(S(60), S(20)),
                TabIndex = 14,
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
                TabIndex = 15,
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
            btnInsertFromFolder.TabIndex = 16;
            btnInsertFromFolder.Click += BtnInsertFromFolder_Click;
            Controls.Add(btnInsertFromFolder);

            btnSelectFiles = UiToolkit.CreateButton("选择文件(&F)", UiToolkit.ButtonStyle.Default);
            btnSelectFiles.Name = "btnSelectFiles";
            btnSelectFiles.AccessibleName = "btnSelectFiles";
            btnSelectFiles.Location = new DrawingPoint(S(125), topPos);
            btnSelectFiles.Size = new Size(S(100), CTRL_HEIGHT);
            btnSelectFiles.TabIndex = 17;
            btnSelectFiles.Click += BtnSelectFiles_Click;
            Controls.Add(btnSelectFiles);

            btnCancel = UiToolkit.CreateButton("取消(&C)", UiToolkit.ButtonStyle.Default);
            btnCancel.Location = new DrawingPoint(S(235), topPos);
            btnCancel.Size = new Size(S(80), CTRL_HEIGHT);
            btnCancel.TabIndex = 18;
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
                txtImageHeight.Text = ConfigService.GetLastImageHeightCM(doc);
                string lastFolderPath = ConfigService.GetLastFolderPath(doc);
                txtFolderPath.Text = Directory.Exists(lastFolderPath) ? lastFolderPath : string.Empty;

                bool needDesc = ConfigService.GetNeedDescription(doc);
                bool useFilename = ConfigService.GetUseFilenameAsDescription(doc);
                bool useFolderName = ConfigService.GetUseFolderNameAsDescription(doc);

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

                chkRemoveNumberPrefix.Checked = ConfigService.GetRemoveFilenameNumberPrefix(doc);

                // 每行图片数持久化；接续开关每次打开窗体一律默认关闭（不持久化）。
                numImagesPerRow.Value = ConfigService.GetImagesPerRow();
                chkContinueFromCursor.Checked = false;

                chkIncludeRoot.Checked = ConfigService.GetIncludeRootImages(doc);
                chkIncludeSubFolder.Checked = ConfigService.GetIncludeSubFolderImages(doc);
                chkAutoNumbering.Checked = ConfigService.GetAutoNumbering();
                chkUseNativeNumbering.Checked = ConfigService.GetUseNativeNumbering();
                optAlignLeft.Checked = ConfigService.GetNumberAlignment() == 1;
                optAlignCenter.Checked = !optAlignLeft.Checked;
                optNumberAfterDesc.Checked = ConfigService.GetNumberPosition() == 2;
                optNumberBeforeDesc.Checked = !optNumberAfterDesc.Checked;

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
                ConfigService.SaveLastImageHeightCM(txtImageHeight.Text.Trim(), doc);
                string folderPath = txtFolderPath.Text.Trim();
                if (Directory.Exists(folderPath))
                {
                    ConfigService.SaveLastFolderPath(folderPath, doc);
                }
                ConfigService.SaveNeedDescription(optNeedDescription.Checked, doc);
                ConfigService.SaveUseFilenameAsDescription(optUseFilename.Checked, doc);
                ConfigService.SaveUseFolderNameAsDescription(optUseFolderName.Checked, doc);
                ConfigService.SaveRemoveFilenameNumberPrefix(chkRemoveNumberPrefix.Checked, doc);
                ConfigService.SaveNumberPosition(optNumberAfterDesc.Checked ? 2 : 1);
                ConfigService.SaveIncludeRootImages(chkIncludeRoot.Checked, doc);
                ConfigService.SaveIncludeSubFolderImages(chkIncludeSubFolder.Checked, doc);
                ConfigService.SaveAutoNumbering(chkAutoNumbering.Checked);
                ConfigService.SaveUseNativeNumbering(chkUseNativeNumbering.Checked);
                ConfigService.SaveNumberAlignment(optAlignCenter.Checked ? 2 : 1);
                ConfigService.SaveImagesPerRow((int)numImagesPerRow.Value);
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
            if (visible != _removeNumberPrefixRowVisible)
            {
                ShiftControlsBelowRemoveNumberPrefixRow(visible);
                _removeNumberPrefixRowVisible = visible;
            }
            chkRemoveNumberPrefix.Visible = visible;
            if (!visible)
            {
                chkRemoveNumberPrefix.Checked = false;
            }
        }

        // 隐藏/显示“去除文件名前序号”行时，同步收放该行占位空间，避免留下空行。
        // 平移对象用构造期快照的固定列表：若按实时 Y 坐标筛选，塌陷后编号行恰好落在
        // 行顶阈值上，展开时会被漏判，导致控件错位重叠。
        private void ShiftControlsBelowRemoveNumberPrefixRow(bool expand)
        {
            int delta = expand ? LINE_SPACING : -LINE_SPACING;
            SuspendLayout();
            foreach (Control control in _controlsBelowRemoveNumberPrefixRow)
            {
                control.Location = new DrawingPoint(control.Location.X, control.Location.Y + delta);
            }
            ClientSize = new Size(ClientSize.Width, ClientSize.Height + delta);
            ResumeLayout(true);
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
                NumberPosition = optNumberAfterDesc.Checked ? 2 : 1
            };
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
            string lastPath = ConfigService.GetLastFolderPath();
            if (!string.IsNullOrEmpty(txtFolderPath.Text))
            {
                lastPath = txtFolderPath.Text;
            }

            string folderPath = SelectFolder("请选择文件夹...", lastPath);
            if (!string.IsNullOrEmpty(folderPath))
            {
                txtFolderPath.Text = folderPath;
                ConfigService.SaveLastFolderPath(folderPath);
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
                    _notificationService.ShowWarning(
                        "所选文件夹不存在，可能已被移动、删除，或当前不可访问。请重新选择有效文件夹。",
                        "提示");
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
                    _notificationService.ShowWarning(
                        "接续插图目前仅支持「选择文件」。插入文件夹会生成分组标题，无法从当前行中间安全接续。",
                        "提示");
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

                PendingRequest = new InsertPhotosRequest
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
                };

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
                    string lastPath = ConfigService.GetLastFolderPath();
                    selectedFiles = SelectImageFiles("请选择图片文件...", lastPath);
                }

                if (selectedFiles == null || selectedFiles.Length == 0)
                {
                    return;
                }

                ConfigService.SaveLastFolderPath(FileService.GetParentFolder(selectedFiles[0]));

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

                PendingRequest = new InsertPhotosRequest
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
                };

                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                _notificationService.ShowError(string.Format("操作失败: {0}", ex.Message), "错误");
            }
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

