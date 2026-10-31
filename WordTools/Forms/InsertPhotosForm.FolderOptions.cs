using System.Drawing;
using System.Windows.Forms;

namespace WordTools.Forms
{
    // Keep the folder scope controls together; the main form owns state and submission.
    public partial class InsertPhotosForm
    {
        private void CreateScopeRow(ref int topPos)
        {
            var lblScope = new Label
            {
                Text = "范围:",
                Location = new Point(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblScope);

            chkIncludeRoot = new CheckBox
            {
                Text = "根目录",
                Location = new Point(S(75), topPos),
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
                Location = new Point(S(160), topPos),
                Size = new Size(S(75), CTRL_HEIGHT),
                Checked = true,
                TabIndex = 3,
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            Controls.Add(chkIncludeSubFolder);

            Controls.Add(new Label
            {
                Text = "深度:",
                Location = new Point(S(245), topPos),
                Size = new Size(S(45), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            });

            cmbFolderDepth = new ComboBox
            {
                Name = "cmbFolderDepth",
                AccessibleName = "子目录扫描深度",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(S(290), topPos),
                Size = new Size(S(105), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                TabIndex = 4
            };
            cmbFolderDepth.Items.AddRange(new object[] { "1 层", "2 层", "3 层", "全部层级" });
            cmbFolderDepth.SelectedIndex = 0;
            Controls.Add(cmbFolderDepth);
            // ComboBox height follows its font; center the actual height at every DPI.
            cmbFolderDepth.Top += (CTRL_HEIGHT - cmbFolderDepth.Height) / 2;
            chkIncludeSubFolder.CheckedChanged += (sender, args) =>
                cmbFolderDepth.Enabled = chkIncludeSubFolder.Checked;
            _toolTip.SetToolTip(cmbFolderDepth, "所选文件夹为第 0 层；根目录图片由范围单独控制。");

            topPos += LINE_SPACING;
            Controls.Add(new Label
            {
                Text = "标题:",
                Location = new Point(S(15), topPos),
                Size = new Size(S(60), CTRL_HEIGHT),
                Font = Theme.Fonts.Bold,
                ForeColor = Theme.Colors.Text,
                TextAlign = ContentAlignment.MiddleLeft
            });
            cmbFolderTitleFormat = new ComboBox
            {
                Name = "cmbFolderTitleFormat",
                AccessibleName = "文件夹标题格式",
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(S(75), topPos),
                Size = new Size(S(160), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                TabIndex = 5
            };
            cmbFolderTitleFormat.Items.AddRange(new object[] { "当前文件夹名称", "相对路径" });
            cmbFolderTitleFormat.SelectedIndex = 0;
            Controls.Add(cmbFolderTitleFormat);
            cmbFolderTitleFormat.Top += (CTRL_HEIGHT - cmbFolderTitleFormat.Height) / 2;

            var lblScopeNote = new Label
            {
                Text = "（仅「插入文件夹」时生效）",
                Location = new Point(S(245), topPos),
                Size = new Size(S(200), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.TextLight,
                TextAlign = ContentAlignment.MiddleLeft
            };
            Controls.Add(lblScopeNote);

            topPos += LINE_SPACING;
        }
    }
}
