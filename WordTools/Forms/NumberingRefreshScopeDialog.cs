using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordTools.Forms
{
    /// <summary>范围只作用于本次刷新；每次打开均回到光标范围，避免继承上次的全表选择。</summary>
    internal sealed class NumberingRefreshScopeDialog : Form
    {
        private readonly int _cursorStartRow;
        private readonly RadioButton _wholeTable;

        internal int SelectedStartRow => _wholeTable.Checked ? 1 : _cursorStartRow;

        internal NumberingRefreshScopeDialog(int cursorStartRow)
        {
            _cursorStartRow = Math.Max(1, cursorStartRow);
            Text = "刷新编号范围";
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Font;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            MaximizeBox = false;
            BackColor = SystemColors.Window;
            ClientSize = new Size(440, 280);
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var layout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Padding = new Padding(24)
            };
            // A fixed content width breaks the Form.AutoSize/Dock percentage-width cycle;
            // the rows still grow with wrapped text and the host font/DPI scaling.
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 392));

            var fromCursor = new RadioButton
            {
                Name = "radFromCursor", Text = "从光标向后（默认）", AutoSize = true,
                Checked = true, Margin = Padding.Empty, TabIndex = 0,
                AccessibleDescription = "补写和重排光标附近及之后的编号"
            };
            _wholeTable = new RadioButton
            {
                Name = "radWholeTable", Text = "当前整张表", AutoSize = true,
                Margin = Padding.Empty, TabIndex = 1,
                AccessibleDescription = "从 1 连续重排整张表，可能改变已有编号及列表格式"
            };
            layout.Controls.Add(fromCursor);
            layout.Controls.Add(Body(string.Format("补写和重排光标附近及之后的编号（第 {0} 行起）。", _cursorStartRow)));
            layout.Controls.Add(_wholeTable);
            layout.Controls.Add(Body("从 1 连续重排，可能改变已有编号及列表格式。"));
            var note = Body("两种范围均沿用现有规则，在整张表内清理孤立编号。取消不作修改。");
            note.MaximumSize = new Size(392, 0);
            note.Margin = new Padding(0, 0, 0, 20);
            layout.Controls.Add(note);

            var buttons = new FlowLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft, Anchor = AnchorStyles.Right,
                WrapContents = false, Margin = Padding.Empty, TabIndex = 2
            };
            var cancel = new Button
            {
                Name = "btnCancel", Text = "取消", AutoSize = true,
                MinimumSize = new Size(88, 32), Margin = Padding.Empty,
                DialogResult = DialogResult.Cancel, TabIndex = 1
            };
            var start = new Button
            {
                Name = "btnStart", Text = "开始刷新", AutoSize = true,
                MinimumSize = new Size(96, 32), Margin = new Padding(0, 0, 8, 0),
                DialogResult = DialogResult.OK, TabIndex = 0
            };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(start);
            layout.Controls.Add(buttons);
            Controls.Add(layout);
            AcceptButton = start;
            CancelButton = cancel;
            ActiveControl = fromCursor;
        }

        private static Label Body(string text) => new Label
        {
            Text = text, AutoSize = true, MaximumSize = new Size(368, 0),
            Margin = new Padding(24, 4, 0, 20), UseMnemonic = false
        };

        internal static int? ChooseStartRow(int cursorStartRow, IntPtr ownerHandle)
        {
            using (var dialog = new NumberingRefreshScopeDialog(cursorStartRow))
            {
                var result = ownerHandle == IntPtr.Zero
                    ? dialog.ShowDialog()
                    : dialog.ShowDialog(new WindowOwner(ownerHandle));
                return result == DialogResult.OK ? dialog.SelectedStartRow : (int?)null;
            }
        }

        // A Word-owned modal window blocks edits to the captured document while the user chooses.
        private sealed class WindowOwner : IWin32Window
        {
            internal WindowOwner(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }
    }
}
