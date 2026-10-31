using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 主窗体「从光标位置接续」联动状态的版式回归门禁。
    ///
    /// 已发生的真实缺陷：行内提示按固定 LINE_SPACING×3 占位，但提示文案在该宽度下
    /// 折行高于这个占位，于是下面的「最小高度」行落进了提示标签矩形内；提示标签
    /// 背景不透明且后加入控件集合，直接盖住那一行文字，看起来像文字被截断。
    /// 这里用几何判据（重叠 / 越界 / 折行高度）锁住，避免再次回归。
    ///
    /// 必须与其它显示顶层窗体的测试串行：它会抢走确认框倒计时依赖的前台激活，
    /// 产生与产品无关的假失败。原因见 <see cref="WinFormsUiCollection"/>。
    ///
    /// 全部用例都经由 <c>CreateForm()</c> 真实 Show()（控件未随父窗体显示时 Visible
    /// 一律为 false，纯状态断言无法覆盖版式联动），因此整组归入显式 UI 验收组
    /// （WORDTOOLS_UI_TESTS=1），默认套件由 <c>NoUnexpectedPluginUiTests</c> 门禁挡下。
    /// </summary>
    [Collection(WinFormsUiCollection.Name)]
    public sealed class InsertPhotosFormLayoutTests
    {
        [PluginUiFact]
        public void Folder_depth_keeps_selection_when_subfolders_are_disabled()
        {
            using (var form = CreateForm())
            {
                var depth = (ComboBox)form.Controls.Find("cmbFolderDepth", true).Single();
                var title = (ComboBox)form.Controls.Find("cmbFolderTitleFormat", true).Single();
                var subfolders = (CheckBox)FindByText(form, "子目录");
                depth.SelectedIndex = 3;
                title.SelectedIndex = 1;
                subfolders.Checked = false;
                Assert.False(depth.Enabled);
                Assert.Equal(3, depth.SelectedIndex);
                Assert.True(title.Enabled);
                subfolders.Checked = true;
                Assert.True(depth.Enabled);
                Assert.Equal(3, depth.SelectedIndex);
                var snapshot = form.CaptureAutomationPeekSnapshot();
                Assert.Equal(0, snapshot["folder_max_depth"]);
                Assert.Equal(1, snapshot["folder_title_format"]);
            }
        }

        /// <summary>
        /// 真实构造并显示窗体。必须真的 Show()：控件未随父窗体显示时，
        /// WinForms 的 <c>Control.Visible</c> getter 一律返回 false，断言看不出联动是否生效。
        /// Word Application 传 null（LoadConfiguration 对 null 有兜底并已 try/catch），
        /// 通知服务用不弹窗的桩，避免测试真的弹 MessageBox。
        /// </summary>
        private static InsertPhotosForm CreateForm()
        {
            var form = new InsertPhotosForm(null, new SilentNotificationService());
            form.Show();
            Application.DoEvents();
            return form;
        }

        /// <summary>不弹窗的通知桩：测试只关心布局，绝不真的弹 MessageBox。</summary>
        private sealed class SilentNotificationService : WordTools.Services.Abstractions.INotificationService
        {
            public void ShowInformation(string message, string title)
            {
            }

            public void ShowWarning(string message, string title)
            {
            }

            public void ShowError(string message, string title)
            {
            }

            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
            {
                return DialogResult.No;
            }
        }

        private static void InvokeLayout(InsertPhotosForm form, string methodName)
        {
            var method = typeof(InsertPhotosForm).GetMethod(
                methodName,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);

            Assert.True(method != null, methodName + " 不存在，测试需要与窗体实现同步");
            method.Invoke(form, null);
        }

        private static void SetContinue(InsertPhotosForm form, bool value)
        {
            var checkbox = (CheckBox)form.Controls.Find("chkContinueFromCursor", true).Single();

            // 先归零再设目标值：默认就是未勾选，直接把 Checked 设成 false 不会触发
            // CheckedChanged，联动状态就必须由测试显式驱动一次。
            checkbox.Checked = !value;
            checkbox.Checked = value;

            InvokeLayout(form, "UpdateContinueFromCursorState");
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

        /// <summary>1px 高的分隔线是刻意的装饰，不参与折行高度判定。</summary>
        private static bool IsDecoration(Control control)
        {
            return control is Label && control.Height <= 2;
        }

        [PluginUiFact]
        public void Continue_hint_collapses_when_unchecked_and_expands_when_checked()
        {
            using (var form = CreateForm())
            {
                var hint = (Label)form.Controls.Find("lblContinueHint", true).Single();

                SetContinue(form, false);
                Assert.False(hint.Visible);
                int collapsedHeight = form.ClientSize.Height;

                SetContinue(form, true);
                Assert.True(hint.Visible);

                // 展开必须真的把下面所有内容让开：窗体按提示实测高度变高。
                // 让出的高度 == 提示高度 + 「展开间距 − 收起间距」，因此必须 ≥ 提示高度本身。
                int expandedHeight = form.ClientSize.Height;
                Assert.True(
                    expandedHeight - collapsedHeight >= hint.Height,
                    "勾选接续后窗体必须为提示让出至少一个提示高度，否则提示会压住下面的行");

                // 提示是勾选框的附注，不能按整行间距排：用 LINE_SPACING 会留出一整行空白
                // （200% DPI 下约 84px），现场表现为勾选框下方有一块无主的空洞。
                var checkbox = (CheckBox)form.Controls.Find("chkContinueFromCursor", true).Single();
                int gap = hint.Top - checkbox.Bottom;
                Assert.True(
                    gap < hint.Font.Height * 2,
                    "勾选框与提示之间的空白过大：gap=" + gap + "px，fontHeight=" + hint.Font.Height + "px");

                foreach (Control other in Flatten(form))
                {
                    if (ReferenceEquals(other, hint) || !other.Visible || IsDecoration(other))
                    {
                        continue;
                    }

                    Assert.False(
                        hint.Bounds.IntersectsWith(other.Bounds),
                        "提示标签与 " + (string.IsNullOrEmpty(other.Name) ? other.Text : other.Name)
                        + " 重叠：hint=" + hint.Bounds + " other=" + other.Bounds);
                }
            }
        }

        [PluginUiFact]
        public void Continue_hint_label_never_clips_its_wrapped_text()
        {
            using (var form = CreateForm())
            {
                SetContinue(form, true);
                var hint = (Label)form.Controls.Find("lblContinueHint", true).Single();

                // 这里刻意**不**断言「标签高度 >= 另一套 MeasureText 的结果」：
                // README §9.1 已经确认那是上一轮高 DPI 误判的根源——用另一套测量逻辑再算一遍，
                // 两套 API 的取整差 1px 就会报出并不存在的「文字被裁切」。
                //
                // 真正要锁住的不变量是：高度由 WinForms 按当前 DPI 自己算（AutoSize + 有界宽度），
                // 且标签确实拿到了它自己要求的那个高度。真实裁切会少整整一行（约 28px），
                // 不是 1px。
                Assert.True(hint.AutoSize, "提示标签必须 AutoSize，高度由 WinForms 按当前 DPI 折行算出");
                Assert.True(hint.MaximumSize.Width > 0, "提示标签必须有折行宽度上限");

                int needed = TextRenderer.MeasureText(
                    hint.Text,
                    hint.Font,
                    new Size(hint.MaximumSize.Width, int.MaxValue),
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPadding).Height;

                Assert.True(
                    hint.Height >= needed - 2,
                    string.Format(
                        "提示文字被裁切：独立测量需要 {0}px，标签只有 {1}px（差值超过 1 行取整范围）",
                        needed,
                        hint.Height));
            }
        }

        /// <summary>
        /// 提示标签的折行宽度必须正好等于内容区宽度（分隔线右边界 − 提示左缩进）。
        ///
        /// 已发生的真实缺陷：宽度写成 <c>S(FORM_WIDTH - 45)</c>，而 <c>FORM_WIDTH</c> 已经是缩放后的像素，
        /// 二次缩放让 200% DPI 下标签最大宽度变成 1830px、窗体却只有 960px，文字不再折行、
        /// 被窗体右边框整段裁掉（现场表现为「提示文本太靠边框，显示不全」）。
        /// 这里用分隔线反推内容区边界，判据与 DPI 无关：100% 下同样会失败。
        /// </summary>
        [PluginUiFact]
        public void Continue_hint_wraps_inside_the_content_width()
        {
            using (var form = CreateForm())
            {
                SetContinue(form, true);
                var hint = (Label)form.Controls.Find("lblContinueHint", true).Single();
                var divider = Flatten(form).First(IsDecoration);

                Assert.Equal(divider.Right - hint.Left, hint.MaximumSize.Width);
                Assert.True(
                    hint.Right <= divider.Right,
                    "提示标签越出内容区右边界：hint=" + hint.Bounds + " contentRight=" + divider.Right);
            }
        }

        /// <summary>
        /// 窗体高度必须按内容结算：任何可见控件都不得落到客户区之外。
        ///
        /// 已发生的真实缺陷：改用工整的基准快照后丢掉了「按内容结算窗体高度」这一步，
        /// 200% DPI 下客户区只有 800px，而内容底边在 1165px——底部的「自动编号」、
        /// 「编号对齐」和三个按钮整段看不见，且勾选/取消接续时这个高度都不再随内容变化。
        /// </summary>
        [PluginUiTheory]
        [InlineData(false)]
        [InlineData(true)]
        public void No_control_falls_outside_the_client_area(bool continueFromCursor)
        {
            using (var form = CreateForm())
            {
                SetContinue(form, continueFromCursor);

                foreach (Control control in Flatten(form))
                {
                    if (!control.Visible)
                    {
                        continue;
                    }

                    Assert.True(
                        control.Bottom <= form.ClientSize.Height,
                        "控件落在客户区下方被裁掉：" + Describe(control) + " bounds=" + control.Bounds
                        + " clientHeight=" + form.ClientSize.Height);

                    Assert.True(
                        control.Right <= form.ClientSize.Width,
                        "控件落在客户区右侧被裁掉：" + Describe(control) + " bounds=" + control.Bounds
                        + " clientWidth=" + form.ClientSize.Width);
                }
            }
        }

        private static string Describe(Control control)
        {
            if (!string.IsNullOrEmpty(control.Name))
            {
                return control.Name;
            }

            return string.IsNullOrEmpty(control.Text) ? control.GetType().Name : control.Text;
        }

        private static Control FindByText(Form form, string text)
        {
            return Flatten(form).First(c => string.Equals(c.Text, text, StringComparison.Ordinal));
        }

        /// <summary>
        /// 「每行图片」的数字框必须与同行文字垂直居中对齐。
        ///
        /// 已发生的真实缺陷：NumericUpDown（UpDownBase）的高度由字体算出的 PreferredHeight 定死，
        /// 不认 <c>Size</c> 里写的高度，于是它比按 CTRL_HEIGHT 居中的标签矮一截、紧贴行顶，
        /// 现场看起来数字比「每行图片:」低半格。判据与 DPI 无关：100% 下差 4px 同样会失败。
        /// </summary>
        [PluginUiFact]
        public void Images_per_row_spinner_is_vertically_centered_with_its_label()
        {
            using (var form = CreateForm())
            {
                var num = (NumericUpDown)form.Controls.Find("numImagesPerRow", true).Single();
                var label = FindByText(form, "每行图片:");

                int numCenter = num.Top + num.Height / 2;
                int labelCenter = label.Top + label.Height / 2;

                Assert.True(
                    Math.Abs(numCenter - labelCenter) <= 2,
                    "数字框未与标签垂直居中：num center=" + numCenter + "px，label center=" + labelCenter + "px");
            }
        }

        /// <summary>
        /// 隐藏「去除文件名前序号」行时必须把它那一整行的占位收回去。
        ///
        /// 已发生的真实缺陷：判断「哪些行在它下面」用的是控件**当前** Y，而接续提示收起时
        /// 已经先把下面的行整体上移过，实时 Y 判断于是整行漏判，占位永远留在窗体上——
        /// 现场表现为「图片描述」与「自动编号」之间空出一整行。
        /// 行距基准取自「文件夹:」「范围:」两行的实际间距，与 DPI 无关。
        /// </summary>
        [PluginUiTheory]
        [InlineData(false)]
        [InlineData(true)]
        public void Number_prefix_row_gives_back_its_whole_row_when_hidden(bool continueFromCursor)
        {
            using (var form = CreateForm())
            {
                SetContinue(form, continueFromCursor);

                var descriptionRow = FindByText(form, "图片描述:");
                var autoNumberingRow = FindByText(form, "自动编号");
                int rowPitch = FindByText(form, "范围:").Top - FindByText(form, "文件夹:").Top;
                Assert.True(rowPitch > 0, "行距基准无效：" + rowPitch);

                // 「文件名」→ 该行可见；「无」→ 该行隐藏，两种情况都必须只差一整行。
                ((RadioButton)FindByText(form, "文件名")).Checked = true;
                int visibleTop = autoNumberingRow.Top;

                ((RadioButton)FindByText(form, "无")).Checked = true;
                int hiddenTop = autoNumberingRow.Top;

                Assert.Equal(rowPitch, visibleTop - hiddenTop);
                Assert.Equal(rowPitch, autoNumberingRow.Top - descriptionRow.Top);
            }
        }

        /// <summary>
        /// 提示的展开/收起必须是严格互逆的：反复切换不能累积漂移，
        /// 否则第二次勾选时控件会整体错位或与提示重叠。
        /// </summary>
        [PluginUiFact]
        public void Toggling_continue_is_reversible_without_drift()
        {
            using (var form = CreateForm())
            {
                var hint = (Label)form.Controls.Find("lblContinueHint", true).Single();

                SetContinue(form, true);
                var firstChecked = Snapshot(form);
                var firstHint = hint.Bounds;
                var firstHeight = form.ClientSize.Height;

                SetContinue(form, false);
                SetContinue(form, true);
                SetContinue(form, false);
                SetContinue(form, true);

                Assert.Equal(firstHint, hint.Bounds);
                Assert.Equal(firstHeight, form.ClientSize.Height);

                foreach (var entry in firstChecked)
                {
                    Assert.Equal(entry.Value, entry.Key.Bounds);
                }
            }
        }

        /// <summary>
        /// 勾选 / 取消接续只切换提示可见性、窗体高度与「插入文件夹」可用性；
        /// 未勾选时提示不得再占用任何高度（否则窗体留出一大块空白）。
        /// </summary>
        [PluginUiFact]
        public void Collapsed_hint_does_not_reserve_blank_space()
        {
            using (var form = CreateForm())
            {
                var hint = (Label)form.Controls.Find("lblContinueHint", true).Single();

                SetContinue(form, true);
                var expanded = Snapshot(form);
                int expandedHeight = form.ClientSize.Height;

                SetContinue(form, false);
                Assert.False(hint.Visible);

                // 收起让出的高度就是提示下方所有控件需要上移的距离。
                int shift = expandedHeight - form.ClientSize.Height;
                Assert.True(shift >= hint.Height, "收起时必须真的把提示占的高度还回去");

                // 提示下方的每一件控件都必须整体上移同样的距离，否则会与提示重叠或留下空白。
                foreach (var entry in expanded)
                {
                    if (entry.Key.Top < hint.Bottom)
                    {
                        continue;
                    }

                    Assert.Equal(entry.Value.Top - shift, entry.Key.Top);
                }

                var insertFromFolder = (Button)form.Controls.Find("btnInsertFromFolder", true).Single();
                Assert.True(insertFromFolder.Enabled);
            }
        }

        /// <summary>
        /// 键盘 Tab 顺序必须等于视觉顺序（同一行从左到右）。
        ///
        /// 已发生的真实缺陷：窗体级控件的 TabIndex 有重复值——「最小高度」文本框写成 4，
        /// 与「每行图片」数字框撞号，而三个单选项容器面板根本没有显式 TabIndex（默认全为 0，
        /// 与「文件夹」文本框撞号）。WinForms 对相同 TabIndex 退化到按 z 序排列，
        /// 结果是 Tab 从第二行直接跳到窗体底部的按钮组、再跳回中间，用户完全无法预期焦点落点。
        ///
        /// 判据只依赖「容器内 TabIndex 互不相同」+「按 (Top, Left) 排序与按 TabIndex 排序一致」，
        /// 与 DPI、字体和具体像素无关。
        ///
        /// 第二根轴刻意打开「文件名」描述与「自动编号」：这两项会让「去除文件名前序号」行
        /// 出现、并启用编号位置与编号对齐两组单选项。不打开它们就只覆盖到窗体的一半控件，
        /// 而默认状态下被隐藏/禁用的控件根本不在 Tab 顺序里（变异验证：只跑默认状态时，
        /// 把「去除文件名前序号」的 TabIndex 改成 99 也能通过）。
        /// </summary>
        [PluginUiTheory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void Tab_order_follows_the_visual_order(bool continueFromCursor, bool allOptionsEnabled)
        {
            using (var form = CreateForm())
            {
                SetContinue(form, continueFromCursor);

                if (allOptionsEnabled)
                {
                    ((RadioButton)FindByText(form, "文件名")).Checked = true;
                    ((CheckBox)FindByText(form, "自动编号")).Checked = true;
                }

                AssertTabOrderMatchesVisualOrder(form);
            }
        }

        private static void AssertTabOrderMatchesVisualOrder(Control container)
        {
            var participants = container.Controls
                .Cast<Control>()
                .Where(ParticipatesInTabOrder)
                .ToList();

            if (participants.Count > 1)
            {
                var byTabIndex = participants
                    .OrderBy(c => c.TabIndex)
                    .ThenBy(container.Controls.GetChildIndex)
                    .Select(Describe)
                    .ToArray();

                // 重复的 TabIndex 会让顺序退化成 z 序，代码上再也看不出真实 Tab 顺序。
                Assert.Equal(
                    participants.Count,
                    participants.Select(c => c.TabIndex).Distinct().Count());

                var byVisualPosition = participants
                    .OrderBy(c => c.Top)
                    .ThenBy(c => c.Left)
                    .Select(Describe)
                    .ToArray();

                Assert.Equal(byVisualPosition, byTabIndex);
            }

            foreach (Control child in container.Controls)
            {
                AssertTabOrderMatchesVisualOrder(child);
            }
        }

        /// <summary>
        /// 参与 Tab 顺序的子控件：可获取焦点的控件，以及内部还有可获取焦点控件的容器。
        /// 容器本身不接收焦点，但它的 TabIndex 决定内部控件在整窗顺序中的位置。
        /// </summary>
        private static bool ParticipatesInTabOrder(Control control)
        {
            if (!control.Visible || !control.Enabled)
            {
                return false;
            }

            if (IsTabContainer(control))
            {
                return control.Controls.Cast<Control>().Any(ParticipatesInTabOrder);
            }

            return control.TabStop && !(control is Label);
        }

        private static bool IsTabContainer(Control control)
        {
            return control is Panel
                || control is GroupBox
                || control is TableLayoutPanel
                || control is FlowLayoutPanel;
        }

        private static Dictionary<Control, Rectangle> Snapshot(InsertPhotosForm form)
        {
            return Flatten(form)
                .Where(c => !string.Equals(c.Name, "lblContinueHint", StringComparison.Ordinal))
                .ToDictionary(c => c, c => c.Bounds);
        }
    }
}
