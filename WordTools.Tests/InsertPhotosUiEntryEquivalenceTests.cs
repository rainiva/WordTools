using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Services;
using WordTools.Services.Numbering;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 计划步骤 1「三入口等价」中两个真实 UI 入口的行为门禁。
    ///
    /// 为什么必须是行为测试而不是源码字符串断言：窗体两个 handler 各自逐字复制了控件读取段
    /// （<c>BtnInsertFromFolder_Click</c> 与 <c>BtnSelectFiles_Click</c>），只有一侧被改动时
    /// 字符串断言不会转红。这里真的设控件状态、真的走 Click 订阅链，比对两个入口产出的合同。
    ///
    /// 默认无界面门禁（INV-TEST-HEADLESS）：本类不调用 Show()。驱动按钮沿用
    /// <see cref="SettingsWriteFailureTests"/> 已验证的做法——.NET 8 WinForms 的
    /// <c>ButtonBase.PerformClick</c> 在父窗体未显示（子控件 Visible 恒为 false）时直接短路，
    /// 因此反射调用 <c>Control.OnClick</c>，即 PerformClick 通过守卫后的同一出口，
    /// 生产处理器仍由窗体自身注册，行为合同不变。
    ///
    /// 必须串行（<c>[Collection(WinFormsUiCollection.Name)]</c>）：本类与
    /// <see cref="InsertPhotosAutomationGateTests"/> 都写同一个进程级环境变量门闩
    /// <c>WORDTOOLS_UI_AUTOMATION</c>，而环境变量是进程共享、非线程隔离的。xUnit 默认按类并行时，
    /// 另一集合把门闩清零会让选文件入口落到真实 <c>OpenFileDialog</c>，整次运行挂死。
    /// </summary>
    [Collection(WinFormsUiCollection.Name)]
    public sealed class InsertPhotosUiEntryEquivalenceTests
    {
        /// <summary>
        /// 文件夹入口会先校验目录存在，因此必须用真实存在的目录；图片文件路径不需要存在
        /// （选文件入口只校验非空，父目录写回走注入的 settings port）。
        /// </summary>
        private static readonly string ExistingFolder = Path.GetTempPath().TrimEnd('\\');

        private const string StubFolder = @"C:\StubImages";

        [Theory]
        [InlineData(4, 0)]
        [InlineData(-1, 0)]
        [InlineData(1, 9)]
        public void Invalid_preset_options_survive_ui_projection_and_match_headless_rejection(int depth, int title)
        {
            RecordingNotificationService notifications;
            using (var form = CreateForm(out notifications))
            {
                var view = (IInsertPhotosViewPort)form;
                var state = view.CaptureState();
                state.FolderPath = ExistingFolder;
                state.FolderMaxDepth = depth;
                state.FolderTitleFormat = (FolderTitleFormat)title;
                view.Render(state);
                var captured = view.CaptureState();
                Assert.Equal(depth, captured.FolderMaxDepth);
                Assert.Equal((FolderTitleFormat)title, captured.FolderTitleFormat);

                var input = InsertPhotosAutomationGate.CreateInputFromPreset(new InsertPhotosAutomationFormPreset
                {
                    FolderMaxDepth = depth,
                    FolderTitleFormat = (FolderTitleFormat)title,
                });
                input.Mode = InsertPhotosRequestMode.Folder;
                input.FolderPath = ExistingFolder;
                Assert.Throws<ArgumentOutOfRangeException>(() => new InsertPhotosRequestFactory().Create(input));
                var failure = Assert.Throws<TargetInvocationException>(() => ClickButton(form, "btnInsertFromFolder"));
                Assert.IsType<InvalidOperationException>(failure.InnerException);
                Assert.Contains(depth == 1 ? "titleFormat" : "maxDepth", failure.InnerException.Message);
                Assert.Null(form.PendingRequest);

                GetControl<ComboBox>(form, "cmbFolderDepth").SelectedIndex = 1;
                GetControl<ComboBox>(form, "cmbFolderTitleFormat").SelectedIndex = 1;
                ClickButton(form, "btnInsertFromFolder");
                Assert.Equal(2, form.PendingRequest.FolderOptions.MaxDepth);
                Assert.Equal(FolderTitleFormat.RelativePath, form.PendingRequest.FolderOptions.TitleFormat);
            }
        }

        [Theory]
        [InlineData(0, 1)]
        [InlineData(1, 2)]
        [InlineData(2, 3)]
        [InlineData(3, 0)]
        public void Folder_controls_and_automation_input_preserve_the_same_options(int index, int depth)
        {
            RecordingNotificationService notifications;
            using (var form = CreateForm(out notifications))
            {
                GetControl<ComboBox>(form, "cmbFolderDepth").SelectedIndex = index;
                GetControl<ComboBox>(form, "cmbFolderTitleFormat").SelectedIndex = 1;
                SetCheckBox(form, "chkIncludeSubFolder", true);
                SetText(form, "txtFolderPath", ExistingFolder);
                ClickButton(form, "btnInsertFromFolder");
                var actual = AssertRequestProduced(form, notifications);

                var input = InsertPhotosAutomationGate.CreateInputFromPreset(
                    new InsertPhotosAutomationFormPreset
                    {
                        FolderMaxDepth = depth,
                        FolderTitleFormat = FolderTitleFormat.RelativePath,
                    });
                input.Mode = InsertPhotosRequestMode.Folder;
                input.FolderPath = ExistingFolder;
                var expected = new InsertPhotosRequestFactory().Create(input);
                Assert.Equal(expected.FolderOptions.MaxDepth, actual.FolderOptions.MaxDepth);
                Assert.Equal(expected.FolderOptions.TitleFormat, actual.FolderOptions.TitleFormat);
            }
        }

        [Theory]
        // 描述来源三选择 × 原生开关 × 对齐 × 编号位置 × 每行图片数。
        // native + after 两行是归一路径：窗体投影与工厂归一必须给出同一个 before。
        [InlineData(0, false, false, false, 2)]
        [InlineData(1, false, true, false, 3)]
        [InlineData(2, false, false, true, 4)]
        [InlineData(0, true, true, true, 2)]
        [InlineData(1, true, false, true, 1)]
        [InlineData(1, true, false, false, 4)]
        public void Both_ui_entries_and_the_automation_entry_agree_on_the_logical_options(
            int descriptionChoice, bool useNativeNumbering, bool alignCenter, bool afterDescription, int imagesPerRow)
        {
            var withFiles = RunSelectedFilesEntry(
                descriptionChoice, useNativeNumbering, alignCenter, afterDescription, imagesPerRow);
            var fromFolder = RunFolderEntry(
                descriptionChoice, useNativeNumbering, alignCenter, afterDescription, imagesPerRow);
            var automated = BuildAutomationRequest(
                descriptionChoice, useNativeNumbering, alignCenter, afterDescription, imagesPerRow);

            // 与唯一决策点对照：编号两字段必须是 policy 的输出，而不是控件原始值。
            var expectedNumbering = NumberingOptionsPolicy.Normalize(
                useNativeNumbering, alignCenter ? 2 : 1, afterDescription ? 2 : 1);

            foreach (var entry in new[] { withFiles, fromFolder, automated })
            {
                Assert.Equal(expectedNumbering.NumberAlignment, entry.NumberAlignment);
                Assert.Equal(expectedNumbering.NumberPosition, entry.NumberPosition);
                Assert.Equal(useNativeNumbering, entry.UseNativeNumbering);
                Assert.True(entry.NeedAutoNumbering);
                Assert.Equal(imagesPerRow, entry.ImagesPerRow);
                Assert.Equal(WordTools.Services.Images.ImageDimensionPolicy.ConvertCMToPoints(2f), entry.MinHeight);
                Assert.Equal(descriptionChoice == 0, entry.NeedDescription);
                Assert.Equal(descriptionChoice == 1, entry.UseFileNameAsDescription);
                Assert.Equal(descriptionChoice == 2, entry.UseFolderNameAsDescription);
                Assert.True(entry.RemoveFilenameNumberPrefix);
            }

            // 横向锁死：两个真实 UI 入口之间不得因单侧改动而漂移。
            Assert.Equal(fromFolder.NumberPosition, withFiles.NumberPosition);
            Assert.Equal(fromFolder.NumberAlignment, withFiles.NumberAlignment);
            Assert.Equal(fromFolder.NeedDescription, withFiles.NeedDescription);
            Assert.Equal(fromFolder.UseFileNameAsDescription, withFiles.UseFileNameAsDescription);
            Assert.Equal(fromFolder.UseFolderNameAsDescription, withFiles.UseFolderNameAsDescription);
            Assert.Equal(fromFolder.RemoveFilenameNumberPrefix, withFiles.RemoveFilenameNumberPrefix);
            Assert.Equal(fromFolder.ImagesPerRow, withFiles.ImagesPerRow);
        }

        [Fact]
        public void Folder_ui_entry_carries_the_scope_flags_that_other_entries_cannot_produce()
        {
            // 「目录范围」只有文件夹入口能产出：自动化入口靠预设、选文件入口按定义无关。
            // 这条把文件夹入口的 scope 字段钉在控件状态上，防止 handler 只改一侧。
            RecordingNotificationService notifications;
            using (var form = CreateForm(out notifications))
            {
                SetDescription(form, 1);
                SetCheckBox(form, "chkAutoNumbering", true);
                SetCheckBox(form, "chkIncludeRoot", true);
                SetCheckBox(form, "chkIncludeSubFolder", false);
                SetCheckBox(form, "chkRemoveNumberPrefix", true);
                SetSpinner(form, "numImagesPerRow", 2);
                SetText(form, "txtFolderPath", ExistingFolder);
                SetText(form, "txtImageHeight", "2");

                ClickButton(form, "btnInsertFromFolder");

                var request = AssertRequestProduced(form, notifications);
                Assert.Equal(InsertPhotosRequestMode.Folder, request.Mode);
                Assert.Equal(ExistingFolder, request.FolderPath);
                Assert.True(request.IncludeRootImages);
                Assert.False(request.IncludeSubFolderImages);
                // 接续勾选时文件夹入口会在扫描前显式拒绝，因此合同里恒为 false。
                Assert.False(request.ContinueFromCursor);
                Assert.Null(request.SelectedFiles);
            }
        }

        [Fact]
        public void File_ui_entry_carries_the_selection_and_the_continue_flag()
        {
            Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.EnableEnvVar, "1");
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.SelectedFilesEnvVar,
                StubFolder + @"\01.jpg;" + StubFolder + @"\02.jpg");
            try
            {
                RecordingNotificationService notifications;
                using (var form = CreateForm(out notifications))
                {
                    SetDescription(form, 1);
                    SetCheckBox(form, "chkAutoNumbering", true);
                    SetCheckBox(form, "chkRemoveNumberPrefix", true);
                    SetCheckBox(form, "chkContinueFromCursor", true);
                    SetSpinner(form, "numImagesPerRow", 3);
                    SetText(form, "txtImageHeight", "2");

                    ClickButton(form, "btnSelectFiles");

                    var request = AssertRequestProduced(form, notifications);
                    Assert.Equal(InsertPhotosRequestMode.SelectedFiles, request.Mode);
                    Assert.Equal(2, request.SelectedFiles.Length);
                    Assert.True(request.ContinueFromCursor);
                    Assert.Null(request.FolderPath);
                }
            }
            finally
            {
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.EnableEnvVar, null);
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.SelectedFilesEnvVar, null);
            }
        }

        private static InsertPhotosRequest RunFolderEntry(
            int descriptionChoice, bool useNativeNumbering, bool alignCenter, bool afterDescription, int imagesPerRow)
        {
            RecordingNotificationService notifications;
            using (var form = CreateForm(out notifications))
            {
                SetLogicalOptions(form, descriptionChoice, useNativeNumbering, alignCenter, afterDescription, imagesPerRow);
                SetCheckBox(form, "chkIncludeRoot", true);
                SetCheckBox(form, "chkIncludeSubFolder", true);
                SetText(form, "txtFolderPath", ExistingFolder);
                SetText(form, "txtImageHeight", "2");

                ClickButton(form, "btnInsertFromFolder");

                return AssertRequestProduced(form, notifications);
            }
        }

        private static InsertPhotosRequest RunSelectedFilesEntry(
            int descriptionChoice, bool useNativeNumbering, bool alignCenter, bool afterDescription, int imagesPerRow)
        {
            Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.EnableEnvVar, "1");
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.SelectedFilesEnvVar,
                StubFolder + @"\01.jpg;" + StubFolder + @"\02.jpg");
            try
            {
                RecordingNotificationService notifications;
                using (var form = CreateForm(out notifications))
                {
                    SetLogicalOptions(form, descriptionChoice, useNativeNumbering, alignCenter, afterDescription, imagesPerRow);
                    SetText(form, "txtImageHeight", "2");

                    ClickButton(form, "btnSelectFiles");

                    return AssertRequestProduced(form, notifications);
                }
            }
            finally
            {
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.EnableEnvVar, null);
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.SelectedFilesEnvVar, null);
            }
        }

        /// <summary>
        /// 自动化入口：预设 → 唯一输入映射 → 唯一工厂。与窗体入口比的是同一组逻辑选项，
        /// 因此这里必须走生产映射（<c>CreateInputFromPreset</c>），不得手搓合同。
        /// </summary>
        private static InsertPhotosRequest BuildAutomationRequest(
            int descriptionChoice, bool useNativeNumbering, bool alignCenter, bool afterDescription, int imagesPerRow)
        {
            var preset = new InsertPhotosAutomationFormPreset
            {
                NeedDescription = descriptionChoice == 0,
                UseFileNameAsDescription = descriptionChoice == 1,
                UseFolderNameAsDescription = descriptionChoice == 2,
                RemoveFilenameNumberPrefix = true,
                NeedAutoNumbering = true,
                UseNativeNumbering = useNativeNumbering,
                NumberAlignment = alignCenter ? 2 : 1,
                NumberPosition = afterDescription ? 2 : 1,
                ImagesPerRow = imagesPerRow,
                MinHeightCm = 2f,
            };

            return new InsertPhotosRequestFactory()
                .Create(InsertPhotosAutomationGate.CreateInputFromPreset(preset));
        }

        private static InsertPhotosRequest AssertRequestProduced(
            InsertPhotosForm form, RecordingNotificationService notifications)
        {
            var request = form.PendingRequest;
            Assert.True(
                request != null,
                "真实 Click 处理器未产出 PendingRequest，说明被前置校验拦下（测试与窗体校验需同步）。窗体反馈："
                + string.Join(" | ", notifications.Messages));
            Assert.Empty(notifications.Messages);
            return request;
        }

        private static void SetLogicalOptions(
            InsertPhotosForm form,
            int descriptionChoice,
            bool useNativeNumbering,
            bool alignCenter,
            bool afterDescription,
            int imagesPerRow)
        {
            SetDescription(form, descriptionChoice);
            SetCheckBox(form, "chkRemoveNumberPrefix", true);
            SetCheckBox(form, "chkAutoNumbering", true);
            SetRadio(form, "optNumberBeforeDesc", !afterDescription);
            SetRadio(form, "optNumberAfterDesc", afterDescription);
            SetRadio(form, "optAlignLeft", !alignCenter);
            SetRadio(form, "optAlignCenter", alignCenter);
            // 原生开关最后设：它的 CheckedChanged 会驱动编号区启用/投影，设在前面会盖掉位置单选。
            SetCheckBox(form, "chkUseNativeNumbering", useNativeNumbering);
            SetSpinner(form, "numImagesPerRow", imagesPerRow);
        }

        private static InsertPhotosForm CreateForm(out RecordingNotificationService notifications)
        {
            notifications = new RecordingNotificationService();
            // 三个作用域桩与 presenter 特征测试共用（见 TestInfrastructure），初值保持本类原样：
            // 用户默认目录/高度非空，会话每行 2 张，文档不覆盖任何键。
            var service = new InsertPhotosSettingsService(
                new StubInsertPhotosUserSettingsStore
                {
                    Value = new InsertPhotosUserSettings
                    {
                        LastFolderPath = StubFolder,
                        LastImageHeightCm = "2",
                    },
                },
                new StubInsertPhotosDocumentSettingsStore(),
                new StubInsertPhotosSessionSettingsStore());
            return new InsertPhotosForm(null, notifications, service);
        }

        /// <summary>
        /// 取窗体的控件字段（而非按 Name 在控件树里搜）：描述来源一行有四个互斥单选，
        /// 按名字搜会撞上「同名多处」歧义而假失败，字段引用才是生产 handler 真正读的对象。
        /// </summary>
        private static T GetControl<T>(InsertPhotosForm form, string fieldName) where T : Control
        {
            var field = typeof(InsertPhotosForm).GetField(
                fieldName,
                BindingFlags.Instance | BindingFlags.NonPublic);
            Assert.True(field != null, fieldName + " 字段不存在，测试需与窗体实现同步");
            var control = field.GetValue(form) as T;
            Assert.True(control != null, fieldName + " 不是预期的 " + typeof(T).Name + " 控件");
            return control;
        }

        private static void SetDescription(InsertPhotosForm form, int choice)
        {
            // 描述来源在窗体上是互斥单选，按名称设值即走真实的单选互斥链。
            SetRadio(form, "optNeedDescription", choice == 0);
            SetRadio(form, "optUseFilename", choice == 1);
            SetRadio(form, "optUseFolderName", choice == 2);
        }

        private static void SetRadio(InsertPhotosForm form, string name, bool value)
        {
            GetControl<RadioButton>(form, name).Checked = value;
        }

        private static void SetCheckBox(InsertPhotosForm form, string name, bool value)
        {
            GetControl<CheckBox>(form, name).Checked = value;
        }

        private static void SetSpinner(InsertPhotosForm form, string name, int value)
        {
            GetControl<NumericUpDown>(form, name).Value = value;
        }

        private static void SetText(InsertPhotosForm form, string name, string value)
        {
            GetControl<TextBox>(form, name).Text = value;
        }

        private static void ClickButton(InsertPhotosForm form, string name)
        {
            var button = GetControl<Button>(form, name);
            typeof(Control)
                .GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(button, new object[] { EventArgs.Empty });
        }

        /// <summary>
        /// 记录型通知桩：不弹窗，但把告警留作失败证据——「静默返回」正是本类要排除的路径。
        /// </summary>
        private sealed class RecordingNotificationService : WordTools.Services.Abstractions.INotificationService
        {
            public readonly List<string> Messages = new List<string>();

            public void ShowInformation(string message, string title)
            {
                Messages.Add("[info] " + message);
            }

            public void ShowWarning(string message, string title)
            {
                Messages.Add("[warn] " + message);
            }

            public void ShowError(string message, string title)
            {
                throw new InvalidOperationException("窗体在无头测试中报错： " + message);
            }

            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
            {
                return DialogResult.No;
            }
        }
    }
}
