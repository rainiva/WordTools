using System;
using System.Collections.Generic;
using System.IO;
using WordTools.Services;
using WordTools.Services.Numbering;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// Task 9 步骤 1：插图 presenter 的行为特征测试（committed-RED 起点）。
    ///
    /// 覆盖简报要求的七类行为：加载设置、无效高度、空目录、取消选择、保存失败提示、
    /// folder/selected 请求生成、自动化预设投影。
    ///
    /// 为什么测 presenter 而不是继续测窗体：窗体侧的入口等价性已由
    /// <see cref="InsertPhotosUiEntryEquivalenceTests"/> 钉住（真控件 + 真 Click 链）。
    /// 本类的价值在于把「决策与编排」从 WinForms 里剥出来单独立约：视图合同只用
    /// <see cref="IInsertPhotosViewPort"/> 假实现，因此这些断言不依赖 Show()、消息泵与前台，
    /// 也不受控件互斥链的影响（INV-TEST-HEADLESS）。
    ///
    /// 串行原因同 <see cref="InsertPhotosUiEntryEquivalenceTests"/>：<see cref="InsertPhotosPresenter.Initialize"/>
    /// 会读进程级门闩 <c>WORDTOOLS_UI_AUTOMATION</c>，而该类写入同一变量。
    /// </summary>
    [Collection(WinFormsUiCollection.Name)]
    public sealed class InsertPhotosPresenterTests
    {
        /// <summary>文件夹入口会校验目录存在，因此必须用真实存在的目录。</summary>
        private static readonly string ExistingFolder = Path.GetTempPath().TrimEnd('\\');

        private const string MissingFolder = @"C:\WordTools-NoSuchFolder-For-Presenter-Tests";

        private readonly FakeInsertPhotosViewPort _view = new FakeInsertPhotosViewPort();
        private readonly StubInsertPhotosUserSettingsStore _user = new StubInsertPhotosUserSettingsStore
        {
            Value = new InsertPhotosUserSettings
            {
                LastFolderPath = ExistingFolder,
                LastImageHeightCm = "2",
                UseFilenameAsDescription = true,
                RemoveFilenameNumberPrefix = true,
                IncludeSubFolderImages = false,
                AutoNumbering = true,
                NumberAlignment = 2,
                NumberPosition = 1,
            },
        };
        private readonly StubInsertPhotosDocumentSettingsStore _document = new StubInsertPhotosDocumentSettingsStore();
        private readonly StubInsertPhotosSessionSettingsStore _session = new StubInsertPhotosSessionSettingsStore
        {
            Value = new InsertPhotosSessionSettings { ImagesPerRow = 3 },
        };

        private InsertPhotosPresenter CreatePresenter()
        {
            // application 传 null：无 Word 上下文，文档作用域不参与解析，
            // 现有原生编号探测（TryReadFromCurrentTable）在无头下必须返回「未发现」。
            return new InsertPhotosPresenter(
                _view, new InsertPhotosSettingsService(_user, _document, _session), null);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        public void Folder_options_reach_request_and_saved_defaults(int depth)
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.FolderMaxDepth = depth;
            _view.State.FolderTitleFormat = FolderTitleFormat.RelativePath;

            presenter.InsertFromFolder();

            var request = Assert.Single(_view.Requests);
            Assert.Equal(depth, request.FolderOptions.MaxDepth);
            Assert.Equal(FolderTitleFormat.RelativePath, request.FolderOptions.TitleFormat);
            Assert.Equal(depth, _user.Value.FolderMaxDepth);
            Assert.Equal(FolderTitleFormat.RelativePath, _user.Value.FolderTitleFormat);
        }

        [Theory]
        [InlineData(0, 1)]
        [InlineData(4, 0)]
        [InlineData(-1, 0)]
        [InlineData(1, 9)]
        public void Selected_files_do_not_inherit_folder_options(int depth, int title)
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFileSelection(_view.State);
            _view.State.FolderMaxDepth = depth;
            _view.State.FolderTitleFormat = (FolderTitleFormat)title;
            _view.FilesToReturn = new[] { Path.Combine(ExistingFolder, "a.jpg") };

            presenter.SelectFiles();

            var request = Assert.Single(_view.Requests);
            Assert.Equal(1, request.FolderOptions.MaxDepth);
            Assert.Equal(FolderTitleFormat.CurrentFolderName, request.FolderOptions.TitleFormat);
        }

        [Theory]
        [InlineData(4, 0)]
        [InlineData(-1, 0)]
        [InlineData(1, 9)]
        public void Invalid_folder_options_do_not_write_any_settings(int depth, int title)
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.FolderMaxDepth = depth;
            _view.State.FolderTitleFormat = (FolderTitleFormat)title;

            presenter.InsertFromFolder();

            Assert.Empty(_view.Requests);
            Assert.Single(_view.OperationFailures);
            Assert.Equal(0, _view.AcceptCount);
            Assert.Equal(0, _user.SaveCount);
            Assert.Equal(0, _document.SaveCount);
            Assert.Null(_session.LastSaved);
        }

        [Theory]
        [InlineData(false, false, false, false, false, false, 2)]
        [InlineData(false, false, true, false, false, false, 2)]
        [InlineData(false, true, false, false, false, false, 2)]
        [InlineData(false, true, true, false, false, false, 2)]
        [InlineData(true, false, false, false, false, false, 2)]
        [InlineData(true, false, true, false, false, false, 2)]
        [InlineData(true, true, false, true, false, true, 2)]
        [InlineData(true, true, true, true, true, false, 1)]
        public void Numbering_projection_preserves_the_description_and_native_constraints(
            bool hasDescription, bool autoNumbering, bool nativeNumbering,
            bool expectedAuto, bool expectedNative, bool expectedAfterEnabled, int expectedPosition)
        {
            var state = new InsertPhotosFormState
            {
                DescriptionSource = hasDescription
                    ? InsertPhotosDescriptionSource.Manual : InsertPhotosDescriptionSource.None,
                AutoNumbering = autoNumbering,
                UseNativeNumbering = nativeNumbering,
                NumberPosition = 2,
                NumberAlignment = 2,
            };

            var result = InsertPhotosPresenter.ProjectNumberingState(state);

            Assert.Equal(hasDescription, result.AutoNumberingEnabled);
            Assert.Equal(expectedAuto, result.AutoNumbering);
            Assert.Equal(expectedNative, result.UseNativeNumbering);
            Assert.Equal(expectedAuto, result.NativeNumberingEnabled);
            Assert.Equal(expectedAuto, result.NumberAlignmentEnabled);
            Assert.Equal(expectedAfterEnabled, result.NumberAfterDescEnabled);
            Assert.Equal(expectedPosition, result.NumberPosition);
            Assert.Equal(2, state.NumberPosition);
            Assert.Equal(nativeNumbering, state.UseNativeNumbering);
        }

        [Fact]
        public void Images_per_row_changes_write_only_the_session()
        {
            CreatePresenter().SaveImagesPerRow(4);

            Assert.Equal(4, _session.LastSaved.ImagesPerRow);
            Assert.Equal(0, _user.SaveCount);
            Assert.Equal(0, _document.SaveCount);
            Assert.Empty(_view.SaveFailures);
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Images_per_row_write_failure_reaches_the_view_without_escaping()
        {
            _session.SaveFailure = new IOException("session denied");

            var error = Record.Exception(() => CreatePresenter().SaveImagesPerRow(4));

            Assert.Null(error);
            Assert.Contains("session denied", Assert.Single(_view.SaveFailures));
            Assert.Null(_session.LastSaved);
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Automation_peek_projects_the_current_view_without_saving_or_rendering()
        {
            _view.State = new InsertPhotosFormState
            {
                FolderPath = " C:\\images ",
                ImageHeightText = " 3 ",
                DescriptionSource = InsertPhotosDescriptionSource.FolderName,
                IncludeRootImages = false,
                IncludeSubFolderImages = true,
                AutoNumbering = true,
                UseNativeNumbering = true,
                NumberAlignment = 1,
                NumberPosition = 2,
                ImagesPerRow = 4,
                ContinueFromCursor = true,
            };
            var expected = new Dictionary<string, object>
            {
                ["folder_path"] = "C:\\images",
                ["image_height_cm"] = "3",
                ["need_description"] = false,
                ["use_filename_as_description"] = false,
                ["use_folder_name_as_description"] = true,
                ["include_root_images"] = false,
                ["include_subfolder_images"] = true,
                ["folder_max_depth"] = 1,
                ["folder_title_format"] = 0,
                ["auto_numbering"] = true,
                ["number_alignment_center"] = false,
                ["number_after_description"] = true,
                ["images_per_row"] = 4,
                ["continue_from_cursor"] = true,
            };

            var actual = CreatePresenter().CaptureAutomationPeekSnapshot();

            Assert.Equal(expected.Count, actual.Count);
            foreach (var entry in expected)
            {
                Assert.Equal(entry.Value, actual[entry.Key]);
            }
            Assert.Empty(_view.Rendered);
            Assert.Empty(_view.Requests);
            Assert.Equal(0, _user.SaveCount);
            Assert.Null(_session.LastSaved);
            Assert.Equal(2, _view.State.NumberPosition);
        }

        [Fact]
        public void Automation_state_json_preserves_the_existing_string_and_boolean_contract()
        {
            _view.State.FolderPath = "C:\\images\\\"quoted\"";
            _view.State.ImagesPerRow = 4;

            var json = CreatePresenter().BuildAutomationStateJson();

            Assert.Contains("\"folder_path\":\"C:\\\\images\\\\\\\"quoted\\\"\"", json);
            Assert.Contains("\"images_per_row\":\"4\"", json);
            Assert.Contains("\"auto_numbering\":false", json);
            Assert.Empty(_view.Rendered);
            Assert.Null(_session.LastSaved);
        }

        [Fact]
        public void Initialize_projects_settings_snapshot_onto_the_view_port()
        {
            CreatePresenter().Initialize();

            var state = Assert.Single(_view.Rendered);
            Assert.Equal(ExistingFolder, state.FolderPath);
            Assert.Equal("2", state.ImageHeightText);
            Assert.Equal(InsertPhotosDescriptionSource.Filename, state.DescriptionSource);
            Assert.True(state.RemoveFilenameNumberPrefix);
            Assert.True(state.IncludeRootImages);
            Assert.False(state.IncludeSubFolderImages);
            Assert.True(state.AutoNumbering);
            Assert.False(state.UseNativeNumbering);
            Assert.Equal(2, state.NumberAlignment);
            Assert.Equal(1, state.NumberPosition);
            Assert.Equal(3, state.ImagesPerRow);
            // 接续开关每次打开窗体一律默认关闭，不持久化。
            Assert.False(state.ContinueFromCursor);
        }

        [Fact]
        public void Initialize_drops_a_stored_folder_that_no_longer_exists()
        {
            _user.Value.LastFolderPath = MissingFolder;

            CreatePresenter().Initialize();

            Assert.Equal(string.Empty, Assert.Single(_view.Rendered).FolderPath);
        }

        [Theory]
        // 描述来源四个键同时为真时的优先级必须唯一：folder 名 > 文件名 > 需要描述 > 不描述。
        // expected 用 int（(InsertPhotosDescriptionSource) 的序号）：测试类是 public，
        // 不能把 internal 的产品枚举写进 public 签名，只能在断言里转。
        [InlineData(true, true, true, 3)]
        [InlineData(false, true, true, 2)]
        [InlineData(false, false, true, 1)]
        [InlineData(false, false, false, 0)]
        public void Initialize_resolves_the_description_source_by_one_priority_chain(
            bool useFolderName, bool useFilename, bool needDescription, int expectedSource)
        {
            _user.Value.UseFolderNameAsDescription = useFolderName;
            _user.Value.UseFilenameAsDescription = useFilename;
            _user.Value.NeedDescription = needDescription;

            CreatePresenter().Initialize();

            var expected = (InsertPhotosDescriptionSource)expectedSource;
            Assert.Equal(expected, Assert.Single(_view.Rendered).DescriptionSource);
        }

        [Fact]
        public void Folder_submission_without_a_path_is_rejected_before_anything_is_saved()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            _view.State.FolderPath = string.Empty;

            presenter.InsertFromFolder();

            Assert.Equal("请选择文件夹！", Assert.Single(_view.ValidationMessages));
            Assert.Equal(InsertPhotosValidationTarget.None, Assert.Single(_view.FocusTargets));
            Assert.Empty(_view.Requests);
            Assert.Equal(0, _view.AcceptCount);
            Assert.Equal(0, _user.SaveCount);
        }

        [Fact]
        public void Folder_submission_with_a_stale_path_asks_to_reselect_and_focuses_the_path_box()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            _view.State.FolderPath = MissingFolder;

            presenter.InsertFromFolder();

            var message = Assert.Single(_view.ValidationMessages);
            Assert.Contains("所选文件夹不存在", message);
            Assert.Equal(InsertPhotosValidationTarget.FolderPath, Assert.Single(_view.FocusTargets));
            Assert.Empty(_view.Requests);
            Assert.Equal(0, _user.SaveCount);
        }

        [Fact]
        public void Folder_submission_requires_at_least_one_scope()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.IncludeRootImages = false;
            _view.State.IncludeSubFolderImages = false;

            presenter.InsertFromFolder();

            Assert.Equal("请至少勾选「根目录」或「子目录」之一。", Assert.Single(_view.ValidationMessages));
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Folder_submission_rejects_continue_from_cursor_even_when_the_button_is_disabled()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.ContinueFromCursor = true;

            presenter.InsertFromFolder();

            var message = Assert.Single(_view.ValidationMessages);
            Assert.Contains("接续插图目前仅支持「选择文件」", message);
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Folder_submission_rejects_an_unparsable_height_and_focuses_the_height_box()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.ImageHeightText = "abc";

            presenter.InsertFromFolder();

            Assert.Equal("输入的高度无效，请输入大于 0 的数字。", Assert.Single(_view.ValidationMessages));
            Assert.Equal(InsertPhotosValidationTarget.ImageHeight, Assert.Single(_view.FocusTargets));
            Assert.Empty(_view.Requests);
            Assert.Equal(0, _user.SaveCount);
        }

        [Fact]
        public void Folder_submission_builds_a_folder_request_through_the_only_factory()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);

            presenter.InsertFromFolder();

            var request = Assert.Single(_view.Requests);
            Assert.Equal(InsertPhotosRequestMode.Folder, request.Mode);
            Assert.Equal(ExistingFolder, request.FolderPath);
            Assert.Null(request.SelectedFiles);
            Assert.Equal(WordTools.Services.Images.ImageDimensionPolicy.ConvertCMToPoints(2f), request.MinHeight);
            Assert.True(request.UseFileNameAsDescription);
            Assert.True(request.RemoveFilenameNumberPrefix);
            Assert.True(request.NeedAutoNumbering);
            Assert.False(request.UseFolderNameAsDescription);
            Assert.False(request.NeedDescription);
            Assert.Equal(3, request.ImagesPerRow);
            Assert.Equal(2, request.NumberAlignment);
            Assert.Equal(1, request.NumberPosition);
            // 文件夹入口按定义不能接续。
            Assert.False(request.ContinueFromCursor);
            Assert.Equal(1, _view.AcceptCount);
            // 提交成功必须走唯一写者落盘，而不是只读不回写。
            Assert.Equal(1, _user.SaveCount);
            Assert.Equal(3, _session.LastSaved.ImagesPerRow);
        }

        [Fact]
        public void Empty_height_is_carried_as_adaptive_instead_of_being_rejected()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.ImageHeightText = string.Empty;

            presenter.InsertFromFolder();

            Assert.Empty(_view.ValidationMessages);
            var request = Assert.Single(_view.Requests);
            Assert.Equal(-1f, request.MinHeight);
        }

        [Fact]
        public void Native_numbering_forces_the_number_before_the_description_in_the_request()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.UseNativeNumbering = true;
            _view.State.AutoNumbering = true;
            _view.State.NumberPosition = 2;
            _view.State.DescriptionSource = InsertPhotosDescriptionSource.Manual;

            presenter.InsertFromFolder();

            var request = Assert.Single(_view.Requests);
            var expected = NumberingOptionsPolicy.Normalize(true, request.NumberAlignment, 2);
            Assert.True(request.UseNativeNumbering);
            Assert.Equal(expected.NumberPosition, request.NumberPosition);
            Assert.Equal(1, request.NumberPosition);
        }

        [Fact]
        public void Non_native_numbering_keeps_the_number_after_the_description()
        {
            // 与上一条配对：presenter 不得提前归一。原生才强制「编号在前」，
            // 非原生 + 编号在描述后必须原样进合同（归一只归唯一决策点管）。
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.State.UseNativeNumbering = false;
            _view.State.AutoNumbering = true;
            _view.State.NumberPosition = 2;

            presenter.InsertFromFolder();

            var request = Assert.Single(_view.Requests);
            Assert.Equal(2, request.NumberPosition);
        }

        [Fact]
        public void Cancelled_file_selection_produces_no_request_and_writes_nothing()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFileSelection(_view.State);
            _view.FilesToReturn = null;

            presenter.SelectFiles();

            Assert.Empty(_view.Requests);
            Assert.Equal(0, _view.AcceptCount);
            Assert.Equal(0, _user.SaveCount);
            Assert.Empty(_view.ValidationMessages);
            Assert.Empty(_view.SaveFailures);
        }

        [Fact]
        public void File_submission_builds_a_selected_files_request_and_remembers_the_parent_folder()
        {
            // 文本框留空、用户默认指向缺失目录：写回的 last-folder 只可能来自「首个文件的父目录」这一步。
            _user.Value.LastFolderPath = MissingFolder;
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFileSelection(_view.State);
            _view.State.DescriptionSource = InsertPhotosDescriptionSource.Manual;
            _view.State.ContinueFromCursor = true;
            _view.FilesToReturn = new[]
            {
                Path.Combine(ExistingFolder, "a.jpg"),
                Path.Combine(ExistingFolder, "b.jpg"),
            };

            presenter.SelectFiles();

            var request = Assert.Single(_view.Requests);
            Assert.Equal(InsertPhotosRequestMode.SelectedFiles, request.Mode);
            Assert.Equal(2, request.SelectedFiles.Length);
            Assert.Null(request.FolderPath);
            // 选择文件入口是唯一能带接续标志的入口。
            Assert.True(request.ContinueFromCursor);
            Assert.True(request.NeedDescription);
            // 目录范围两个标志只属于「插入文件夹」语义：基线窗体的选择文件入口从不携带它们
            // （留空即 false），尽管复选框自身处于勾选态。迁移不得把这个载荷差异「顺手统一」，
            // 否则 SelectedFiles 请求的范围语义由 false 漂成 true。
            Assert.False(request.IncludeRootImages);
            Assert.False(request.IncludeSubFolderImages);
            Assert.Equal(ExistingFolder, _user.Value.LastFolderPath);
            Assert.Equal(1, _view.AcceptCount);
        }

        [Fact]
        public void File_submission_validates_the_height_after_the_selection()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFileSelection(_view.State);
            _view.State.ImageHeightText = "0";
            _view.FilesToReturn = new[] { Path.Combine(ExistingFolder, "a.jpg") };

            presenter.SelectFiles();

            Assert.Equal("输入的高度无效，请输入大于 0 的数字。", Assert.Single(_view.ValidationMessages));
            Assert.Equal(InsertPhotosValidationTarget.ImageHeight, Assert.Single(_view.FocusTargets));
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Save_failure_is_reported_but_does_not_fabricate_a_success()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _user.SaveFailure = new InvalidOperationException("注册表项被拒绝访问");

            presenter.InsertFromFolder();

            var failure = Assert.Single(_view.SaveFailures);
            Assert.Contains("用户默认值写入失败", failure);
            Assert.Contains("注册表项被拒绝访问", failure);
            // 与既有窗体行为一致：设置写失败不阻断本次插图请求的产出。
            Assert.Single(_view.Requests);
            Assert.Empty(_view.OperationFailures);
        }

        [Fact]
        public void Session_layout_failure_is_reported_through_the_same_save_failure_channel()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _session.SaveFailure = new InvalidOperationException("会话状态被占用");

            presenter.InsertFromFolder();

            var failure = Assert.Single(_view.SaveFailures);
            Assert.Contains("会话布局写入失败", failure);
        }

        [Fact]
        public void Unexpected_failure_inside_a_submission_is_shown_instead_of_escapes()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            UseValidFolderSelection(_view.State);
            _view.CaptureFailure = new InvalidOperationException("控件状态读取失败");

            presenter.InsertFromFolder();

            var failure = Assert.Single(_view.OperationFailures);
            Assert.Contains("操作失败", failure);
            Assert.Contains("控件状态读取失败", failure);
            Assert.Empty(_view.Requests);
        }

        [Fact]
        public void Browse_folder_seeds_the_dialog_with_the_current_path_and_stores_the_choice()
        {
            // 用户默认目录指到一个不存在的路径：既能验证「空文本框回落到用户默认」，
            // 又能让「选定后写回 last-folder」这一步可观测（否则写回值与初值同值，断言恒真）。
            _user.Value.LastFolderPath = MissingFolder;
            var presenter = CreatePresenter();
            presenter.Initialize();
            Assert.Equal(string.Empty, _view.State.FolderPath);
            _view.FolderToReturn = ExistingFolder;

            presenter.BrowseFolder();

            Assert.Equal(MissingFolder, Assert.Single(_view.PickFolderInitialPaths));
            Assert.Equal(ExistingFolder, _view.Rendered[_view.Rendered.Count - 1].FolderPath);
            Assert.Equal(ExistingFolder, _user.Value.LastFolderPath);
        }

        [Fact]
        public void Browse_folder_reports_a_persistence_failure_without_losing_the_selection()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            _view.FolderToReturn = ExistingFolder;
            _user.SaveFailure = new SettingsWriteException("user", "LastFolderPath", new IOException("拒绝访问"));

            presenter.BrowseFolder();

            // 写失败必须显式反馈，但用户选好的目录不能因此丢失。
            Assert.Equal(ExistingFolder, _view.State.FolderPath);
            Assert.Contains("LastFolderPath", Assert.Single(_view.SaveFailures));
        }

        [Fact]
        public void Cancelled_folder_browse_leaves_the_form_untouched()
        {
            var presenter = CreatePresenter();
            presenter.Initialize();
            _view.State.FolderPath = ExistingFolder;
            _view.FolderToReturn = string.Empty;
            _view.Rendered.Clear();

            presenter.BrowseFolder();

            Assert.Empty(_view.Rendered);
            Assert.Equal(0, _user.SaveCount);
        }

        [Fact]
        public void Automation_preset_overrides_the_loaded_state_and_is_rendered_once()
        {
            // 走生产路径：门闩 + case id → Initialize 内的预设投影。
            // 加载态是 height="2"、会话每行 3 张；AC-UI-B15 预设是 3cm、每行 2 张，
            // 断言取预设值即证明「预设覆盖已加载状态」，Assert.Single 证明只渲染一次。
            WithAutomationCase("AC-UI-B15", () =>
            {
                var presenter = CreatePresenter();

                presenter.Initialize();

                var state = Assert.Single(_view.Rendered);
                Assert.Equal(InsertPhotosDescriptionSource.Filename, state.DescriptionSource);
                Assert.Equal("3", state.ImageHeightText);
                Assert.Equal(2, state.ImagesPerRow);
                Assert.True(state.AutoNumbering);
                Assert.Equal(2, state.NumberAlignment);
                Assert.Equal(1, state.NumberPosition);
                Assert.True(state.IncludeRootImages);
                Assert.True(state.IncludeSubFolderImages);
                Assert.False(state.ContinueFromCursor);
            });
        }

        [Fact]
        public void Automation_entry_with_a_folder_name_preset_overrides_the_source_and_clears_the_height()
        {
            // AC-UI-B11 预设不带高度：已加载的 "2" 必须被清空为自适应行，
            // 且描述来源从「文件名」改判为「文件夹名」——两者都是预设对加载态的覆盖。
            WithAutomationCase("AC-UI-B11", () =>
            {
                var presenter = CreatePresenter();

                presenter.Initialize();

                var state = Assert.Single(_view.Rendered);
                Assert.Equal(InsertPhotosDescriptionSource.FolderName, state.DescriptionSource);
                Assert.Equal(string.Empty, state.ImageHeightText);
            });
        }

        /// <summary>
        /// 在真实门闩（<c>WORDTOOLS_UI_AUTOMATION=1</c> + case id）下执行一段编排。
        /// 环境变量是进程级共享的，因此必须成对清理；本类已挂串行集合避免并发（INV-TEST-HEADLESS）。
        /// </summary>
        private static void WithAutomationCase(string caseId, Action run)
        {
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.EnableEnvVar, "1");
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.CaseIdEnvVar, caseId);
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.SelectedFilesEnvVar, null);
            Environment.SetEnvironmentVariable(
                InsertPhotosAutomationGate.FolderPathEnvVar, null);
            try
            {
                run();
            }
            finally
            {
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.EnableEnvVar, null);
                Environment.SetEnvironmentVariable(InsertPhotosAutomationGate.CaseIdEnvVar, null);
            }
        }

        private static void UseValidFolderSelection(InsertPhotosFormState state)
        {
            state.FolderPath = ExistingFolder;
            state.ImageHeightText = "2";
            state.IncludeRootImages = true;
            state.IncludeSubFolderImages = true;
        }

        /// <summary>
        /// 选择文件入口不读目录范围与文件夹路径，因此这里的 FolderPath 故意留空：
        /// 既符合真实窗体状态，也让「写回 last-folder 来自文件父目录」这一步可观测。
        /// </summary>
        private static void UseValidFileSelection(InsertPhotosFormState state)
        {
            state.FolderPath = string.Empty;
            state.ImageHeightText = "2";
        }
    }
}
