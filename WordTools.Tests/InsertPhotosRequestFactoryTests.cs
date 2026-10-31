using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 唯一插图请求合同与工厂（V2 Task 8 步骤 1）。锁定三条规则：
    /// 1) 合同对象只能由 <see cref="InsertPhotosRequestFactory.Create"/> 构造，工厂只做映射与编号归一，不额外发明规则；
    /// 2) 编号归一与越界拒绝全部委托 <c>NumberingOptionsPolicy</c>（原生编号不支持「编号在描述后」）；
    /// 3) 自动化入口与窗体入口在同一逻辑选项下必须产出等价请求（描述模式、目录范围、每行图片数、编号归一）。
    /// 窗体两个按钮处理器不再自建请求由架构棘轮 <c>Request_construction_owned_by_single_factory</c> 锁定。
    /// </summary>
    public sealed class InsertPhotosRequestFactoryTests
    {
        [Fact]
        public void Request_has_no_public_constructor_or_property_setter()
        {
            Assert.Empty(typeof(InsertPhotosRequest).GetConstructors());
            Assert.All(typeof(InsertPhotosRequest).GetProperties(), property =>
                Assert.Null(property.GetSetMethod(true)));
        }

        [Fact]
        public void Request_owns_the_selected_files_instead_of_sharing_mutable_arrays()
        {
            var input = ValidInput(InsertPhotosRequestMode.SelectedFiles);
            var expectedFirst = input.SelectedFiles[0];
            var request = new InsertPhotosRequestFactory().Create(input);

            input.SelectedFiles[0] = "changed-input.jpg";
            var returned = request.SelectedFiles;
            returned[0] = "changed-output.jpg";

            Assert.Equal(expectedFirst, request.SelectedFiles[0]);
            Assert.NotSame(input.SelectedFiles, request.SelectedFiles);
            Assert.NotSame(returned, request.SelectedFiles);
        }

        [Fact]
        public void Factory_maps_every_input_field_onto_the_request()
        {
            var input = ValidInput();

            var request = new InsertPhotosRequestFactory().Create(input);

            Assert.Equal(InsertPhotosRequestMode.Folder, request.Mode);
            Assert.Equal(input.FolderPath, request.FolderPath);
            Assert.Equal(input.SelectedFiles, request.SelectedFiles);
            Assert.Equal(input.MinHeight, request.MinHeight);
            Assert.Equal(input.NeedDescription, request.NeedDescription);
            Assert.Equal(input.UseFileNameAsDescription, request.UseFileNameAsDescription);
            Assert.Equal(input.RemoveFilenameNumberPrefix, request.RemoveFilenameNumberPrefix);
            Assert.Equal(input.UseFolderNameAsDescription, request.UseFolderNameAsDescription);
            Assert.Equal(input.IncludeRootImages, request.IncludeRootImages);
            Assert.Equal(input.IncludeSubFolderImages, request.IncludeSubFolderImages);
            Assert.Equal(input.NeedAutoNumbering, request.NeedAutoNumbering);
            Assert.Equal(input.UseNativeNumbering, request.UseNativeNumbering);
            Assert.Equal(input.ImagesPerRow, request.ImagesPerRow);
            Assert.Equal(input.ContinueFromCursor, request.ContinueFromCursor);
            Assert.Equal(input.NumberAlignment, request.NumberAlignment);
            Assert.Equal(input.NumberPosition, request.NumberPosition);
        }

        [Fact]
        public void Folder_options_are_validated_and_selected_files_ignore_unused_options()
        {
            var input = ValidInput();
            input.FolderMaxDepth = 0;
            input.FolderTitleFormat = FolderTitleFormat.RelativePath;
            var request = new InsertPhotosRequestFactory().Create(input);
            Assert.Equal(0, request.FolderOptions.MaxDepth);
            Assert.Equal(FolderTitleFormat.RelativePath, request.FolderOptions.TitleFormat);
            input.FolderMaxDepth = -1;
            Assert.Throws<ArgumentOutOfRangeException>(() => new InsertPhotosRequestFactory().Create(input));
            input.Mode = InsertPhotosRequestMode.SelectedFiles;
            request = new InsertPhotosRequestFactory().Create(input);
            Assert.Equal(1, request.FolderOptions.MaxDepth);
            Assert.Equal(FolderTitleFormat.CurrentFolderName, request.FolderOptions.TitleFormat);
        }

        [Fact]
        public void Factory_keeps_native_numbering_position_after_when_not_native()
        {
            var input = ValidInput();
            input.UseNativeNumbering = false;
            input.NumberPosition = 2;

            var request = new InsertPhotosRequestFactory().Create(input);

            Assert.Equal(2, request.NumberPosition);
        }

        [Fact]
        public void Factory_normalizes_native_numbering_to_position_before()
        {
            var input = ValidInput();
            input.UseNativeNumbering = true;
            input.NumberAlignment = 3;
            input.NumberPosition = 2;

            var request = new InsertPhotosRequestFactory().Create(input);

            Assert.Equal(1, request.NumberPosition);
            Assert.Equal(3, request.NumberAlignment);
        }

        [Theory]
        [InlineData(0, 1)]
        [InlineData(4, 1)]
        [InlineData(-1, 2)]
        [InlineData(2, 0)]
        [InlineData(2, 3)]
        [InlineData(2, -2)]
        public void Factory_rejects_out_of_range_numbering_without_clamping(
            int numberAlignment, int numberPosition)
        {
            var input = ValidInput();
            input.NumberAlignment = numberAlignment;
            input.NumberPosition = numberPosition;

            Assert.Throws<ArgumentOutOfRangeException>(
                () => new InsertPhotosRequestFactory().Create(input));
        }

        [Fact]
        public void Factory_rejects_missing_input()
        {
            Assert.Throws<ArgumentNullException>(
                () => new InsertPhotosRequestFactory().Create(null));
        }

        [Fact]
        public void Factory_is_deterministic_for_the_same_input()
        {
            var input = ValidInput();
            input.UseNativeNumbering = true;
            input.NumberPosition = 2;

            var first = new InsertPhotosRequestFactory().Create(input);
            var second = new InsertPhotosRequestFactory().Create(input);

            Assert.Equal(first.NumberPosition, second.NumberPosition);
            Assert.Equal(first.NumberAlignment, second.NumberAlignment);
            Assert.Equal(first.ImagesPerRow, second.ImagesPerRow);
            Assert.NotSame(first, second);
            // 工厂不得回写输入：归一只体现在请求上。
            Assert.Equal(2, input.NumberPosition);
        }

        [Fact]
        public void Automation_entry_matches_ui_entry_for_the_same_logical_options()
        {
            // 同一组逻辑选项（文件名描述、仅根目录、每行 4 张、原生编号 + 「编号在描述后」）
            // 经自动化预设与经窗体形态的输入必须得到等价请求；任一入口自带规则都会在此转红。
            var preset = new InsertPhotosAutomationFormPreset
            {
                NeedDescription = false,
                UseFileNameAsDescription = true,
                UseFolderNameAsDescription = false,
                RemoveFilenameNumberPrefix = true,
                IncludeRootImages = true,
                IncludeSubFolderImages = false,
                NeedAutoNumbering = true,
                UseNativeNumbering = true,
                NumberAlignment = 2,
                NumberPosition = 2,
                ImagesPerRow = 4,
                ContinueFromCursor = false,
                MinHeightCm = 4f,
            };

            var automationInput = InsertPhotosAutomationGate.CreateInputFromPreset(preset);
            automationInput.Mode = InsertPhotosRequestMode.SelectedFiles;
            automationInput.SelectedFiles = new[] { @"C:\imgs\a.jpg", @"C:\imgs\b.jpg" };
            var automationRequest = new InsertPhotosRequestFactory().Create(automationInput);

            var uiInput = ValidInput(InsertPhotosRequestMode.SelectedFiles);
            uiInput.NeedDescription = false;
            uiInput.UseFileNameAsDescription = true;
            uiInput.UseFolderNameAsDescription = false;
            uiInput.RemoveFilenameNumberPrefix = true;
            uiInput.IncludeRootImages = true;
            uiInput.IncludeSubFolderImages = false;
            uiInput.NeedAutoNumbering = true;
            uiInput.UseNativeNumbering = true;
            uiInput.NumberAlignment = 2;
            uiInput.NumberPosition = 2;
            uiInput.ImagesPerRow = 4;
            uiInput.ContinueFromCursor = false;
            uiInput.MinHeight = WordTools.Services.Images.ImageDimensionPolicy.ConvertCMToPoints(4f);
            var uiRequest = new InsertPhotosRequestFactory().Create(uiInput);

            Assert.Equal(uiRequest.Mode, automationRequest.Mode);
            Assert.Equal(uiRequest.MinHeight, automationRequest.MinHeight);
            Assert.Equal(uiRequest.NeedDescription, automationRequest.NeedDescription);
            Assert.Equal(uiRequest.UseFileNameAsDescription, automationRequest.UseFileNameAsDescription);
            Assert.Equal(uiRequest.UseFolderNameAsDescription, automationRequest.UseFolderNameAsDescription);
            Assert.Equal(uiRequest.RemoveFilenameNumberPrefix, automationRequest.RemoveFilenameNumberPrefix);
            Assert.Equal(uiRequest.IncludeRootImages, automationRequest.IncludeRootImages);
            Assert.Equal(uiRequest.IncludeSubFolderImages, automationRequest.IncludeSubFolderImages);
            Assert.Equal(uiRequest.NeedAutoNumbering, automationRequest.NeedAutoNumbering);
            Assert.Equal(uiRequest.UseNativeNumbering, automationRequest.UseNativeNumbering);
            Assert.Equal(uiRequest.ImagesPerRow, automationRequest.ImagesPerRow);
            Assert.Equal(uiRequest.ContinueFromCursor, automationRequest.ContinueFromCursor);
            Assert.Equal(uiRequest.NumberAlignment, automationRequest.NumberAlignment);
            // 归一后的位置是两端共同唯一真源的输出，禁止一端留 2、另一端留 1。
            Assert.Equal(uiRequest.NumberPosition, automationRequest.NumberPosition);
            Assert.Equal(1, automationRequest.NumberPosition);
        }

        [Fact]
        public void Automation_entry_carries_mode_and_source_from_the_preset_config()
        {
            // 预设本身不含 Mode/来源；入口适配器必须在输入 DTO 上落定模式，
            // 工厂之后的请求不得再被入口二次改写。
            var preset = new InsertPhotosAutomationFormPreset { ImagesPerRow = 3 };

            var input = InsertPhotosAutomationGate.CreateInputFromPreset(preset);
            input.Mode = InsertPhotosRequestMode.SelectedFiles;
            input.SelectedFiles = new[] { @"C:\imgs\a.jpg" };

            var request = new InsertPhotosRequestFactory().Create(input);

            Assert.Equal(InsertPhotosRequestMode.SelectedFiles, request.Mode);
            Assert.Equal(new[] { @"C:\imgs\a.jpg" }, request.SelectedFiles);
            Assert.Equal(3, request.ImagesPerRow);
            Assert.Equal(2, request.NumberAlignment);
            Assert.Equal(1, request.NumberPosition);
        }

        private static InsertPhotosInput ValidInput(
            InsertPhotosRequestMode mode = InsertPhotosRequestMode.Folder)
        {
            return new InsertPhotosInput
            {
                Mode = mode,
                FolderPath = @"C:\imgs",
                SelectedFiles = new[] { @"C:\imgs\a.jpg", @"C:\imgs\b.jpg" },
                MinHeight = 113.4f,
                NeedDescription = true,
                UseFileNameAsDescription = false,
                RemoveFilenameNumberPrefix = true,
                UseFolderNameAsDescription = false,
                IncludeRootImages = true,
                IncludeSubFolderImages = false,
                NeedAutoNumbering = true,
                UseNativeNumbering = false,
                ImagesPerRow = 4,
                ContinueFromCursor = true,
                NumberAlignment = 1,
                NumberPosition = 2,
            };
        }
    }
}
