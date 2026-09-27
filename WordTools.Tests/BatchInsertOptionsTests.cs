using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertOptionsTests
    {
        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Create_accepts_supported_images_per_row(int value)
        {
            Assert.Equal(value, BatchInsertOptions.Create(value, false, -1f).ImagesPerRow);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(5)]
        [InlineData(-1)]
        public void Create_rejects_unsupported_images_per_row(int value)
        {
            Assert.Throws<ArgumentOutOfRangeException>(() => BatchInsertOptions.Create(value, false, -1f));
        }

        [Theory]
        [InlineData(0)]
        [InlineData(4)]
        public void Create_rejects_unsupported_number_alignment(int value)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => BatchInsertOptions.Create(2, false, -1f, numberAlignment: value));
        }

        [Theory]
        [InlineData(0)]
        [InlineData(3)]
        public void Create_rejects_unsupported_number_position(int value)
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => BatchInsertOptions.Create(2, false, -1f, numberPosition: value));
        }

        [Fact]
        public void Create_defaults_to_two_columns_and_no_continuation()
        {
            var options = BatchInsertOptions.Create(2, false, -1f);

            Assert.Equal(2, options.ImagesPerRow);
            Assert.False(options.ContinueFromCursor);
            Assert.Equal(BatchDescriptionMode.None, options.DescriptionMode);
            Assert.False(options.NeedDescription);
        }

        [Fact]
        public void Create_normalizes_native_numbering_with_after_to_before()
        {
            // headless/自动化是绕过 UI 的关键关口：native+after 必须在 Create 处归一，
            // 否则执行器会收到自相矛盾的选项并静默忽略 position。
            var options = BatchInsertOptions.Create(
                2, false, -1f,
                needAutoNumbering: true,
                useNativeNumbering: true,
                numberAlignment: 2,
                numberPosition: 2);

            Assert.Equal(1, options.NumberPosition);
            Assert.True(options.NumberingWasNormalized);
        }

        [Fact]
        public void Create_leaves_plain_text_position_untouched()
        {
            var options = BatchInsertOptions.Create(
                2, false, -1f,
                needAutoNumbering: true,
                useNativeNumbering: false,
                numberAlignment: 1,
                numberPosition: 2);

            Assert.Equal(2, options.NumberPosition);
            Assert.False(options.NumberingWasNormalized);
        }

        [Theory]
        [InlineData((int)BatchDescriptionMode.None, false, false, false)]
        [InlineData((int)BatchDescriptionMode.Manual, true, false, false)]
        [InlineData((int)BatchDescriptionMode.FileName, true, true, false)]
        [InlineData((int)BatchDescriptionMode.FolderName, true, false, true)]
        public void Description_mode_is_the_single_source_for_legacy_flags(
            int mode, bool needDescription, bool useFileName, bool useFolderName)
        {
            var options = BatchInsertOptions.Create(2, false, -1f, (BatchDescriptionMode)mode);

            Assert.Equal(needDescription, options.NeedDescription);
            Assert.Equal(useFileName, options.UseFileNameAsDescription);
            Assert.Equal(useFolderName, options.UseFolderNameAsDescription);
        }

        [Fact]
        public void Invalid_description_mode_is_rejected()
        {
            Assert.Throws<ArgumentOutOfRangeException>(
                () => BatchInsertOptions.Create(2, false, -1f, (BatchDescriptionMode)99));
        }

        [Fact]
        public void Folder_request_rejects_continue_mode()
        {
            var options = BatchInsertOptions.Create(2, true, -1f);
            Assert.Throws<ArgumentException>(
                () => BatchInsertPreflight.CreateFolderRequest("x", true, false, options));
        }

        [Fact]
        public void Selected_request_carries_options_and_source_path()
        {
            var options = BatchInsertOptions.Create(3, false, 30f);
            var request = BatchInsertPreflight.CreateSelectedRequest(
                new[] { @"C:\images\01.jpg", @"C:\images\02.jpg" }, options);

            Assert.Equal(BatchInsertSourceMode.SelectedFiles, request.Mode);
            Assert.False(request.IsFolderMode);
            Assert.Same(options, request.Options);
            Assert.Equal(@"C:\images", request.SourcePath);
            Assert.Equal(2, request.CountFiles());
        }

        [Fact]
        public void Selected_request_without_files_is_empty_not_throwing()
        {
            var request = BatchInsertPreflight.CreateSelectedRequest(new string[0], BatchInsertOptions.Create(2, false, -1f));

            Assert.Equal(BatchInsertSourceMode.SelectedFiles, request.Mode);
            Assert.Empty(request.Groups);
            Assert.Equal(0, request.CountFiles());
            Assert.Equal(string.Empty, request.SourcePath);
        }

        /// <summary>
        /// V2 Task 10 评审修复 I-4：「起始编号要不要读表计算」在普通模式与接续模式必须是同一判据，
        /// 判据归属持有 NeedAutoNumbering 的选项本身；rowIndex 1 是表格首行，没有上一行可扫描。
        /// </summary>
        [Theory]
        [InlineData(false, 0, false)]
        [InlineData(false, 7, false)]
        [InlineData(true, 0, false)]
        [InlineData(true, 1, false)]
        [InlineData(true, 2, true)]
        [InlineData(true, 37, true)]
        public void Start_number_scan_is_decided_by_the_numbering_option_and_the_cursor_row(
            bool needAutoNumbering,
            int targetRowIndex,
            bool expected)
        {
            var options = BatchInsertOptions.Create(2, false, -1f, needAutoNumbering: needAutoNumbering);

            Assert.Equal(expected, options.RequiresStartNumberScan(targetRowIndex));
        }

        /// <summary>
        /// 第 3 轮评审 I-3：「本次是否为续插」的判据必须只有一个定义点。
        /// 协调器据此选模式实现、运行生命周期据此决定风险确认与恢复边界必要性，
        /// 两处各写一份表达式时，一旦不同步就会出现「按普通执行但按接续确认风险」或反之。
        /// </summary>
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Request_is_the_single_source_of_the_continuation_judgement(bool continueFromCursor)
        {
            var options = BatchInsertOptions.Create(2, continueFromCursor, -1f);
            var request = BatchInsertPreflight.CreateSelectedRequest(
                new[] { @"C:\images\01.jpg" },
                options);

            Assert.Equal(continueFromCursor, request.IsContinuation);
        }
    }
}
