using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class InsertPhotosLayoutUiStateTests
    {
        [Theory]
        [InlineData(false, true, false)]
        [InlineData(true, false, true)]
        public void Continue_mode_disables_folder_action_and_shows_hint(
            bool enabled, bool folderEnabled, bool hintVisible)
        {
            var state = InsertPhotosLayoutUiState.Create(enabled);
            Assert.Equal(folderEnabled, state.InsertFolderEnabled);
            Assert.Equal(hintVisible, state.ContinueHintVisible);
        }

        [Fact]
        public void Continue_hint_mentions_no_new_na_and_cancel_semantics()
        {
            var hint = InsertPhotosLayoutUiState.ContinueHintText;

            Assert.Contains("N/A", hint);
            Assert.Contains("光标", hint);
            Assert.Contains("撤销本次接续", hint);
        }

        /// <summary>
        /// 发布阻断修复计划 Task 8.2 Step 1：勾选接续会在同一次操作里停用末格自动补 N/A，
        /// 因此提示必须在勾选处就说清「N/A 不再自动填写」以及「想保留占位该怎么办」。
        /// 这不是仅靠颜色表达的信息，屏幕上与屏幕阅读器里读到的都是这段文字。
        /// </summary>
        [Fact]
        public void Continue_hint_states_that_na_autofill_is_disabled_and_how_to_keep_the_placeholder()
        {
            var hint = InsertPhotosLayoutUiState.ContinueHintText;

            Assert.Contains("最后一个空单元格不会自动填写 N/A", hint);
            Assert.Contains("如需保留占位，请先取消接续插图", hint);
        }

        [Fact]
        public void Continue_mode_is_not_persisted_by_the_ui_state()
        {
            // 每次打开窗体默认关闭：Create(true) 只反映本次勾选，不提供服务端记忆。
            Assert.False(InsertPhotosLayoutUiState.Create(false).ContinueFromCursor);
            Assert.True(InsertPhotosLayoutUiState.Create(true).ContinueFromCursor);
        }

        [Theory]
        [InlineData(1, 1)]
        [InlineData(2, 2)]
        [InlineData(3, 3)]
        [InlineData(4, 4)]
        [InlineData(0, 2)]
        [InlineData(5, 2)]
        [InlineData(-1, 2)]
        public void Images_per_row_falls_back_to_two_for_invalid_values(int input, int expected)
        {
            Assert.Equal(expected, InsertPhotosLayoutUiState.NormalizeImagesPerRow(input));
            Assert.Equal(expected, InsertPhotosLayoutUiState.Create(false, input).ImagesPerRow);
        }
    }
}
