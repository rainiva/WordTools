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
