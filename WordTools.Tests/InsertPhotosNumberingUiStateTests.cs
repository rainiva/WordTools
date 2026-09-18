using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class InsertPhotosNumberingUiStateTests
    {
        [Fact]
        public void AutoNumbering_disabled_disables_native_option()
        {
            var state = new InsertPhotosNumberingUiState();
            state.AutoNumbering = false;
            state.UseNativeNumbering = true;

            Assert.False(state.NativeNumberingEnabled);
        }

        [Fact]
        public void NativeNumbering_disables_number_after_and_forces_before()
        {
            var state = new InsertPhotosNumberingUiState
            {
                AutoNumbering = true,
                UseNativeNumbering = true,
                NumberPosition = 2
            };

            state.ApplyNativeNumberingConstraints();

            Assert.False(state.NumberAfterDescEnabled);
            Assert.Equal(1, state.EffectiveNumberPosition);
        }

        [Fact]
        public void AutoNumbering_disabled_disables_number_alignment()
        {
            var state = new InsertPhotosNumberingUiState { AutoNumbering = false };

            Assert.False(state.NumberAlignmentEnabled);
        }

        [Fact]
        public void AutoNumbering_enabled_enables_number_alignment()
        {
            var state = new InsertPhotosNumberingUiState { AutoNumbering = true };

            Assert.True(state.NumberAlignmentEnabled);
        }

        [Fact]
        public void Plain_text_allows_number_after()
        {
            var state = new InsertPhotosNumberingUiState
            {
                AutoNumbering = true,
                UseNativeNumbering = false,
                NumberPosition = 2
            };

            Assert.True(state.NumberAfterDescEnabled);
            Assert.Equal(2, state.EffectiveNumberPosition);
        }

        [Fact]
        public void Existing_native_numbering_only_seeds_initial_position_and_alignment()
        {
            var state = new InsertPhotosNumberingUiState
            {
                UseNativeNumbering = false,
                NumberPosition = 2,
                NumberAlignment = 2
            };

            state.ApplyExistingNativeNumberingDefaults(
                hasExistingNativeNumbering: true,
                existingAlignment: 1);

            Assert.Equal(1, state.NumberPosition);
            Assert.Equal(1, state.NumberAlignment);

            state.NumberPosition = 2;
            state.NumberAlignment = 2;

            Assert.Equal(2, state.EffectiveNumberPosition);
            Assert.Equal(2, state.NumberAlignment);
        }

        [Fact]
        public void Missing_native_numbering_preserves_configured_defaults()
        {
            var state = new InsertPhotosNumberingUiState
            {
                NumberPosition = 2,
                NumberAlignment = 2
            };

            state.ApplyExistingNativeNumberingDefaults(
                hasExistingNativeNumbering: false,
                existingAlignment: 1);

            Assert.Equal(2, state.NumberPosition);
            Assert.Equal(2, state.NumberAlignment);
        }
    }
}
