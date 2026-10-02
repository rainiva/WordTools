using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertRiskConfirmationClockTests
    {
        [Fact]
        public void Confirmation_boundary_is_exact_at_zero_two_point_nine_and_three_seconds()
        {
            var clock = new FakeClock();
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            var countdown = new FocusedConfirmationCountdown(state, clock);
            countdown.SetFocused(true);
            countdown.Poll();
            Assert.False(state.CanConfirm);
            Assert.Equal(3, state.SecondsRemaining);
            clock.Elapsed = TimeSpan.FromMilliseconds(2900);
            countdown.Poll();
            Assert.False(state.CanConfirm);
            Assert.Equal(1, state.SecondsRemaining);
            clock.Elapsed = TimeSpan.FromSeconds(3);
            countdown.Poll();
            Assert.True(state.CanConfirm);
            Assert.Equal(TimeSpan.FromSeconds(3), state.FocusedTime);
        }

        [Fact]
        public void Unfocused_time_and_time_before_activation_never_count()
        {
            var clock = new FakeClock { Elapsed = TimeSpan.FromSeconds(10) };
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            var countdown = new FocusedConfirmationCountdown(state, clock);
            clock.Elapsed = TimeSpan.FromSeconds(20);
            countdown.Poll();
            countdown.SetFocused(true);
            clock.Elapsed = TimeSpan.FromSeconds(22);
            countdown.SetFocused(false);
            Assert.Equal(TimeSpan.FromSeconds(2), state.FocusedTime);
            clock.Elapsed = TimeSpan.FromSeconds(100);
            countdown.Poll();
            countdown.SetFocused(true);
            clock.Elapsed = TimeSpan.FromSeconds(101);
            countdown.Poll();
            Assert.Equal(TimeSpan.FromSeconds(3), state.FocusedTime);
            Assert.True(state.CanConfirm);
        }

        [Fact]
        public void Repeated_focus_events_and_polling_do_not_duplicate_elapsed_time()
        {
            var clock = new FakeClock();
            var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
            var countdown = new FocusedConfirmationCountdown(state, clock);
            countdown.SetFocused(true);
            clock.Elapsed = TimeSpan.FromSeconds(1);
            countdown.SetFocused(true);
            countdown.Poll();
            countdown.Poll();
            countdown.SetFocused(false);
            Assert.Equal(TimeSpan.FromSeconds(1), state.FocusedTime);
        }

        private sealed class FakeClock : IMonotonicClock
        {
            public TimeSpan Elapsed { get; set; }
        }
    }
}
