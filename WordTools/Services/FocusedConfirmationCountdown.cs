using System;
using System.Diagnostics;

namespace WordTools.Services
{
    internal interface IMonotonicClock
    {
        TimeSpan Elapsed { get; }
    }

    internal sealed class StopwatchMonotonicClock : IMonotonicClock
    {
        private readonly Stopwatch _watch = Stopwatch.StartNew();
        public TimeSpan Elapsed => _watch.Elapsed;
    }

    internal sealed class FocusedConfirmationCountdown
    {
        private readonly BatchInsertRiskConfirmationState _state;
        private readonly IMonotonicClock _clock;
        private TimeSpan _lastSample;
        private bool _focused;

        internal FocusedConfirmationCountdown(BatchInsertRiskConfirmationState state, IMonotonicClock clock)
        {
            _state = state ?? throw new ArgumentNullException(nameof(state));
            _clock = clock ?? throw new ArgumentNullException(nameof(clock));
            _lastSample = clock.Elapsed;
        }

        internal void SetFocused(bool focused)
        {
            Poll();
            _focused = focused;
        }

        internal void Poll()
        {
            TimeSpan now = _clock.Elapsed;
            if (_focused) _state.AdvanceFocusedTime(now - _lastSample);
            _lastSample = now;
        }
    }
}
