using WordTools.Services;
using WordTools.Services.Abstractions;
using Xunit;

namespace WordTools.Tests
{
    public class EscapeKeyMonitorTests
    {
        [Fact]
        public void IsCancelled_InitiallyFalse()
        {
            var monitor = new EscapeKeyMonitor(new FakeAppContext());
            Assert.False(monitor.IsCancelled);
        }

        [Fact]
        public void Reset_ClearsCancelledState()
        {
            var monitor = new EscapeKeyMonitor(new FakeAppContext());
            monitor.Cancel();
            monitor.Reset();
            Assert.False(monitor.IsCancelled);
        }

        [Fact]
        public void ShouldCancel_UsesTheInjectedSignalWithoutReadingPhysicalKeyboardState()
        {
            var monitor = new EscapeKeyMonitor(
                new FakeAppContext(),
                new StubCancellationSignal(isCancellationRequested: true));

            Assert.True(monitor.ShouldCancel(progressReporter: null));
            Assert.True(monitor.IsCancelled);
        }

        private sealed class StubCancellationSignal : ICancellationSignal
        {
            internal StubCancellationSignal(bool isCancellationRequested)
            {
                IsCancellationRequested = isCancellationRequested;
            }

            public bool IsCancellationRequested { get; }
        }
    }
}
