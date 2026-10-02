using System;
using System.Collections.Generic;
using System.Reflection;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertRealModePresentationTests
    {
        [Theory]
        [InlineData(false, BatchInsertRunStatus.RollbackFailed)]
        [InlineData(false, BatchInsertRunStatus.Rollbacked)]
        [InlineData(false, BatchInsertRunStatus.Error)]
        [InlineData(true, BatchInsertRunStatus.RollbackFailed)]
        [InlineData(true, BatchInsertRunStatus.Rollbacked)]
        public void Failure_presentation_preserves_mode_specific_close_and_running_clock(bool continuation, string status)
        {
            var events = new List<string>();
            var ports = CreatePorts(events);
            var request = Request(continuation);
            var run = new BatchInsertRunResult(request) { Status = status, ErrorMessage = "failed" };
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(ports)
                : new BatchInsertNormalModeExecution(ports);
            mode.PresentResult(run, new BatchInsertModeOutcome { Succeeded = false });
            Assert.Equal(continuation
                ? new[] { "completion", status == BatchInsertRunStatus.RollbackFailed ? "error" : "warning" }
                : new[] { "completion", "close", "error" }, events);
            Assert.True(ports.Telemetry.Total.IsRunning);
            Assert.Equal(continuation ? BatchInsertCancellationPolicy.RollbackEntireOperation : BatchInsertCancellationPolicy.PreserveCompleted,
                mode.CancellationPolicy);
            Assert.Equal(!continuation, mode.ReportsRejectionReasonInBenchmark);
        }

        [Fact]
        public void Normal_cancelled_presentation_freezes_before_completion_and_closes_before_warning()
        {
            var events = new List<string>();
            WordBatchInsertRunPorts ports = null;
            ports = CreatePorts(events, name => Assert.False(ports.Telemetry.Total.IsRunning));
            var run = new BatchInsertRunResult(Request(false)) { Status = BatchInsertRunStatus.Cancelled, Cancelled = true };
            new BatchInsertNormalModeExecution(ports).PresentResult(run, new BatchInsertModeOutcome());
            Assert.Equal(new[] { "completion", "close", "warning" }, events);
            Assert.False(ports.Telemetry.Total.IsRunning);
        }

        [Fact]
        public void Close_progress_swallows_ui_failure_and_can_be_called_again()
        {
            var events = new List<string>();
            var ports = CreatePorts(events, name =>
            {
                if (name == "close") throw new InvalidOperationException("UI closed");
            });
            ports.CloseProgress();
            ports.CloseProgress();
            Assert.Equal(new[] { "close", "close" }, events);
        }

        private static BatchInsertRequest Request(bool continuation)
            => new BatchInsertRequest(BatchInsertSourceMode.SelectedFiles, "", new BatchInsertGroup[0],
                BatchInsertOptions.Create(2, continuation, -1));

        private static WordBatchInsertRunPorts CreatePorts(List<string> events, Action<string> observed = null)
        {
            Action<string> record = name => { events.Add(name); observed?.Invoke(name); };
            var progress = Proxy<IProgressReporter>((method, args) =>
            {
                if (method.Name == "ShowCompletion") record("completion");
                else if (method.Name == "Close") record("close");
                else throw new InvalidOperationException(method.Name);
                return null;
            });
            var notifications = Proxy<INotificationService>((method, args) =>
            {
                if (method.Name == "ShowWarning") record("warning");
                else if (method.Name == "ShowError") record("error");
                else if (method.Name == "ShowInformation") record("information");
                else throw new InvalidOperationException(method.Name);
                return null;
            });
            var app = Proxy<IWordApplicationContext>((method, args) => throw new InvalidOperationException("Unexpected Word access: " + method.Name));
            var cancellation = Proxy<ICancellationSignal>((method, args) => false);
            var ports = new WordBatchInsertRunPorts(app, progress, null, notifications, null, null, null, cancellation);
            // Presentation is exercised with a prepared diagnostic carrier, without target discovery or Word startup.
            typeof(WordBatchInsertRunPorts).GetProperty("Telemetry", BindingFlags.NonPublic | BindingFlags.Instance)
                .SetValue(ports, new BatchInsertRunTelemetry(new InsertionPerformanceDiagnostics()));
            return ports;
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> handler) where T : class
        {
            var proxy = DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)proxy).Handler = handler;
            return proxy;
        }
    }
}
