using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertRealModeAssemblyTests
    {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Real_modes_assemble_in_their_own_slot_and_pass_the_actual_plan(bool continuation)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, continuation);
            var marker = new Marker(log);
            BatchInsertContext seen = null;
            var actions = Proxy<IBatchInsertNormalPlanActions>((method, args) =>
            {
                seen = (BatchInsertContext)args[0];
                if (method.Name == "VerifyPostconditions") Assert.Same(fixture.Prepared, args[1]);
                else Assert.Same(fixture.Prepared.Plan, args[1]);
                if (method.Name == "ExecuteStructure") log.Add("execute");
                if (method.Name == "ExecuteImages") { seen.SuccessCount = 1; return null; }
                args[2] = null;
                return true;
            });
            var writer = Proxy<IBatchInsertContinuationWriter>((method, args) =>
            {
                seen = (BatchInsertContext)args[0];
                Assert.Same(fixture.Prepared.Plan, args[1]);
                seen.SuccessCount = 1;
                args[2] = null;
                log.Add("execute");
                return true;
            });
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(fixture.Ports, () => { log.Add("assemble"); return writer; })
                : new BatchInsertNormalModeExecution(fixture.Ports, () => { log.Add("assemble"); return actions; });
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            fixture.Ports.ShowProgress();
            var outcome = mode.Execute(fixture.Run, fixture.Prepared, marker);
            Assert.Equal(continuation
                ? new[] { "assemble", "show", "write", "execute" }
                : new[] { "show", "assemble", "write", "execute" }, log);
            Assert.True(outcome.Succeeded);
            Assert.Equal(1, outcome.SuccessCount);
            Assert.Same(fixture.Run.Request, seen.Request);
            Assert.Same(fixture.Target, seen.Target);
            Assert.Same(fixture.Prepared.ColumnShape, seen.ColumnShape);
            Assert.Same(fixture.Ports.Telemetry.Diagnostics, seen.Diagnostics);
            Assert.Equal(1, seen.RowIndex);
            Assert.Equal(1, seen.CurrentNumber);
            Assert.Equal(1, marker.Count);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Assembly_failure_escapes_before_write_and_preserves_progress_slot(bool continuation)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, continuation);
            var marker = new Marker(log);
            var failure = new InvalidOperationException("assembly failed");
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(fixture.Ports, () => throw failure)
                : new BatchInsertNormalModeExecution(fixture.Ports, () => throw failure);
            if (continuation)
                Assert.Same(failure, Assert.Throws<InvalidOperationException>(() => mode.EnterRunScope(fixture.Run, fixture.Prepared)));
            else
            {
                mode.EnterRunScope(fixture.Run, fixture.Prepared);
                fixture.Ports.ShowProgress();
                Assert.Same(failure, Assert.Throws<InvalidOperationException>(() => mode.Execute(fixture.Run, fixture.Prepared, marker)));
            }
            Assert.Equal(continuation ? new string[0] : new[] { "show" }, log);
            Assert.Equal(0, marker.Count);
        }

        private sealed class Fixture
        {
            internal readonly WordBatchInsertRunPorts Ports;
            internal readonly BatchInsertRunResult Run;
            internal readonly BatchInsertTarget Target;
            internal readonly BatchInsertPreparedRun Prepared;
            internal Fixture(List<string> log, bool continuation)
            {
                var document = Proxy<Document>((method, args) => throw new InvalidOperationException(method.Name));
                var table = Proxy<Table>((method, args) => throw new InvalidOperationException(method.Name));
                Target = new BatchInsertTarget(document, table, new BatchInsertTargetIdentity("doc", 1, 20, 1, 1, 2));
                var app = Proxy<IWordApplicationContext>((method, args) =>
                {
                    if (method.Name == "DoEvents") return null;
                    if (method.Name == "get_Application") return null;
                    throw new InvalidOperationException(method.Name);
                });
                var progress = Proxy<IProgressReporter>((method, args) =>
                {
                    Assert.Equal("Show", method.Name);
                    log.Add("show");
                    return null;
                });
                Ports = new WordBatchInsertRunPorts(app, progress, null, null, null, null, null,
                    Proxy<ICancellationSignal>((method, args) => false));
                typeof(WordBatchInsertRunPorts).GetField("_target", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(Ports, Target);
                typeof(WordBatchInsertRunPorts).GetField("_table", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(Ports, table);
                typeof(WordBatchInsertRunPorts).GetProperty("Telemetry", BindingFlags.NonPublic | BindingFlags.Instance)
                    .SetValue(Ports, new BatchInsertRunTelemetry(new InsertionPerformanceDiagnostics()) { TotalFiles = 1 });
                var request = new BatchInsertRequest(BatchInsertSourceMode.SelectedFiles, "", new BatchInsertGroup[0],
                    BatchInsertOptions.Create(2, continuation, -1));
                Run = new BatchInsertRunResult(request);
                Prepared = new BatchInsertPreparedRun(new BatchInsertPlan(null, null, null, null, null, null, 2),
                    new BatchInsertPlanningGroup[0], new (string, string)[0], null, BatchInsertColumnAction.Keep);
            }
        }

        private sealed class Marker : IBatchInsertWriteMarker
        {
            private readonly List<string> _log;
            internal int Count;
            internal Marker(List<string> log) { _log = log; }
            public void RecordWrite() { Count++; _log.Add("write"); }
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> handler) where T : class
        {
            var proxy = DispatchProxy.Create<T, TableSelectionReaderTests.ReadOnlyWordProxy>();
            ((TableSelectionReaderTests.ReadOnlyWordProxy)(object)proxy).Handler = handler;
            return proxy;
        }
    }
}
