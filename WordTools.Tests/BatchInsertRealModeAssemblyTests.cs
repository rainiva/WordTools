using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Interop.Word;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using WordTools.Services.BatchInsert.Planning;
using WordTools.Services.Tables;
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
                if (method.Name == "ExecuteImages") { seen.RecordWrite(); seen.SuccessCount = 1; return null; }
                args[2] = null;
                return true;
            });
            var writer = Proxy<IBatchInsertContinuationWriter>((method, args) =>
            {
                seen = (BatchInsertContext)args[0];
                Assert.Same(fixture.Prepared.Plan, args[1]);
                seen.SuccessCount = 1;
                seen.RecordWrite();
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
                : new[] { "show", "assemble", "execute", "write" }, log);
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

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Strict_target_refusal_occurs_before_the_write_marker(bool continuation)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, continuation, protectedTarget: true);
            var marker = new Marker(log);
            var writer = Proxy<IBatchInsertContinuationWriter>((_, _) => throw new InvalidOperationException("Must not execute"));
            var actions = Proxy<IBatchInsertNormalPlanActions>((_, _) => throw new InvalidOperationException("Must not execute"));
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(fixture.Ports, () => writer)
                : new BatchInsertNormalModeExecution(fixture.Ports, () => actions);
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            var outcome = mode.Execute(fixture.Run, fixture.Prepared, marker);
            Assert.False(outcome.Succeeded);
            Assert.True(outcome.FatalFailure);
            Assert.Equal(0, marker.Count);
            Assert.Contains("protected", outcome.Error);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Continuation_unreadable_preparation_refuses_before_write_marker(bool format)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, true, unreadableFormat: format, unreadableDownstream: !format);
            var marker = new Marker(log);
            var writer = Proxy<IBatchInsertContinuationWriter>((_, args) => { args[2] = null; return true; });
            var mode = new BatchInsertContinuationModeExecution(fixture.Ports, () => writer);
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            var outcome = mode.Execute(fixture.Run, fixture.Prepared, marker);
            Assert.False(outcome.Succeeded);
            Assert.Equal(0, marker.Count);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Read_failure_after_preparation_does_not_mark_a_document_write(bool continuation, bool guard)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, continuation);
            var marker = new Marker(log);
            bool Refuse(object[] args)
            {
                if (guard)
                {
                    fixture.PhotoTable.ProtectedRow = 1;
                    bool writable = BatchInsertNumberingBoundary.TryValidateTargetCell(fixture.Target.Table.Cell(1, 1),
                        PlannedNumberingCellRole.Image, out _, out string error);
                    args[2] = error;
                    return writable;
                }
                fixture.PhotoTable.FailRowsAfter = fixture.PhotoTable.RowCountReads;
                try { _ = fixture.Target.Table.Rows.Count; throw new Exception("Expected read failure"); }
                catch (InvalidOperationException ex) { args[2] = ex.Message; return false; }
            }
            var actions = Proxy<IBatchInsertNormalPlanActions>((_, args) => Refuse(args));
            var writer = Proxy<IBatchInsertContinuationWriter>((_, args) => Refuse(args));
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(fixture.Ports, () => writer)
                : new BatchInsertNormalModeExecution(fixture.Ports, () => actions);
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            var outcome = mode.Execute(fixture.Run, fixture.Prepared, marker);
            Assert.False(outcome.Succeeded);
            Assert.True(outcome.FatalFailure);
            Assert.Equal(0, marker.Count);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Actual_executor_rechecks_refuse_without_a_mutation_marker(bool continuation, bool guard)
        {
            var log = new List<string>();
            var fixture = new Fixture(log, continuation, insertion: continuation && !guard);
            var marker = new Marker(log);
            var realActions = new WordBatchInsertNormalPlanActions(fixture.Ports.App, fixture.Ports.Progress, fixture.Ports.Escape);
            var realWriter = new BatchInsertContinuationExecutor(fixture.Ports.App, fixture.Ports.Progress, fixture.Ports.Escape);
            void Drift()
            {
                if (guard) fixture.PhotoTable.ProtectedRow = 1;
                else fixture.PhotoTable.FailRowsAfter = fixture.PhotoTable.RowCountReads;
            }
            var actions = Proxy<IBatchInsertNormalPlanActions>((method, args) =>
            {
                Drift();
                string error;
                bool result = guard ? realActions.PrepareTargets((BatchInsertContext)args[0], (BatchInsertPlan)args[1], out error)
                    : realActions.ExecuteStructure((BatchInsertContext)args[0], (BatchInsertPlan)args[1], out error);
                args[2] = error;
                return result;
            });
            var writer = Proxy<IBatchInsertContinuationWriter>((_, args) =>
            {
                Drift();
                bool result = realWriter.Execute((BatchInsertContext)args[0], (BatchInsertPlan)args[1], out string error);
                args[2] = error;
                return result;
            });
            IBatchInsertModeExecution mode = continuation
                ? new BatchInsertContinuationModeExecution(fixture.Ports, () => writer)
                : new BatchInsertNormalModeExecution(fixture.Ports, () => actions);
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            var outcome = mode.Execute(fixture.Run, fixture.Prepared, marker);
            Assert.False(outcome.Succeeded);
            Assert.True(outcome.FatalFailure);
            Assert.Equal(0, marker.Count);
        }

        [Fact]
        public void Actual_width_mutation_marks_before_its_setter()
        {
            var log = new List<string>();
            var fixture = new Fixture(log, false, fixWidth: true);
            var marker = new Marker(log);
            fixture.PhotoTable.BeforeAutoFitSet = () => Assert.Equal(1, marker.Count);
            var realActions = new WordBatchInsertNormalPlanActions(fixture.Ports.App, fixture.Ports.Progress, fixture.Ports.Escape);
            var actions = Proxy<IBatchInsertNormalPlanActions>((method, args) =>
            {
                if (method.Name == "ExecuteStructure")
                {
                    bool success = realActions.ExecuteStructure((BatchInsertContext)args[0], (BatchInsertPlan)args[1], out string error);
                    args[2] = error;
                    return success;
                }
                if (method.Name == "ExecuteImages") return null;
                args[2] = null;
                return true;
            });
            var mode = new BatchInsertNormalModeExecution(fixture.Ports, () => actions);
            mode.EnterRunScope(fixture.Run, fixture.Prepared);
            Assert.True(mode.Execute(fixture.Run, fixture.Prepared, marker).Succeeded);
            Assert.False(fixture.PhotoTable.AutoFit);
            Assert.Equal(1, fixture.PhotoTable.Writes);
            Assert.Equal(1, marker.Count);
        }

        private sealed class Fixture
        {
            internal readonly WordBatchInsertRunPorts Ports;
            internal readonly BatchInsertRunResult Run;
            internal readonly BatchInsertTarget Target;
            internal readonly BatchInsertPreparedRun Prepared;
            internal readonly PhotoNumberingComTests.PhotoTable PhotoTable;
            internal Fixture(List<string> log, bool continuation, bool protectedTarget = false,
                bool unreadableFormat = false, bool unreadableDownstream = false, bool insertion = false, bool fixWidth = false)
            {
                var photoTable = PhotoTable = new PhotoNumberingComTests.PhotoTable(1);
                if (protectedTarget) photoTable.ProtectedRow = 1;
                if (unreadableFormat) photoTable.UnreadableFormatRow = 1;
                if (unreadableDownstream) photoTable.UnreadableRow = 3;
                var document = photoTable.Document;
                var table = photoTable.Table;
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
                Prepared = new BatchInsertPreparedRun(new BatchInsertPlan(insertion ? new[] { new PlannedRowInsertion(2, PlannedRowKind.ImageRow) } : null,
                    new[] { new PlannedImagePlacement(1, 1, "photo.jpg", 0) }, null, null, null,
                    fixWidth ? new[] { new PlannedTableMutation(PlannedTableMutationKind.FixColumnWidth) } : null, 2),
                    new BatchInsertPlanningGroup[0], new (string, string)[0], TableColumnShapeSnapshot.FromTrustedRow(1, new[] { 100f }, 1), BatchInsertColumnAction.Keep);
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
