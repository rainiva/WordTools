using System;
using System.Reflection;
using WordTools.Services;
using WordTools.Services.Adapters;
using Xunit;
using Word = Microsoft.Office.Interop.Word;

namespace WordTools.Tests
{
    public sealed class WordOperationRecoveryContextTests
    {
        public class RecoveryProxy : DispatchProxy
        {
            public Func<MethodInfo, object[], object> InvokeCall { get; set; }
            protected override object Invoke(MethodInfo method, object[] args) => InvokeCall(method, args);
        }

        private static T Proxy<T>(Func<MethodInfo, object[], object> invoke) where T : class
        {
            var value = DispatchProxy.Create<T, RecoveryProxy>();
            ((RecoveryProxy)(object)value).InvokeCall = invoke;
            return value;
        }

        private sealed class Host
        {
            internal string Top = "prior user edit", Name;
            internal bool Recording, ChangeDocument, ThrowEnd, ThrowRead, UndoSucceeds = true;
            internal int UndoCalls, EndCalls;
            internal Action OnEnd;
            internal WordOperationRecoveryContext Context;

            internal Host()
            {
                var document = Proxy<Word.Document>((method, args) =>
                {
                    if (method.Name == "Undo") { UndoCalls++; return UndoSucceeds; }
                    throw new NotSupportedException(method.Name);
                });
                var other = Proxy<Word.Document>((method, args) => throw new NotSupportedException(method.Name));
                var record = Proxy<Word.UndoRecord>((method, args) =>
                {
                    switch (method.Name)
                    {
                        case "get_IsRecordingCustomRecord": return Recording;
                        case "get_CustomRecordName": return Name;
                        case "StartCustomRecord": Recording = true; Name = (string)args[0]; return null;
                        case "EndCustomRecord":
                            EndCalls++;
                            if (ThrowEnd) throw new InvalidOperationException("end failed");
                            Recording = false; OnEnd?.Invoke(); return null;
                        default: throw new NotSupportedException(method.Name);
                    }
                });
                var app = Proxy<Word.Application>((method, args) =>
                {
                    if (method.Name == "get_ActiveDocument") return ChangeDocument ? other : document;
                    if (method.Name == "get_UndoRecord") return record;
                    throw new NotSupportedException(method.Name);
                });
                Context = new WordOperationRecoveryContext(app, () => ThrowRead ? throw new InvalidOperationException("unreadable") : Top);
            }
        }

        [Fact]
        public void Empty_record_preserves_prior_edit_and_reports_no_undo()
        {
            var host = new Host();
            Assert.True(host.Context.TryBegin(out _));
            Assert.True(host.Context.TryRollback(out _));
            Assert.Equal(0, host.UndoCalls);
            Assert.False(host.Context.RollbackAttempted);
        }

        [Fact]
        public void Owned_record_is_undone_once()
        {
            var host = new Host();
            host.OnEnd = () => host.Top = host.Name;
            Assert.True(host.Context.TryBegin(out _));
            Assert.True(host.Context.TryRollback(out _));
            Assert.Equal(1, host.UndoCalls);
            Assert.True(host.Context.RollbackAttempted);
            Assert.False(host.Context.TryRollback(out _));
            Assert.Equal(1, host.UndoCalls);
        }

        [Theory]
        [InlineData("foreign")]
        [InlineData("unreadable")]
        [InlineData("end")]
        [InlineData("document")]
        [InlineData("record")]
        public void Uncertain_ownership_never_undoes_prior_or_foreign_work(string failure)
        {
            var host = new Host();
            Assert.True(host.Context.TryBegin(out _));
            if (failure == "foreign") host.OnEnd = () => host.Top = "other operation";
            if (failure == "unreadable") host.ThrowRead = true;
            if (failure == "end") host.ThrowEnd = true;
            if (failure == "document") host.ChangeDocument = true;
            if (failure == "record") host.Name = "foreign active record";
            Assert.False(host.Context.TryRollback(out var error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(0, host.UndoCalls);
            Assert.False(host.Context.RollbackAttempted);
            if (failure == "document" || failure == "record") Assert.Equal(0, host.EndCalls);
        }

        [Fact]
        public void Prior_same_named_batch_cannot_be_mistaken_for_empty_current_record()
        {
            var host = new Host { Top = BatchInsertRecoverySession.RecordName };
            Assert.True(host.Context.TryBegin(out _));
            Assert.NotEqual(host.Top, host.Name);
            Assert.True(host.Context.TryRollback(out _));
            Assert.Equal(0, host.UndoCalls);
        }

        [Fact]
        public void Existing_foreign_record_is_not_nested_or_ended()
        {
            var host = new Host { Recording = true, Name = "foreign" };
            Assert.False(host.Context.TryBegin(out _));
            Assert.Equal("foreign", host.Name);
            Assert.Equal(0, host.EndCalls);
        }

        [Fact]
        public void Word_undo_false_is_reported_as_failure()
        {
            var host = new Host { UndoSucceeds = false };
            host.OnEnd = () => host.Top = host.Name;
            Assert.True(host.Context.TryBegin(out _));
            Assert.False(host.Context.TryRollback(out _));
            Assert.True(host.Context.RollbackAttempted);
        }

        [Fact]
        public void End_failure_keeps_ownership_and_dispose_retries_close_without_undo()
        {
            var host = new Host { ThrowEnd = true };
            var session = new BatchInsertRecoverySession(host.Context, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            Assert.False(session.TryComplete(false, true, out _));
            Assert.True(host.Context.RecordStarted);
            host.ThrowEnd = false;
            Assert.True(session.TryDispose(out _));
            Assert.False(host.Recording);
            Assert.False(host.Context.RecordStarted);
            Assert.Equal(2, host.EndCalls);
            Assert.Equal(0, host.UndoCalls);
        }

        [Fact]
        public void Switched_document_cleanup_never_ends_a_foreign_record()
        {
            var host = new Host();
            var session = new BatchInsertRecoverySession(host.Context, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            host.ChangeDocument = true;
            Assert.False(session.TryComplete(false, true, out _));
            Assert.True(host.Context.RecordStarted);
            Assert.False(session.TryDispose(out _));
            Assert.Equal(0, host.EndCalls);
            Assert.Equal(0, host.UndoCalls);
        }

        [Fact]
        public void Failed_mutation_attempt_without_word_entry_is_not_a_rollback_attempt()
        {
            var host = new Host();
            using (var session = new BatchInsertRecoverySession(host.Context, BatchInsertRecoveryMode.Required))
            {
                Assert.True(session.TryBegin(out _));
                session.RecordWrite();
                Assert.True(session.TryComplete(false, true, out _));
                Assert.False(session.RollbackAttempted);
                Assert.Equal(0, host.UndoCalls);
            }
        }
    }
}
