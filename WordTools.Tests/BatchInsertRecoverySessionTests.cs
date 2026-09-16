using System;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using Xunit;

namespace WordTools.Tests
{
    internal sealed class FakeRecoveryContext : IOperationRecoveryContext
    {
        public bool StartSucceeds { get; set; } = true;
        public bool CommitSucceeds { get; set; } = true;
        public bool RollbackSucceeds { get; set; } = true;

        public int StartCount { get; private set; }
        public int CommitCount { get; private set; }
        public int RollbackCount { get; private set; }
        public bool Recording { get; private set; }

        public bool TryBegin(out string error)
        {
            StartCount++;
            error = StartSucceeds ? null : "start failed";
            Recording = StartSucceeds;
            return StartSucceeds;
        }

        public bool TryCommit(out string error)
        {
            CommitCount++;
            Recording = false;
            error = CommitSucceeds ? null : "commit failed";
            return CommitSucceeds;
        }

        public bool TryRollback(out string error)
        {
            RollbackCount++;
            Recording = false;
            error = RollbackSucceeds ? null : "rollback failed";
            return RollbackSucceeds;
        }
    }

    public sealed class BatchInsertRecoverySessionTests
    {
        [Fact]
        public void Continuation_cancellation_rolls_back_entire_operation()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            string error;
            Assert.True(session.TryComplete(cancelled: true, failed: false, out error), error);
            Assert.Equal(0, fake.CommitCount);
            Assert.Equal(1, fake.RollbackCount);
        }

        [Fact]
        public void Matching_column_normal_mode_does_not_require_operation_scope()
        {
            var fake = new FakeRecoveryContext { StartSucceeds = false };
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.NotRequired);
            Assert.True(session.TryBegin(out _));
            Assert.Equal(0, fake.StartCount);
            Assert.False(session.Started);
        }

        [Fact]
        public void Required_mode_begin_failure_blocks_before_any_write()
        {
            var fake = new FakeRecoveryContext { StartSucceeds = false };
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);

            string error;
            Assert.False(session.TryBegin(out error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, fake.StartCount);
            Assert.False(session.Started);
        }

        [Fact]
        public void Continuation_exception_rolls_back_exactly_once()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            string error;
            Assert.True(session.TryComplete(cancelled: false, failed: true, out error), error);
            Assert.Equal(1, fake.RollbackCount);
            Assert.Equal(0, fake.CommitCount);

            // 重复结束不得再次回滚。
            Assert.True(session.TryComplete(cancelled: true, failed: true, out error), error);
            Assert.Equal(1, fake.RollbackCount);
        }

        [Fact]
        public void Successful_completion_commits_without_rollback()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            string error;
            Assert.True(session.TryComplete(cancelled: false, failed: false, out error), error);
            Assert.Equal(1, fake.CommitCount);
            Assert.Equal(0, fake.RollbackCount);
        }

        [Fact]
        public void Rollback_without_any_write_ends_the_record_without_undo()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));

            string error;
            Assert.True(session.TryComplete(cancelled: true, failed: false, out error), error);
            Assert.Equal(0, fake.RollbackCount);
            Assert.Equal(1, fake.CommitCount);
        }

        [Fact]
        public void Rollback_failure_reports_rollback_failed_code()
        {
            var fake = new FakeRecoveryContext { RollbackSucceeds = false };
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            string error;
            Assert.False(session.TryComplete(cancelled: true, failed: false, out error));
            Assert.StartsWith("ROLLBACK_FAILED", error);
        }

        [Fact]
        public void Dispose_does_not_end_the_record_twice()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            Assert.True(session.TryComplete(cancelled: false, failed: false, out _));

            string error;
            Assert.True(session.TryDispose(out error), error);
            session.Dispose();

            Assert.Equal(1, fake.CommitCount);
            Assert.Equal(0, fake.RollbackCount);
        }

        [Fact]
        public void Dispose_ends_an_open_record_without_undo()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            string error;
            Assert.True(session.TryDispose(out error), error);

            Assert.Equal(1, fake.CommitCount);
            Assert.Equal(0, fake.RollbackCount);
            Assert.False(fake.Recording);
        }

        [Fact]
        public void Begin_after_completion_is_rejected()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            Assert.True(session.TryComplete(cancelled: false, failed: false, out _));

            string error;
            Assert.False(session.TryBegin(out error));
            Assert.False(string.IsNullOrEmpty(error));
        }

        [Fact]
        public void Commit_failure_is_reported_and_not_retried()
        {
            var fake = new FakeRecoveryContext { CommitSucceeds = false };
            var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            string error;
            Assert.False(session.TryComplete(cancelled: false, failed: false, out error));
            Assert.False(string.IsNullOrEmpty(error));
            Assert.Equal(1, fake.CommitCount);

            Assert.True(session.TryComplete(cancelled: false, failed: false, out error));
            Assert.Equal(1, fake.CommitCount);
        }

        [Fact]
        public void Record_name_is_the_fixed_product_name()
        {
            Assert.Equal("WordTools 批量插图", BatchInsertRecoverySession.RecordName);
        }

        // ------------------------------------------------------------ Task 1.3 Step 1：模式化完成语义

        [Fact]
        public void Required_normal_session_commits_when_user_cancels()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(
                fake,
                BatchInsertRecoveryMode.Required,
                BatchInsertCancellationPolicy.PreserveCompleted);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            Assert.True(session.TryComplete(cancelled: true, failed: false, out _));
            Assert.Equal(1, fake.CommitCount);
            Assert.Equal(0, fake.RollbackCount);
            Assert.False(fake.Recording);
        }

        [Fact]
        public void Required_continuation_session_rolls_back_when_user_cancels()
        {
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(
                fake,
                BatchInsertRecoveryMode.Required,
                BatchInsertCancellationPolicy.RollbackEntireOperation);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();
            Assert.True(session.TryComplete(cancelled: true, failed: false, out _));
            Assert.Equal(0, fake.CommitCount);
            Assert.Equal(1, fake.RollbackCount);
        }

        [Fact]
        public void Preserve_completed_still_rolls_back_on_fatal_failure()
        {
            // 取消语义只影响「用户取消」，结构性/状态性失败仍然整次回滚。
            var fake = new FakeRecoveryContext();
            var session = new BatchInsertRecoverySession(
                fake,
                BatchInsertRecoveryMode.Required,
                BatchInsertCancellationPolicy.PreserveCompleted);
            Assert.True(session.TryBegin(out _));
            session.RecordWrite();

            Assert.True(session.TryComplete(cancelled: false, failed: true, out _));
            Assert.Equal(0, fake.CommitCount);
            Assert.Equal(1, fake.RollbackCount);
        }

        [Fact]
        public void Default_cancellation_policy_keeps_the_strict_rollback_behavior()
        {
            var session = new BatchInsertRecoverySession(
                new FakeRecoveryContext(), BatchInsertRecoveryMode.Required);
            Assert.Equal(BatchInsertCancellationPolicy.RollbackEntireOperation, session.CancellationPolicy);
        }

        // ------------------------------------------------------------ Task 1.3 Step 2：故障分类

        [Fact]
        public void Failure_classifier_only_escalates_fatal_errors()
        {
            Assert.Equal(
                BatchInsertFailureKind.None,
                BatchInsertFailureClassifier.Classify(executorFatal: false, failedFileCount: 0));
            Assert.Equal(
                BatchInsertFailureKind.RecoverableFileFailure,
                BatchInsertFailureClassifier.Classify(executorFatal: false, failedFileCount: 3));
            Assert.Equal(
                BatchInsertFailureKind.FatalStructureOrStateFailure,
                BatchInsertFailureClassifier.Classify(executorFatal: true, failedFileCount: 0));
            Assert.Equal(
                BatchInsertFailureKind.FatalStructureOrStateFailure,
                BatchInsertFailureClassifier.Classify(executorFatal: true, failedFileCount: 3));
        }
    }
}
