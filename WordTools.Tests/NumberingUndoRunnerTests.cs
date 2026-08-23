using System;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingUndoRunnerTests
    {
        [Fact]
        public void RunRefresh_starts_and_ends_custom_record()
        {
            var fake = new FakeUndoRecordContext();

            NumberingUndoRunner.RunRefresh(fake, () => { });

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("刷新编号", fake.LastRecordName);
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void RunAutoNumbering_starts_and_ends_custom_record()
        {
            var fake = new FakeUndoRecordContext();

            NumberingUndoRunner.RunAutoNumbering(fake, () => { });

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("自动编号", fake.LastRecordName);
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void RunRefresh_invokes_action_inside_scope()
        {
            var fake = new FakeUndoRecordContext();
            var invoked = false;

            NumberingUndoRunner.RunRefresh(fake, () => invoked = true);

            Assert.True(invoked);
        }

        [Fact]
        public void RunRefresh_start_failure_does_not_invoke_action_and_is_reported()
        {
            var fake = new FakeUndoRecordContext { StartShouldSucceed = false };
            var invoked = false;

            var result = NumberingUndoRunner.RunRefreshWithResult(
                fake,
                (System.Func<NumberingOperationResult>)(() =>
                {
                    invoked = true;
                    return new NumberingOperationResult();
                }));

            Assert.False(invoked);
            Assert.False(result.IsSuccess);
            Assert.Single(result.Failures);
            Assert.Contains("撤销记录", result.Failures[0]);
            Assert.Equal(0, fake.EndCount);
        }

        [Fact]
        public void RunRefresh_end_failure_is_merged_into_result()
        {
            var fake = new FakeUndoRecordContext { EndShouldSucceed = false };

            var result = NumberingUndoRunner.RunRefreshWithResult(
                fake,
                (System.Func<NumberingOperationResult>)(() =>
                {
                    var operation = new NumberingOperationResult();
                    operation.RecordSuccess();
                    return operation;
                }));

            Assert.False(result.IsSuccess);
            Assert.Equal(2, result.Attempted);
            Assert.Equal(1, result.Succeeded);
            Assert.Contains("结束撤销记录", result.Failures[0]);
            Assert.Equal(1, fake.EndCount);
        }
    }
}
