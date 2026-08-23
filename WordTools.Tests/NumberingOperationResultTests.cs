using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingOperationResultTests
    {
        [Fact]
        public void One_success_and_one_failure_is_partial_not_success()
        {
            var result = new NumberingOperationResult();
            result.RecordSuccess();
            result.RecordFailure("cell 2 failed");

            Assert.True(result.IsPartial);
            Assert.False(result.IsSuccess);
            Assert.Equal(2, result.Attempted);
            Assert.Equal(1, result.Succeeded);
        }

        [Fact]
        public void Empty_result_is_no_op()
        {
            var result = new NumberingOperationResult();

            Assert.True(result.IsNoOp);
            Assert.False(result.IsSuccess);
            Assert.False(result.IsPartial);
        }

        [Fact]
        public void Merge_preserves_attempts_successes_and_failures()
        {
            var first = new NumberingOperationResult();
            first.RecordSuccess();
            var second = new NumberingOperationResult();
            second.RecordFailure("cell 2 failed");

            first.Merge(second);

            Assert.Equal(2, first.Attempted);
            Assert.Equal(1, first.Succeeded);
            Assert.Single(first.Failures);
        }
    }
}
