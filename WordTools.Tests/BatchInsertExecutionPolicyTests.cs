using WordTools.Services.BatchInsert;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 发布阻断修复计划 Task 0.2 Step 1：列策略必须 fail-closed。
    /// 4→2 永远拒绝（删列会丢数据）；能力关闭时 2→4 也必须拒绝。
    /// </summary>
    public sealed class BatchInsertExecutionPolicyTests
    {
        [Theory]
        [InlineData(4, 2, true, (int)BatchInsertColumnAction.RejectWouldDelete)]
        [InlineData(4, 2, false, (int)BatchInsertColumnAction.RejectWouldDelete)]
        [InlineData(2, 4, false, (int)BatchInsertColumnAction.RejectStrictMismatch)]
        [InlineData(2, 4, true, (int)BatchInsertColumnAction.Expand)]
        [InlineData(3, 3, true, (int)BatchInsertColumnAction.Keep)]
        [InlineData(3, 3, false, (int)BatchInsertColumnAction.Keep)]
        [InlineData(2, 3, true, (int)BatchInsertColumnAction.Expand)]
        [InlineData(1, 4, false, (int)BatchInsertColumnAction.RejectStrictMismatch)]
        public void ResolveColumnAction_is_fail_closed(
            int actual,
            int requested,
            bool expansionEnabled,
            int expected)
        {
            var policy = new BatchInsertExecutionPolicy(expansionEnabled);

            // 期望值用 int 传入：策略枚举是生产内部类型，public 测试方法不能把它写进签名。
            Assert.Equal((BatchInsertColumnAction)expected, policy.ResolveColumnAction(actual, requested));
        }

        [Fact]
        public void Column_reduction_is_rejected_even_when_expansion_is_enabled()
        {
            var policy = new BatchInsertExecutionPolicy(true);

            Assert.Equal(BatchInsertColumnAction.RejectWouldDelete, policy.ResolveColumnAction(6, 4));
        }

        [Fact]
        public void Expansion_capability_is_reported()
        {
            Assert.False(new BatchInsertExecutionPolicy(false).AutoColumnExpansionEnabled);
            Assert.True(new BatchInsertExecutionPolicy(true).AutoColumnExpansionEnabled);
        }
    }
}
