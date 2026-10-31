using System.Text.Json;
using WordTools.Services;
using WordTools.Services.BatchInsert;
using Xunit;

namespace WordTools.Tests
{
    public sealed class BatchInsertAutomationReceiptTests
    {
        [Theory]
        [InlineData("Completed", true)]
        [InlineData("CompletedWithWarnings", true)]
        [InlineData("CompletedWithFailures", false)]
        [InlineData("Rejected", false)]
        [InlineData("Cancelled", false)]
        [InlineData("Rollbacked", false)]
        [InlineData("RollbackFailed", false)]
        [InlineData("Error", false)]
        public void Receipt_preserves_the_authoritative_outcome_and_valid_json(string status, bool succeeded)
        {
            var run = new BatchInsertRunResult(null)
            {
                Status = status, SuccessCount = 2, FailureCount = 1, ProcessedCount = 3,
                Cancelled = status == "Cancelled", ErrorMessage = "quote\" slash\\ newline\n tab\t control\u0001 中文"
            };
            var receipt = new BatchInsertAutomationReceipt(run);
            using var json = JsonDocument.Parse(receipt.ToJson());
            Assert.Equal(status, json.RootElement.GetProperty("status").GetString());
            Assert.Equal(succeeded, json.RootElement.GetProperty("succeeded").GetBoolean());
            Assert.Equal(run.ErrorMessage, json.RootElement.GetProperty("error").GetString());
            Assert.Equal(2, json.RootElement.GetProperty("success_count").GetInt32());
            Assert.Equal(1, json.RootElement.GetProperty("failure_count").GetInt32());
            run.Status = "changed";
            Assert.Equal(status, receipt.Status);
        }

        [Fact]
        public void Internal_execution_chain_returns_the_session_result()
        {
            foreach (var type in new[] { typeof(BatchInsertRunCoordinator), typeof(ProgressService) })
            foreach (var method in type.GetMethods(System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic))
                if (method.Name == "Run") Assert.Equal(typeof(BatchInsertRunResult), method.ReturnType);
        }
    }
}
