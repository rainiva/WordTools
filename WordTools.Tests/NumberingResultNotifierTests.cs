using WordTools.Services.Adapters;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingResultNotifierTests
    {
        [Fact]
        public void Success_reports_information_only()
        {
            var notification = new CapturingNotificationService();
            var result = new NumberingOperationResult();
            result.RecordSuccess();

            NumberingResultNotifier.Show(notification, result);

            Assert.Single(notification.Informations);
            Assert.Empty(notification.Warnings);
            Assert.Empty(notification.Errors);
            Assert.Contains("完成", notification.Informations[0].Message);
        }

        [Fact]
        public void No_op_reports_completion_without_success_title()
        {
            var notification = new CapturingNotificationService();

            NumberingResultNotifier.Show(notification, new NumberingOperationResult());

            Assert.Single(notification.Informations);
            Assert.Equal("完成", notification.Informations[0].Title);
            Assert.DoesNotContain("成功", notification.Informations[0].Title);
        }

        [Fact]
        public void Partial_reports_warning_without_success_information()
        {
            var notification = new CapturingNotificationService();
            var result = new NumberingOperationResult();
            result.RecordSuccess();
            result.RecordFailure("第 2 行第 1 列：写入失败");

            NumberingResultNotifier.Show(notification, result);

            Assert.Empty(notification.Informations);
            Assert.Single(notification.Warnings);
            Assert.Contains("成功 1/2", notification.Warnings[0].Message);
            Assert.Contains("第 2 行第 1 列", notification.Warnings[0].Message);
        }

        [Fact]
        public void Failure_reports_error_without_success_information()
        {
            var notification = new CapturingNotificationService();
            var result = new NumberingOperationResult();
            result.RecordFailure("第 1 行第 1 列：写入失败");

            NumberingResultNotifier.Show(notification, result);

            Assert.Empty(notification.Informations);
            Assert.Empty(notification.Warnings);
            Assert.Single(notification.Errors);
            Assert.Contains("第 1 行第 1 列", notification.Errors[0].Message);
        }
    }
}
