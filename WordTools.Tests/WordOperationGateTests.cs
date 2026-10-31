using System;
using System.Collections.Generic;
using System.Windows.Forms;
using WordTools.Services;
using WordTools.Services.Abstractions;
using WordTools.Services.BatchInsert;
using Xunit;

namespace WordTools.Tests
{
    public sealed class WordOperationGateTests
    {
        [Fact]
        public void Same_host_reentry_is_rejected_and_dispose_is_idempotent()
        {
            var host = new object();
            var scope = WordOperationGate.TryEnter(host);
            Assert.NotNull(scope);
            Assert.Null(WordOperationGate.TryEnter(host));
            using (var other = WordOperationGate.TryEnter(new object())) Assert.NotNull(other);
            scope.Dispose();
            using (var next = WordOperationGate.TryEnter(host))
            {
                Assert.NotNull(next);
                scope.Dispose();
                Assert.Null(WordOperationGate.TryEnter(host));
            }
        }

        [Fact]
        public void Failed_operation_releases_its_host()
        {
            var host = new object();
            Assert.Throws<InvalidOperationException>((Action)(() =>
            {
                using (WordOperationGate.TryEnter(host)) throw new InvalidOperationException();
            }));
            using (var next = WordOperationGate.TryEnter(host)) Assert.NotNull(next);
        }

        [Fact]
        public void Production_insert_and_refresh_entries_share_the_context_gate_and_release_it()
        {
            var app = new FakeAppContext();
            var notifications = new Notifications();
            var insert = new ProgressService(app, null, null, notifications);
            var refresh = new NumberingRefreshService(app, notifications);
            var request = new BatchInsertRequest(BatchInsertSourceMode.SelectedFiles, "", new List<BatchInsertGroup>(),
                BatchInsertOptions.Create(2, false, 4f));
            using (WordOperationGate.TryEnter(app))
            {
                var result = insert.Run(request);
                Assert.Equal(BatchInsertRunStatus.Rejected, result.Status);
                Assert.Contains("尚未结束", new BatchInsertAutomationReceipt(result).Error);
                refresh.RefreshFromCurrentSelection();
                Assert.Equal(2, notifications.Warnings.Count);
                Assert.All(notifications.Warnings, text => Assert.Contains("尚未结束", text));
            }
            notifications.Warnings.Clear();
            Assert.Equal(BatchInsertRunStatus.Rejected, insert.Run(request).Status);
            refresh.RefreshFromCurrentSelection();
            Assert.DoesNotContain(notifications.Warnings, text => text.Contains("尚未结束"));
            using (var released = WordOperationGate.TryEnter(app)) Assert.NotNull(released);
        }

        private sealed class Notifications : INotificationService
        {
            internal readonly List<string> Warnings = new List<string>();
            public void ShowInformation(string message, string title) { }
            public void ShowWarning(string message, string title) => Warnings.Add(message);
            public void ShowError(string message, string title) => throw new InvalidOperationException(message);
            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon) => DialogResult.OK;
        }
    }
}
