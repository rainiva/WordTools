using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Services.Abstractions;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    [Collection(WinFormsUiCollection.Name)]
    public sealed class InsertPhotosLifecycleTests
    {
        [Fact]
        public void Spinner_write_failure_uses_the_injected_notification_channel()
        {
            var notifications = new RecordingNotifications();
            var session = new StubInsertPhotosSessionSettingsStore();
            using (var form = CreateForm(session, notifications))
            {
                session.SaveFailure = new IOException("session denied");

                var error = Record.Exception(() => Get<NumericUpDown>(form, "numImagesPerRow").Value = 4);

                Assert.Null(error);
                Assert.Contains("session denied", Assert.Single(notifications.Errors));
                Assert.Equal(4, form.CaptureAutomationPeekSnapshot()["images_per_row"]);
                Assert.Null(form.PendingRequest);
            }
        }

        [Fact]
        public void Description_radio_transitions_preserve_numbering_until_no_description_is_selected()
        {
            using (var form = CreateForm(new StubInsertPhotosSessionSettingsStore(), new RecordingNotifications()))
            {
                var auto = Get<CheckBox>(form, "chkAutoNumbering");
                var native = Get<CheckBox>(form, "chkUseNativeNumbering");
                var after = Get<RadioButton>(form, "optNumberAfterDesc");
                var before = Get<RadioButton>(form, "optNumberBeforeDesc");
                Get<RadioButton>(form, "optNeedDescription").Checked = true;
                auto.Checked = true;
                after.Checked = true;

                Get<RadioButton>(form, "optUseFilename").Checked = true;

                Assert.True(auto.Checked);
                Assert.True(after.Checked);
                Assert.True(after.Enabled);
                native.Checked = true;
                Assert.True(before.Checked);
                Assert.False(after.Enabled);
                Get<RadioButton>(form, "optUseFolderName").Checked = true;
                Assert.True(auto.Checked);
                Assert.True(native.Checked);
                Get<RadioButton>(form, "optNoDescription").Checked = true;
                Assert.False(auto.Checked);
                Assert.False(auto.Enabled);
                Assert.False(native.Checked);
                Assert.False(native.Enabled);
                Assert.False(before.Enabled);
                Assert.False(after.Enabled);
                Assert.False(Get<RadioButton>(form, "optAlignCenter").Enabled);
            }
        }

        private static InsertPhotosForm CreateForm(
            StubInsertPhotosSessionSettingsStore session, RecordingNotifications notifications)
        {
            return new InsertPhotosForm(null, notifications, new InsertPhotosSettingsService(
                new StubInsertPhotosUserSettingsStore(),
                new StubInsertPhotosDocumentSettingsStore(), session));
        }

        private static T Get<T>(InsertPhotosForm form, string field) where T : Control
            => (T)typeof(InsertPhotosForm).GetField(field, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(form);

        private sealed class RecordingNotifications : INotificationService
        {
            internal readonly List<string> Errors = new List<string>();
            public void ShowError(string message, string title) => Errors.Add(message);
            public void ShowWarning(string message, string title) => throw new InvalidOperationException(message);
            public void ShowInformation(string message, string title) => throw new InvalidOperationException(message);
            public DialogResult ShowQuestion(string message, string title, MessageBoxButtons buttons, MessageBoxIcon icon)
                => throw new InvalidOperationException(message);
        }
    }
}
