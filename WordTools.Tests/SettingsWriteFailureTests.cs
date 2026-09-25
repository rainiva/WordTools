using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using WordTools.Forms;
using WordTools.Services.Adapters;
using WordTools.Services.Settings;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// 写失败真实性合同（Task 1 核心缺陷）：任何 writer 失败都必须结构化上浮，
    /// <see cref="InsertPhotosSettingsService.SaveEffective"/> 只在真实成功后计数，
    /// Form 必须经注入的 notification port 反馈 <c>!Ok</c>，默认测试全程无 MessageBox。
    /// </summary>
    [Collection(WinFormsUiCollection.Name)]
    public class SettingsWriteFailureTests
    {
        private sealed class ThrowingUserStore : IInsertPhotosUserSettingsStore
        {
            private readonly string _message;
            internal ThrowingUserStore(string message) { _message = message; }
            public InsertPhotosUserSettings Load() => new InsertPhotosUserSettings();
            public void Save(InsertPhotosUserSettings value) => throw new InvalidOperationException(_message);
        }

        private sealed class ThrowingDocStore : IInsertPhotosDocumentSettingsStore
        {
            private readonly string _message;
            internal ThrowingDocStore(string message) { _message = message; }
            public InsertPhotosDocumentSettings Load(object document) => new InsertPhotosDocumentSettings();
            public void Save(object document, InsertPhotosDocumentSettings value) => throw new InvalidOperationException(_message);
        }

        private sealed class FakeUserStore : IInsertPhotosUserSettingsStore
        {
            public InsertPhotosUserSettings Value = new InsertPhotosUserSettings();
            public InsertPhotosUserSettings Load() => Value;
            public void Save(InsertPhotosUserSettings value) { Value = value; }
        }

        private sealed class FakeDocStore : IInsertPhotosDocumentSettingsStore
        {
            public InsertPhotosDocumentSettings Load(object document) => new InsertPhotosDocumentSettings();
            public void Save(object document, InsertPhotosDocumentSettings value) { }
        }

        private sealed class FakeSessionStore : IInsertPhotosSessionSettingsStore
        {
            public InsertPhotosSessionSettings Value = new InsertPhotosSessionSettings();
            public InsertPhotosSessionSettings Load() => Value;
            public void Save(InsertPhotosSessionSettings value) { Value = value; }
        }

        private static InsertPhotosSettingsSaveCommand ValidCommand()
        {
            return new InsertPhotosSettingsSaveCommand
            {
                LastImageHeightCm = "4.0",
                PersistLastFolderPath = true,
                LastFolderPath = @"C:\somewhere",
                NeedDescription = true,
                ImagesPerRow = 2,
            };
        }

        [Fact]
        public void SaveEffective_reports_user_store_failure_without_incrementing_user_writes()
        {
            var service = new InsertPhotosSettingsService(
                new ThrowingUserStore("registry denied"),
                new FakeDocStore(),
                new FakeSessionStore());

            var result = service.SaveEffective(null, ValidCommand());

            Assert.False(result.Ok);
            Assert.Equal(0, result.UserWrites);
            Assert.Contains(result.Errors, e => e.Contains("registry denied"));
        }

        [Fact]
        public void SaveEffective_reports_document_store_failure_without_incrementing_document_writes()
        {
            var service = new InsertPhotosSettingsService(
                new FakeUserStore(),
                new ThrowingDocStore("property write denied"),
                new FakeSessionStore());

            var result = service.SaveEffective(new object(), ValidCommand());

            Assert.False(result.Ok);
            Assert.Equal(0, result.DocumentWrites);
            Assert.Equal(1, result.UserWrites);
            Assert.Contains(result.Errors, e => e.Contains("property write denied"));
        }

        [Fact]
        public void Registry_user_store_surfaces_port_write_failure_as_SettingsWriteException()
        {
            var port = new InMemoryRegistryValueStore
            {
                WriteFailure = new UnauthorizedAccessException("registry denied"),
            };
            var store = new RegistryInsertPhotosSettingsStore(port);

            var ex = Assert.Throws<SettingsWriteException>(() => store.Save(new InsertPhotosUserSettings()));

            Assert.Equal("user", ex.Scope);
            Assert.NotNull(ex.Key);
            Assert.IsType<UnauthorizedAccessException>(ex.InnerException);
            Assert.Contains("registry denied", ex.Message);
        }

        [Fact]
        public void Registry_logging_store_surfaces_port_write_failure_as_SettingsWriteException()
        {
            var port = new InMemoryRegistryValueStore
            {
                WriteFailure = new UnauthorizedAccessException("logging key locked"),
            };
            var store = new RegistryLoggingSettingsStore(port);

            var ex = Assert.Throws<SettingsWriteException>(
                () => store.Save(new LoggingSettings { DetailedLoggingEnabled = true }));

            Assert.Equal("logging", ex.Scope);
            Assert.Equal("EnableDetailedLogging", ex.Key);
            Assert.Contains("logging key locked", ex.Message);
        }

        [Fact]
        public void Real_registry_store_write_failure_reaches_SaveEffective_as_not_ok()
        {
            // 端到端反伪成功：真实 store（内存端口、注入写故障）→ 服务计数必须为 0。
            var port = new InMemoryRegistryValueStore
            {
                WriteFailure = new UnauthorizedAccessException("hkcu denied"),
            };
            var service = new InsertPhotosSettingsService(
                new RegistryInsertPhotosSettingsStore(port),
                new FakeDocStore(),
                new FakeSessionStore());

            var result = service.SaveEffective(null, ValidCommand());

            Assert.False(result.Ok);
            Assert.Equal(0, result.UserWrites);
            Assert.Contains(result.Errors, e => e.Contains("hkcu denied"));
        }

        private static TextBox GetField(InsertPhotosForm form, string fieldName)
        {
            var field = typeof(InsertPhotosForm).GetField(
                fieldName,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
            Assert.True(field != null, fieldName + " 字段不存在，测试需要与窗体实现同步");
            return (TextBox)field.GetValue(form);
        }

        [Fact]
        public void WordDocumentStore_Save_rejects_non_document_input_instead_of_vacuous_success()
        {
            var store = new WordDocumentInsertPhotosSettingsStore();

            var ex = Assert.Throws<SettingsWriteException>(
                () => store.Save(new object(), new InsertPhotosDocumentSettings()));

            Assert.Equal("document", ex.Scope);
        }

        [Fact]
        public void SaveEffective_reports_vacuous_document_input_without_incrementing_document_writes()
        {
            // 非 Document 输入曾被 store 静默返回，SaveEffective 会计入 DocumentWrites=1 的伪成功。
            var service = new InsertPhotosSettingsService(
                new FakeUserStore(),
                new WordDocumentInsertPhotosSettingsStore(),
                new FakeSessionStore());

            var result = service.SaveEffective(new object(), ValidCommand());

            Assert.False(result.Ok);
            Assert.Equal(0, result.DocumentWrites);
            Assert.Equal(1, result.UserWrites);
            Assert.Contains(result.Errors, e => e.Contains("document setting write failed"));
        }

        [Fact]
        public void Form_browse_folder_save_failure_surfaces_notification_without_escaping_handler()
        {
            // BtnBrowseFolder_Click 选目录后的保存步骤：失败必须经注入 notification port 反馈，
            // SettingsWriteException 不得逸出事件处理器（窗体对话框无法在无头测试中点击，
            // 故对提取出的保存步骤接缝做反射调用，行为合同不变）。
            var notification = new CapturingNotificationService();
            var port = new InMemoryRegistryValueStore
            {
                WriteFailure = new UnauthorizedAccessException("registry denied"),
            };
            var service = new InsertPhotosSettingsService(
                new RegistryInsertPhotosSettingsStore(port),
                new FakeDocStore(),
                new FakeSessionStore());

            using (var form = new InsertPhotosForm(null, notification, service))
            {
                var safeSave = typeof(InsertPhotosForm).GetMethod(
                    "SaveLastFolderUserDefaultSafe",
                    System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                Assert.True(
                    safeSave != null,
                    "SaveLastFolderUserDefaultSafe 必须存在：浏览/选文件后的 last-folder 保存失败必须经 notification port 反馈且不得逸出事件处理器");

                var escaped = Record.Exception(() => safeSave.Invoke(form, new object[] { Path.GetTempPath() }));

                Assert.Null(escaped);
                Assert.Contains(notification.Errors, e => e.Message.Contains("registry denied"));
            }
        }

        [Fact]
        public void Form_surfaces_save_failure_through_injected_notification_without_messagebox()
        {
            // 默认无界面门禁（INV-TEST-HEADLESS）：本用例不 Show()，保持默认执行。
            // 注意不能用 PerformClick 触发未显示窗体上的按钮：.NET 8 WinForms 的
            // ButtonBase.PerformClick 在 Visible=false（子控件可见性随父窗体，窗体未显示恒为
            // false；实测 enabled=True/visible=False 时事件不触发）时直接短路。
            // 改为反射调用 Control.OnClick——即 PerformClick 通过守卫后的同一出口，
            // 走真实的 Click 订阅链（生产处理器仍由窗体自身注册），行为合同不变。
            var notification = new CapturingNotificationService();
            var service = new InsertPhotosSettingsService(
                new ThrowingUserStore("registry denied"),
                new FakeDocStore(),
                new FakeSessionStore());

            using (var form = new InsertPhotosForm(null, notification, service))
            {
                GetField(form, "txtFolderPath").Text = Path.GetTempPath();
                GetField(form, "txtImageHeight").Text = "2";

                var insertButton = (Button)form.Controls.Find("btnInsertFromFolder", true).Single();
                typeof(Control)
                    .GetMethod("OnClick", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                    .Invoke(insertButton, new object[] { EventArgs.Empty });
                Application.DoEvents();

                Assert.Contains(notification.Errors, e => e.Message.Contains("registry denied"));
            }
        }
    }
}
