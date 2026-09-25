using WordTools.Services.Settings;

namespace WordTools
{
    /// <summary>
    /// 应用组合根：集中构造并持有设置服务的唯一实例（INV-WRITER）。
    /// 调用方从此处取得服务，禁止各自 <c>new</c> 注册表/文档 store。
    /// 会话 store 为进程级单例，使每行图片数在窗体多次开关间保持，且 Word 重启后恢复默认 2。
    /// </summary>
    public static class WordToolsRuntime
    {
        private static readonly InsertPhotosSessionSettingsStore SessionStore = new InsertPhotosSessionSettingsStore();

        public static InsertPhotosSettingsService InsertPhotosSettings { get; } = new InsertPhotosSettingsService(
            new RegistryInsertPhotosSettingsStore(),
            new WordDocumentInsertPhotosSettingsStore(),
            SessionStore);

        public static LoggingSettingsService Logging { get; } =
            new LoggingSettingsService(new RegistryLoggingSettingsStore());
    }
}
