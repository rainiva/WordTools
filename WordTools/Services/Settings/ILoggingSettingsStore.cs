namespace WordTools.Services.Settings
{
    /// <summary>日志开关记录。</summary>
    public sealed class LoggingSettings
    {
        public bool DetailedLoggingEnabled { get; set; }
        public bool BenchmarkLoggingEnabled { get; set; }
    }

    /// <summary>日志设置持久化端口（唯一写者：<see cref="RegistryLoggingSettingsStore"/>）。</summary>
    public interface ILoggingSettingsStore
    {
        LoggingSettings Load();
        void Save(LoggingSettings value);
    }
}
