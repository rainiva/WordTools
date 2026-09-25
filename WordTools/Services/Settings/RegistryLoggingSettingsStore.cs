using System;
using Microsoft.Win32;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 详细/基准日志键的唯一持久化者（INV-WRITER）。仅负责存取，不含开关联动规则；
    /// 联动规则仍唯一由 <see cref="LoggingOptionsStateController"/> 拥有（BLK-04）。
    /// 注册表访问经 <see cref="IRegistryValueStore"/> 端口注入；写失败转
    /// <see cref="SettingsWriteException"/>，禁止吞异常伪报成功。
    /// </summary>
    public sealed class RegistryLoggingSettingsStore : ILoggingSettingsStore
    {
        private const string KeyDetailed = "EnableDetailedLogging";
        private const string KeyBenchmark = "EnableBenchmarkLogging";

        private readonly IRegistryValueStore _values;

        public RegistryLoggingSettingsStore()
            : this(new CurrentUserRegistryValueStore())
        {
        }

        public RegistryLoggingSettingsStore(IRegistryValueStore values)
        {
            _values = values ?? throw new ArgumentNullException(nameof(values));
        }

        public LoggingSettings Load()
        {
            return new LoggingSettings
            {
                DetailedLoggingEnabled = ReadBool(KeyDetailed),
                BenchmarkLoggingEnabled = ReadBool(KeyBenchmark),
            };
        }

        public void Save(LoggingSettings value)
        {
            if (value == null) throw new ArgumentNullException(nameof(value));
            Write(KeyDetailed, value.DetailedLoggingEnabled ? "True" : "False");
            Write(KeyBenchmark, value.BenchmarkLoggingEnabled ? "True" : "False");
        }

        private bool ReadBool(string keyName)
        {
            string raw = _values.Read(keyName, "False")?.ToString() ?? "False";
            return string.Equals(raw, "True", StringComparison.OrdinalIgnoreCase)
                || string.Equals(raw, "1", StringComparison.OrdinalIgnoreCase);
        }

        private void Write(string keyName, string value)
        {
            try
            {
                _values.Write(keyName, value, RegistryValueKind.String);
            }
            catch (Exception ex)
            {
                throw new SettingsWriteException("logging", keyName, ex);
            }
        }
    }
}
