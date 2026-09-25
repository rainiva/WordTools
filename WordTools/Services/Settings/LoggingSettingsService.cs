using System;

namespace WordTools.Services.Settings
{
    /// <summary>
    /// 日志设置用例入口：编排 <see cref="ILoggingSettingsStore"/> 读写，
    /// 并复用唯一持有联动规则的 <see cref="LoggingOptionsStateController"/>（BLK-04）。
    /// 本类不复制“详细日志关闭时基准日志必须关闭”规则。
    /// </summary>
    public sealed class LoggingSettingsService
    {
        private readonly ILoggingSettingsStore _store;

        public LoggingSettingsService(ILoggingSettingsStore store)
        {
            _store = store ?? throw new ArgumentNullException(nameof(store));
        }

        /// <summary>迁移诊断专用：读取未归一的原始存储组合。业务消费一律走 <see cref="GetEffectiveState"/>。</summary>
        public LoggingSettings Load() => _store.Load();

        /// <summary>日志有效状态的唯一投影（归一后），Ribbon/自动化/写入判定全部消费它。</summary>
        public LoggingOptionsState GetEffectiveState()
        {
            var stored = _store.Load();
            return LoggingOptionsStateController.Normalize(
                stored.DetailedLoggingEnabled, stored.BenchmarkLoggingEnabled);
        }

        public bool DetailedEnabled => GetEffectiveState().DetailedLoggingEnabled;

        public bool BenchmarkEnabled => GetEffectiveState().BenchmarkLoggingEnabled;

        public LoggingOptionsState ToggleDetailed(bool pressed)
        {
            var current = _store.Load();
            var state = LoggingOptionsStateController.Normalize(pressed, current.BenchmarkLoggingEnabled);
            Persist(state);
            return state;
        }

        public LoggingOptionsState ToggleBenchmark(bool pressed)
        {
            var current = _store.Load();
            var state = LoggingOptionsStateController.Normalize(current.DetailedLoggingEnabled, pressed);
            Persist(state);
            return state;
        }

        public bool ShouldShowDetailedLog() =>
            LoggingOptionsStateController.ShouldShowDetailedLog(GetEffectiveState().DetailedLoggingEnabled);

        public bool ShouldWriteBenchmarkLog() => GetEffectiveState().BenchmarkLoggingEnabled;

        private void Persist(LoggingOptionsState state)
        {
            _store.Save(new LoggingSettings
            {
                DetailedLoggingEnabled = state.DetailedLoggingEnabled,
                BenchmarkLoggingEnabled = state.BenchmarkLoggingEnabled,
            });
        }
    }
}
