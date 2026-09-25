using WordTools.Services;
using WordTools.Services.Settings;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// Task 4/5：日志设置服务只编排读写，开关联动规则必须来自唯一所有者
    /// <see cref="LoggingOptionsStateController"/>（BLK-04），不得复制规则。
    /// </summary>
    public class LoggingSettingsServiceTests
    {
        private sealed class FakeLoggingStore : ILoggingSettingsStore
        {
            public FakeLoggingStore()
            {
            }

            public FakeLoggingStore(bool detailed, bool benchmark)
            {
                Value = new LoggingSettings { DetailedLoggingEnabled = detailed, BenchmarkLoggingEnabled = benchmark };
            }

            public LoggingSettings Value = new LoggingSettings();
            public int SaveCount;
            public LoggingSettings Load() => Value;
            public void Save(LoggingSettings v) { SaveCount++; Value = v; }
        }

        [Fact]
        public void Effective_logging_state_disables_benchmark_when_detailed_is_false()
        {
            // 唯一有效投影：磁盘上 (false,true) 的脏组合必须归一为双 false，
            // Ribbon pressed 状态与自动化 JSON 只能消费该投影，禁止第二投影。
            var store = new FakeLoggingStore(detailed: false, benchmark: true);

            var state = new LoggingSettingsService(store).GetEffectiveState();

            Assert.False(state.DetailedLoggingEnabled);
            Assert.False(state.BenchmarkLoggingEnabled);
            Assert.Equal(0, store.SaveCount);
        }

        [Fact]
        public void Effective_state_properties_are_the_same_single_projection()
        {
            var store = new FakeLoggingStore(detailed: false, benchmark: true);
            var service = new LoggingSettingsService(store);

            Assert.False(service.DetailedEnabled);
            Assert.False(service.BenchmarkEnabled);
            Assert.False(service.ShouldWriteBenchmarkLog());
        }

        [Fact]
        public void Turning_off_detailed_logging_clears_benchmark_via_controller_rule()
        {
            var store = new FakeLoggingStore { Value = new LoggingSettings { DetailedLoggingEnabled = true, BenchmarkLoggingEnabled = true } };
            var service = new LoggingSettingsService(store);

            var state = service.ToggleDetailed(false);

            Assert.False(state.DetailedLoggingEnabled);
            Assert.False(state.BenchmarkLoggingEnabled, "基准日志的关闭必须由联动规则推导，而非服务另写一套");
            Assert.False(store.Value.BenchmarkLoggingEnabled);
        }

        [Fact]
        public void Turning_on_benchmark_requires_detailed_by_controller_rule()
        {
            var store = new FakeLoggingStore { Value = new LoggingSettings { DetailedLoggingEnabled = false, BenchmarkLoggingEnabled = false } };
            var service = new LoggingSettingsService(store);

            var state = service.ToggleBenchmark(true);

            // 联动规则：详细关闭时基准必须关闭（Normalize 的真实语义由控制器保证）。
            Assert.False(state.DetailedLoggingEnabled);
            Assert.False(state.BenchmarkLoggingEnabled);
            Assert.Equal(1, store.SaveCount);
        }
    }
}
