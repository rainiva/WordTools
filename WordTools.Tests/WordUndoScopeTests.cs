using WordTools.Services;
using WordTools.Services.Abstractions;
using Xunit;

namespace WordTools.Tests
{
    public class WordUndoScopeTests
    {
        [Fact]
        public void Dispose_calls_EndCustomRecord_after_StartCustomRecord()
        {
            var fake = new FakeUndoRecordContext();
            using (new WordUndoScope(fake, "刷新编号")) { }

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("刷新编号", fake.LastRecordName);
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void Constructor_with_null_context_does_not_throw_on_dispose()
        {
            using (var scope = new WordUndoScope(null, "刷新编号"))
            {
            }
        }

        [Fact]
        public void Constructor_with_empty_name_does_not_call_start()
        {
            var fake = new FakeUndoRecordContext();
            using (new WordUndoScope(fake, "")) { }

            Assert.Equal(0, fake.StartCount);
            Assert.Equal(0, fake.EndCount);
        }

        [Fact]
        public void StartCustomRecord_failure_does_not_throw_and_skips_end()
        {
            var fake = new FakeUndoRecordContext { StartShouldSucceed = false };
            using (new WordUndoScope(fake, "刷新编号")) { }

            Assert.Equal(1, fake.StartCount);
            Assert.Equal(0, fake.EndCount);
        }
    }

    internal sealed class FakeUndoRecordContext : IUndoRecordContext
    {
        public int StartCount { get; private set; }
        public int EndCount { get; private set; }
        public string LastRecordName { get; private set; }
        public bool StartShouldSucceed { get; set; } = true;

        public bool TryStartCustomRecord(string name)
        {
            StartCount++;
            LastRecordName = name;
            return StartShouldSucceed;
        }

        public void EndCustomRecord()
        {
            EndCount++;
        }
    }
}
