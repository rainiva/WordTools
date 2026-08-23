using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingUndoSessionTests
    {
        [Fact]
        public void BeforeNumberingWrite_starts_record_on_first_call()
        {
            var fake = new FakeUndoRecordContext();
            var session = new NumberingUndoSession(fake);

            session.BeforeNumberingWrite();

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("自动编号", fake.LastRecordName);
            session.Dispose();
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void BeforeNumberingWrite_only_starts_once()
        {
            var fake = new FakeUndoRecordContext();
            var session = new NumberingUndoSession(fake);

            session.BeforeNumberingWrite();
            session.BeforeNumberingWrite();

            Assert.Equal(1, fake.StartCount);
            session.Dispose();
        }

        [Fact]
        public void Dispose_without_start_does_not_end()
        {
            var fake = new FakeUndoRecordContext();
            var session = new NumberingUndoSession(fake);

            session.Dispose();

            Assert.Equal(0, fake.EndCount);
        }

        [Fact]
        public void BeforeNumberingWrite_start_failure_prevents_numbering_scope()
        {
            var fake = new FakeUndoRecordContext { StartShouldSucceed = false };
            var session = new NumberingUndoSession(fake);

            Assert.False(session.BeforeNumberingWrite(out var error));
            Assert.Contains("start failed", error);
            Assert.Equal(1, fake.StartCount);
            Assert.Equal(0, fake.EndCount);
        }

        [Fact]
        public void TryDispose_reports_end_failure_and_is_idempotent()
        {
            var fake = new FakeUndoRecordContext { EndShouldSucceed = false };
            var session = new NumberingUndoSession(fake);

            Assert.True(session.BeforeNumberingWrite(out _));
            Assert.False(session.TryDispose(out var error));
            Assert.Contains("end failed", error);
            Assert.True(session.TryDispose(out _));
            Assert.Equal(1, fake.EndCount);
        }
    }
}
