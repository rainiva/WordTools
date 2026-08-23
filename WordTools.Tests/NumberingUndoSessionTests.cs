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
    }
}
