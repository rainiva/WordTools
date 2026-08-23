using System;
using WordTools.Services;
using WordTools.Services.Abstractions;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingUndoRunnerTests
    {
        [Fact]
        public void RunRefresh_starts_and_ends_custom_record()
        {
            var fake = new FakeUndoRecordContext();

            NumberingUndoRunner.RunRefresh(fake, () => { });

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("刷新编号", fake.LastRecordName);
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void RunAutoNumbering_starts_and_ends_custom_record()
        {
            var fake = new FakeUndoRecordContext();

            NumberingUndoRunner.RunAutoNumbering(fake, () => { });

            Assert.Equal(1, fake.StartCount);
            Assert.Equal("自动编号", fake.LastRecordName);
            Assert.Equal(1, fake.EndCount);
        }

        [Fact]
        public void RunRefresh_invokes_action_inside_scope()
        {
            var fake = new FakeUndoRecordContext();
            var invoked = false;

            NumberingUndoRunner.RunRefresh(fake, () => invoked = true);

            Assert.True(invoked);
        }
    }
}
