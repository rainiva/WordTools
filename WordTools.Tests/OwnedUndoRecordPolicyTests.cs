using System;
using System.Reflection;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public sealed class OwnedUndoRecordPolicyTests
    {
        private static object Invoke(string method, params object[] arguments)
        {
            var type = typeof(BatchInsertRecoverySession).Assembly.GetType("WordTools.Services.Adapters.OwnedUndoRecordPolicy");
            Assert.NotNull(type);
            return type.GetMethod(method, BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, arguments);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("typing")]
        [InlineData("WordTools 批量插图")]
        [InlineData("WordTools 批量插图（本次）")]
        public void Record_name_never_collides_with_previous_undo_entry(string prior)
        {
            var current = (string)Invoke("ChooseRecordName", "WordTools 批量插图", prior);
            Assert.NotEqual(prior, current);
            Assert.StartsWith("WordTools 批量插图", current);
        }

        [Theory]
        [InlineData("typing", "owned", "owned", "Owned")]
        [InlineData("typing", "owned", "typing", "Empty")]
        [InlineData(null, "owned", null, "Empty")]
        [InlineData("typing", "owned", "foreign", "Unknown")]
        [InlineData("owned", "owned", "owned", "Unknown")]
        public void Rollback_requires_a_new_owned_top_entry(string prior, string current, string actual, string expected)
            => Assert.Equal(expected, Invoke("Classify", prior, current, actual).ToString());

        [Fact]
        public void Unavailable_prior_top_uses_fresh_names_for_each_record()
            => Assert.NotEqual(Invoke("ChooseRecordName", "WordTools 批量插图", null),
                Invoke("ChooseRecordName", "WordTools 批量插图", null));
    }
}
