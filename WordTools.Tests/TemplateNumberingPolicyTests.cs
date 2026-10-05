using System.Reflection;
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class TemplateNumberingPolicyTests
    {
        [Fact]
        public void Strict_start_policy_exists()
        {
            Assert.NotNull(typeof(NumberingTextParser).Assembly.GetType("WordTools.Services.Numbering.TemplateNumberingPolicy"));
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        [InlineData(3)]
        [InlineData(4)]
        public void Last_document_order_candidate_wins_over_maximum(int columns)
        {
            Assert.True(TemplateNumberingPolicy.TryResolveStartNumber(4, columns,
                (r, c) => new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, r == 3 && c == columns ? 7 : 99),
                out int next, out _));
            Assert.Equal(8, next);
        }

        [Theory]
        [InlineData(null)]
        [InlineData(0)]
        [InlineData(-1)]
        [InlineData(int.MaxValue)]
        public void Invalid_eligible_values_refuse(int? value)
        {
            Assert.False(TemplateNumberingPolicy.TryResolveStartNumber(3, 2,
                (_, _) => new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, value), out _, out _));
        }

        [Fact]
        public void Unknown_null_and_callback_exception_refuse()
        {
            Assert.False(TemplateNumberingPolicy.TryResolveStartNumber(3, 2, (_, _) => null, out _, out _));
            Assert.False(TemplateNumberingPolicy.TryResolveStartNumber(3, 2,
                (_, _) => new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous), out _, out _));
            Assert.False(TemplateNumberingPolicy.TryResolveStartNumber(3, 2,
                (_, _) => throw new InvalidOperationException(), out _, out _));
        }

        [Fact]
        public void Complete_empty_template_starts_one_without_reading_insertion_row()
        {
            Assert.True(TemplateNumberingPolicy.TryResolveStartNumber(3, 2,
                (_, _) => new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded), out int next, out _));
            Assert.Equal(1, next);
            Assert.True(TemplateNumberingPolicy.TryResolveStartNumber(1, 2,
                (_, _) => throw new InvalidOperationException(), out next, out _));
            Assert.Equal(1, next);
        }
    }
}
