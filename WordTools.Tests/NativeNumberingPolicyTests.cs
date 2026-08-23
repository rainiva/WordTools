using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NativeNumberingPolicyTests
    {
        [Fact]
        public void Resolve_disallows_number_after_when_native_enabled()
        {
            var result = NativeNumberingPolicy.Resolve(useNativeNumbering: true, numberPosition: 2);

            Assert.False(result.Allowed);
            Assert.Equal(1, result.EffectiveNumberPosition);
        }

        [Fact]
        public void Resolve_allows_number_before_when_native_enabled()
        {
            var result = NativeNumberingPolicy.Resolve(useNativeNumbering: true, numberPosition: 1);

            Assert.True(result.Allowed);
            Assert.Equal(1, result.EffectiveNumberPosition);
        }

        [Theory]
        [InlineData(1)]
        [InlineData(2)]
        public void Resolve_allows_any_position_when_plain_text(int numberPosition)
        {
            var result = NativeNumberingPolicy.Resolve(useNativeNumbering: false, numberPosition: numberPosition);

            Assert.True(result.Allowed);
            Assert.Equal(numberPosition, result.EffectiveNumberPosition);
        }
    }
}
