namespace WordTools.Services.Numbering
{
    public sealed class NativeNumberingPolicyResult
    {
        public bool Allowed { get; set; }
        public int EffectiveNumberPosition { get; set; }
    }

    public static class NativeNumberingPolicy
    {
        public static NativeNumberingPolicyResult Resolve(bool useNativeNumbering, int numberPosition)
        {
            if (useNativeNumbering && numberPosition == 2)
            {
                return new NativeNumberingPolicyResult
                {
                    Allowed = false,
                    EffectiveNumberPosition = 1
                };
            }

            return new NativeNumberingPolicyResult
            {
                Allowed = !useNativeNumbering || numberPosition == 1,
                EffectiveNumberPosition = useNativeNumbering ? 1 : numberPosition
            };
        }
    }
}
