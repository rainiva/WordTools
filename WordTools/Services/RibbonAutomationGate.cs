using System;

namespace WordTools.Services
{
    /// <summary>
    /// Ribbon 辅助功能自动化门禁（日志开关、关于等 E2E）。
    /// </summary>
    public static class RibbonAutomationGate
    {
        public const string EnableEnvVar = "WORDTOOLS_RIBBON_AUTOMATION";

        public static bool IsEnabled =>
            string.Equals(
                Environment.GetEnvironmentVariable(EnableEnvVar),
                "1",
                StringComparison.Ordinal);

        public static void EnsureEnabled()
        {
            if (!IsEnabled)
            {
                throw new InvalidOperationException(
                    "Ribbon automation is disabled. Set WORDTOOLS_RIBBON_AUTOMATION=1 for test runs only.");
            }
        }
    }
}
