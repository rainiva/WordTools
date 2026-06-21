using System;

namespace WordTools.Services
{
    /// <summary>
    /// 刷新编号自动化入口门禁：仅当 WORDTOOLS_NUMBERING_AUTOMATION=1 时启用。
    /// </summary>
    public static class NumberingAutomationGate
    {
        public const string EnableEnvVar = "WORDTOOLS_NUMBERING_AUTOMATION";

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
                    "Numbering automation entry is disabled. Set WORDTOOLS_NUMBERING_AUTOMATION=1 for test runs only.");
            }
        }
    }
}
