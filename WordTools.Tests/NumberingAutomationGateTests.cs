using System;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingAutomationGateTests
    {
        [Fact]
        public void NumberingAutomationGate_is_enabled_when_env_set()
        {
            Environment.SetEnvironmentVariable(NumberingAutomationGate.EnableEnvVar, "1");
            try
            {
                Assert.True(NumberingAutomationGate.IsEnabled);
                NumberingAutomationGate.EnsureEnabled();
            }
            finally
            {
                Environment.SetEnvironmentVariable(NumberingAutomationGate.EnableEnvVar, null);
            }
        }

        [Fact]
        public void NumberingAutomationGate_throws_when_disabled()
        {
            Environment.SetEnvironmentVariable(NumberingAutomationGate.EnableEnvVar, null);
            Assert.Throws<InvalidOperationException>(() => NumberingAutomationGate.EnsureEnabled());
        }
    }
}
