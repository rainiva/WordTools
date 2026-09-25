using System;
using Xunit;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// 显式 HKCU 集成测试门闩：默认跳过，绝不进入默认套件（不污染用户环境）。
    /// 设 <c>WORDTOOLS_RUN_REGISTRY_INTEGRATION=1</c> 才执行；此类测试只允许写
    /// <c>HKCU\Software\WordTools\Tests\&lt;run-id&gt;</c>，且必须在 finally 中整树清理。
    /// </summary>
    public sealed class RegistryIntegrationFactAttribute : FactAttribute
    {
        public const string EnableEnvironmentVariable = "WORDTOOLS_RUN_REGISTRY_INTEGRATION";

        public RegistryIntegrationFactAttribute()
        {
            if (Environment.GetEnvironmentVariable(EnableEnvironmentVariable) != "1")
            {
                Skip = "显式 HKCU 集成测试：默认跳过；设置 " + EnableEnvironmentVariable
                    + "=1 后运行（仅写 Software\\WordTools\\Tests\\<run-id> 并在 finally 清理）。";
            }
        }
    }
}
