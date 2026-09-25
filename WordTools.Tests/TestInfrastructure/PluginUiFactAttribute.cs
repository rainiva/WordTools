using System;
using Xunit;

namespace WordTools.Tests.TestInfrastructure
{
    /// <summary>
    /// 显式插件 UI 验收门闩（INV-TEST-HEADLESS）：默认跳过，绝不进入默认套件
    /// （默认 <c>dotnet test</c> 不允许弹出任何真实插件窗口）。
    /// 设 <c>WORDTOOLS_UI_TESTS=1</c> 才执行；此类用例会真实 <c>Show()</c> 顶层窗体，
    /// 依赖前台激活与消息泵，必须保持 <c>[Collection(WinFormsUiCollection)]</c> 串行。
    /// 门控模式镜像 <see cref="RegistryIntegrationFactAttribute"/>。
    /// </summary>
    public sealed class PluginUiFactAttribute : FactAttribute
    {
        public const string EnableEnvironmentVariable = "WORDTOOLS_UI_TESTS";

        public PluginUiFactAttribute()
        {
            if (Environment.GetEnvironmentVariable(EnableEnvironmentVariable) != "1")
            {
                Skip = "显式插件 UI 验收用例：默认跳过；设置 " + EnableEnvironmentVariable
                    + "=1 后运行（会真实显示顶层窗体，见 NoUnexpectedPluginUiTests 门禁）。";
            }
        }
    }

    /// <summary>
    /// <see cref="PluginUiFactAttribute"/> 的 Theory 对应物：同一环境门闩，用于带参数的
    /// 显示窗体用例（xUnit 要求带参数的用例挂 <see cref="TheoryAttribute"/> 派生类）。
    /// </summary>
    public sealed class PluginUiTheoryAttribute : TheoryAttribute
    {
        public PluginUiTheoryAttribute()
        {
            if (Environment.GetEnvironmentVariable(PluginUiFactAttribute.EnableEnvironmentVariable) != "1")
            {
                Skip = "显式插件 UI 验收用例：默认跳过；设置 "
                    + PluginUiFactAttribute.EnableEnvironmentVariable + "=1 后运行。";
            }
        }
    }
}
