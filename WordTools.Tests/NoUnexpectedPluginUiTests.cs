using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Windows.Forms;
using WordTools.Services;
using WordTools.Tests.TestInfrastructure;
using Xunit;

namespace WordTools.Tests
{
    /// <summary>
    /// INV-TEST-HEADLESS 结构门禁：默认执行的任何 xUnit 用例都不得触达真实插件窗口
    /// （<c>Form.Show()/ShowDialog()</c>、原生 <c>MessageBox.Show</c>）或四个真实 UI 适配器类型
    /// （MessageBoxNotificationService / ProgressFormAdapter / BatchInsertRiskConfirmationDialogAdapter /
    /// FailureDetailsFormAdapter）。
    ///
    /// 检测方式为反射扫描本测试程序集：对每个「默认会跑」的 Fact/Theory，
    /// 线性解码其 IL 并沿本程序集内的调用闭包做 BFS（含 newobj/call/callvirt/ldftn 等 token，
    /// 因此闭包 lambda 与私有静态 helper——如 InsertPhotosFormLayoutTests.CreateForm——同样可见）。
    /// 已挂 PluginUiFact/PluginUiTheory 的用例视为显式 UI 验收组（WORDTOOLS_UI_TESTS=1 才跑，
    /// Task 15 用户授权执行），不在违规扫描范围；带 Skip 的用例默认不执行，同样豁免。
    ///
    /// 本门禁必须是有判别力的：在当前树仍存在 Show() 用例时必须失败（RED 证据），
    /// 全部迁移后才转绿；任何新增「默认执行且弹窗」的用例都会被再次拦截。
    /// </summary>
    public sealed class NoUnexpectedPluginUiTests
    {
        /// <summary>会弹真实窗口的四个生产 UI 适配器全名（测试里以任何方式触碰都视为弹窗路径）。</summary>
        private static readonly string[] RealUiAdapterTypeNames =
        {
            "WordTools.Services.Adapters.MessageBoxNotificationService",
            "WordTools.Services.Adapters.ProgressFormAdapter",
            "WordTools.Services.Adapters.BatchInsertRiskConfirmationDialogAdapter",
            "WordTools.Services.Adapters.FailureDetailsFormAdapter",
        };

        [Fact]
        public void Default_running_tests_never_reach_real_window_show_paths()
        {
            var module = typeof(NoUnexpectedPluginUiTests).Module;
            var offenders = new List<string>();

            foreach (var type in GetLoadableTypes(module.Assembly))
            {
                foreach (var method in type.GetMethods(
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly))
                {
                    var factAttributes = method.GetCustomAttributes(inherit: false)
                        .OfType<FactAttribute>()
                        .ToList();
                    if (factAttributes.Count == 0)
                    {
                        continue;
                    }

                    // 带 Skip（含环境门闩默认值）的用例在默认命令下不会执行，豁免。
                    if (factAttributes.All(a => !string.IsNullOrEmpty(a.Skip)))
                    {
                        continue;
                    }

                    // 显式 UI 验收组（PluginUiFact/PluginUiTheory）是合规出口，豁免。
                    if (factAttributes.Any(a => a.GetType().Name.StartsWith("PluginUi", StringComparison.Ordinal)))
                    {
                        continue;
                    }

                    var violation = FindShowPathFrom(method, module);
                    if (violation != null)
                    {
                        offenders.Add((method.DeclaringType == null ? "?" : method.DeclaringType.FullName)
                            + "." + method.Name + "  =>  " + violation);
                    }
                }
            }

            Assert.True(
                offenders.Count == 0,
                "INV-TEST-HEADLESS 违规：以下默认执行用例可触达真实窗口显示路径，"
                + "必须改为 [PluginUiFact]/[PluginUiTheory]（显式 UI 验收组）或换用不弹窗接缝：\n"
                + string.Join("\n", offenders));
        }

        [Fact]
        public void PluginUi_gate_attributes_are_env_gated_fact_variants()
        {
            Assert.Equal("WORDTOOLS_UI_TESTS", PluginUiFactAttribute.EnableEnvironmentVariable);
            Assert.True(typeof(FactAttribute).IsAssignableFrom(typeof(PluginUiFactAttribute)));
            Assert.True(typeof(TheoryAttribute).IsAssignableFrom(typeof(PluginUiTheoryAttribute)));
        }

        [Fact]
        public void Detector_itself_has_discriminating_power_on_known_show_probe()
        {
            // 测量器自检：探针方法从未被执行，只用于证明 IL 扫描能识别 Form.Show 调用。
            // 该断言失败 = 门禁失效（假绿），必须先修扫描器再谈用例迁移。
            var probe = typeof(NoUnexpectedPluginUiTests)
                .GetMethod(nameof(ShowProbeForGateSelfCheck), BindingFlags.NonPublic | BindingFlags.Static);

            Assert.NotNull(probe);
            Assert.NotNull(FindShowPathFrom(probe, typeof(NoUnexpectedPluginUiTests).Module));
        }

        private static void ShowProbeForGateSelfCheck()
        {
            using (var form = new Form())
            {
                form.Show();
            }
        }

        // ===================== 抛错 UI 替身契约 =====================

        [Fact]
        public void ThrowingNotificationService_any_member_throws_unexpected_plugin_ui()
        {
            var sut = new ThrowingNotificationService();

            var info = Assert.Throws<InvalidOperationException>(() => sut.ShowInformation("m", "提示"));
            Assert.Contains("Unexpected plugin UI", info.Message);
            Assert.Contains("提示", info.Message);

            Assert.Throws<InvalidOperationException>(() => sut.ShowWarning("m", "警告"));
            Assert.Throws<InvalidOperationException>(() => sut.ShowError("m", "错误"));
            Assert.Throws<InvalidOperationException>(() => sut.ShowQuestion(
                "m", "确认", MessageBoxButtons.OKCancel, MessageBoxIcon.Question));
        }

        [Fact]
        public void ThrowingProgressReporter_any_member_throws_unexpected_plugin_ui()
        {
            var sut = new ThrowingProgressReporter();

            Assert.Throws<InvalidOperationException>(() => sut.Show());
            Assert.Throws<InvalidOperationException>(() => sut.Close());
            Assert.Throws<InvalidOperationException>(() => sut.UpdateProgress(1, 2, "a.jpg", TimeSpan.Zero));
            Assert.Throws<InvalidOperationException>(() => sut.ShowCompletion(1, 0, 1.0));
            Assert.Throws<InvalidOperationException>(() => { var _ = sut.IsCancelled; });
            Assert.Throws<InvalidOperationException>(() => { var _ = sut.Handle; });
        }

        [Fact]
        public void ThrowingRiskConfirmation_throws_unless_result_preset_and_never_shows_dialog()
        {
            var summary = BatchInsertRiskSummary.FromPlan(plan: null, startRow: 24, startColumn: 2, isContinuation: false);

            var unpreset = new ThrowingBatchInsertRiskConfirmationService();
            var ex = Assert.Throws<InvalidOperationException>(() => unpreset.Confirm(summary));
            Assert.Contains("Unexpected plugin UI", ex.Message);

            var confirmed = new ThrowingBatchInsertRiskConfirmationService { PresetConfirmResult = true };
            Assert.True(confirmed.Confirm(summary));

            var declined = new ThrowingBatchInsertRiskConfirmationService { PresetConfirmResult = false };
            Assert.False(declined.Confirm(summary));
        }

        [Fact]
        public void ThrowingFailureDetailsPresenter_throws_unless_result_preset()
        {
            var unpreset = new ThrowingFailureDetailsPresenter();
            var ex = Assert.Throws<InvalidOperationException>(() => unpreset.ShowDetails(
                "summary",
                new List<(string fileName, string errorReason)>(),
                new List<int>(),
                new List<string>()));
            Assert.Contains("Unexpected plugin UI", ex.Message);

            var preset = new ThrowingFailureDetailsPresenter { PresetCopyRequested = true };
            Assert.True(preset.ShowDetails(
                "summary",
                new List<(string fileName, string errorReason)>(),
                new List<int>(),
                new List<string>()));
        }

        // ===================== IL 结构扫描实现 =====================

        private static IEnumerable<Type> GetLoadableTypes(Assembly assembly)
        {
            try
            {
                return assembly.GetTypes();
            }
            catch (ReflectionTypeLoadException ex)
            {
                return ex.Types.Where(t => t != null).ToList();
            }
        }

        /// <summary>
        /// 从用例方法出发做调用闭包 BFS。硬违规（真实 UI 适配器、原生 MessageBox.Show）即刻返回；
        /// 「窗体显示」= 闭包内构造过 Form 派生类型 且 闭包内出现窗体语义的 Show/ShowDialog 调用
        /// ——Form 并不声明无参 Show 重写，C# 把 <c>form.Show()</c> 编译到 <c>Control.Show</c>，
        /// 只按声明类型判断会漏检，只见 Show 又无法区分游离控件与真实窗体。
        /// </summary>
        private static string FindShowPathFrom(MethodBase testMethod, Module module)
        {
            var visited = new HashSet<MethodBase> { testMethod };
            var parents = new Dictionary<MethodBase, MethodBase>();
            var queue = new Queue<MethodBase>();
            queue.Enqueue(testMethod);

            bool formConstructed = false;
            List<string> showHits = null;

            while (queue.Count > 0)
            {
                var current = queue.Dequeue();

                foreach (var token in EnumerateTokenOperands(current))
                {
                    var member = SafeResolveMember(module, token);
                    if (member == null)
                    {
                        continue;
                    }

                    string hardViolation = DescribeHardViolation(member);
                    if (hardViolation != null)
                    {
                        return DescribePath(testMethod, current, parents) + " -> " + hardViolation;
                    }

                    if (IsFormConstruction(member))
                    {
                        formConstructed = true;
                    }

                    string show = DescribeWindowShowCall(member);
                    if (show != null)
                    {
                        showHits = showHits ?? new List<string>();
                        if (showHits.Count < 8)
                        {
                            showHits.Add(DescribePath(testMethod, current, parents) + " -> " + show);
                        }
                    }

                    if (member is MethodBase callee
                        && SafeIsInModule(callee, module)
                        && visited.Add(callee))
                    {
                        parents[callee] = current;
                        queue.Enqueue(callee);
                    }
                }
            }

            if (formConstructed && showHits != null && showHits.Count > 0)
            {
                return showHits[0] + "（闭包内构造过真实窗体）";
            }

            return null;
        }

        private static bool SafeIsInModule(MethodBase method, Module module)
        {
            try
            {
                return method.Module == module;
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static string DescribePath(
            MethodBase testMethod,
            MethodBase holder,
            Dictionary<MethodBase, MethodBase> parents)
        {
            var chain = new List<string>();
            for (var node = holder; node != null; node = parents.TryGetValue(node, out var parent) ? parent : null)
            {
                chain.Add((node.DeclaringType == null ? "?" : node.DeclaringType.Name) + "." + node.Name);
                if (node == testMethod)
                {
                    break;
                }
            }

            chain.Reverse();
            return string.Join(" -> ", chain);
        }

        private static MemberInfo SafeResolveMember(Module module, int token)
        {
            try
            {
                return module.ResolveMethod(token);
            }
            catch (Exception)
            {
                // token 可能不是 methoddef/memberref/methodspec；继续按类型/字段尝试。
            }

            try
            {
                return module.ResolveType(token);
            }
            catch (Exception)
            {
            }

            try
            {
                return module.ResolveField(token);
            }
            catch (Exception)
            {
            }

            return null;
        }

        /// <summary>闭包内出现窗体语义的 Show/ShowDialog 调用（须与真实窗体构造合并判定）。</summary>
        private static string DescribeWindowShowCall(MemberInfo member)
        {
            var method = member as MethodBase;
            if (method == null)
            {
                return null;
            }

            var declaringType = method.DeclaringType;
            if (declaringType == null)
            {
                return null;
            }

            if (method.Name == "ShowDialog" && typeof(Form).IsAssignableFrom(declaringType))
            {
                return "窗体 ShowDialog() 模态弹窗";
            }

            if (method.Name == "Show"
                && (declaringType == typeof(Control) || typeof(Form).IsAssignableFrom(declaringType)))
            {
                return "窗体 Show() 显示";
            }

            return null;
        }

        /// <summary>newobj 一个 Form 派生类型（含裸 Form 探针）。</summary>
        private static bool IsFormConstruction(MemberInfo member)
        {
            var method = member as MethodBase;
            if (method == null || method.Name != ".ctor")
            {
                return false;
            }

            var declaringType = method.DeclaringType;
            return declaringType != null
                && declaringType != typeof(Control)
                && typeof(Form).IsAssignableFrom(declaringType);
        }

        /// <summary>无条件违规：触碰真实 UI 适配器，或原生 MessageBox.Show。</summary>
        private static string DescribeHardViolation(MemberInfo member)
        {
            Type declaringType = null;
            string name = member.Name;

            if (member is MethodBase methodBase)
            {
                declaringType = methodBase.DeclaringType;
            }
            else if (member is Type directType)
            {
                declaringType = directType;
                name = "typeof";
            }
            else if (member is FieldInfo field)
            {
                declaringType = field.FieldType;
                name = "field " + field.Name;
            }

            if (declaringType == null)
            {
                return null;
            }

            string fullName = declaringType.FullName ?? string.Empty;

            if (RealUiAdapterTypeNames.Contains(fullName))
            {
                return "触碰真实 UI 适配器 " + declaringType.Name + "." + name;
            }

            if (fullName == "System.Windows.Forms.MessageBox" && name == "Show")
            {
                return "原生 MessageBox.Show 弹窗";
            }

            return null;
        }

        /// <summary>
        /// 线性解码方法体 IL，产出所有 token 型操作数（InlineMethod / InlineType / InlineTok）。
        /// 操作数字节长度表在运行时由 <see cref="OpCodes"/> 反射构建，避免手抄 ECMA 表出错。
        /// </summary>
        private static IEnumerable<int> EnumerateTokenOperands(MethodBase method)
        {
            MethodBody body;
            byte[] il;
            try
            {
                body = method.GetMethodBody();
                il = body == null ? null : body.GetILAsByteArray();
            }
            catch (Exception)
            {
                yield break;
            }

            if (il == null || il.Length == 0)
            {
                yield break;
            }

            var table = OpcodeOperandTable;

            int i = 0;
            while (i < il.Length)
            {
                int first = il[i++];
                int code;
                if (first == 0xFE)
                {
                    if (i >= il.Length)
                    {
                        yield break;
                    }

                    code = 0xFE00 | il[i++];
                }
                else
                {
                    code = first;
                }

                if (!table.TryGetValue(code, out var operand))
                {
                    // 未知操作码说明已错位（理论上不应发生）；保守终止本方法扫描。
                    yield break;
                }

                if (operand.HasToken && i + 4 <= il.Length)
                {
                    yield return BitConverter.ToInt32(il, i);
                }

                i += operand.Size;
            }
        }

        private struct OperandInfo
        {
            public int Size;
            public bool HasToken;
        }

        private static readonly Dictionary<int, OperandInfo> OpcodeOperandTable = BuildOpcodeTable();

        private static Dictionary<int, OperandInfo> BuildOpcodeTable()
        {
            var map = new Dictionary<int, OperandInfo>();

            foreach (var field in typeof(OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static))
            {
                if (field.FieldType != typeof(OpCode))
                {
                    continue;
                }

                var opCode = (OpCode)field.GetValue(null);

                int size;
                bool hasToken;
                switch (opCode.OperandType)
                {
                    case OperandType.InlineNone:
                        size = 0;
                        hasToken = false;
                        break;
                    case OperandType.ShortInlineI:
                    case OperandType.ShortInlineVar:
                    case OperandType.ShortInlineR:
                        size = 1;
                        hasToken = false;
                        break;
                    case OperandType.InlineI8:
                        size = 8;
                        hasToken = false;
                        break;
                    case OperandType.InlineSwitch:
                        size = 4;
                        hasToken = false;
                        break;
                    case OperandType.InlineMethod:
                    case OperandType.InlineType:
                    case OperandType.InlineTok:
                        size = 4;
                        hasToken = true;
                        break;
                    default:
                        size = 4;
                        hasToken = false;
                        break;
                }

                map[opCode.Value] = new OperandInfo { Size = size, HasToken = hasToken };
            }

            return map;
        }
    }
}
