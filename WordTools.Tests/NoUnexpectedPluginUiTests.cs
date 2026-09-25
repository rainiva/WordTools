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
        /// <summary>会弹真实窗口的四个生产 UI 适配器全名（测试里调用其弹窗方法即视为弹窗路径；
        /// 仅 newobj 构造不弹窗，见 <see cref="DescribeHardViolation"/> 的精度规则）。</summary>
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
            var decodeFailures = new List<string>();
            int scannedTestMethods = 0;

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

                    scannedTestMethods++;

                    // 带 Skip（含环境门闩默认值）的用例在默认命令下不会执行，豁免。
                    if (factAttributes.All(a => !string.IsNullOrEmpty(a.Skip)))
                    {
                        continue;
                    }

                    // 显式 UI 验收组（PluginUiFact/PluginUiTheory）是合规出口，豁免。
                    // 必须按精确类型判定：StartsWith("PluginUi") 的字符串嗅探会被同名前缀的
                    // 任意 FactAttribute 派生类意外绕过。
                    if (factAttributes.Any(a => a is PluginUiFactAttribute || a is PluginUiTheoryAttribute))
                    {
                        continue;
                    }

                    var violation = FindShowPathFrom(method, module, decodeFailures);
                    if (violation != null)
                    {
                        offenders.Add((method.DeclaringType == null ? "?" : method.DeclaringType.FullName)
                            + "." + method.Name + "  =>  " + violation);
                    }
                }
            }

            // 解码失败必须响亮报错：静默截断会让门禁在最需要它时（IL 错位）变成永真检查。
            Assert.True(
                decodeFailures.Count == 0,
                "INV-TEST-HEADLESS 门禁的 IL 解码失败（扫描不可信，必须先修解码器再谈用例合规）：\n"
                + string.Join("\n", decodeFailures));

            // 枚举健全性锚点：GetMethods 标志位回归（如丢失 DeclaredOnly/NonPublic）不得让门禁空转。
            Assert.True(
                scannedTestMethods > 300,
                "INV-TEST-HEADLESS 门禁枚举到的 Fact/Theory 测试方法仅 " + scannedTestMethods
                + " 个（预期 > 300）：反射枚举可能回归，门禁已失去覆盖面。");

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
            var decodeFailures = new List<string>();
            var violation = FindShowPathFrom(probe, typeof(NoUnexpectedPluginUiTests).Module, decodeFailures);
            Assert.True(decodeFailures.Count == 0, "探针方法 IL 解码失败：\n" + string.Join("\n", decodeFailures));
            Assert.NotNull(violation);
        }

        [Fact]
        public void Detector_itself_has_discriminating_power_on_branch_guarded_show_probe()
        {
            // 测量器自检（分支防护 + 浮点常量形态）：探针从未被执行。方法 IL 含
            // `if (guard) return;`（br/br.s 跳转）与 double 字面量（ldc.r8，InlineR 8 字节操作数）；
            // 若操作码长度表把 InlineR/短跳转算错，IL 流会错位并静默截断扫描，导致弹窗路径漏检（假绿）。
            // 此探针锁死「解码错位=必须失败」的回归。
            var probe = typeof(NoUnexpectedPluginUiTests)
                .GetMethod(nameof(BranchGuardedShowProbeForGateSelfCheck), BindingFlags.NonPublic | BindingFlags.Static);

            Assert.NotNull(probe);
            var decodeFailures = new List<string>();
            var violation = FindShowPathFrom(probe, typeof(NoUnexpectedPluginUiTests).Module, decodeFailures);
            Assert.True(decodeFailures.Count == 0, "探针方法 IL 解码失败：\n" + string.Join("\n", decodeFailures));
            Assert.NotNull(violation);
        }

        private static void ShowProbeForGateSelfCheck()
        {
            using (var form = new Form())
            {
                form.Show();
            }
        }

        private static void BranchGuardedShowProbeForGateSelfCheck(bool guard)
        {
            if (guard)
            {
                return;
            }

            var form = new Form();
            form.Opacity = 1.75 / 2.5;
            form.Show();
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
        /// 从用例方法出发做调用闭包 BFS。硬违规（真实 UI 适配器**方法调用**、原生 MessageBox.Show）即刻返回；
        /// 「窗体显示」= 闭包内构造过 Form 派生类型 且 闭包内出现窗体语义的 Show/ShowDialog 调用
        /// ——Form 并不声明无参 Show 重写，C# 把 <c>form.Show()</c> 编译到 <c>Control.Show</c>，
        /// 只按声明类型判断会漏检，只见 Show 又无法区分游离控件与真实窗体。
        /// 两个精度规则（防止把「无窗口可弹」的构造路径误判为违规）：
        /// ① 适配器类型的 <c>.ctor</c> token 不算硬违规——构造不弹窗，UI 只在方法调用时出现；
        ///    构造体本身仍会被 BFS 展开，弹窗逻辑若藏在构造体里照样被抓。
        /// ② Form 派生类 <c>InitializeComponent</c> 里经 ldftn/ldvirtftn 挂接的事件处理器不再展开——
        ///    未显示的窗体永远触发不了处理器；而测试方法里同步执行的 lambda（如 Assert.Throws 探针）
        ///    从 call 边可达，检测力不受影响。
        /// </summary>
        private static string FindShowPathFrom(MethodBase testMethod, Module module, List<string> decodeFailures)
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
                bool currentIsFormInitializeComponent = IsFormInitializeComponent(current);

                foreach (var reference in EnumerateTokenReferences(current, decodeFailures))
                {
                    var member = SafeResolveMember(module, reference.Token);
                    if (member == null)
                    {
                        continue;
                    }

                    bool isMemberFunctionPointer = reference.IsFunctionPointer;
                    string hardViolation = DescribeHardViolation(member, isMemberFunctionPointer);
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

                    // 静态构造器不由调用链触发（运行时保证），不进入闭包。
                    if (member is MethodBase callee
                        && callee.Name != ".cctor"
                        && SafeIsInModule(callee, module)
                        && visited.Add(callee))
                    {
                        if (isMemberFunctionPointer && currentIsFormInitializeComponent)
                        {
                            // 规则②：设计器挂接的事件处理器只在用户点击时执行，默认 headless 用例
                            // 不 Show 就永远不可达，不作为可执行闭包展开。
                            continue;
                        }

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

        private static bool IsFormInitializeComponent(MethodBase method)
        {
            var declaringType = method.DeclaringType;
            return declaringType != null
                && typeof(Form).IsAssignableFrom(declaringType)
                && method.Name == "InitializeComponent";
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

        /// <summary>
        /// 无条件违规：调用真实 UI 适配器方法，或原生 MessageBox.Show。
        /// 精度规则：① 适配器类型的 <c>.ctor</c> 不算违规（构造不弹窗，方法调用才弹窗）；
        /// ② 仅作函数指针引用（ldftn/ldvirtftn 挂处理器/委托）不构成"执行了弹窗"。
        /// </summary>
        private static string DescribeHardViolation(MemberInfo member, bool isFunctionPointerReference)
        {
            if (isFunctionPointerReference)
            {
                return null;
            }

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

            if (fullName == "System.Windows.Forms.MessageBox" && name == "Show")
            {
                return "原生 MessageBox.Show 弹窗";
            }

            if (RealUiAdapterTypeNames.Contains(fullName))
            {
                if (member is MethodBase adapterMember && adapterMember.Name == ".ctor")
                {
                    // newobj 适配器本身不显示任何 UI；其构造体会被 BFS 继续展开核对。
                    return null;
                }

                return "触碰真实 UI 适配器 " + declaringType.Name + "." + name;
            }

            return null;
        }

        /// <summary>token 型操作数引用：token 值 + 是否仅作函数指针（ldftn/ldvirtftn）引用。</summary>
        private struct TokenReference
        {
            public int Token;
            public bool IsFunctionPointer;
        }

        /// <summary>
        /// 线性解码方法体 IL，产出所有 token 型操作数（InlineMethod / InlineType / InlineTok）。
        /// 操作码长度表在运行时由 <see cref="OpCodes"/> 反射构建，避免手抄 ECMA 表出错。
        /// 任何解码失败（未知操作码、字节流截断、switch 表越界）都记入 <paramref name="decodeFailures"/>
        /// 并终止本方法扫描——绝不允许静默截断造成漏检假绿；调用方必须把失败清单当硬错误断言。
        /// </summary>
        private static IEnumerable<TokenReference> EnumerateTokenReferences(MethodBase method, List<string> decodeFailures)
        {
            MethodBody body;
            byte[] il;
            try
            {
                body = method.GetMethodBody();
                il = body == null ? null : body.GetILAsByteArray();
            }
            catch (Exception ex)
            {
                decodeFailures.Add(DescribeMethod(method) + ": 无法读取方法体 IL（" + ex.GetType().Name + "）");
                yield break;
            }

            if (il == null || il.Length == 0)
            {
                yield break;
            }

            var table = OpcodeOperandTable;
            string owner = DescribeMethod(method);

            int i = 0;
            while (i < il.Length)
            {
                int offset = i;
                int first = il[i++];
                int code;
                if (first == 0xFE)
                {
                    if (i >= il.Length)
                    {
                        decodeFailures.Add(owner + ": IL 偏移 " + offset + " 处 0xFE 前缀后无第二字节（流截断）");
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
                    // 未知操作码说明已错位：响亮记录并终止本方法扫描。
                    decodeFailures.Add(owner + ": IL 偏移 " + offset + " 处出现未知操作码 0x"
                        + code.ToString("X4") + "（解码错位，扫描已中止）");
                    yield break;
                }

                if (operand.IsSwitch)
                {
                    if (i + 4 > il.Length)
                    {
                        decodeFailures.Add(owner + ": IL 偏移 " + offset + " 处 inline switch 缺少 4 字节跳表长度（流截断）");
                        yield break;
                    }

                    long count = BitConverter.ToInt32(il, i);
                    i += 4;
                    if (count < 0 || i + count * 4 > il.Length)
                    {
                        decodeFailures.Add(owner + ": IL 偏移 " + offset + " 处 inline switch 跳表（" + count
                            + " 项）超出方法体范围（解码错位或流截断）");
                        yield break;
                    }

                    i += (int)(count * 4);
                    continue;
                }

                if (i + operand.Size > il.Length)
                {
                    decodeFailures.Add(owner + ": IL 偏移 " + offset + " 处操作码 0x" + code.ToString("X4")
                        + " 的操作数（" + operand.Size + " 字节）超出方法体范围（流截断）");
                    yield break;
                }

                if (operand.HasToken)
                {
                    yield return new TokenReference
                    {
                        Token = BitConverter.ToInt32(il, i),
                        IsFunctionPointer = code == LdftnOpcode || code == LdvirtftnOpcode,
                    };
                }

                i += operand.Size;
            }
        }

        // ldftn=0xFE06、ldvirtftn=0xFE05（ECMA-335 II.26.5，双字节操作码低 16 位）。
        private static readonly int LdftnOpcode = OpCodes.Ldftn.Value & 0xFFFF;
        private static readonly int LdvirtftnOpcode = OpCodes.Ldvirtftn.Value & 0xFFFF;

        private static string DescribeMethod(MethodBase method)
        {
            return (method.DeclaringType == null ? "?" : method.DeclaringType.Name) + "." + method.Name;
        }

        private struct OperandInfo
        {
            public int Size;
            public bool HasToken;
            public bool IsSwitch;
        }

        private static readonly Dictionary<int, OperandInfo> OpcodeOperandTable = BuildOpcodeTable();

        /// <summary>
        /// 由 <see cref="OpCodes"/> 全量反射构建操作数长度表。按 ECMA-335 逐值显式覆盖
        /// <see cref="OperandType"/>，禁止兜底默认值——历史上的 <c>default: 4</c> 曾把
        /// ShortInlineBrTarget（br.s，1 字节）、ShortInlineR（ldc.r4，4 字节）、InlineR（ldc.r8，8 字节）、
        /// InlineVar（2 字节）全部算错，导致 IL 错位后静默截断扫描。
        /// </summary>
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
                bool isSwitch;
                switch (opCode.OperandType)
                {
                    case OperandType.InlineNone:
                        size = 0; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.ShortInlineI:
                    case OperandType.ShortInlineVar:
                    case OperandType.ShortInlineBrTarget:
                        size = 1; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineVar:
                        size = 2; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineI:
                    case OperandType.InlineBrTarget:
                    case OperandType.InlineField:
                    case OperandType.InlineString:
                    case OperandType.InlineSig:
                        size = 4; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineMethod:
                    case OperandType.InlineType:
                    case OperandType.InlineTok:
                        size = 4; hasToken = true; isSwitch = false;
                        break;
                    case OperandType.ShortInlineR: // ldc.r4：4 字节 float 字面量
                        size = 4; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineI8:
                        size = 8; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineR: // ldc.r8：8 字节 double 字面量
                        size = 8; hasToken = false; isSwitch = false;
                        break;
                    case OperandType.InlineSwitch: // 4 字节跳表长度 + count*4 跳转目标（变长，解码器特判）
                        size = 0; hasToken = false; isSwitch = true;
                        break;
                    default:
                        throw new NotSupportedException(
                            "未覆盖的 OperandType：" + opCode.OperandType + "（操作码 "
                            + opCode.Name + "）。禁止兜底猜测长度，必须显式处理。");
                }

                map[NormalizeOpcodeValue(opCode.Value)] = new OperandInfo { Size = size, HasToken = hasToken, IsSwitch = isSwitch };
            }

            return map;
        }

        /// <summary>
        /// ECMA 定义的双字节操作码为 <c>0xFE00 | second</c>，但 CLR 反射给出的 <see cref="OpCode.Value"/>
        /// 是 16 位有符号值（如 ceq=0xFE01 报为 int 0xFFFFFE01）。统一压回低 16 位无符号，
        /// 否则解码器（0xFE00|字节）与长度表键永不匹配，所有双字节操作码都会被判为未知而截断扫描。
        /// </summary>
        private static int NormalizeOpcodeValue(int value)
        {
            return value & 0xFFFF;
        }
    }
}
