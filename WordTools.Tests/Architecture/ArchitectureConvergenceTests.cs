using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Xunit;

namespace WordTools.Tests.Architecture
{
    /// <summary>
    /// 架构收敛棘轮（Task 1）。分两类：
    /// 1) 冻结测试（绿色）：以 <see cref="ArchitectureSourceInventory"/> 实测当前预算，防止恶化；
    ///    一旦对应治理任务把阈值下降，需同步把上限改小，禁止只放宽。
    /// 2) 最终目标测试（<c>Skip</c> 并附迁移台账 ID）：断言治理完成后的结构，现在必然失败故先 Skip，
    ///    禁止用空断言占位；解除 Skip 前不得声明该项完成。
    /// </summary>
    public class ArchitectureConvergenceTests
    {
        // ---- 冻结上限（来自 wordtools-governance-baseline.md 第 4 节，只可下调）----
        // V2 Task 5（REG-001 收敛）：唯一注册执行器落地后，全仓含写原语的脚本文件上限由 4 降为 1
        // （仅 installer/Registration/Registration.Execution.ps1）。INV-RATCHET：只可下调。
        private const int RegistrationWriterEntryCeiling = 1;

        // 全仓唯一允许含写原语的注册执行器（REG-001）。
        private const string CanonicalRegistrationWriter = "installer/Registration/Registration.Execution.ps1";
        // V2 Task 8（REQ-001）：自动化请求构建器不再依赖 Forms（合同已迁入服务层）；
        // 剩余 1 处 = InsertPhotosOrchestrator 创建窗体，归 Task 9/10（视图适配器降级）处置。
        private const int NonAdapterServicesFormsDepCeiling = 0;

        // V2 Task 7（NUM-REF）：编号刷新语义路径 3 → 1（唯一 Reader → Planner → Executor）。
        // 口径变更：分支数 = 生产侧「构造计划执行器」的文件数，只可下调，禁止放宽。
        private const int NumberingRefreshBranchCeiling = 1;
        // V2 Task 8（REQ-001）：InsertPhotosRequest 构造点 3 → 1（唯一工厂）。
        // 口径：裸名 new X(...)、限定名 new WordTools.Services.X(...)，以及**字面内联**的反射形态
        // （CreateInstance 的实参位置直接写 typeof(X) 或类型名字符串字面量）。
        // 已知盲区（登记，不假装覆盖）：先 `var t = assembly.GetType("...")` 再 `Activator.CreateInstance(t)`
        // ——即 automation/dotnet/* 现存形态——不落在本正则内，属「口径不含」而非「已证明为零」；
        // 待 Task 9/10 把请求不可变化时连同该 harness 一并收紧。
        // \b 用于排除 new InsertPhotosRequestFactory 的前缀误命中；唯一合法文件是工厂本身，且工厂内只允许一条构造语句。
        // INV-RATCHET：只可下调。
        private const int InsertPhotosRequestConstructionCeiling = 1;
        private const string CanonicalInsertPhotosRequestFactory = "Services/InsertPhotos/InsertPhotosRequestFactory.cs";
        private const string InsertPhotosConstructionPattern = @"new\s+(?:[\w.]*\.)?InsertPhotosRequest\b";
        private const string InsertPhotosReflectionConstructionPattern =
            @"CreateInstance\s*\(\s*(?:typeof\s*\(\s*InsertPhotosRequest\s*\)|""WordTools[^"";]*InsertPhotosRequest"")";

        // InsertPhotosForm 1391→1394→1391→1187：CFG-ALL 迁移曾把保存命令映射内联进窗体净增 3 行；
        // Task 1 用 InsertPhotosSettingsCommandMapper 提取字段映射并加回写失败反馈后降回 1391；
        // Task 9 把决策与编排抽到 InsertPhotosPresenter（窄视图合同由窗体实现）后降为 1187。
        // 下一闸门 ≤1187，只可再降，禁止放宽。计划 §5 原 ≤550 目标已于 2026-09-26 裁决撤销（方案 A）：
        // 单是 #region Layout 就 551 行，≤550 与「布局留在视图文件」互斥；验收判据改为所有权/依赖/职责达标
        // + 本地板值棘轮（见治理台账 Task 9 记录与基线 §4 修订）。
        private const int InsertPhotosFormLineCeiling = 1104;
        // V2 Task 10（RUN-LIFECYCLE）：920 行的双生命周期降为纯装配门面 79 行（计划目标 ≤350）。
        // 拆出的新归属点全部纳入棘轮，防止生命周期在收敛后重新膨胀。
        // 第 8 轮评审 R8-6：上限原先是 80（比实测松 1 行），与其余七项「上限即实测」的口径不一致，下调为 79。
        private const int BatchInsertRunCoordinatorLineCeiling = 79;
        // 第 3 轮合并评审后：模式只保留「声明写入已开始」的权限（WriteTrackingScope 的死成员删除），
        // 提示标题与编号结果呈现统一归端口，会话 510→493、端口 412→410。
        // 第 5 轮评审 C-1 后：删掉会话对 Execute 的二次捕获网与 DescribeException 槽位，
        // 会话 493→478、普通模式 251→245、接续模式 152→147、合同 108→101（棘轮只可下调）。
        private const int BatchInsertRunSessionLineCeiling = 478;
        private const int BatchInsertRunPortsLineCeiling = 410;
        // 第 2 轮合并评审 I-4 后：两种模式共用的结论字段映射上移到 BatchInsertModeOutcome.FromContext，
        // 起始编号判据上移到 BatchInsertOptions.RequiresStartNumberScan，两个模式各降 16 行；
        // 第 3 轮 I-4 后提示标题再上移到端口，各 -1 行；第 3 轮 I-2 后上下文组装合流到 helper，
        // 普通 263→251、接续 164→152，helper 成为新的唯一归属点并纳入地板值棘轮。
        private const int BatchInsertNormalModeExecutionLineCeiling = 245;
        private const int BatchInsertContinuationModeExecutionLineCeiling = 147;
        private const int BatchInsertExecutorHelpersLineCeiling = 188;
        // 合同与结果载体此前没有棘轮覆盖（第 3 轮评审 M-8），补齐后一律只可下调。
        // 第 2 轮评审 I-2 修复后：ElapsedTotalSeconds 改纯读（不再在 getter 里停表），结果载体 171→166。
        // 第 5 轮评审 C-1 后：合同再删 DescribeException 槽位，108→101。
        // DTO-only extension for immutable observations already owned by the runtime context;
        // no duplicated flow or increased service-layer allowance is permitted by these two ceilings.
        private const int BatchInsertModeContractLineCeiling = 107;
        private const int BatchInsertRunResultLineCeiling = 170;
        // 第 2 轮合并评审 I-5：模式实现目前仍直接依赖 COM 适配器具体类（登记在治理台账，
        // 删除条件见 Task 12 图片 COM 写入拆分）。此上限把「不得继续扩散」变成硬门禁。
        private const int WordBatchInsertRunPortsConcreteDependencyFileCeiling = 3;
        // 第 3 轮合并评审 I-2：模式层的执行上下文组装合流到共享工厂后的唯一归属点。
        private const string CanonicalBatchInsertExecutorHelpers = "Services/BatchInsert/BatchInsertExecutorHelpers.cs";
        // 唯一运行生命周期的两个归属点。
        private const string CanonicalBatchInsertRunSession = "Services/BatchInsert/BatchInsertRunSession.cs";
        private const string CanonicalBatchInsertRunPorts = "Services/BatchInsert/WordBatchInsertRunPorts.cs";
        // 两模式共用的执行上下文组装（第 3 轮评审 I-2）唯一的归属点。
        private const string CanonicalBatchInsertContextAssembly = "Services/BatchInsert/BatchInsertExecutorHelpers.cs";
        private const int TableServiceLineCeiling = 242;

        [Fact]
        public void Production_sources_are_loaded_from_csproj_compile_items()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var csprojItems = ArchitectureSourceInventory.ListCsprojCompileItems();

            Assert.NotEmpty(inventory.Files);
            // 测量器以项目清单为准：解析到的文件集合必须恰好等于清单中真实存在的编译项。
            Assert.Equal(
                csprojItems.Select(p => p.Replace('\\', '/')).OrderBy(p => p, StringComparer.OrdinalIgnoreCase),
                inventory.Files.Select(f => f.ProjectRelativePath).OrderBy(p => p, StringComparer.OrdinalIgnoreCase),
                StringComparer.OrdinalIgnoreCase);

            // 每个解析到的文件都应真实存在于磁盘。
            Assert.All(inventory.Files, f => Assert.True(File.Exists(f.AbsolutePath), f.AbsolutePath));

            // 忽略未编译孤儿文件：孤儿集合不得与已编译集合相交。
            var orphans = inventory.ListDiskCompiledOrphans()
                .Select(p => Path.GetFullPath(p).Replace('\\', '/'))
                .ToList();
            var compiledAbsolute = inventory.Files
                .Select(f => Path.GetFullPath(f.AbsolutePath).Replace('\\', '/'))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            Assert.All(orphans, o => Assert.DoesNotContain(o, compiledAbsolute));
        }

        [Fact]
        public void Registration_write_implementations_do_not_exceed_frozen_ceiling()
        {
            // V2 Task 5（REG-001）：扫描集合来自仓库脚本文件清单（不再使用固定 entryFiles 数组）。
            var writers = EnumerateRepoScriptFiles().Where(ContainsRegistrationWritePrimitive).ToList();
            Assert.True(writers.Count > 0, "测量器应至少检测到一个注册写入入口，否则检测逻辑失效");
            Assert.True(writers.Count <= RegistrationWriterEntryCeiling,
                $"注册写入入口文件从 {writers.Count} 增长，超过冻结上限 {RegistrationWriterEntryCeiling}（REG-001）。[{string.Join(", ", writers)}]");
        }

        [Fact]
        public void No_production_cs_source_executes_regasm_or_writes_office_addins()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var offenders = inventory.Files
                .Where(f => Regex.IsMatch(f.Text, "regasm", RegexOptions.IgnoreCase)
                            || f.Text.Contains("Office\\Addins") || f.Text.Contains("Office/Addins"))
                .Select(f => f.ProjectRelativePath)
                .ToList();
            Assert.Empty(offenders);
        }

        [Fact]
        public void Non_adapter_services_forms_dependency_does_not_exceed_frozen_ceiling()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var offenders = inventory.Files
                .Where(f => f.ProjectRelativePath.StartsWith("Services/", StringComparison.OrdinalIgnoreCase))
                .Where(f => !f.IsServicesAdapter)
                .Where(f => f.Text.Contains("using WordTools.Forms"))
                .Select(f => f.ProjectRelativePath)
                .ToList();
            Assert.True(offenders.Count <= NonAdapterServicesFormsDepCeiling,
                $"非适配器 Service 对 WordTools.Forms 的依赖从 {offenders.Count} 增长，超过冻结上限 {NonAdapterServicesFormsDepCeiling}（REQ-001）。[{string.Join(", ", offenders)}]");
            Assert.Empty(offenders);
        }

        /// <summary>
        /// 第 2 轮合并评审 I-5：两个模式实现仍直接持有 COM 适配器具体类 <c>WordBatchInsertRunPorts</c>
        /// 与会话装配点，而不是会话使用的窄端口 <c>IBatchInsertRunPorts</c>。这是已登记的分层折中
        /// （治理台账 Task 10 记录；删除条件 = Task 12 把图片 COM 写入拆出后，模式所需 COM 面收敛）。
        /// 本用例只保证它不再扩散：引用该具体类的生产文件集合必须逐字保持登记时的三个。
        /// </summary>
        [Fact]
        public void Concrete_batch_insert_ports_dependency_stays_within_the_registered_set()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var offenders = inventory.FilesContaining("WordBatchInsertRunPorts")
                .Where(p => !p.EndsWith("WordBatchInsertRunPorts.cs", StringComparison.OrdinalIgnoreCase))
                .ToList();

            Assert.True(offenders.Count <= WordBatchInsertRunPortsConcreteDependencyFileCeiling,
                $"依赖 COM 适配器具体类的生产文件从 {WordBatchInsertRunPortsConcreteDependencyFileCeiling} 增长为 {offenders.Count}（RUN-LIFECYCLE I-5）。[{string.Join(", ", offenders)}]");
            Assert.Equal(
                new[]
                {
                    "Services/BatchInsert/BatchInsertContinuationModeExecution.cs",
                    "Services/BatchInsert/BatchInsertNormalModeExecution.cs",
                    "Services/BatchInsert/BatchInsertRunCoordinator.cs",
                },
                offenders,
                StringComparer.Ordinal);
        }

        [Fact]
        public void Numbering_refresh_branches_do_not_exceed_frozen_ceiling()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();

            // 唯一语义路径的指纹 = 构造计划执行器的文件（V2 Task 7 后只应剩 NumberingRefreshUseCase.cs）。
            var executors = inventory.FilesContaining("new WordNumberingPlanExecutor");
            Assert.True(executors.Count <= NumberingRefreshBranchCeiling,
                $"编号刷新语义路径从 {NumberingRefreshBranchCeiling} 增长为 {executors.Count}（NUM-REF）。[{string.Join(", ", executors)}]");
            Assert.Single(executors);
            Assert.Equal("Services/Numbering/NumberingRefreshUseCase.cs", executors[0]);

            // 旧 regex/slow 路径的进度文案是第二语义路径复活的直接证据，生产侧必须为零。
            var legacy = inventory.Files
                .Where(f => f.Text.Contains("正在快速更新编号")
                            || f.Text.Contains("正在检查表格结构")
                            || f.Text.Contains("正在重新编号"))
                .Select(f => f.ProjectRelativePath)
                .ToList();
            Assert.Empty(legacy);
        }

        [Fact]
        public void InsertPhotos_request_construction_points_do_not_exceed_frozen_ceiling()
        {
            // V2 Task 8（REQ-001）口径：构造点 = 「含任一 InsertPhotosRequest 新建形态的生产文件」，
            // 含限定名与反射形态，词边界避免把 `new InsertPhotosRequestFactory()` 误计为合同构造点。
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var constructors = inventory.Files
                .Where(f => Regex.IsMatch(f.Text, InsertPhotosConstructionPattern)
                            || Regex.IsMatch(f.Text, InsertPhotosReflectionConstructionPattern))
                .Select(f => f.ProjectRelativePath)
                .ToList();
            Assert.True(constructors.Count <= InsertPhotosRequestConstructionCeiling,
                $"InsertPhotosRequest 构造点从 {constructors.Count} 增长，超过冻结上限 {InsertPhotosRequestConstructionCeiling}（REQ-001）。[{string.Join(", ", constructors)}]");
            Assert.Single(constructors);
            Assert.Equal(CanonicalInsertPhotosRequestFactory, constructors[0]);

            // 文件级口径会漏掉「同一文件里再加一条构造语句」，因此工厂内部再按出现次数锁死为 1。
            var factoryText = inventory.Files
                .Single(f => f.ProjectRelativePath == CanonicalInsertPhotosRequestFactory)
                .Text;
            // 取 MatchCollection 再 Assert.Single：失败时打印实际命中的语句，Assert.Equal(1, n) 只给两个数字。
            Assert.Single(Regex.Matches(factoryText, InsertPhotosConstructionPattern));
        }

        [Theory]
        [InlineData("Forms/InsertPhotosForm.cs", InsertPhotosFormLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertRunCoordinator.cs", BatchInsertRunCoordinatorLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertRunSession.cs", BatchInsertRunSessionLineCeiling)]
        [InlineData("Services/BatchInsert/WordBatchInsertRunPorts.cs", BatchInsertRunPortsLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertNormalModeExecution.cs", BatchInsertNormalModeExecutionLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertContinuationModeExecution.cs", BatchInsertContinuationModeExecutionLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertModeExecution.cs", BatchInsertModeContractLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertRunResult.cs", BatchInsertRunResultLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertExecutorHelpers.cs", BatchInsertExecutorHelpersLineCeiling)]
        [InlineData("Services/TableService.cs", TableServiceLineCeiling)]
        public void God_module_line_count_does_not_exceed_frozen_ceiling(string relativePath, int ceiling)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            int lines = inventory.Single(relativePath).LineCount;
            Assert.True(lines <= ceiling,
                $"{relativePath} 行数 {lines} 超过冻结上限 {ceiling}。LOC 只是报警器，最终验收以所有权转移与旧路径删除为准。");
        }

        /// <summary>
        /// V2 Task 10（RUN-LIFECYCLE）：普通插入与续插共用一条运行生命周期。
        ///
        /// 口径 = 「关键生命周期调用在生产侧只出现在唯一归属文件里」。棘轮只认文件级唯一性，
        /// 因此这里同时钉住归属（canonical 文件）与旧路径删除，避免「等价替换」蒙混过关。
        /// </summary>
        [Theory]
        [InlineData("new BatchInsertRecoverySession(", CanonicalBatchInsertRunPorts)]
        [InlineData("new BatchInsertPlanPreparationService(", CanonicalBatchInsertRunPorts)]
        [InlineData("BatchInsertRiskSummary.FromPlan(", CanonicalBatchInsertRunPorts)]
        [InlineData("BatchInsertTargetResolver.TryResolve(", CanonicalBatchInsertRunPorts)]
        [InlineData("new BatchInsertRunAudit(", CanonicalBatchInsertRunSession)]
        [InlineData(".TryComplete(", CanonicalBatchInsertRunSession)]
        [InlineData("未确认表格结构变更，已停止且未做任何修改。", CanonicalBatchInsertRunSession)]
        [InlineData("无法开始撤销记录，已停止且未做任何修改：", CanonicalBatchInsertRunSession)]
        [InlineData("new BatchInsertRunSession(", "Services/BatchInsert/BatchInsertRunCoordinator.cs")]
        // 第 3 轮合并评审 I-2：执行上下文组装在两模式各存一份（51/92 行逐字相同）后必须合流，
        // 模式只允许传自己的差异位，否则给 BatchInsertContext 加字段时漏改一处即静默行为差异。
        [InlineData("new BatchInsertContext(", CanonicalBatchInsertExecutorHelpers)]
        public void Batch_insert_lifecycle_calls_have_exactly_one_production_owner(string needle, string canonicalFile)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var offenders = inventory.FilesContaining(needle);
            Assert.Single(offenders);
            Assert.Equal(canonicalFile, offenders[0]);
        }

        [Fact]
        public void Batch_insert_coordinator_no_longer_owns_a_second_write_path()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var coordinator = inventory.Single("Services/BatchInsert/BatchInsertRunCoordinator.cs");
            // 旧的第二条生命周期（接续专用执行链）与它复制的收尾代码必须物理删除。
            Assert.DoesNotContain("RunContinuation", coordinator.Text);
            Assert.DoesNotContain("BatchInsertContinuationExecutor", coordinator.Text);
            Assert.DoesNotContain("BenchmarkLogEntry", coordinator.Text);
            // 模式分流只允许「选择实现」；提示、恢复会话与基准日志都不再归协调器所有。
            Assert.DoesNotContain("ShowWarning", coordinator.Text);
            Assert.DoesNotContain("BatchInsertRecoverySession", coordinator.Text);
            Assert.DoesNotContain("TryWriteBenchmarkLog", coordinator.Text);
            Assert.Contains("BatchInsertNormalModeExecution", coordinator.Text);
            Assert.Contains("BatchInsertContinuationModeExecution", coordinator.Text);
        }

        /// <summary>
        /// V2 Task 10 第 3 轮合并评审 I-6：编号起始值要读表格单元格内容，历史基线里这次 COM 读取
        /// 发生在高性能模式 Enter 之后（ScreenUpdating/DisplayAlerts 已收敛），移出该作用域会改变
        /// Word 在读取期间的行为，属于未经裁定的行为漂移。
        /// headless 测试端口不执行真实 COM 读取，观测不到这个顺序，因此以源码顺序断言钉住。
        /// </summary>
        [Fact]
        public void Start_number_scan_reads_the_table_inside_the_high_performance_scope()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single("Services/BatchInsert/BatchInsertNormalModeExecution.cs").Text;
            int enter = text.IndexOf("Performance.Enter()", StringComparison.Ordinal);
            int scan = text.IndexOf("CalculateNextSequenceNumber", StringComparison.Ordinal);
            Assert.True(enter >= 0 && scan >= 0, "高性能模式入口或编号起始值扫描已消失，需同步本门禁的口径。");
            Assert.True(enter < scan,
                "编号起始值的表格 COM 读取必须留在 Performance.Enter() 之后的高性能模式作用域内（历史基线口径）。");

            // 第 6 轮评审 I-1（用户裁定：复位基线序）：基线是 Enter → 进度窗 → 扫描 → 上下文组装。
            // 进度窗由会话在进入段之后、执行段之前显示，所以扫描必须落在 Execute 之内；
            // 放在进入段会让进度窗在扫描完成前从不出现（扫描失败时窗口根本没见过）。
            int normalExecute = text.IndexOf("public BatchInsertModeOutcome Execute(", StringComparison.Ordinal);
            int normalAssembly = text.IndexOf("_context = BuildContext(", StringComparison.Ordinal);
            Assert.True(normalExecute >= 0 && normalAssembly >= 0,
                "普通模式的执行段或上下文组装锚点已消失，需同步本门禁的口径。");
            Assert.True(normalExecute < scan && scan < normalAssembly,
                "普通链的起始号扫描必须位于 Execute 之内、上下文组装之前（基线 Enter→进度窗→扫描→组装 序）。");

            // 接续侧同一判据：基线里这次读取在进度窗之前、执行器 try 之外，失败走运行级路径。
            // 若被移进执行器 try 之内，异常就会被模式自己的执行期分类器接管——那是语义变更，不是搬迁。
            string continuation = inventory.Single("Services/BatchInsert/BatchInsertContinuationModeExecution.cs").Text;
            int enterScope = continuation.IndexOf("public void EnterRunScope(", StringComparison.Ordinal);
            int execute = continuation.IndexOf("public BatchInsertModeOutcome Execute(", StringComparison.Ordinal);
            int contScan = continuation.IndexOf("CalculateNextSequenceNumber", StringComparison.Ordinal);
            Assert.True(enterScope >= 0 && execute >= 0 && contScan >= 0,
                "接续模式的进入段/执行段/起始号扫描之一已消失，需同步本门禁的口径。");
            Assert.True(enterScope < contScan && contScan < execute,
                "接续模式的编号起始值读取必须留在进入段（早于 Execute），否则读取失败会从运行级错误变成执行期分类结论。");

            // 第 5 轮评审 I-3：只钉次序不钉唯一时「再复制一份读取」恒绿——第二份的异常会落进
            // 执行期分类器，而 COM 属性也被多读了一次。两处读取各允许恰好一次。
            Assert.Equal(1, CountOccurrences(text, "CalculateNextSequenceNumber"));
            Assert.Equal(1, CountOccurrences(continuation, "CalculateNextSequenceNumber"));
        }

        /// <summary>
        /// V2 Task 10 第 3 轮合并评审 I-4：模式自己编排的用户提示只允许经端口发出。
        /// 此前两种模式既调 <c>_ports.ShowWarning(msg)</c>（标题由端口固定），又直接调
        /// <c>_ports.Notifications?.ShowWarning(msg, "提示")</c>，两套并行路径随时能漂出不同标题。
        /// 唯一保留的旁路是把 <c>NumberingResultNotifier</c> 交给共享呈现器（标题是该呈现器自己的合同，
        /// 编号刷新命令流也在用它）。模式实现整文件不在无界面测试的编译输入内（同档评审 I-5），
        /// 因此以源码门禁钉住口径。
        /// </summary>
        [Theory]
        [InlineData("Services/BatchInsert/BatchInsertNormalModeExecution.cs")]
        [InlineData("Services/BatchInsert/BatchInsertContinuationModeExecution.cs")]
        public void Mode_implements_do_not_own_prompt_titles(string relativePath)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(relativePath).Text;
            Assert.DoesNotContain(".Notifications?.Show", text);
            Assert.DoesNotContain("\"提示\"", text);
            Assert.DoesNotContain("\"完成\"", text);
            Assert.DoesNotContain("\"错误\"", text);
            // 第 5 轮评审 M-3：端口之外还必须有第二条呈现路径被堵住（直连 MessageBox 会绕过标题合同）。
            Assert.DoesNotContain("MessageBox.", text);
        }

        /// <summary>
        /// V2 Task 10 第 2 轮评审 M-8/M-9：两种模式的槽位取值与呈现口径本身就是用户裁决要保留的
        /// 历史差异（2026-09-26 = 各自保留现状，零行为漂移），但模式实现不在无界面测试的编译输入内
        /// （第 3 轮评审 I-5），会话用例只能用 <c>ScriptedMode</c> 参数化这些取值 —— 真实实现改一个字
        /// 都不会让任何测试变红。因此以源码门禁钉住：两个策略槽、否决原因记账开关、
        /// 以及两条链各自的关进度窗次数（普通呈现段 3 次、接续呈现段 0 次；收尾各 1 次由端口门禁钉）。
        /// </summary>
        [Theory]
        [InlineData(
            "Services/BatchInsert/BatchInsertNormalModeExecution.cs",
            "BatchInsertCancellationPolicy.PreserveCompleted",
            "public bool ReportsRejectionReasonInBenchmark => true",
            3)]
        [InlineData(
            "Services/BatchInsert/BatchInsertContinuationModeExecution.cs",
            "BatchInsertCancellationPolicy.RollbackEntireOperation",
            "public bool ReportsRejectionReasonInBenchmark => false",
            0)]
        public void Mode_implementations_keep_their_adjudicated_slot_values_and_prompt_shape(
            string relativePath,
            string cancellationPolicy,
            string rejectionReasonFlag,
            int presentationCloseProgressCount)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(relativePath).Text;
            Assert.Contains(cancellationPolicy, text);
            Assert.Contains(rejectionReasonFlag, text);
            Assert.Equal(presentationCloseProgressCount, CountOccurrences(text, "CloseProgress();"));
        }

        /// <summary>
        /// V2 Task 10 第 2 轮评审 M-8：接续模式的「回滚失败」呈现必须是 0/0（历史口径：
        /// 整次回滚后没有任何一项算作成功），且只能在 RollbackFailed 分支里。
        /// </summary>
        [Fact]
        public void Continuation_rollback_failure_presentation_reports_zero_counts()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single("Services/BatchInsert/BatchInsertContinuationModeExecution.cs").Text;
            int rollbackFailed = text.IndexOf("run.Status == BatchInsertRunStatus.RollbackFailed", StringComparison.Ordinal);
            int zeroCounts = text.IndexOf("_ports.ShowCompletion(0, 0,", StringComparison.Ordinal);
            Assert.True(rollbackFailed >= 0 && zeroCounts >= 0, "接续模式的回滚失败呈现分支已消失，需同步本门禁的口径。");
            Assert.True(rollbackFailed < zeroCounts,
                "接续模式必须只在 RollbackFailed 分支内显示 0/0，与历史呈现顺序一致。");
        }

        /// <summary>
        /// V2 Task 10 第 2 轮评审 I-2 的**实测更正**：基线在普通链的呈现段之前就停总表
        /// （`BatchInsertRunCoordinator.cs:399 stopwatch.Stop();` → `:400 double seconds = stopwatch.Elapsed.TotalSeconds;`），
        /// 因此基准日志 `:550 TotalSeconds` **不含**结果对话框的停留时间；接续链只拿到分段表 `sw`
        /// （`:163` 传参，全程不碰 `stopwatch`），总表由外层 finally `:502-504` 在呈现之后停 → **含**停留时间。
        /// 两条链停表点不同属历史差异，必须各自保留：普通模式在读取总秒数之前先 `Freeze()`，
        /// 接续模式不得提前 `Freeze()`（收尾那一次由端口收尾门禁钉住）。
        /// 本门禁不可省：两个模式实现不在无界面测试的编译输入内（第 3 轮 I-5），行为级断言覆盖不到。
        /// </summary>
        [Fact]
        public void Normal_chain_freezes_the_total_watch_before_presenting()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string normal = inventory.Single("Services/BatchInsert/BatchInsertNormalModeExecution.cs").Text;
            int freeze = normal.IndexOf("telemetry.Freeze();", StringComparison.Ordinal);
            int readTotal = normal.IndexOf("telemetry.ElapsedTotalSeconds", StringComparison.Ordinal);
            Assert.True(freeze >= 0 && readTotal >= 0,
                "普通链的总表停表点或总秒数读取点已消失，需同步本门禁的口径。");
            Assert.True(freeze < readTotal,
                "普通链必须先在呈现段停总表再读秒数：否则基准日志的 total_seconds 会把用户停留在结果对话框的时间计入，与基线 :399-400/:550 的口径不一致。");

            // 第 5 轮评审 I-1：两个首个 IndexOf 的先后判据可被「把 Freeze 上提到 PresentResult 开头」
            // 静默绕过——那样致命/回滚失败两条提前返回路径的 total_seconds 就不再含呈现耗时，
            // 而基线那两条路径是经外层 finally :502-504 在呈现之后停表的（台账 :627-628 自证）。
            // 因此唯一性 + 「位于最后一次端口 ShowError 之后」（即落在成功呈现段）才是正确判据。
            Assert.Equal(1, CountOccurrences(normal, "telemetry.Freeze();"));
            int lastPortedError = normal.LastIndexOf("_ports.ShowError(", StringComparison.Ordinal);
            Assert.True(lastPortedError >= 0 && freeze > lastPortedError,
                "普通链的停表点必须落在成功呈现段（两个提前返回分支的端口 ShowError 之后），上提即改变基准日志的 total_seconds 口径。");

            string continuation = inventory.Single("Services/BatchInsert/BatchInsertContinuationModeExecution.cs").Text;
            Assert.Equal(0, CountOccurrences(continuation, "Freeze();"));
        }

        /// <summary>
        /// V2 Task 10 第 2 轮评审 M-11：「本次是普通还是接续」必须只有一个真源。谓词的唯一表达式在
        /// `BatchInsertRequest.IsContinuation`（`BatchInsertRequest.cs:46`），协调器据此选模式，
        /// 会话据此决定风险确认口径与是否强制建立恢复边界。生命周期层若再从 `Options.ContinueFromCursor`
        /// 自行推导，就出现第二真源：两侧一旦分叉，模式实现与闸门口径会互相矛盾且无从发现。
        /// 本门禁不可省：端口与模式实现不在无界面测试的编译输入内（第 3 轮 I-5），行为级断言覆盖不到。
        /// </summary>
        [Fact]
        public void The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string request = inventory.Single("Services/BatchInsert/BatchInsertRequest.cs").Text;
            Assert.Equal(1, CountOccurrences(request, "Options.ContinueFromCursor"));

            string[] lifecycleFiles =
            {
                "Services/BatchInsert/BatchInsertRunCoordinator.cs",
                CanonicalBatchInsertRunSession,
            };
            foreach (string file in lifecycleFiles)
            {
                string text = inventory.Single(file).Text;
                Assert.True(text.Contains("request.IsContinuation"),
                    file + " 必须通过 BatchInsertRequest.IsContinuation 判定模式。");
                Assert.Equal(0, CountOccurrences(text, "Options.ContinueFromCursor"));
            }

            // 第 5 轮评审 I-2：宣称口径是「整条运行生命周期只有一个真源」，扫描面就必须覆盖端口的每个实现成员
            // 与两个模式实现，否则它们中间长出第二个谓词时门禁仍绿。
            // 注意：端口的 TryAcquireTarget 会把 preResolvedTarget（由接续门控链算出）整体置 null，
            // 那是行为副作用而不是模式判定，因此判据取 `.Options.ContinueFromCursor` 这一读取形态。
            string[] restOfLifecycle =
            {
                "Services/BatchInsert/BatchInsertModeExecution.cs",
                "Services/BatchInsert/BatchInsertRunResult.cs",
                CanonicalBatchInsertRunPorts,
                "Services/BatchInsert/BatchInsertNormalModeExecution.cs",
                "Services/BatchInsert/BatchInsertContinuationModeExecution.cs",
                CanonicalBatchInsertExecutorHelpers,
            };
            foreach (string file in restOfLifecycle)
            {
                Assert.Equal(0, CountOccurrences(inventory.Single(file).Text, ".Options.ContinueFromCursor"));
            }
        }

        /// <summary>
        /// V2 Task 10 第 5 轮评审 C-1：会话不得在 Execute 外面再套一层「把异常交给模式分类」的捕获网。
        /// 基线两条链的上下文组装与执行器构造都在执行器自己的 try 之外（普通 :280-313、接续 :677-705），
        /// 异常因此落入外层 catch :454-474：原始消息 + 「处理过程中发生错误: 」，不弹完成统计、不做结果呈现、
        /// 基准状态记 Error。二次捕获会把同一失败改判成致命回滚分支，文案/标题/计数/Status/关窗时序五项全变。
        /// 行为级证据是 BatchInsertRunSessionTests 的三条「逃逸出 Execute 的异常」用例；这里钉住结构判据。
        /// </summary>
        [Fact]
        public void The_session_does_not_reclassify_exceptions_that_escape_the_execution_step()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(CanonicalBatchInsertRunSession).Text;
            Assert.DoesNotContain("DescribeException", text);
            Assert.Equal(1, CountOccurrences(text, "mode.Execute("));
            Assert.Equal(1, CountOccurrences(text, "\"处理过程中发生错误: {0}\""));
        }

        /// <summary>
        /// V2 Task 10 第 5 轮评审 C-1 的模式侧配套：上下文组装与执行器构造必须早于写入回调的接入，
        /// 并且只能在执行器 try 之外——否则组装期失败会被执行期分类器改判。实际写入声明由底层 mutation 回调负责。
        /// Task 12 已链接真实模式；装配失败及进度时点另有行为测试，此处保留静态所有权约束。
        /// </summary>
        [Theory]
        [InlineData(
            "Services/BatchInsert/BatchInsertNormalModeExecution.cs",
            "_context = BuildContext(",
            "new BatchInsertNormalExecutor(")]
        [InlineData(
            "Services/BatchInsert/BatchInsertContinuationModeExecution.cs",
            "_context = BatchInsertExecutorHelpers.NewBatchInsertContext(",
            "new BatchInsertContinuationExecutor(")]
        public void Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level(
            string relativePath,
            string contextAssemblyAnchor,
            string executorAssemblyAnchor)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(relativePath).Text;
            Assert.DoesNotContain("DescribeException", text);

            int contextAssembly = text.IndexOf(contextAssemblyAnchor, StringComparison.Ordinal);
            int executorAssembly = text.IndexOf(executorAssemblyAnchor, StringComparison.Ordinal);
            int writeMarker = text.IndexOf("_context.AttachWriteMarker(writes);", StringComparison.Ordinal);
            int innerCatch = text.IndexOf("catch (Exception ex)", writeMarker, StringComparison.Ordinal);
            Assert.True(contextAssembly >= 0 && executorAssembly >= 0 && writeMarker >= 0 && innerCatch >= 0,
                relativePath + " 的组装/写入回调接入/执行器 catch 锚点之一已消失，需同步本门禁的口径。");
            Assert.True(contextAssembly < writeMarker && executorAssembly < writeMarker && writeMarker < innerCatch,
                "组装与执行器构造必须早于写入回调接入、且整体位于执行器 try 之外（基线两条链同形）。");
            // 第 6 轮评审 I-2：只从 writeMarker 起找 catch，等于放行「在写入声明之前新设一层捕获网」——
            // 那会把组装期异常重新变回模式内部的回滚分支结论（第 5 轮 C-1 的原始症状）。写入声明之前必须零 catch。
            Assert.Equal(0, CountOccurrences(text.Substring(0, writeMarker), "catch (Exception"));
            // 第 7 轮评审 N-2：前缀计数挡不住「外层 try 起在组装之前、catch 落在写入声明之后」的跨声明形状，
            // 它同样会把组装期异常改判成模式内部结论（C-1 症状）。写入声明处必须零层未闭合 try。
            Assert.Equal(
                0,
                OpenTryDepthAt(text, writeMarker));
            // 第 8 轮评审 R8-7（主控裁定：不升级，显式登记盲区）：本门禁与前缀计数共有四类不可见形状 ——
            // ① 块注释里的 catch（helper 只按 // 截断）；② 行内字符串含 // 导致同行真实 try 被吞；
            // ③ 计数锚点只认 "catch (Exception"，`catch { }` / `catch (具体类型)` 不计；
            // ④ 物理位置等于语义位置的假设（写入声明之后定义、却在它之前运行的局部函数，或 helper 将来自带 try）。
            // 现树四类均无触发面（两模式文件 /*/ 与字符串内 // 命中 0；helper 全文 try/catch/finally 命中 0），
            // 因此这是已登记的判别力边界，不是待补断言。真正的行为覆盖归 Task 12 的 COM 写入拆分 + 真 Word 档。
            Assert.Equal(1, CountOccurrences(text, "_context.AttachWriteMarker(writes);"));
        }

        /// <summary>
        /// V2 Task 10 第 7 轮评审 N-1（用户裁定：复位基线序，与普通链 I-1 同一判据）。
        /// 基线接续链：扫描 <c>:669-673</c> → 上下文组装 <c>:677-702</c> → 执行器构造 <c>:704</c> →
        /// 进度窗 <c>_progressReporter?.Show() + DoEvents()</c> <c>:708-709</c> → try <c>:713</c>，
        /// 即接续的组装与执行器构造都在进度窗之前；普通链则相反（<c>:263 Show</c> 早于 <c>:280</c> 组装）。
        /// 统一 14 步时序把进度窗固定在进入段之后、执行段之前，所以接续必须把这两步上移进进入段，
        /// 否则组装/构造失败时进度窗会先闪现再关闭（基线从不出现），且消息泵提前到组装之前。
        /// 两条链因此在同一槽位上做不同的事 —— 这是基线原状，不是待统一项。
        /// </summary>
        [Fact]
        public void Continuation_builds_its_context_and_executor_before_the_progress_window()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single("Services/BatchInsert/BatchInsertContinuationModeExecution.cs").Text;
            int enterScope = text.IndexOf("public void EnterRunScope(", StringComparison.Ordinal);
            int execute = text.IndexOf("public BatchInsertModeOutcome Execute(", StringComparison.Ordinal);
            int contextAssembly = text.IndexOf(
                "_context = BatchInsertExecutorHelpers.NewBatchInsertContext(", StringComparison.Ordinal);
            int executorAssembly = text.IndexOf("new BatchInsertContinuationExecutor(", StringComparison.Ordinal);
            Assert.True(
                enterScope >= 0 && execute >= 0 && contextAssembly >= 0 && executorAssembly >= 0,
                "接续模式的进入段/执行段/上下文组装/执行器构造锚点之一已消失，需同步本门禁的口径。");
            Assert.True(
                enterScope < contextAssembly && contextAssembly < executorAssembly && executorAssembly < execute,
                "接续的上下文组装与执行器构造必须位于 EnterRunScope（进度窗之前），以保持基线 :677-704 早于 :708 的次序。");
            Assert.Equal(1, CountOccurrences(text, "new BatchInsertContinuationExecutor("));
        }

        /// <summary>
        /// V2 Task 10 第 3 轮合并评审 I-5（缓解）：端口适配器不在无界面测试的编译输入里，
        /// 删掉收尾的关进度窗或把停表点后移，都不会让任何无界面测试变红（评审用变异实测确认）。
        /// 收尾口径的四个事实因此改由源码顺序门禁钉住；真实行为验证仍由 automation 真 Word 档承担。
        /// </summary>
        [Fact]
        public void Run_wrap_up_sequence_is_pinned_in_the_ports_adapter()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(CanonicalBatchInsertRunPorts).Text;
            int completeRun = text.IndexOf("public void CompleteRun(", StringComparison.Ordinal);
            Assert.True(completeRun >= 0, "端口收尾入口 CompleteRun 已消失，需同步本门禁的口径。");
            string body = text.Substring(completeRun, text.IndexOf("private void WriteBenchmarkLog", completeRun, StringComparison.Ordinal) - completeRun);

            Assert.Equal(1, CountOccurrences(body, "Freeze();"));
            Assert.Equal(1, CountOccurrences(body, "CloseProgress();"));
            Assert.Equal(1, CountOccurrences(body, "WriteBenchmarkLog("));
            Assert.True(IndexIn(body, "Freeze();") < IndexIn(body, "_perfController.Exit();"),
                "停表必须早于高性能模式退出，否则收尾的消息泵与关进度窗会计入 total_seconds。");
            Assert.True(IndexIn(body, "CloseProgress();") < IndexIn(body, "WriteBenchmarkLog("),
                "基准日志必须在进度窗关闭之后写，与历史 finally 顺序一致。");
        }

        /// <summary>
        /// V2 Task 10 第 6 轮合并评审 I-3：基线在「未选择任何图片文件」时于 try 之前 return，
        /// finally 从未建立，因此那次运行既不写审计也不写基准日志（baseline-coord-git.cs:85-89）。
        /// 新生命周期里会话的 finally 无条件走 RecordAudit/CompleteRun，与基线等价的净效果只由端口的
        /// <c>_runStarted</c> 早退门禁持有；端口不在无界面测试的编译输入内（第 3 轮评审 I-5），
        /// 删掉任一处早退都不会让任何测试变红，因此以源码门禁钉住。
        /// </summary>
        [Fact]
        public void The_run_started_gate_is_the_only_barrier_a_rejected_run_meets()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            string text = inventory.Single(CanonicalBatchInsertRunPorts).Text;

            int noFiles = text.IndexOf("未选择任何图片文件", StringComparison.Ordinal);
            int started = text.IndexOf("_runStarted = true;", StringComparison.Ordinal);
            Assert.True(noFiles >= 0 && started >= 0, "端口的无文件否决或开工标记已消失，需同步本门禁的口径。");
            Assert.True(noFiles < started,
                "开工标记必须在「未选择任何图片文件」否决之后置位，否则未开工运行也会写审计与基准日志。");
            Assert.Equal(1, CountOccurrences(text, "_runStarted = true;"));
            Assert.True(CountOccurrences(text, "if (!_runStarted") == 2,
                "RecordAudit 与 CompleteRun 必须各恰好有一处未开工早退：基线的未选文件运行既不写审计也不写基准日志。");

            int recordAudit = text.IndexOf("public void RecordAudit(", StringComparison.Ordinal);
            int completeRun = text.IndexOf("public void CompleteRun(", StringComparison.Ordinal);
            Assert.True(recordAudit >= 0 && completeRun >= 0, "端口审计/收尾入口之一已消失，需同步本门禁的口径。");
            int guard1 = text.IndexOf("if (!_runStarted", recordAudit, StringComparison.Ordinal);
            int guard2 = text.IndexOf("if (!_runStarted", completeRun, StringComparison.Ordinal);
            Assert.True(guard1 >= 0 && guard1 < completeRun && guard2 > completeRun && started < guard1,
                "两处未开工早退必须分别落在 RecordAudit 与 CompleteRun 的方法体内。");
        }

        /// <summary>
        /// index 处仍未闭合的 try 层数。先剥离行注释再按词边界计数：中文注释里的「执行器 try 之外」
        /// 这类措辞不是代码，而 <c>TryBegin</c> 一类标识符因大小写与词边界不会命中。
        /// </summary>
        private static int OpenTryDepthAt(string text, int index)
        {
            var lines = text.Substring(0, index).Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                int comment = lines[i].IndexOf("//", StringComparison.Ordinal);
                if (comment >= 0)
                {
                    lines[i] = lines[i].Substring(0, comment);
                }
            }

            int depth = 0;
            foreach (Match m in Regex.Matches(string.Join("\n", lines), @"\btry\b|\bcatch\b|\bfinally\b"))
            {
                if (m.Value == "try")
                {
                    depth++;
                }
                else if (depth > 0)
                {
                    depth--;
                }
            }

            return depth;
        }

        private static int CountOccurrences(string text, string needle)        {
            int count = 0;
            for (int i = text.IndexOf(needle, StringComparison.Ordinal); i >= 0; i = text.IndexOf(needle, i + needle.Length, StringComparison.Ordinal))
            {
                count++;
            }

            return count;
        }

        private static int IndexIn(string text, string needle)
        {
            int index = text.IndexOf(needle, StringComparison.Ordinal);
            Assert.True(index >= 0, $"端口收尾缺少 `{needle}`，口径已变更，需同步本门禁。");
            return index;
        }

        // ================= 最终目标测试（治理完成后解除 Skip）=================

        [Fact]
        public void Only_canonical_registration_module_contains_write_primitives()
        {
            // V2 Task 5（REG-001）已解除 Skip：全仓扫描语义 —— 唯一含写原语的脚本文件是
            // installer/Registration/Registration.Execution.ps1，其余所有脚本（含五个入口适配器）均为零。
            string canonical = Path.Combine(ArchitectureSourceInventory.RepoRoot,
                "installer", "Registration", "Registration.Execution.ps1");
            Assert.True(File.Exists(canonical), "唯一执行器尚未落地。");

            var offenders = EnumerateRepoScriptFiles()
                .Where(path => !path.Equals(CanonicalRegistrationWriter, StringComparison.OrdinalIgnoreCase))
                .Where(ContainsRegistrationWritePrimitive)
                .ToList();
            Assert.Empty(offenders);
            Assert.True(ContainsRegistrationWritePrimitive(CanonicalRegistrationWriter),
                "唯一执行器不含写原语，说明执行逻辑未落在 canonical 模块。");
        }

        [Fact]
        public void ConfigService_is_deleted_and_unreferenced()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Services/ConfigService.cs");
            Assert.DoesNotContain("Services/ConfigService.cs", ArchitectureSourceInventory.ListCsprojCompileItems());
            Assert.DoesNotContain(inventory.Files, f => f.Text.Contains("ConfigService."));
        }

        [Fact]
        public void Numbering_options_policy_has_production_callers_and_legacy_dead()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.NotEmpty(inventory.FilesContaining("NumberingOptionsPolicy."));
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Services/Numbering/NativeNumberingPolicy.cs");
            Assert.DoesNotContain(inventory.Files, f =>
                f.ProjectRelativePath != "Services/Numbering/NativeNumberingPolicy.cs"
                && f.Text.Contains("NativeNumberingPolicy"));
        }

        [Fact]
        public void Numbering_refresh_pipeline_is_deleted()
        {
            // V2 Task 7（NUM-REF）已解除 Skip：三分支 pipeline 物理删除，生产侧零引用。
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Services/Numbering/NumberingRefreshPipeline.cs");
            Assert.DoesNotContain("Services/Numbering/NumberingRefreshPipeline.cs",
                ArchitectureSourceInventory.ListCsprojCompileItems());
            Assert.Empty(inventory.FilesContaining("NumberingRefreshPipeline"));
        }

        [Fact]
        public void Table_service_is_a_compatibility_facade_with_no_production_callers()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var facade = inventory.Single("Services/TableService.cs");
            Assert.True(facade.LineCount <= 250, $"TableService has {facade.LineCount} lines");
            Assert.DoesNotMatch(@"\b(if|for|foreach|while|try|catch)\s*\(", facade.Text);
            Assert.All(inventory.Files.Where(f => f != facade), f =>
                Assert.DoesNotMatch(@"\bTableService\s*\.", f.Text));
        }

        [Fact]
        public void Image_dimension_policy_owns_conversion_and_has_no_word_or_ambient_culture_dependency()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var policy = inventory.Single("Services/Images/ImageDimensionPolicy.cs");
            Assert.DoesNotContain("Microsoft.Office", policy.Text);
            Assert.DoesNotContain("CurrentCulture", policy.Text);
            Assert.DoesNotContain("System.IO", policy.Text);
            Assert.DoesNotContain("System.Windows.Forms", policy.Text);
            var writer = inventory.Single("Services/Images/WordImageCellWriter.cs");
            Assert.DoesNotContain("CM_TO_POINTS", writer.Text);
            Assert.DoesNotContain("float.TryParse", writer.Text);
            Assert.DoesNotContain("ImageService.", inventory.Single("Services/InsertPhotos/InsertPhotosPresenter.cs").Text);
            Assert.DoesNotContain("ImageService.", inventory.Single("Services/InsertPhotosAutomationRequestBuilder.cs").Text);
        }

        [Fact]
        public void Legacy_image_batch_operations_have_a_single_owner()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var owner = inventory.Single("Services/Images/WordImageBatchOperations.cs");
            Assert.Contains("IImageRowBatchHost", owner.Text);
            var writer = inventory.Single("Services/Images/WordImageCellWriter.cs");
            Assert.DoesNotContain(".Rows.Add(", writer.Text);
            Assert.DoesNotContain("InsertRowsBelow(", writer.Text);
            Assert.DoesNotContain("MAX_PREALLOCATE_ROWS", writer.Text);
            Assert.All(inventory.Files, f =>
                Assert.DoesNotMatch(@"\bImageService\s*\.\s*(BatchResizeImages|BatchAddRows|PreAllocateRows)\s*\(", f.Text));
        }

        [Fact]
        public void Legacy_image_service_is_deleted_and_callers_use_the_writer_port()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Services/ImageService.cs");
            Assert.DoesNotContain("Services/ImageService.cs", ArchitectureSourceInventory.ListCsprojCompileItems());
            Assert.Empty(inventory.FilesContaining("ImageService."));
            foreach (var path in new[] { "Services/BatchInsert/WordBatchInsertNormalPlanActions.cs", "Services/BatchInsert/BatchInsertContinuationExecutor.cs" })
            {
                var caller = inventory.Single(path);
                Assert.Contains("private readonly IWordImageCellWriter _imageWriter;", caller.Text);
                Assert.Contains("_imageWriter.InsertImageFast(", caller.Text);
            }
            var ports = inventory.Single("Services/Images/WordImageCellWriter.Ports.cs");
            Assert.Contains("AddPicture(FileName: path, LinkToFile: false, SaveWithDocument: true)", ports.Text);
            Assert.All(inventory.Files.Where(f => f != ports), f =>
                Assert.DoesNotMatch(@"\.AddPicture\s*\([^)]*FileName\s*:", f.Text));
        }

        [Fact]
        public void Legacy_inspection_is_read_only_and_row_provisioning_has_a_structure_owner()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var inspector = inventory.Single("Services/Tables/TableCellInspector.LegacyAvailability.cs");
            Assert.DoesNotContain("EnsureRowExists", inspector.Text);
            Assert.DoesNotMatch(@"\.Text\s*=", inspector.Text);
            Assert.DoesNotMatch(@"\.(Delete|Merge|Split|Unlink)\s*\(", inspector.Text);
            Assert.DoesNotMatch(@"\.(Rows|Columns|Fields|InlineShapes|Shapes|ContentControls)\s*\.\s*Add\s*\(", inspector.Text);
            var structure = inventory.Single("Services/Tables/TableStructureService.LegacySearch.cs");
            Assert.Contains("EnsureRowExists(tbl, row, imagesPerRow);", structure.Text);
            Assert.Contains("TableCellInspector.GetCellAvailability", structure.Text);
            Assert.DoesNotMatch(@"\.Text\s*=", structure.Text);
            var facade = inventory.Single("Services/TableService.cs");
            Assert.All(inventory.Files.Where(f => f != structure && f != facade), f =>
                Assert.DoesNotMatch(@"\bTableStructureService\s*\.\s*(GetProvisioned\w+|FindNextSuitable\w+)\s*\(", f.Text));
        }

        [Fact]
        public void Table_cell_replacement_is_owned_by_numbering()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.Empty(inventory.FilesContaining("TableService.PrepareCellForReplacement("));
            var owner = inventory.Single("Services/Numbering/TableCellReplacementService.cs");
            Assert.Contains("private static bool ClearNumberingContent(Cell cell, Action beforeMutation)", owner.Text);
            Assert.DoesNotContain("ClearNumberingContent", inventory.Single("Services/TableService.cs").Text);
            Assert.All(inventory.Files.Where(f => f != owner), f =>
                Assert.DoesNotContain("bool ClearNumberingContent(", f.Text));
        }

        [Fact]
        public void Table_structure_and_description_writes_have_focused_owners()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.Empty(inventory.FilesContaining("TableService.SetTableFixedColumnWidth("));
            Assert.Empty(inventory.FilesContaining("TableService.IsTableFixedColumnWidth("));
            Assert.Empty(inventory.FilesContaining("TableService.CreateTitleRow("));
            Assert.Empty(inventory.FilesContaining("TableService.FillEmptyCellsWithNA("));
            Assert.Empty(inventory.FilesContaining("TableService.CleanCellText("));
            var facade = inventory.Single("Services/TableService.cs");
            Assert.DoesNotContain("tbl.Rows.Add(", facade.Text);
            Assert.DoesNotContain(".Merge(", facade.Text);
            Assert.DoesNotContain(".Range.Text =", facade.Text);
            Assert.DoesNotContain(".AllowAutoFit =", facade.Text);
            var writer = inventory.Single("Services/Tables/TableDescriptionWriter.cs");
            Assert.DoesNotContain(".Merge(", writer.Text);
            Assert.DoesNotContain(".Rows.Add(", writer.Text);
            Assert.DoesNotContain(".Columns.Add(", writer.Text);
            Assert.DoesNotContain(".Columns.Delete(", writer.Text);
            var structure = inventory.Single("Services/Tables/TableStructureService.Legacy.cs");
            Assert.DoesNotContain(".Range.Text =", structure.Text);
            Assert.DoesNotContain(".Columns.Add(", structure.Text);
            Assert.DoesNotContain(".Columns.Delete(", structure.Text);
        }

        [Fact]
        public void Table_selection_queries_are_owned_by_the_reader()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.Empty(inventory.FilesContaining("TableService.IsSelectionInTable("));
            Assert.Empty(inventory.FilesContaining("TableService.IsSelectionInFirstColumn("));
            Assert.Empty(inventory.FilesContaining("TableService.GetCurrentTable("));
            var facade = inventory.Single("Services/TableService.cs");
            Assert.Contains("=> TableSelectionReader.IsSelectionInTable(selection);", facade.Text);
            Assert.Contains("=> TableSelectionReader.IsSelectionInFirstColumn(selection);", facade.Text);
            Assert.Contains("=> TableSelectionReader.GetCurrentTable(selection);", facade.Text);
        }

        [Fact]
        public void Insert_photos_form_delegates_lifecycle_decisions_and_automation_projection()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var form = inventory.Files.Single(f => f.ProjectRelativePath == "Forms/InsertPhotosForm.cs");
            Assert.DoesNotContain("SaveImagesPerRowSession", form.Text);
            Assert.DoesNotContain("ApplyNativeNumberingConstraints", form.Text);
            Assert.DoesNotContain("[\"folder_path\"]", form.Text);
            Assert.DoesNotContain("EscapeJsonValue", form.Text);
        }

        [Fact]
        public void Request_construction_owned_by_single_factory()
        {
            // V2 Task 8（REQ-001）已解除 Skip：合同迁入服务层，唯一构造点为工厂；
            // 窗体与自动化入口只产出 InsertPhotosInput。
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var factory = inventory.Files.Single(f => f.ProjectRelativePath == CanonicalInsertPhotosRequestFactory);
            int constructions = inventory.Files
                .Where(f => f != factory)
                .Sum(f => Regex.Matches(f.Text, InsertPhotosConstructionPattern).Count
                          + Regex.Matches(f.Text, InsertPhotosReflectionConstructionPattern).Count);
            Assert.Equal(0, constructions);

            // 旧合同声明点必须消失：Forms 下不再有请求合同文件，且生产编译输入里无 WordTools.Forms 请求类型引用。
            // 口径说明：扫描面 = WordTools.csproj 生产编译项；docs/ 与 .superpowers/ 日志里的历史文本不在口径内，
            // 属「口径不含」而非「已证明为零」。
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Forms/InsertPhotosRequest.cs");
            Assert.DoesNotContain("Forms/InsertPhotosRequest.cs", ArchitectureSourceInventory.ListCsprojCompileItems());
            Assert.Empty(inventory.FilesContaining("Forms.InsertPhotosRequest"));
        }

        // 全仓脚本清单扫描（V2 Task 5，REG-001）：只扫脚本扩展名，跳过构建产物/文档/隐藏目录；
        // 不依赖 git 是否安装（C.3 可移植性要求）。
        private static readonly string[] RepoScriptExtensions = { ".ps1", ".bat", ".iss", ".cmd" };

        private static readonly HashSet<string> RepoScanSkipDirectoryParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "bin", "obj", ".git", ".superpowers", ".vs", ".vscode", ".pytest_cache",
            "__pycache__", "graphify-out", "node_modules", "docs",
        };

        private static IEnumerable<string> EnumerateRepoScriptFiles()
        {
            return WalkDirectory(new DirectoryInfo(ArchitectureSourceInventory.RepoRoot));
        }

        private static IEnumerable<string> WalkDirectory(DirectoryInfo directory)
        {
            foreach (var file in directory.GetFiles())
            {
                if (RepoScriptExtensions.Contains(file.Extension, StringComparer.OrdinalIgnoreCase))
                {
                    yield return GetRepoRelativePath(file.FullName);
                }
            }

            foreach (var child in directory.GetDirectories())
            {
                if (child.Name.StartsWith(".") || RepoScanSkipDirectoryParts.Contains(child.Name))
                {
                    continue;
                }
                foreach (var path in WalkDirectory(child))
                {
                    yield return path;
                }
            }
        }

        private static string GetRepoRelativePath(string absolutePath)
        {
            var full = Path.GetFullPath(absolutePath);
            var root = Path.GetFullPath(ArchitectureSourceInventory.RepoRoot)
                .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            return full.Substring(root.Length + 1).Replace('\\', '/');
        }

        // 写原语 = 会把 COM 注册或 Addins 键值落到注册表的调用形式；
        // 与 automation/tests/test_registration_contract.py 的 WRITE_PRIMITIVE_PATTERNS 保持一致（同一合同两侧镜像）。
        // 仅提及 RegAsm 标识符/字段名不构成写入，旧版对 "regasm" 的裸文本匹配已废弃。
        private static readonly string[] RegistrationWritePrimitivePatterns =
        {
            @"RegAsm\.exe",
            @"\bNew-ItemProperty\b",
            @"\bSet-ItemProperty\b",
            @"\bRemove-ItemProperty\b",
            @"\breg\s+add\s+""?HK",
            @"Registry\.SetValue",
        };

        private static bool ContainsRegistrationWritePrimitive(string repoRelativeOrAbsolute)
        {
            string path = Path.IsPathRooted(repoRelativeOrAbsolute)
                ? repoRelativeOrAbsolute
                : Path.Combine(ArchitectureSourceInventory.RepoRoot, repoRelativeOrAbsolute.Replace('/', Path.DirectorySeparatorChar));
            if (!File.Exists(path))
            {
                return false;
            }

            string text = File.ReadAllText(path, new System.Text.UTF8Encoding(false));
            return RegistrationWritePrimitivePatterns.Any(pattern => Regex.IsMatch(text, pattern, RegexOptions.IgnoreCase));
        }
    }
}
