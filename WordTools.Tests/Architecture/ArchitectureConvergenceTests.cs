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
        private const int NonAdapterServicesFormsDepCeiling = 2;

        // V2 Task 7（NUM-REF）：编号刷新语义路径 3 → 1（唯一 Reader → Planner → Executor）。
        // 口径变更：分支数 = 生产侧「构造计划执行器」的文件数，只可下调，禁止放宽。
        private const int NumberingRefreshBranchCeiling = 1;
        private const int InsertPhotosRequestConstructionCeiling = 3;

        // InsertPhotosForm 1391→1394→1391：CFG-ALL 迁移曾把保存命令映射内联进窗体净增 3 行；
        // Task 1 用 InsertPhotosSettingsCommandMapper 提取字段映射并加回写失败反馈后降回 1391。
        // 下一闸门 ≤1391，只可再降，禁止放宽。
        private const int InsertPhotosFormLineCeiling = 1391;
        private const int BatchInsertRunCoordinatorLineCeiling = 921;
        private const int TableServiceLineCeiling = 1018;
        private const int ImageServiceLineCeiling = 820;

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
            var inventory = ArchitectureSourceInventory.LoadProduction();
            int constructions = inventory.Files.Sum(f =>
                Regex.Matches(f.Text, "new\\s+InsertPhotosRequest").Count);
            Assert.True(constructions <= InsertPhotosRequestConstructionCeiling,
                $"InsertPhotosRequest 构造点从 {constructions} 增长，超过冻结上限 {InsertPhotosRequestConstructionCeiling}（REQ-001）。");
        }

        [Theory]
        [InlineData("Forms/InsertPhotosForm.cs", InsertPhotosFormLineCeiling)]
        [InlineData("Services/BatchInsert/BatchInsertRunCoordinator.cs", BatchInsertRunCoordinatorLineCeiling)]
        [InlineData("Services/TableService.cs", TableServiceLineCeiling)]
        [InlineData("Services/ImageService.cs", ImageServiceLineCeiling)]
        public void God_module_line_count_does_not_exceed_frozen_ceiling(string relativePath, int ceiling)
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            int lines = inventory.Single(relativePath).LineCount;
            Assert.True(lines <= ceiling,
                $"{relativePath} 行数 {lines} 超过冻结上限 {ceiling}。LOC 只是报警器，最终验收以所有权转移与旧路径删除为准。");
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

        [Fact(Skip = "REQ-001: Task 10 请求工厂收敛后解除")]
        public void Request_construction_owned_by_single_factory()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            var factory = inventory.Files.FirstOrDefault(f => f.ProjectRelativePath.EndsWith("InsertPhotosRequestFactory.cs"));
            Assert.NotNull(factory);
            int constructions = inventory.Files
                .Where(f => f != factory)
                .Sum(f => Regex.Matches(f.Text, "new\\s+InsertPhotosRequest").Count);
            Assert.Equal(0, constructions);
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
