using System;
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
        private const int RegistrationWriterEntryCeiling = 4;
        private const int NonAdapterServicesFormsDepCeiling = 2;
        private const int NumberingRefreshBranchCeiling = 3;
        private const int InsertPhotosRequestConstructionCeiling = 3;

        // InsertPhotosForm 1391→1394→1391：CFG-ALL 迁移曾把保存命令映射内联进窗体净增 3 行；
        // Task 1 用 InsertPhotosSettingsCommandMapper 提取字段映射并加回写失败反馈后降回 1391。
        // 下一闸门 ≤1391，只可再降，禁止放宽。
        private const int InsertPhotosFormLineCeiling = 1391;
        private const int BatchInsertRunCoordinatorLineCeiling = 921;
        private const int NumberingRefreshPipelineLineCeiling = 934;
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
            string[] entryFiles = { "Setup.iss", "RegisterPlugin.ps1", "RegisterPlugin.bat", "Installer.Core.ps1" };
            int writers = entryFiles.Count(ContainsRegistrationWritePrimitive);
            Assert.True(writers > 0, "测量器应至少检测到一个注册写入入口，否则检测逻辑失效");
            Assert.True(writers <= RegistrationWriterEntryCeiling,
                $"注册写入入口文件从 {writers} 增长，超过冻结上限 {RegistrationWriterEntryCeiling}（REG-001）。");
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
            string pipeline = inventory.Single("Services/Numbering/NumberingRefreshPipeline.cs").Text;

            bool plannerPath = pipeline.Contains("NumberingRefreshPlanner.CreatePlan");
            bool regexFastPath = pipeline.Contains("快速路径") && pipeline.Contains("Regex");
            bool inlineShapesFallback = pipeline.Contains("回退") && pipeline.Contains("InlineShapes");
            int branches = new[] { plannerPath, regexFastPath, inlineShapesFallback }.Count(x => x);

            // 检测逻辑本身必须成立：三条已知分支都应被识别。
            Assert.Equal(3, branches);
            Assert.True(branches <= NumberingRefreshBranchCeiling,
                $"编号刷新语义分支从 {branches} 增长，超过冻结上限 {NumberingRefreshBranchCeiling}（NUM-REF）。");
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
        [InlineData("Services/Numbering/NumberingRefreshPipeline.cs", NumberingRefreshPipelineLineCeiling)]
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

        [Fact(Skip = "REG-001: Task 3 建立唯一注册权威后解除；预期仅 Registration.Execution.ps1 含写原语")]
        public void Only_canonical_registration_module_contains_write_primitives()
        {
            string[] adapterFiles = { "Setup.iss", "RegisterPlugin.ps1", "RegisterPlugin.bat", "Installer.Core.ps1" };
            Assert.All(adapterFiles, f => Assert.False(ContainsRegistrationWritePrimitive(f),
                $"适配器 {f} 仍含独立 RegAsm/Office Addins 写入，未降为纯适配器。"));
            string canonical = Path.Combine(ArchitectureSourceInventory.RepoRoot,
                "installer", "Registration", "Registration.Execution.ps1");
            Assert.True(File.Exists(canonical), "唯一执行器尚未落地。");
            Assert.True(ContainsRegistrationWritePrimitive(Path.GetFullPath(canonical)));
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

        [Fact(Skip = "NUM-REF: Task 9 单一计划模型后解除；预期 pipeline 删除、仅剩 planner 语义")]
        public void Numbering_refresh_pipeline_is_deleted()
        {
            var inventory = ArchitectureSourceInventory.LoadProduction();
            Assert.DoesNotContain(inventory.Files, f => f.ProjectRelativePath == "Services/Numbering/NumberingRefreshPipeline.cs");
            Assert.DoesNotContain("Services/Numbering/NumberingRefreshPipeline.cs",
                ArchitectureSourceInventory.ListCsprojCompileItems());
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

        private static bool ContainsRegistrationWritePrimitive(string repoRelativeOrAbsolute)
        {
            string path = Path.IsPathRooted(repoRelativeOrAbsolute)
                ? repoRelativeOrAbsolute
                : Path.Combine(ArchitectureSourceInventory.RepoRoot, repoRelativeOrAbsolute);
            if (!File.Exists(path))
            {
                return false;
            }

            string text = File.ReadAllText(path, new System.Text.UTF8Encoding(false));
            bool regasm = Regex.IsMatch(text, "regasm", RegexOptions.IgnoreCase);
            bool addinsWrite = text.Contains("New-ItemProperty") || text.Contains("reg add")
                || text.Contains("LoadBehavior") || Regex.IsMatch(text, "Office.{0,3}Addins", RegexOptions.IgnoreCase);
            return regasm || addinsWrite;
        }
    }
}
