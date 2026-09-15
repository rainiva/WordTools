# WordTools 审查整改实施计划（P0–P2 至 v1.3.4 发布）

> **状态说明（2026-09-15）：** 本文是历史计划，不可直接从头执行。已完成项、仍适用项和被后续架构替代项，以 `2026-09-15-insert-photos-architecture-enablement.md` 的实时重基线为准。

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development（推荐）或 superpowers:executing-plans 逐任务执行本计划。步骤用 checkbox（`- [ ]`）跟踪。

**Goal:** 依据 2026-09-06 六维度审计报告，修复 P0/P1 发布阻断与高优缺陷并发布 v1.3.4；P2 以任务组清单+验收形式排入 v1.3.5+ 积压。

**Architecture:** 三阶段推进——Phase A 修复"发布身份基座"（GUID、强名称），Phase B 修复运行时缺陷（日志通道、执行互斥/取消、FullGc 除零、探针隔离，全部 TDD），Phase C 加固回归网与门禁（源码链接通配、CI 版本防漂移、E2E 定时调度、矩阵报告证据字段），Phase D 完成 v1.3.4 发布运行书，Phase E 列出 P2 任务组（不含逐行代码，含验收要点）作为后续积压。所有对含中文文件的修改必须走精确补丁（edit/write），禁止脚本整文件回写（AGENTS.md 编码规则）。

**Tech Stack:** C# / .NET Framework 4.8 + xUnit（net8.0-windows 链接编译）、MSBuild + build.bat、PowerShell（sync-version.ps1 / build-installer.ps1）、Inno Setup 6（Setup.iss）、GitHub Actions（ci.yml / integration.yml）、pytest 自动化矩阵（automation/）。

**已确认决策（2026-09-06 用户选定）：**
1. 范围：P0–P2 全量，单份计划；P0/P1 任务完整细化，P2 以任务组清单+验收形式给出。
2. 强名称：**启用强名称，密钥 `WordTools\Key.snk` 提交入库**（开源项目常规做法；Authenticode 不在本次范围）。
3. 发布：**纳入 bump 1.3.4 → 全量回归 → 重建安装包 → GitHub Release**；真机 E2E 步骤标 `[人工]`，由你在真实 Word/WPS 环境执行。

---

## Global Constraints

- **编码安全（最高优先级，违反即返工）**：本仓库含大量中文注释/UI 文案。所有修改只允许用精确补丁工具（edit/write），禁止 `Get-Content|Set-Content`、`Out-File`、重定向、`type` 等终端整文件读写；`sync-version.ps1` / `build-installer.ps1` 是仓库既有受信脚本（内部 UTF-8 无 BOM 写回），可执行，但不得用 PowerShell 改写任何含中文源文件。修改后抽查：文件头无 BOM、无 U+FFFD。
- **执行环境**：本计划在具备 VS2022/Build Tools + .NET 8 SDK + Inno Setup 6 的开发机上执行（`dotnet`、`msbuild`、`git`、`pytest` 均可用）。`[人工]` = 需要真实 Word/WPS 宿主机（含管理员权限）。
- **提交规范**：每完成一个任务提交一次（`git add` 精确到文件，`git commit -m "fix|feat|refactor|ci|docs: ..."`），遵循仓库既有提交风格（小写前缀+英文摘要，如 `fix: guard batch insert reentrancy`）。
- **测试纪律**：所有新建行为先写失败测试再实现；改完必须 `dotnet test WordTools.Tests --nologo` 全绿 + 相关 pytest 期望层绿，才允许提交。
- **新 GUID（本计划一次性定稿，禁止再生成）**：
  - COM 类 Guid（`ThisAddIn.cs`）：`03138523-148E-40B6-B79E-F06D33D35967`
  - 工程 ProjectGuid（csproj + sln）：`E3C2ABF3-27DB-4242-B678-6E3ABE15DEE5`
  - 安装包 AppId（`Setup.iss`）：`40E1D836-8703-4F84-9939-B48ABE1E46FF`
  - 程序集 Guid（`AssemblyInfo.cs`）：`38D38532-845C-42A3-BFC2-640501A9E7E8`

## 审计发现 → 任务映射（验收总表见文末附录）

| 审计编号 | 摘要 | 严重度 | 归属 |
|---|---|---|---|
| F-01 | 发布产物与源码脱节、8/23 修复未发、无 CI 打包/发布 | 严重 | Phase A/D + C2 防漂移 |
| F-02 | 未强名称 × 全部 `/codebase` 注册 | 高 | A2 |
| F-03 | 模板 GUID 三处共用（COM/Project/AppId）+ AssemblyInfo 假 Guid | 高 | A1 |
| F-04 | 核心执行器零单测、Word E2E 无自动触发 | 高 | C1/C2（残余见 E1） |
| F-05 | Release 故障零日志（Debug.WriteLine × ~38） | 高 | B2 |
| F-06 | 批量执行无重入保护（嵌套运行可损坏表格） | 高 | B3 |
| F-07 | reports/ 同秒双绿、证据链无机器指纹 | 高 | C3 + D `[人工]` |
| F-08 | FullGcInterval=0 取模除零被吞 | 中 | B1 |
| F-09 | GetCellAvailability 查询中静默删 SEQ/清空 | 中 | E2 |
| F-10 | NumberingRefreshPipeline 单方法 ~750 行 | 中 | E1 |
| F-11 | 产品代码内嵌 AC-UI-CANCEL 用例探针 | 中 | B4 |
| F-12 | 请求参数手写转发链（10-11 位置参数） | 中 | E3 |
| F-13 | COM 生命周期回调空转、退出无协作 | 中 | B3（取消）+ E4 |
| F-14 | 安装器无宿主检测、MsgBox 破坏静默 | 中 | E6 |
| F-15 | NuGet 门只扫 1 工程、无覆盖率 | 中 | E8 |
| F-16 | PIA HintPath 不可复现 | 中 | E7 |
| F-17 | 注册双轨（Installer.Core 状态失真） | 中 | E5 |
| F-18 | README/AGENTS.md 漂移 | 中 | E13（D 只做版本行） |
| F-19 | 计划文档无状态、checkbox 背离 | 中 | E14 |
| F-20 | gitignore 漏 AI 目录、架构知识在 .qoder | 中 | E15 |
| F-21 | 死代码候选 | 低 | E10 |
| F-22 | 重复逻辑（对齐映射/文本清洗/忙判定/JSON） | 低 | E11 |
| F-23 | .bat 参数注入面、action 非 SHA pin | 低 | E12 |
| F-24 | 命名/魔法数散点 | 低 | E17 |
| F-25 | 根目录游离产物/双输出目录 | 低 | E16 |
| F-26 | Release 内置自动化钩子 | 低 | E9 |
| F-27 | NGen/密钥/延迟签名失实声明、WaitForUiSettle hack | 低 | A2（声明）+ E18 |

---

# Phase A — 发布身份基座（P0）

### Task A1: 替换全部模板/伪造 GUID

**Files:**
- Modify: `WordTools/ThisAddIn.cs:14`
- Modify: `WordTools/WordTools.csproj:7`
- Modify: `WordTools.sln:5`
- Modify: `Setup.iss:39`
- Modify: `WordTools/Properties/AssemblyInfo.cs:24`

**Interfaces:** 无（标识符替换，不改任何 API）。

- [ ] **Step 1: 全仓定位旧 GUID 出现点**

Run（在仓库根）：
```powershell
Select-String -Path WordTools\ThisAddIn.cs, WordTools\WordTools.csproj, WordTools.sln, Setup.iss, WordTools\Properties\AssemblyInfo.cs -Pattern 'A1B2C3D4|E5F6-7890|c3d4e5f6'
```
Expected: 命中 5 处（`ThisAddIn.cs:14`、`WordTools.csproj:7`、`WordTools.sln:5`、`Setup.iss:39`、`AssemblyInfo.cs:24`）。若还命中 `bin/`、`dist/`、`Output/` 下的 `.reg`/旧文件：属构建产物，忽略（构建后自动重生成）。

- [ ] **Step 2: 精确替换 5 处 GUID**

逐文件用 edit 工具替换（只改 GUID 字面量，不动周边）：

| 文件 | 旧值 | 新值 |
|---|---|---|
| `ThisAddIn.cs:14` | `[Guid("A1B2C3D4-E5F6-7890-ABCD-EF1234567890")]` | `[Guid("03138523-148E-40B6-B79E-F06D33D35967")]` |
| `WordTools.csproj:7` | `<ProjectGuid>{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}</ProjectGuid>` | `<ProjectGuid>{E3C2ABF3-27DB-4242-B678-6E3ABE15DEE5}</ProjectGuid>` |
| `WordTools.sln:5` | `{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}` | `{E3C2ABF3-27DB-4242-B678-6E3ABE15DEE5}` |
| `Setup.iss:39` | `AppId={{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}` | `AppId={{40E1D836-8703-4F84-9939-B48ABE1E46FF}` |
| `AssemblyInfo.cs:24` | `[assembly: Guid("c3d4e5f6-a7b8-9012-cdef-345678901234")]` | `[assembly: Guid("38D38532-845C-42A3-BFC2-640501A9E7E8")]` |

- [ ] **Step 3: 验证无残留**

```powershell
Select-String -Path WordTools\ThisAddIn.cs, WordTools\WordTools.csproj, WordTools.sln, Setup.iss, WordTools\Properties\AssemblyInfo.cs -Pattern 'A1B2C3D4|c3d4e5f6'
```
Expected: 0 命中（输出为空）。

- [ ] **Step 4: 构建验证**

Run: `dotnet test WordTools.Tests --nologo`
Expected: PASS（GUID 不参与断言）；随后 `msbuild WordTools.sln /p:Configuration=Release /p:Platform="Any CPU" /v:minimal` 成功。

- [ ] **Step 5: Commit**

```powershell
git add WordTools/ThisAddIn.cs WordTools/WordTools.csproj WordTools.sln Setup.iss WordTools/Properties/AssemblyInfo.cs
git commit -m "fix: replace template GUIDs with generated identifiers"
```

**验收（A1）:** `[x]` 上述 5 文件无旧 GUID；`[x]` Release 构建成功；`[x]` 构建后 `WordTools/bin/Release/WordTools.reg` 中 CLSID 为新值 `03138523-148E-40B6-B79E-F06D33D35967`（人工核验 1 次）。

### Task A2: 启用强名称签名（密钥入库）

**Files:**
- Create: `WordTools/Key.snk`（二进制，`sn.exe -k` 生成后提交）
- Modify: `WordTools/WordTools.csproj:51-53`
- Modify: `.gitignore`（`*.snk` 规则处，加例外）
- Modify: `build.bat:81-99`（[2/6] 步骤整块替换为密钥存在性校验）
- Modify: `README.md:156`（脚本表 build.bat 行文案）

**Interfaces:** 程序集 PublicKeyToken 由 null → 新令牌（`sn -T` 可查）；注册身份随之变更属预期。

- [ ] **Step 1: 生成并提交密钥**

```powershell
# 定位 sn.exe（候选路径，取第一个存在的）
$sn = @(
  "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\sn.exe",
  "${env:ProgramFiles}\Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\sn.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $sn) { throw "sn.exe not found; install .NET Framework 4.8 SDK / VS desktop workload" }
& $sn -k WordTools\Key.snk
```
Expected: 生成 `WordTools/Key.snk`（约 596 字节）。

> 说明：决策已确认密钥入仓（开源项目常规）。`*.snk` 的 gitignore 例外是本次必须配套的修改，防止密钥被规则吞掉后构建在 CI/换机失败。

- [ ] **Step 2: .gitignore 加例外**

`Modify .gitignore`——在 `## 密钥与证书（安全敏感文件）` 段（`*.pfx *.snk *.key` 之后）追加：

```
!WordTools/Key.snk
```

- [ ] **Step 3: csproj 开启签名**

`Modify WordTools/WordTools.csproj:51-53`，将：

```xml
  <PropertyGroup>
    <SignAssembly>false</SignAssembly>
  </PropertyGroup>
```

替换为：

```xml
  <PropertyGroup>
    <SignAssembly>true</SignAssembly>
    <AssemblyOriginatorKeyFile>Key.snk</AssemblyOriginatorKeyFile>
  </PropertyGroup>
```

- [ ] **Step 4: build.bat 的 [2/6] 密钥步骤改为校验**

`Modify build.bat:81-99`，将整个块：

```bat
:: 生成强名称密钥
echo [2/6] 生成强名称密钥...
if not exist "WordTools\Key.snk" (
    "%MSBUILD_PATH:\MSBuild.exe=\..\..\sn.exe%" -k "WordTools\Key.snk" 2>nul
    if %errorlevel% neq 0 (
        echo 尝试使用 sn.exe 生成密钥...
        where sn >nul 2>nul
        if %errorlevel% equ 0 (
            sn -k "WordTools\Key.snk"
        ) else (
            echo 警告: 无法生成强名称密钥，将使用延迟签名
            echo 请在 Visual Studio 中生成项目以自动创建密钥
        )
    ) else (
        echo 强名称密钥已生成
    )
) else (
    echo 强名称密钥已存在
)
```

替换为：

```bat
:: 校验强名称密钥（Key.snk 已随仓库提交，禁止再生成覆盖）
echo [2/6] 校验强名称密钥...
if not exist "WordTools\Key.snk" (
    echo 错误: 缺少 WordTools\Key.snk（应随仓库提交），无法执行强名称签名。
    pause
    exit /b 1
)
echo 强名称密钥已就绪
```

- [ ] **Step 5: README 失实声明修正**

`Modify README.md:156`，将该行：

```markdown
| `build.bat` | 自动查找 MSBuild，构建 Release 配置，生成强名称密钥，执行 NGen 预编译 |
```

替换为：

```markdown
| `build.bat` | 自动查找 MSBuild，校验强名称密钥（Key.snk 已入库），构建 Release 配置并执行 NGen 预编译 |
```

- [ ] **Step 6: 重建并核验签名**

```powershell
msbuild WordTools\WordTools.csproj /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
$asm = [System.Reflection.AssemblyName]::GetAssemblyName("$PWD\WordTools\bin\Release\WordTools.dll")
$asm.FullName
```
Expected: FullName 含 `PublicKeyToken=<16 位十六进制>`（非 `null`）。

- [ ] **Step 7: 回归测试 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
git add WordTools/Key.snk .gitignore WordTools/WordTools.csproj build.bat README.md
git commit -m "build: strong-name sign WordTools with committed key"
```

**验收（A2）:** `[x]` Key.snk 已提交（`git ls-files WordTools/Key.snk` 有输出）；`[x]` Release DLL `PublicKeyToken` 非 null；`[x]` build.bat 在密钥缺失时以错误码 1 退出（人工删除临时副本验证一次后还原，或跳过——git 提交保证存在）；`[x]` README/build.bat 不再声称"生成/延迟签名"；`[x]` 单测全绿。

> **A2 完成即解除 F-02 的 /codebase 冲突**。真实 Word 中 regasm /codebase 注册成功与否的最终确认在 Phase D `[人工]` 步骤完成。

### Task A3: 回归确认 A1+A2 对自动化资产无破坏

- [ ] **Step 1: 运行期望层 pytest**

```powershell
cd automation
python -m pytest tests -v
```
Expected: 全绿（含 test_register_core / test_config_validation / test_nuget_vulnerability_gate）。

- [ ] **Step 2: 检查测试对 GUID/签名的既有断言**

```powershell
Select-String -Path WordTools.Tests\*.cs -Pattern 'A1B2C3D4|SignAssembly|PublicKeyToken'
```
Expected: 无命中（说明无断言依赖旧值，若意外命中按错误处理——先读上下文判断该断言是否需同步更新，再决定）。

- [ ] **Step 3: Commit**

```powershell
git add -A
git commit -m "test: confirm identity changes break no assertions"   # 若没有文件变更则跳过本步
```
（无变更时跳过提交。）

**验收（A3）:** `[x]` 期望层 pytest 全绿；`[x]` 无测试依赖旧 GUID/签名状态。

---

# Phase B — 运行时可靠性修复（P1，TDD）

### Task B1: 修复 FullGcInterval=0 取模除零

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertMemoryManager.cs:30`
- Test: `WordTools.Tests/BatchInsertMemoryManagerTests.cs`（新建；生产文件已在测试 csproj 链接 `BatchInsertMemoryManager.cs`）

**Interfaces:** 无签名变化。`MaybeCollect(int processedCount)` 语义：`FullGcInterval <= 0`（默认 0 = 不按计数触发全量回收）时不再取模。

- [ ] **Step 1: 写失败测试**

`WordTools.Tests/BatchInsertMemoryManagerTests.cs`（测试工程为 SDK 自动 glob，放目录即编译）：

```csharp
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class BatchInsertMemoryManagerTests
    {
        [Fact]
        public void MaybeCollect_DefaultIntervalZero_DoesNotThrow()
        {
            var manager = new BatchInsertMemoryManager(new FakeAppContext());
            manager.FullGcInterval = 0;   // 默认值，SelectedFiles 模式路径

            for (int i = 1; i <= 200; i++)
            {
                manager.MaybeCollect(i);  // 修复前 i 为任何值时都会除零抛异常（被内部吞掉）
            }
        }

        [Fact]
        public void MaybeCollect_PositiveInterval_DoesNotThrowOnMultiples()
        {
            var manager = new BatchInsertMemoryManager(new FakeAppContext());
            manager.FullGcInterval = 50;

            for (int i = 1; i <= 200; i++)
            {
                manager.MaybeCollect(i);
            }
        }
    }
}
```

`FakeAppContext` 已存在于 `WordTools.Tests/HighPerformanceModeControllerTests.cs:37-43` 且**完整实现接口**（`Application => null`、`DoEvents()` 空实现、`ScreenUpdating`/`SetStatusBar` 齐备），B1 测试可直接复用，无需改动该文件。

- [ ] **Step 2: 运行测试确认行为基线**

Run: `dotnet test WordTools.Tests --filter FullyQualifiedName~BatchInsertMemoryManagerTests --nologo`
Expected: PASS（缺陷被内部 catch 吞掉，现有断言只验证"不抛"，属基线保护；下一步用代码审查锁定根因）。

- [ ] **Step 3: 修复取模**

`Modify WordTools/Services/BatchInsert/BatchInsertMemoryManager.cs:30`，将：

```csharp
                else if (processedCount % FullGcInterval == 0)
```

替换为：

```csharp
                // FullGcInterval <= 0（默认）表示不按计数触发全量回收，仅做 0 代回收
                else if (FullGcInterval > 0 && processedCount % FullGcInterval == 0)
```

- [ ] **Step 4: 全量单测 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
git add WordTools/Services/BatchInsert/BatchInsertMemoryManager.cs WordTools.Tests/BatchInsertMemoryManagerTests.cs
git commit -m "fix: avoid modulo-by-zero in batch memory cleanup"
```

**验收（B1）:** `[x]` 单测全绿；`[x]` 新增 2 用例覆盖默认 0 与正间隔；`[x]` grep 确认不再存在 `% FullGcInterval` 无守卫表达式。

### Task B2: 建立 Release 故障日志通道并迁移全部 Debug.WriteLine

**Files:**
- Create: `WordTools/Services/DiagnosticLog.cs`（新，完整代码见下）
- Modify: `WordTools/WordTools.csproj`（Compile 项加入 `Services\DiagnosticLog.cs`）
- Modify: `WordTools.Tests/WordTools.Tests.csproj`（链接 `DiagnosticLog.cs`）
- Test: `WordTools.Tests/DiagnosticLogTests.cs`（新建）
- Modify（机械迁移，8 个文件 SafeIgnore + 其余 Debug.WriteLine 错误点）：
  `TableService.cs`、`NumberingRefreshPipeline.cs`、`NumberingClearService.cs`、`NumberingScanService.cs`、`NumberingWriteService.cs`、`InsertionResultPresenter.cs`、`BatchInsertRunCoordinator.cs`、`BatchInsert/BatchInsertExecutorHelpers.cs`、`ImageService.cs`、`WindowActivationService.cs`（约 30 处，按 Step 4 规则逐处替换）

**Interfaces:**
- 产出：`WordTools.Services.DiagnosticLog` 静态类——`Write(string message)`、`Write(string context, Exception ex)`、`SetPathForTesting(string path)`（测试专用，进程内生效）。

- [ ] **Step 1: 写失败测试**

`WordTools.Tests/DiagnosticLogTests.cs`：

```csharp
using System;
using System.IO;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class DiagnosticLogTests : IDisposable
    {
        private readonly string _tempFile;

        public DiagnosticLogTests()
        {
            _tempFile = Path.Combine(Path.GetTempPath(), "wordtools-diaglog-" + Guid.NewGuid().ToString("N") + ".log");
            DiagnosticLog.SetPathForTesting(_tempFile);
        }

        public void Dispose()
        {
            DiagnosticLog.SetPathForTesting(null);
            if (File.Exists(_tempFile))
            {
                File.Delete(_tempFile);
            }
        }

        [Fact]
        public void Write_Message_CreatesFileWithLine()
        {
            DiagnosticLog.Write("表格操作失败");

            string content = File.ReadAllText(_tempFile);
            Assert.Contains("表格操作失败", content);
        }

        [Fact]
        public void Write_ContextAndException_RecordsTypeAndMessage()
        {
            DiagnosticLog.Write("刷新编号失败", new InvalidOperationException("boom"));

            string content = File.ReadAllText(_tempFile);
            Assert.Contains("刷新编号失败", content);
            Assert.Contains("InvalidOperationException", content);
            Assert.Contains("boom", content);
        }

        [Fact]
        public void Write_AppendsMultipleEntries()
        {
            DiagnosticLog.Write("a");
            DiagnosticLog.Write("b");

            string[] lines = File.ReadAllLines(_tempFile);
            Assert.Equal(2, lines.Length);
        }
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `dotnet test WordTools.Tests --filter FullyQualifiedName~DiagnosticLogTests --nologo`
Expected: FAIL（编译错误：`DiagnosticLog` 不存在——先把测试 csproj 链接加好再跑，若仍报类型缺失即符合预期失败）。

- [ ] **Step 3: 实现 DiagnosticLog**

`Create WordTools/Services/DiagnosticLog.cs`：

```csharp
using System;
using System.IO;
using System.Text;

namespace WordTools.Services
{
    /// <summary>
    /// 进程内故障日志：Release 构建下 Debug.WriteLine 是 no-op，故障必须落盘才能追溯。
    /// 默认写入 %LocalApplicationData%\WordToolbox\logs\wordtools-error.log（追加，UTF-8 无 BOM）。
    /// 日志失败绝不影响业务：Write 内部吞掉所有 IO 异常。
    /// </summary>
    public static class DiagnosticLog
    {
        private static readonly object SyncRoot = new object();
        private static string _overridePath;

        public static string FilePath => _overridePath ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "WordToolbox",
            "logs",
            "wordtools-error.log");

        /// <summary>仅供单元测试注入临时路径；传 null 恢复默认。</summary>
        public static void SetPathForTesting(string path)
        {
            _overridePath = path;
        }

        public static void Write(string message)
        {
            if (string.IsNullOrEmpty(message))
            {
                return;
            }

            try
            {
                lock (SyncRoot)
                {
                    string path = FilePath;
                    string dir = Path.GetDirectoryName(path);
                    if (!string.IsNullOrEmpty(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }
                    File.AppendAllText(
                        path,
                        string.Format("[{0:yyyy-MM-dd HH:mm:ss}] {1}{2}", DateTime.Now, message, Environment.NewLine),
                        new UTF8Encoding(false));
                }
            }
            catch
            {
                // 日志写入失败不得影响宿主流程（Word COM 加载项内尤其如此）。
            }
        }

        public static void Write(string context, Exception ex)
        {
            if (ex == null)
            {
                return;
            }

            Write(context + " -> " + ex.GetType().Name + ": " + ex.Message);
            if (ex.StackTrace != null)
            {
                Write(ex.StackTrace);
            }
        }
    }
}
```

`Modify WordTools/WordTools.csproj`：在 `<Compile Include="Services\EscapeKeyMonitor.cs" />`（:164）后加一行 `<Compile Include="Services\DiagnosticLog.cs" />`。
`Modify WordTools.Tests/WordTools.Tests.csproj`：在 `<Compile Include="..\WordTools\Services\EscapeKeyMonitor.cs" ... />`（:50）后加一行 `<Compile Include="..\WordTools\Services\DiagnosticLog.cs" Link="Services\DiagnosticLog.cs" />`。

- [ ] **Step 4: 机械迁移（规则 + 代表例）**

迁移规则：Services 目录内**所有错误路径**的 `Debug.WriteLine(...)` 一律改为 `DiagnosticLog.Write(<上下文串>, ex)`（上下文串保留原中文语义）；无异常参数的消息用 `DiagnosticLog.Write(<原文>)`。**逐处用 edit 工具改**，禁止脚本批量替换。

典型形态 1（SafeIgnore 私有副本，7 个文件 + ExecutorHelpers 内部版）——每个文件把方法体（如 `TableService.cs:17` 附近）：

```csharp
        private static void SafeIgnore(Exception ex, string context)
        {
            Debug.WriteLine($"{context}: {ex.Message}");
        }
```

改为：

```csharp
        private static void SafeIgnore(Exception ex, string context)
        {
            DiagnosticLog.Write(context, ex);
        }
```

> 7 个副本分别位于：`TableService.cs`、`NumberingRefreshPipeline.cs`、`NumberingClearService.cs`、`NumberingScanService.cs`、`NumberingWriteService.cs`、`InsertionResultPresenter.cs`、`BatchInsertRunCoordinator.cs`；另有 `BatchInsertExecutorHelpers.cs` 内部版（其定义处 `Debug.WriteLine` 同样替换为 `DiagnosticLog.Write(context, ex)`）。若其中某文件 SafeIgnore 无 context 参数，调用 `DiagnosticLog.Write(ex)` 之外的签名（见下方补充），保持一致即可；实现细节以现场代码为准，改动目标 = 该文件不再出现错误路径 `Debug.WriteLine`。

典型形态 2（内联 catch，如 `ImageService.cs:205/268/288/511`、`WindowActivationService.cs:30/42`）：

```csharp
            catch (COMException ex)
            {
                Debug.WriteLine("恢复屏幕更新失败: " + ex.Message);
                ...
            }
```

改为：

```csharp
            catch (COMException ex)
            {
                DiagnosticLog.Write("恢复屏幕更新失败", ex);
                ...
            }
```

> **上下文失真同步修复（quality F3）**：凡 `try { app.ScreenUpdating = ...; } catch { SafeIgnore(ex, "表格操作失败"); }` 形态（`NumberingRefreshPipeline.cs:74/77/417-420/496-499/520-524/537-540/618-621`），上下文串一并改为准确描述，例如 `"恢复 ScreenUpdating 失败"`。

形态 3（纯消息，无异常）：`DiagnosticLog.Write("原消息文本");`。

允许保留 `Debug.WriteLine` 的唯一场景：非错误路径的调试信息（如 `BenchmarkLogService.cs:75` 的容错提示可不迁）；若无法判定，一律迁移并在提交说明中列明。

- [ ] **Step 5: 验证迁移完整（失败门禁）**

```powershell
Select-String -Path WordTools\Services\*.cs, WordTools\Services\BatchInsert\*.cs, WordTools\Services\Numbering\*.cs -Pattern 'Debug\.WriteLine' -Recurse
```
Expected: **0 命中**。若残留，逐处按 Step 4 规则处理后再查。

- [ ] **Step 6: 测试 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
git add WordTools/Services WordTools.Tests/DiagnosticLogTests.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj
git commit -m "fix: persist Release failure logs via DiagnosticLog"
```

**验收（B2）:** `[x]` 单测全绿（新增 3 用例）；`[x]` Services 三目录 `Debug.WriteLine` 0 命中；`[x]` 上下文失真点已改准确文案；`[x]` 默认路径落在 `%LocalApplicationData%\WordToolbox\logs\`（人工确认一次目录创建）。

### Task B3: 批量执行互斥 + 宿主关闭取消（BatchRunState）

**Files:**
- Create: `WordTools/Services/BatchRunState.cs`（新，完整代码见下）
- Modify: `WordTools/Services/EscapeKeyMonitor.cs`（ShouldCancel/Reset 附近）
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs:80-131`（Execute 加守卫）
- Modify: `WordTools/RibbonController.cs:58-68`（OnInsertPhotosClick / OnRefreshNumberingClick 加守卫）
- Modify: `WordTools/Ribbon.xml`（两个按钮加 getEnabled）
- Modify: `WordTools/ThisAddIn.cs`（回调 + 生命周期取消 + StateChanged 订阅）
- Modify: `WordTools/WordTools.csproj`、`WordTools.Tests/WordTools.Tests.csproj`（加入 BatchRunState.cs）
- Test: `WordTools.Tests/BatchRunStateTests.cs`、`WordTools.Tests/EscapeKeyMonitorTests.cs`（追加用例）

**Interfaces:**
- 产出：`WordTools.Services.BatchRunState`——`TryBegin()/End()/IsRunning/RequestCancel()/ClearCancellationRequest()/IsCancellationRequested/BusyMessage/StateChanged`。
- 依赖既有：`INotificationService.ShowInformation(string, string)`、`EscapeKeyMonitor.ShouldCancel(IProgressReporter)`、`Office.IRibbonUI.Invalidate()`。

- [ ] **Step 1: 写失败测试**

`WordTools.Tests/BatchRunStateTests.cs`：

```csharp
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class BatchRunStateTests
    {
        [Fact]
        public void TryBegin_FirstCall_SucceedsAndRaisesRunning()
        {
            bool raised = false;
            BatchRunState.StateChanged += () => raised = true;
            try
            {
                Assert.True(BatchRunState.TryBegin());
                Assert.True(BatchRunState.IsRunning);
                Assert.True(raised, "state change should be raised on begin");
            }
            finally
            {
                BatchRunState.End();
            }
        }

        [Fact]
        public void TryBegin_WhileRunning_ReturnsFalse()
        {
            Assert.True(BatchRunState.TryBegin());
            try
            {
                Assert.False(BatchRunState.TryBegin(), "second begin while running must be rejected");
            }
            finally
            {
                BatchRunState.End();
            }
            Assert.False(BatchRunState.IsRunning);
            Assert.True(BatchRunState.TryBegin(), "state must be reusable after End");
            BatchRunState.End();
        }

        [Fact]
        public void CancelRequest_FlowsThroughFlags()
        {
            BatchRunState.RequestCancel();
            Assert.True(BatchRunState.IsCancellationRequested);
            BatchRunState.ClearCancellationRequest();
            Assert.False(BatchRunState.IsCancellationRequested);
        }
    }
}
```

`Modify WordTools.Tests/EscapeKeyMonitorTests.cs` 追加：

```csharp
        [Fact]
        public void ShouldCancel_WhenGlobalCancelRequested_ReturnsTrue()
        {
            BatchRunState.RequestCancel();
            try
            {
                var monitor = new EscapeKeyMonitor(new FakeAppContext());
                Assert.True(monitor.ShouldCancel(null),
                    "global cancel request must cancel at the next per-file check");
                Assert.True(monitor.IsCancelled);
            }
            finally
            {
                BatchRunState.ClearCancellationRequest();
            }
        }
```

- [ ] **Step 2: 运行确认失败**

Run: `dotnet test WordTools.Tests --filter "FullyQualifiedName~BatchRunStateTests|FullyQualifiedName~EscapeKeyMonitorTests" --nologo`
Expected: FAIL（`BatchRunState` 类型不存在）。

- [ ] **Step 3: 实现 BatchRunState**

`Create WordTools/Services/BatchRunState.cs`：

```csharp
using System;

namespace WordTools.Services
{
    /// <summary>
    /// 进程级批量执行互斥与取消状态。
    /// 背景：Word 加载项单线程 + DoEvents 泵，批处理期间 Ribbon/自动化入口可被重入触发，
    /// 两轮任务会交错修改同一张表格；本类在入口处互斥（TryBegin 失败即提示返回）。
    /// 全部调用发生在 STA 主线程，普通 int 字段即安全；StateChanged 供 Ribbon 失效重查。
    /// </summary>
    public static class BatchRunState
    {
        public const string BusyMessage = "已有批量插图或编号刷新正在运行，请等待当前任务完成。";

        private static int _active;
        private static int _cancelRequested;

        public static bool IsRunning => _active != 0;

        public static bool IsCancellationRequested => _cancelRequested != 0;

        public static event Action StateChanged;

        public static bool TryBegin()
        {
            if (_active != 0)
            {
                return false;
            }

            _active = 1;
            StateChanged?.Invoke();
            return true;
        }

        public static void End()
        {
            if (_active == 0)
            {
                return;
            }

            _active = 0;
            StateChanged?.Invoke();
        }

        /// <summary>宿主开始关闭/断开时置位；下一次逐文件检查点（EscapeKeyMonitor.ShouldCancel）生效。</summary>
        public static void RequestCancel()
        {
            _cancelRequested = 1;
        }

        public static void ClearCancellationRequest()
        {
            _cancelRequested = 0;
        }
    }
}
```

csproj 两处同步加入 `BatchRunState.cs`（方式同 B2 Step 3 对 DiagnosticLog.cs 的操作；BatchRunState.cs 排在前，EscapeKeyMonitor.cs 之后即可）。

- [ ] **Step 4: EscapeKeyMonitor 接入全局取消**

`Modify WordTools/Services/EscapeKeyMonitor.cs`，在 `ShouldCancel` 中把：

```csharp
            if (_isCancelled) return true;

            if (progressReporter?.IsCancelled == true)
            {
                _isCancelled = true;
                return true;
            }
```

替换为：

```csharp
            if (_isCancelled) return true;

            if (progressReporter?.IsCancelled == true)
            {
                _isCancelled = true;
                return true;
            }

            if (BatchRunState.IsCancellationRequested)
            {
                _isCancelled = true;
                return true;
            }
```

（全局取消检查放在 ESC 键检查之前，保证测试确定性且宿主关闭时优先。）

- [ ] **Step 5: 批量插图入口加互斥**

`Modify WordTools/Services/InsertPhotosOrchestrator.cs:80-131`，将整个 `Execute(InsertPhotosRequest request, InsertPhotosExecutionServices services)` 方法体替换为：

```csharp
        public void Execute(InsertPhotosRequest request, InsertPhotosExecutionServices services)
        {
            if (request == null)
            {
                return;
            }

            if (!BatchRunState.TryBegin())
            {
                _notification.ShowInformation(BatchRunState.BusyMessage, "Word工具箱");
                return;
            }

            try
            {
                var appContext = new WordApplicationContext(_application);

                int totalFiles = request.Mode == InsertPhotosRequestMode.Folder
                    ? FileService.CountTotalImageFiles(
                        request.FolderPath,
                        request.IncludeRootImages,
                        request.IncludeSubFolderImages)
                    : (request.SelectedFiles?.Length ?? 0);

                services = services ?? CreateDefaultServices(totalFiles);

                var progressService = new ProgressService(
                    appContext,
                    services.ProgressReporter,
                    services.FailureDetailsPresenter,
                    services.NotificationService);

                if (request.Mode == InsertPhotosRequestMode.Folder)
                {
                    progressService.InsertPhotosWithProgress(
                        request.FolderPath,
                        request.MinHeight,
                        request.NeedDescription,
                        request.UseFileNameAsDescription,
                        request.UseFolderNameAsDescription,
                        request.IncludeRootImages,
                        request.IncludeSubFolderImages,
                        request.NeedAutoNumbering,
                        request.UseNativeNumbering,
                        request.NumberAlignment,
                        request.NumberPosition);
                    return;
                }

                progressService.InsertSelectedPhotosWithProgress(
                    request.SelectedFiles,
                    request.MinHeight,
                    request.NeedDescription,
                    request.UseFileNameAsDescription,
                    request.UseFolderNameAsDescription,
                    request.NeedAutoNumbering,
                    request.UseNativeNumbering,
                    request.NumberAlignment,
                    request.NumberPosition);
            }
            finally
            {
                BatchRunState.End();
            }
        }
```

同时给 `ExecuteDeferred`（:133-159）的 Timer Tick 开头加宿主关闭保护——把：

```csharp
                try
                {
                    Execute(request);
                }
```

替换为：

```csharp
                try
                {
                    if (BatchRunState.IsCancellationRequested)
                    {
                        return; // 宿主正在关闭，放弃本次延迟调度
                    }

                    Execute(request);
                }
```

- [ ] **Step 6: 编号刷新入口加互斥**

`Modify WordTools/RibbonController.cs:63-68`，将：

```csharp
        public void OnRefreshNumberingClick(Word.Application application)
        {
            var appContext = new WordApplicationContext(application);
            var numberingRefreshService = new NumberingRefreshService(appContext, _notification);
            numberingRefreshService.RefreshFromCurrentSelection();
        }
```

替换为：

```csharp
        public void OnRefreshNumberingClick(Word.Application application)
        {
            if (!BatchRunState.TryBegin())
            {
                _notification.ShowInformation(BatchRunState.BusyMessage, "Word工具箱");
                return;
            }

            try
            {
                var appContext = new WordApplicationContext(application);
                var numberingRefreshService = new NumberingRefreshService(appContext, _notification);
                numberingRefreshService.RefreshFromCurrentSelection();
            }
            finally
            {
                BatchRunState.End();
            }
        }
```

- [ ] **Step 7: Ribbon 运行期禁用两个按钮**

`Modify WordTools/Ribbon.xml`：
- `btnInsertPhotos`（:7）加属性 `getEnabled="GetInsertPhotosEnabled"`；
- `btnRefreshNumbering`（:15）加属性 `getEnabled="GetRefreshNumberingEnabled"`。

`Modify WordTools/ThisAddIn.cs`，在 `GetBenchmarkLoggingEnabled`（:140-143）之后追加：

```csharp
        public bool GetInsertPhotosEnabled(Office.IRibbonControl control)
        {
            return !BatchRunState.IsRunning;
        }

        public bool GetRefreshNumberingEnabled(Office.IRibbonControl control)
        {
            return !BatchRunState.IsRunning;
        }
```

`Modify WordTools/ThisAddIn.cs:119-123`，将 `Ribbon_Load` 替换为：

```csharp
        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbonUI = ribbonUI;
            _ribbonController.OnRibbonLoad(ribbonUI);
            BatchRunState.StateChanged -= OnBatchRunStateChanged;
            BatchRunState.StateChanged += OnBatchRunStateChanged;
        }

        private void OnBatchRunStateChanged()
        {
            InvalidateRibbon();
        }
```

- [ ] **Step 8: 生命周期取消与反订阅**

`Modify WordTools/ThisAddIn.cs:84-99`，将：

```csharp
        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref System.Array custom)
        {
            ThisAddIn_Shutdown(this, EventArgs.Empty);
        }
```

替换为：

```csharp
        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref System.Array custom)
        {
            BatchRunState.StateChanged -= OnBatchRunStateChanged;
            BatchRunState.RequestCancel();
            ThisAddIn_Shutdown(this, EventArgs.Empty);
        }
```

并将：

```csharp
        public void OnBeginShutdown(ref System.Array custom)
        {
        }
```

替换为：

```csharp
        public void OnBeginShutdown(ref System.Array custom)
        {
            // 通知运行中的批次在下一个逐文件检查点停止，避免 Word 退出期间继续改写文档。
            BatchRunState.RequestCancel();
        }
```

- [ ] **Step 9: 全量测试 + 期望层 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
cd automation; python -m pytest tests -v
git add WordTools/Services/BatchRunState.cs WordTools/Services/EscapeKeyMonitor.cs WordTools/Services/InsertPhotosOrchestrator.cs WordTools/RibbonController.cs WordTools/Ribbon.xml WordTools/ThisAddIn.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchRunStateTests.cs WordTools.Tests/EscapeKeyMonitorTests.cs
git commit -m "fix: guard batch insert/numbering against reentrant runs"
```

**验收（B3）:** `[x]` 单测新增 4 用例全绿；`[x]` 期望层 pytest 全绿；`[x]` Tests.cs 既有源码断言（RibbonController/Orchestrator 无 MessageBox 直调、ThisAddIn 委托 controller）仍绿；`[x]` `[人工]`（真机，Phase D 一起做）：大批量运行中点 Ribbon 两个按钮 → 按钮置灰（或点击弹"已有…运行"提示），第二次不产生第二进度窗；Word 关闭过程中批处理在文件边界停止不崩溃。

### Task B4: 移除产品代码中的 AC-UI-CANCEL 探针

**Files:**
- Modify: `WordTools/Services/InsertPhotosAutomationGate.cs`（partial；`GetCaseId` 所在文件，加常量与纯函数）
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs:161-179`（CreateDefaultServices 去分支）
- Test: `WordTools.Tests/InsertPhotosAutomationGateTests.cs`（追加 2 用例）

**Interfaces:**
- 产出：`InsertPhotosAutomationGate.UiCancelCaseId`（const string）、`InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount(string caseId)` → int。

- [ ] **Step 1: 写失败测试**

`Modify WordTools.Tests/InsertPhotosAutomationGateTests.cs` 追加：

```csharp
        [Fact]
        public void ResolveCancelAfterUpdateCount_UiCancelCase_ReturnsTwo()
        {
            Assert.Equal(2, WordTools.Services.InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount(
                WordTools.Services.InsertPhotosAutomationGate.UiCancelCaseId));
            Assert.Equal(2, WordTools.Services.InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount(
                WordTools.Services.InsertPhotosAutomationGate.UiCancelCaseId.ToLowerInvariant()));
        }

        [Fact]
        public void ResolveCancelAfterUpdateCount_OtherOrNull_ReturnsZero()
        {
            Assert.Equal(0, WordTools.Services.InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount(null));
            Assert.Equal(0, WordTools.Services.InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount("AC-OTHER"));
        }
```

- [ ] **Step 2: 运行确认失败**

Run: `dotnet test WordTools.Tests --filter FullyQualifiedName~InsertPhotosAutomationGateTests --nologo`
Expected: FAIL（成员不存在）。

- [ ] **Step 3: Gate 增加常量与纯函数**

在 `InsertPhotosAutomationGate.cs`（类体末尾、现有成员之后；`GetCaseId()` 已存在于该类）追加：

```csharp
        /// <summary>UI 自动化用例：窗体进度更新第 2 次后模拟用户取消。</summary>
        public const string UiCancelCaseId = "AC-UI-CANCEL";

        /// <summary>按用例 id 解析 UI 路径的自动取消计数；非该用例一律 0（不自动取消）。</summary>
        public static int ResolveCancelAfterUpdateCount(string caseId)
        {
            return string.Equals(caseId, UiCancelCaseId, StringComparison.OrdinalIgnoreCase) ? 2 : 0;
        }
```
（确认文件顶部已有 `using System;`，缺则补。）

- [ ] **Step 4: Orchestrator 去分支**

`Modify WordTools/Services/InsertPhotosOrchestrator.cs:161-179`，将整个 `CreateDefaultServices` 方法替换为：

```csharp
        private InsertPhotosExecutionServices CreateDefaultServices(int totalFiles)
        {
            var progressReporter = new ProgressFormAdapter(totalFiles)
            {
                CancelAfterUpdateCount = InsertPhotosAutomationGate.ResolveCancelAfterUpdateCount(
                    InsertPhotosAutomationGate.IsEnabled
                        ? InsertPhotosAutomationGate.GetCaseId()
                        : null)
            };

            return new InsertPhotosExecutionServices
            {
                ProgressReporter = progressReporter,
                NotificationService = _notification,
                FailureDetailsPresenter = new FailureDetailsFormAdapter()
            };
        }
```

- [ ] **Step 5: 全量测试 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
Select-String -Path WordTools\Services\InsertPhotosOrchestrator.cs -Pattern 'AC-UI-CANCEL|CancelAfterUpdateCount = 2'
# Expected: 无命中（探针只存在于 Gate 常量）
git add WordTools/Services/InsertPhotosAutomationGate.cs WordTools/Services/InsertPhotosOrchestrator.cs WordTools.Tests/InsertPhotosAutomationGateTests.cs
git commit -m "refactor: move UI-cancel case probe out of orchestrator"
```

**验收（B4）:** `[x]` 新增 2 用例绿；`[x]` `InsertPhotosOrchestrator.cs` 不含 `AC-UI-CANCEL`/魔法数 2；`[x]` AC-UI-CANCEL E2E 行为不变（真机矩阵 Phase D 复验 `[人工]`）。

---

# Phase C — 回归网与门禁（P1）

### Task C1: 测试工程改通配链接，获得 Services 全量编译覆盖

**Files:**
- Modify: `WordTools.Tests/WordTools.Tests.csproj`（ItemGroup 替换）

- [ ] **Step 1: 替换链接清单**

将 `WordTools.Tests.csproj:20-69` 整个 `<ItemGroup>`（48 条 `<Compile Include="..\WordTools\...">`）替换为：

```xml
  <ItemGroup>
    <!-- 生产 Services 全量链接（编译期覆盖：新增/搬移源文件无需再维护清单）。
         排除项原则：依赖 WinForms 宿主窗体/ThisAddIn 的类型不整体引入，按需显式链接。 -->
    <Compile Include="..\WordTools\Services\**\*.cs" LinkBase="Services" />
    <Compile Include="..\WordTools\Forms\FailureDetailsForm.cs" Link="Forms\FailureDetailsForm.cs" />
    <Compile Include="..\WordTools\Forms\InsertPhotosRequest.cs" Link="Forms\InsertPhotosRequest.cs" />
    <Compile Include="..\WordTools\Theme.cs" Link="Theme.cs" />
    <Compile Include="..\WordTools\UiToolkit.cs" Link="UiToolkit.cs" />
  </ItemGroup>
```

> 说明：通配后 `Forms/FailureDetailsForm.cs`、`Forms/InsertPhotosRequest.cs`、`Theme.cs`、`UiToolkit.cs` 是窗体依赖的必要显式项（原清单已含前两者；后两者视编译错误按需保留/删除）。主工程根文件（`ThisAddIn.cs`、`RibbonController.cs` 等）与 `Forms/InsertPhotosForm.cs`、`Forms/ProgressForm.cs` 不在范围（宿主耦合），维持现状。

- [ ] **Step 2: 编译并收敛残留错误（最多 3 轮）**

```powershell
dotnet build WordTools.Tests\WordTools.Tests.csproj --nologo
```
Expected: 成功。若报缺类型错误（某 Services 文件依赖未链接类型），按报错逐一补齐显式 `<Compile Include>`（优先补 `Services/Adapters/*.cs` 中缺失项；若牵连 WinForms 窗体则补窗体依赖链），每轮后重跑，最多 3 轮；仍失败则回退该依赖文件为排除并记录于提交说明（不得静默绕过）。

- [ ] **Step 3: 单测 + 提交**

```powershell
dotnet test WordTools.Tests --nologo
git add WordTools.Tests/WordTools.Tests.csproj
git commit -m "test: link all Services sources into unit test project"
```

**验收（C1）:** `[x]` csproj 中 `..\WordTools\Services` 的逐文件链接 ≤ 显式例外数（通配生效）；`[x]` `dotnet test` 全绿；`[x]` 任取 1 个此前未链接的 Services 文件（如 `TableService.cs`）确认现参与编译（临时在测试工程加 `Compile Include` 检查？不需要——链接后主工程已无遗漏，若有遗漏项请用以下命令核对：`dotnet build` 输出中该文件出现即说明参与编译）。

### Task C2: CI 版本防漂移门 + Word E2E 定时调度

**Files:**
- Modify: `.github/workflows/ci.yml`（dotnet-tests job 末尾加版本一致性步骤）
- Modify: `.github/workflows/integration.yml`（on 段加 schedule）

- [ ] **Step 1: 阅读 integration.yml 现状**

```powershell
Get-Content .github/workflows/integration.yml -TotalCount 20
```
（先读再改；以现场内容为锚点。）

- [ ] **Step 2: ci.yml 增加版本防漂移步骤**

`Modify .github/workflows/ci.yml`，在 `dotnet test` 步骤（:63-64）之后追加：

```yaml
      - name: Version drift guard
        shell: pwsh
        run: |
          $version = (Get-Content version.json -Raw | ConvertFrom-Json).version
          $checks = @(
            @{ File = 'WordTools/Properties/AssemblyInfo.cs'; Fragment = "[assembly: AssemblyInformationalVersion(`"$version`")]" },
            @{ File = 'Setup.iss'; Fragment = "MyAppVersion `"$version`"" },
            @{ File = 'WordTools/WordTools.csproj'; Fragment = "<ApplicationVersion>$version.0</ApplicationVersion>" }
          )
          $failed = $false
          foreach ($check in $checks) {
            $content = Get-Content $check.File -Raw
            if (-not $content.Contains($check.Fragment)) {
              Write-Error ("Version drift: {0} does not contain `"{1}`"" -f $check.File, $check.Fragment)
              $failed = $true
            }
          }
          if ($failed) { exit 1 }
          Write-Host "version.json $version is in sync across AssemblyInfo/Setup.iss/csproj"
```

- [ ] **Step 3: integration.yml 加定时触发**

`Modify .github/workflows/integration.yml` 的 `on:` 段，保留 `workflow_dispatch`，追加：

```yaml
  schedule:
    # 每工作日 01:45 UTC（北京时间 09:45）跑 Word E2E；需自托管 word-e2e runner 在线
    - cron: '45 1 * * 1-5'
```

- [ ] **Step 4: 提交**

```powershell
git add .github/workflows/ci.yml .github/workflows/integration.yml
git commit -m "ci: guard version drift and schedule Word E2E on weekdays"
```

**验收（C2）:** `[x]` YAML 语法有效（本地 `pwsh -Command "Get-Content ... | ConvertFrom-Yaml"` 不可用则跳过，推送后看 Actions）；`[x]` 本地模拟运行 guard 脚本片段通过（pwsh 内联执行同段逻辑 1 次）；`[x]` integration.yml 保留手动触发且新增 schedule；`[x]` 推送 main 后 ci.yml 全绿（`[人工]`，需推送权限）。

### Task C3: 矩阵报告加机器指纹与 git 提交（证据链加固）

**Files:**
- Modify: `automation/lib/report.py`
- Test: `automation/tests/test_report.py`（追加 1 用例）

- [ ] **Step 1: 写失败测试**

`Modify automation/tests/test_report.py` 追加：

```python
def test_report_embeds_runner_identity():
    report = MatrixReport("env_test")
    report.add_layer("host_probe", {"pass": True})
    payload = report.to_dict()
    assert "runner" in payload
    assert payload["runner"]["host"]
    assert isinstance(payload["runner"]["git_commit"], (str, type(None)))
```

Run: `python -m pytest tests/test_report.py -v`（在 automation/ 目录）
Expected: FAIL（`to_dict` 尚无 `runner` 字段）。

- [ ] **Step 2: report.py 加证据字段**

`Modify automation/lib/report.py`，把：

```python
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
```

替换为：

```python
import json
import socket
import platform
import subprocess
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Optional


def _git_commit() -> Optional[str]:
    """报告生成时的 git HEAD；非 git 环境返回 None。失败不阻断报告。"""
    try:
        result = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            capture_output=True,
            text=True,
            timeout=10,
        )
        if result.returncode == 0:
            return result.stdout.strip() or None
    except Exception:
        pass
    return None
```

并把 `to_dict` 方法（:15-21）替换为：

```python
    def to_dict(self) -> dict[str, Any]:
        return {
            "env_name": self.env_name,
            "generated_at_utc": datetime.now(timezone.utc).isoformat(),
            "runner": {
                "host": socket.gethostname(),
                "platform": platform.platform(),
                "git_commit": _git_commit(),
            },
            "pass": all(layer["payload"].get("pass", False) for layer in self.layers),
            "layers": self.layers,
        }
```

- [ ] **Step 3: 期望层全量回归 + 提交**

```powershell
cd automation
python -m pytest tests -v
git add automation/lib/report.py automation/tests/test_report.py
git commit -m "ci: embed runner identity and git commit in matrix reports"
```

**验收（C3）:** `[x]` test_report 新增用例绿；`[x]` 期望层全绿；`[x]` 历史坏报告（`automation/reports/word32_wps64`、`word64_wps32` 的 2026-09-01 双绿文件）在 Phase D 真机重跑后删除/覆盖（`[人工]`）。

---

# Phase D — v1.3.4 发布运行书（P0，门禁：Phase A+B+C 全部验收通过）

> `[人工]` = 需要真实 Word/WPS 宿主机（含管理员）；`[人工-远端]` = 需要 GitHub 推送权限。发布内容 = P0+P1 修复（GUID/签名/日志/互斥/探针/回归网）。P2（Phase E）不阻塞本版本。

- [ ] **Step 1: 分支与基线**

```powershell
git status --short   # 期望干净或仅剩本计划产生的已提交改动
git pull --ff-only
```

- [ ] **Step 2: bump 版本 1.3.3 → 1.3.4**

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sync-version.ps1 -Bump Patch
git status --short   # 期望 4 个文件被改：version.json / AssemblyInfo.cs / Setup.iss / WordTools.csproj
```
Expected: `version.json` 中 `"version": "1.3.4"`。

- [ ] **Step 3: 同步 README 版本引用与更新日志**

`Modify README.md`：
- `:35` 与 `:38`：`v1.3.3` / `WordToolbox_Setup_1.3.3_x64.exe` → `v1.3.4` / `WordToolbox_Setup_1.3.4_x64.exe`（注意 `:35` 同时写"当前 **v1.3.3**"）。
- `:112`："当前 **1.3.3**" → "当前 **1.3.4**"。
- `:126` 更新日志顶部插入：

```markdown
### v1.3.4

- 修复：全部替换模板/伪造 GUID（COM 类、工程、安装包 AppId、程序集）
- 修复：启用强名称签名（Key.snk 入库），消除 regasm /codebase 与未签名程序集的冲突
- 修复：Release 构建下故障日志落盘（%LocalAppData%\WordToolbox\logs\wordtools-error.log）
- 修复：批量插图/编号刷新互斥，防止运行中重入损坏表格；宿主关闭时批次在文件边界停止
- 修复：自动化取消用例（AC-UI-CANCEL）探针移出编排器
- 修复：批量内存清理 FullGcInterval 默认值下的除零
- 工程：单测工程通配链接全部 Services 源码；CI 版本防漂移门；Word E2E 工作日定时调度；矩阵报告含机器指纹与 git 提交
```

- [ ] **Step 4: 版本残留扫描**

```powershell
Select-String -Path README.md, INSTALLATION.md, version.json, Setup.iss, WordTools\Properties\AssemblyInfo.cs, WordTools\WordTools.csproj -Pattern '1\.3\.3'
```
Expected: README 更新日志历史条目内允许出现（v1.3.3 小节标题），其余位置（版本引用、同步文件）**0 命中**。

- [ ] **Step 5: 全量本地回归**

```powershell
dotnet test WordTools.Tests --nologo                     # xUnit 全绿
msbuild WordTools.sln /p:Configuration=Release /p:Platform="Any CPU" /v:minimal   # 主工程 Release 构建成功
cd automation; python -m pytest tests -v                  # 期望层全绿
$asm = [System.Reflection.AssemblyName]::GetAssemblyName("$PWD\..\WordTools\bin\Release\WordTools.dll")
$asm.FullName                                            # 含 1.3.4.0 与 PublicKeyToken
```
Run（back 到仓库根后）version drift guard 片段（C2 的 pwsh 逻辑）本地复跑 1 次，Expected: 输出 in sync。

- [ ] **Step 6: 提交版本准备**

```powershell
git add version.json WordTools/Properties/AssemblyInfo.cs Setup.iss WordTools/WordTools.csproj README.md
git commit -m "release: bump version to 1.3.4"
```

- [ ] **Step 7: `[人工]` 真机 E2E 全量回归（发布门禁）**

按 `docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md` 执行 L0–L4；至少包括：
- L1 register/verify：64 位 Word 机器管理员注册（`RegisterPlugin.bat`）→ `Installer.SupportMatrix.json` 校验逻辑全过；**特别确认强名称启用后 regasm /codebase 注册成功且 Word 可加载**（F-02 的终验）。
- L2 standard（headless）：`integration.yml` 手动 dispatch 或本地 `run_matrix_test.py` word64 变体（probe→register→verify→smoke→unregister→cleanup）全绿。
- L3 UI：批量插图大样本（≥200 张）运行中执行 B3 验收项（按钮置灰/重入拒绝/关闭 Word 中断）。
- L4 full（大批量/取消用例）：AC-UI-CANCEL 等 full 层用例（AC-UI-B04/B08/B11）在真机全绿（B4 行为不变的终验）。
- 结果归档：本轮**全部真机矩阵报告**用 C3 新格式生成（含 runner.host / git_commit），并**删除** `automation/reports/word32_wps64`、`word64_wps32` 下 2026-09-01 的旧双绿报告（无新报告前不得以旧报告支撑任何结论）；若本地无 Word32/WPS64 双宿主环境，则在 SupportMatrix 对应项标注 "pending 真机重跑" 而非引用旧报告。

- [ ] **Step 8: 重建安装包**

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build-installer.ps1   # Bump 保持 None（版本已是 1.3.4）
Get-ChildItem dist | Select-Object Name, Length
```
Expected: `dist\WordToolbox_Setup_1.3.4_x64.exe`、`dist\WordToolbox_Setup_1.3.4_x86.exe` 生成（x86 仍为"不支持提示"包）。

- [ ] **Step 9: 产物自检**

```powershell
Get-FileHash dist\WordToolbox_Setup_1.3.4_x64.exe -Algorithm SHA256
Select-String -Path dist\WordToolbox_Setup_1.3.4_x64.exe -Pattern 'WordToolbox' -Quiet   # 冒烟（可选）
```
Expected: 输出哈希（记入发布说明）。清理 dist 中 1.3.0–1.3.3 旧安装包（`Remove-Item dist\WordToolbox_Setup_1.3*.exe` 中非 1.3.4 者；如需留档先移走）。

- [ ] **Step 10: `[人工-远端]` 打 tag 并发 GitHub Release**

```powershell
git add -A
git commit -m "docs: record v1.3.4 E2E evidence and support matrix"   # 若 Step 7/9 有产物变更（如 SupportMatrix/报告）
git tag -a v1.3.4 -m "Word工具箱 v1.3.4"
git push origin main --tags
gh release create v1.3.4 dist\WordToolbox_Setup_1.3.4_x64.exe dist\WordToolbox_Setup_1.3.4_x86.exe `
  --title "Word工具箱 v1.3.4" --notes "见 README「更新日志」；x86 包仅用于展示暂不支持的位数提示。"
gh release view v1.3.4
```
Expected: Release 页面含两个资产与正确标题；`dist` 哈希与远端资产哈希一致（`gh release download v1.3.4` 后 `Get-FileHash` 对照）。

**验收（D / 发布退出条件）:** `[x]` version.json/AssemblyInfo/Setup.iss/csproj/README 全部 1.3.4；`[x]` Step 5 全绿；`[x]` Step 7 清单逐项有记录（机器+日期+报告文件）；`[x]` 新安装包强名称 DLL 且真机注册加载成功；`[x]` Release v1.3.4 资产哈希与本地一致；`[x]` 旧双绿报告已删除或标注 pending；`[x]` CI main 分支绿（含新 guard 步骤）。

---

# Phase E — P2 积压任务组（v1.3.5+，不含逐行代码）

> 每个任务组按「目标 → 涉及文件 → 改动要点 → 验收要点（可执行检查）」推进；进入开发时按 writing-plans 粒度再展开为带测试任务。**本阶段不阻塞 v1.3.4。**

| # | 目标（审计编号） | 涉及文件（已知锚点） | 验收要点 |
|---|---|---|---|
| E1 | 拆分 `RefreshTableNumberingWithResult` 巨型方法（F-10）：按注释阶段拆私有方法，消除 `goto`(:159) 与 13 层嵌套；行为不变 | `WordTools/Services/Numbering/NumberingRefreshPipeline.cs:34` 起 | 编译+单测全绿；文件单方法 ≤ 120 行；无 `goto`；编号 E2E 真机回归全绿 `[人工]`；为后续行为级单测铺路（F-04 残余） |
| E2 | `GetCellAvailability` 副作用移出查询（F-09）：删除/清空动作改名如 `PrepareCellForReuse` 独立暴露；与 `ImageService.ValidateCellForImage` 收敛为单一可用性判定 | `TableService.cs:59-128,54-57`、`ImageService.cs:77-177` | 全仓 grep `IsCellSuitableForImage` 调用点无预扫描用途；单测/源码断言绿；真机批量插图回归 |
| E3 | 请求流转收敛（F-12）：砍掉 ProgressService/RunCoordinator 11/9 位置参数转发链，Orchestrator 以下统一流转 `BatchInsertRequest` | `InsertPhotosOrchestrator.cs:98-130`、`ProgressService.cs:26-74`、`BatchInsertRunCoordinator.cs:45-105`、`BatchInsertPreflight.cs:8-65` | 编译绿；`BatchInsertRequest` 单一流转对象；新增选项仅需改 1 处映射 |
| E4 | COM 生命周期协作补全（F-13）：`Globals` 引用清理、双连接保护、运行中批次卸载提示 | `ThisAddIn.cs`、`ThisAddIn.Designer.cs` | 真机：禁用/启用加载项 2 次仍正常；退出无异常弹窗 `[人工]` |
| E5 | 注册单实现收敛（F-17）：`Setup.iss [Run]/[UninstallRun]` 与 `RegisterPlugin.ps1` 委托 `Installer.Core.ps1`；删除 3027-3036 失真状态 | `Setup.iss:80-88`、`RegisterPlugin.ps1:86-102`、`Installer.Core.ps1:3027-3036` | 安装/卸载真机全流程与手工注册结果一致 `[人工]`；状态自报与实际一致 |
| E6 | 安装器宿主检测与静默兼容（F-14）：InitializeSetup 检测 64 位 Word 存在性（ClickToRun/InstallRoot），不符 Return False；MsgBox 以 `not IsSilent()` 包裹；卸载检测 WINWORD | `Setup.iss:[Code]` 段 | x64 包在纯 32 位/WPS-only 机器拒绝安装 `[人工]`；`/VERYSILENT` 安装无弹窗卡死 |
| E7 | PIA 引用 NuGet 化（F-16）：`Microsoft.Office.Interop.Word`/`Office` 包替换 HintPath；保留 EmbedInteropTypes | `WordTools/WordTools.csproj:64-76` | 干净机器（无 GAC PIA）编译成功（CI windows-latest 即验证）；无 MSB3245 |
| E8 | NuGet 门扩全 + 覆盖率门禁（F-15）：gate 扫 sln 全部 6 工程；`dotnet test --collect` + 阈值；CI 上传 trx/junit | `ci.yml:44-64`、`automation/ps/Test-NuGetVulnerabilityGate.ps1:146-163` | 门覆盖 E2E 宿主工程；覆盖率报告进 artifact；阈值断裂即红 |
| E9 | Release 裁剪自动化钩子（F-26）：`Automation_*`/`GetComAddInAutomationService` 以 `#if DEBUG` 隔离（保留 COM 自动化接口声明兼容） | `ThisAddIn.cs:112-217` | Release DLL 反编译/反射无 `Automation_ExecuteFromConfig` 等公开方法（自动化门禁仍默认关闭双保险） |
| E10 | 死代码清理（F-21）：确认无引用后删除 `InsertImageToCell`/`BatchResizeImages`/`ConvertPointsToCM`（ImageService）与 TableNumberingService 5 个无调用门面方法 | `ImageService.cs:431,647,45`、`TableNumberingService.cs` | 编译绿（删除后无 broken reference）；git 历史可回溯 |
| E11 | 重复实现收敛（F-22）：`MapAlignment`（5 处、统一非法值默认）、`CellText.Normalize`（8 处）、`InsertionErrorClassifier.IsComBusy`（2 处）、JSON 转义/读写（3 处）单点化 | `NumberingRefreshPipeline.cs:56-58`、`ScanService/WriteService/ClearService`、`ImageService.cs:211-216`、`InsertionErrorClassifier.cs`、`InsertPhotosForm.cs:96-120`、`InsertPhotosAutomationGate.cs:84-118` | 每项收敛后单测绿；grep 重复模式计数下降至单点 |
| E12 | .bat 入口加固 + CI 供应链（F-23）：参数白名单/环境变量传递；actions pin commit SHA + Dependabot | `UnregisterPlugin.bat:48-60`、`RegisterPlugin.bat:46`、`.github/workflows/*` | 恶意参数用例返回非零且不执行注册（含 `'`/`"` 注入样本）；Dependabot 开启 |
| E13 | 文档漂移修复（F-18）：README 功能表补"调试与日志→日志设置"、刷新编号归"图片工具"组（`Ribbon.xml:6-47` 为准）；结构图 `Ribbon.cs`→`RibbonController.cs` 并标注 Services 4 子目录；AGENTS.md:57-58 失效引用删除或改指；`docs/specs/` 空目录收尾 | `README.md:7-11,82-108`、`AGENTS.md:57-58` | 文档与实际文件逐一对应（对照 glob）；README 表与 `Ribbon.xml` 一致 |
| E14 | 计划文档状态治理（F-19）：5 份 dated 计划加"已完成/部分完成/已归档"横幅（对照代码现实与 checkbox），或移 `archive/` | `docs/superpowers/plans/*.md` | 每份文档首行横幅；2026-08-23 文档补剩余 12 项或标注弃用 |
| E15 | gitignore 补齐 + 架构知识沉淀（F-20）：`.workpro/`、`.understand-anything/`、`.codex-patches/` 入 ignore（核对无已跟踪项）；从 `.qoder/repowiki/zh` 提炼 `docs/architecture.md` | `.gitignore`、`.qoder/repowiki/` | `git status` 对三目录无提示；`docs/architecture.md` 覆盖分层/生命周期/自动化走廊 |
| E16 | 根目录与输出目录清理（F-25）：物理删除 `plan-output.json`、`probe-output.json`、`msbuild_temp.exe`、`Theme.dll`、`nul`；`Output/` 归档或并入 `dist/`；README 结构图补 dist | 仓库根 | 根目录仅源文件+文档+脚本；README 无 Output 引用 |
| E17 | 命名与魔法数收敛（F-24）：实例 SCREAMING 字段（`InsertPhotosForm.cs:50-53`）改 const 或并入 Theme.Layout；`TextLight`/`TextSecondary` 合并；对齐 1/2/3 常量化；进度/DoEvents 间隔常量化；`WaitForUiSettle` 线程 hack 重写为等待循环 | `InsertPhotosForm.cs`、`Theme.cs:34-58`、`NumberingRefreshService.cs:114-123` | 编译+单测绿；无裸对齐魔法数 |
| E18 | 构建声明与 NGen 收尾（F-27）：评估移除 build.bat [6/6] NGen 步骤（安装器无 ngen 步骤=名不副实）或真在安装器实现；README/脚本声明同步 | `build.bat:126-137`、`Setup.iss` | 声明与实际一致；构建无需管理员（若移除 NGen） |

---

# 附录：验收要求总表（交付核对单）

> 用法：每行对应审计发现；"证据"列给出可执行检查。全部 P0/P1 行通过 = 允许进入 Phase D；D 行通过 = v1.3.4 可发布。

| 审计 | 修复任务 | 验收证据（命令/检查） | 状态 |
|---|---|---|---|
| F-01 | A 系列 + C2 + D | D Step 5/10 全绿；Release 资产含 8/23+ 修复；CI 无漂移 | ☐ |
| F-02 | A2 + D Step 7 | `sn -T`/AssemblyName 非 null token；真机 regasm /codebase 加载成功 `[人工]` | ☐ |
| F-03 | A1 | 5 文件 grep 旧 GUID = 0；`WordTools.reg` CLSID 为新值 | ☐ |
| F-04 | C1/C2 + E1 | Services 全量参与测试编译；integration.yml 含 schedule；E1 后流水线有行为级测试 | ☐ |
| F-05 | B2 | Services 三目录 `Debug.WriteLine` = 0；日志文件落盘（人工 1 次） | ☐ |
| F-06 | B3 | 单测 4 例绿；真机重入/置灰验证通过 `[人工]` | ☐ |
| F-07 | C3 + D Step 7 | 新报告含 runner.host/git_commit；旧双绿报告删除或 pending | ☐ |
| F-08 | B1 | 新 2 例绿；无未守卫 `% FullGcInterval` | ☐ |
| F-09..F-27 | E1..E18 | 各任务组验收要点逐项 ☐（v1.3.5+ 跟踪，不阻塞 v1.3.4） | ☐ |

**已知未决/风险（执行前确认）：**
1. regasm 对未签名 `/codebase` 的实际行为未在本计划内实机验证——A2 后按官方约束应已消除，终验在 D Step 7。
2. C1 通配链接可能触发依赖连锁编译错误；按 Step 2 的 3 轮收敛规则处理，若波及 WinForms 窗体依赖链（ProgressForm 等）需评估是否值得引入 `Forms/ProgressForm.cs` 链接。
3. Word E2E/nightly 依赖自托管 `word-e2e` runner 在线；schedule 触发不保证执行，`workflow_dispatch` 保留。
4. 本环境（受限沙箱）无法运行 dotnet/git/msbuild/pytest——计划中所有 Run 命令需在开发机执行；我的验收声明仅覆盖"文件已按计划修改"，运行类验收由执行者产出记录。

---

**执行交接（二选一，选定后按对应 skill 执行）：**

1. **Subagent-Driven（推荐）** — 每个 Task 派发独立 subagent（subagent-driven-development），任务间我审查，快迭代。
2. **Inline Execution** — 本会话按 executing-plans 批量执行，带检查点。
