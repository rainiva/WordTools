# WordTools 多入口、多真源与上帝模块治理修复执行计划（V2）

> **面向执行 Agent：** 必须使用 `subagent-driven-development`（推荐）或 `executing-plans` 按任务逐项执行；所有步骤使用复选框跟踪。任何任务只有在“新路径建立、调用方迁移、旧路径删除、证据通过”四项同时成立时才可关闭。

**目标：** 在保持 WordTools 现有可观察行为的前提下，消除配置保存伪成功和测试污染用户状态，完成注册、编号刷新、插图请求与运行生命周期的单入口/单权威收敛，并按变化原因拆解现存上帝模块。

**架构：** 采用“多适配入口 → 唯一应用用例 → 唯一领域决策 → 唯一写入端口”的收敛漏斗；每个迁移波次遵循“冻结、特征测试、建立新所有者、迁移调用方、删除旧实现、行为验收”。结构预算按单项单调下降，不允许以删除另一个模块来抵消当前模块增长。

**技术栈：** C# / .NET Framework 4.8 COM Add-in、xUnit `net8.0-windows`、Microsoft Office Interop Word、PowerShell、Inno Setup、pytest、多宿主自动化、CodeGraph。

## 全局约束

- 方法论权威：`C:\Users\coxte\Desktop\Other\多入口_多真源_上帝模块治理方法论.md`。
- 当前执行基线：`main`，`HEAD=194b0387e382374d2bb5de2dee04f25c380e76bd`；其上的配置与编号治理改动尚未提交，执行时必须先重新核对。
- 不覆盖、不回退用户既有改动；每次写入前重新读取目标文件和 `git status --short`。
- 含中文文件只允许精确补丁编辑；禁止 shell 整文件回写和依赖终端编码的替换。
- 先测试后实现；每个任务形成独立、可审查、可回滚的提交。
- 多物理入口允许存在，但不得复制校验、决策、写入、恢复、审计或错误映射。
- 每类事实只有一个权威源和一个规范写入边界；投影必须只读、可追溯、可重建。
- UI、COM Adapter、安装入口脚本不得拥有领域决策或直接写入实现。
- 结构预算逐项只能持平或下降；临时上升必须先登记 `EX-ARCH-*`，写明责任人、最晚删除版本和退出条件。
- 白名单、冻结上限和历史日志只是迁移工具，不是完成证据。
- 完成声明必须区分：当前源码构建、单元测试、结构测试、自动化、真实 Word、真实安装/卸载。
- 真实 HKCU、真实文档和 COM 注册测试必须隔离、可恢复、默认不污染用户环境。
- 默认单元测试、集成测试和 COM 自动化不得弹出插件窗体、MessageBox、风险确认框或进度窗；只允许在单独标记、明确授权的真实 UI 验收中显示界面。

---

## 1. 当前现场与证据等级

### 1.1 当前已确认事实

| 领域 | 当前值 | 结论 |
|---|---:|---|
| 注册写入入口 | 至少 5 | `Setup.iss`、`RegisterPlugin.ps1/.bat`、`Installer.Core.ps1`、`automation/scripts/register-release-noninteractive.ps1` 各自写入 |
| 编号刷新语义路径 | 3 | planner、Regex 快速路径、InlineShapes 回退 |
| `InsertPhotosRequest` 构造点 | 3 | 窗体 2、自动化 builder 1 |
| 非 Adapter Service → Forms 依赖 | 2 | orchestrator、automation builder |
| `InsertPhotosForm.cs` | 1394 行 | 配置、UI、自动化、验证、请求构造混合 |
| `BatchInsertRunCoordinator.cs` | 920 行 | 普通/续插生命周期重复 |
| `NumberingRefreshPipeline.cs` | 934 行 | 三套刷新语义与 COM 执行混合 |
| `TableService.cs` | 1018 行 | 查询、判定、结构写入、描述、编号混合 |
| `ImageService.cs` | 820 行 | 纯策略、COM 写入、清理、批处理混合 |
| `Installer.Core.ps1` | 4666 行 / 90 函数 | 探测、证据、决策、执行、记录混合 |

### 1.2 当前验证快照

- Visual Studio MSBuild Release：通过，0 警告、0 错误。
- 架构测试：13 通过、3 跳过；跳过项为 REG-001、NUM-REF、REQ-001。
- 全量 xUnit：一次为 554 通过、1 个焦点计时用例失败、3 跳过；该失败定向复跑通过，属于未消除的 flaky。
- 默认受限环境运行时，9 个测试因直接访问真实 HKCU 失败。
- 真实 Word 文档属性、真实编号刷新、真实安装/卸载尚未在本轮执行。

### 1.3 证据状态规则

| 状态 | 可支持的结论 |
|---|---|
| 当前源码重新构建并通过 | 可作为当前静态完成证据 |
| 当前源码测试通过但未构建 | 仅作诊断，不可宣称交付完成 |
| 历史日志通过 | 只能说明历史运行 |
| 结构测试 Skip | 对应治理项未完成 |
| 真实 Word/安装未执行 | 不得宣称用户路径或部署路径完成 |

---

## 2. 架构不变量

- **INV-ENTRY：** 批量插图、编号刷新、注册/卸载各只有一个规范业务用例。
- **INV-SOURCE：** 用户设置、文档设置、会话设置、日志有效状态、编号策略、版本与注册元数据分别只有一个最终裁决者。
- **INV-WRITER：** HKCU 设置、文档属性、COM/Office Addins 注册分别只有一个规范写入器。
- **INV-RESULT：** 外部写入失败必须进入结构化结果或抛出可识别异常，禁止日志后伪报成功。
- **INV-OWNER：** 请求构造、编号计划、运行生命周期、表格结构写入、图片 COM 写入各有唯一所有者。
- **INV-DEPENDENCY：** 应用/领域代码不依赖 `WordTools.Forms`、具体注册表、Word COM 或入口脚本。
- **INV-TEST-ISOLATION：** 默认单元测试不得写生产 HKCU、真实文档或系统 COM 注册。
- **INV-TEST-HEADLESS：** 默认测试与自动化不得显示插件 UI；UI 验收必须使用独立命令、明确标记并由用户授权。
- **INV-MIGRATION：** 兼容层必须登记调用方、删除条件和最晚删除版本；迁移以旧实现物理删除结束。
- **INV-RATCHET：** 每个结构指标独立持平或下降；禁止跨模块抵消。
- **INV-EVIDENCE：** 代码、结构、动态、文档和真实宿主证据分层记录，互不替代。

---

## 3. 权威登记目标

| 概念 | 唯一权威/所有者 | 唯一写入者 | 允许的适配器/投影 | 禁止项 |
|---|---|---|---|---|
| 插图用户默认 | `RegistryInsertPhotosSettingsStore` | 同左 | `InsertPhotosSettingsService` | UI/测试直接写生产键 |
| 插图文档设置 | `WordDocumentInsertPhotosSettingsStore` | 同左 | `InsertPhotosSettingsService` | Form 直接访问 CustomDocumentProperties |
| 会话布局 | `InsertPhotosSessionSettingsStore` | 同左 | `InsertPhotosSettingsService` | 注册表副本 |
| 设置保存结果 | `InsertPhotosSettingsService` | 各 store 返回真实失败 | Form presenter | 吞异常后 `Ok=true` |
| 日志有效状态 | `LoggingOptionsStateController` | `LoggingSettingsService` | Ribbon/自动化只读归一投影 | 暴露未归一原始组合 |
| 编号选项 | `NumberingOptionsPolicy` | 不适用 | UI、自动化、执行器 | 第二套 native/position 规则 |
| 编号刷新 | `NumberingRefreshUseCase` + `NumberingRefreshPlanner` | `WordNumberingPlanExecutor` | Ribbon/自动化 Adapter | Regex/InlineShapes 独立决策 |
| 插图请求 | `InsertPhotosRequestFactory` | 同左 | Form/自动化输入 Adapter | Form 内 `new InsertPhotosRequest` |
| 批量运行生命周期 | `BatchInsertRunSession` | 同左 | normal/continuation mode executor | 两套准备/风险/恢复/审计流程 |
| 注册计划与元数据 | `WordTools.Registration` 模块 | `Registration.Execution.ps1` | iss/ps1/bat/core 参数 Adapter | 入口脚本直接 RegAsm/写 Addins |
| 版本 | `version.json` | `sync-version.ps1` | AssemblyInfo/Setup 投影 | 手工维护第二版本值 |

---

## 4. 文件与模块目标图

### 新增或最终保留的聚焦文件

- `WordTools/Services/Settings/SettingsWriteException.cs`：外部设置写失败的结构化异常。
- `WordTools/Services/Settings/IRegistryValueStore.cs`：注册表键值读写端口。
- `WordTools/Services/Settings/CurrentUserRegistryValueStore.cs`：生产 HKCU 适配器，路径由构造参数明确给出。
- `WordTools/Services/Settings/InsertPhotosSettingsPresenter.cs`：Form 设置加载/保存编排，不读取控件。
- `WordTools.Tests/TestInfrastructure/InMemoryRegistryValueStore.cs`：默认测试的隔离注册表替身。
- `WordTools.Tests/TestInfrastructure/RegistryIntegrationFactAttribute.cs`：显式开启真实 HKCU 集成测试。
- `WordTools.Tests/TestInfrastructure/ThrowingUiTestAdapters.cs`：测试中任何意外 UI 调用立即失败。
- `installer/Registration/Registration.Metadata.ps1`：ProgID、名称、描述、注册表值的唯一数据定义。
- `installer/Registration/Registration.Plan.ps1`：纯计划生成，无系统写入。
- `installer/Registration/Registration.Execution.ps1`：唯一 RegAsm/注册表写入实现。
- `WordTools/Services/Numbering/NumberingRefreshUseCase.cs`：编号刷新唯一应用入口。
- `WordTools/Services/Numbering/WordNumberingSnapshotReader.cs`：Word COM → 纯快照。
- `WordTools/Services/Numbering/WordNumberingPlanExecutor.cs`：计划 → Word COM 操作。
- `WordTools/Services/InsertPhotos/InsertPhotosInput.cs`：物理入口产生的纯输入 DTO。
- `WordTools/Services/InsertPhotos/InsertPhotosRequest.cs`：脱离 Forms 的请求合同。
- `WordTools/Services/InsertPhotos/InsertPhotosRequestFactory.cs`：三个物理入口的唯一构造规则。
- `WordTools/Services/BatchInsert/BatchInsertRunSession.cs`：共同生命周期与恢复/审计边界。
- `WordTools/Services/BatchInsert/BatchInsertRunResult.cs`：运行生命周期唯一结果合同。
- `WordTools/Services/BatchInsert/BatchInsertModeExecution.cs`：普通/续插的差异策略合同。
- `WordTools/Services/Tables/*`：查询、判定、结构、描述四个变化轴。
- `WordTools/Services/Images/*`：尺寸策略、单元格写入、批处理三个变化轴。
- `installer/Discovery/*`、`installer/Evidence/*`、`installer/Decision/*`：从 `Installer.Core.ps1` 迁出的只读职责。

### 必须删除或降为纯适配器的旧实现

- 删除 `WordTools/Services/Numbering/NumberingRefreshPipeline.cs`。
- 删除 Forms 命名空间中的请求合同及三个分散构造点。
- `BatchInsertRunCoordinator` 降为不超过 350 行的用例门面，或在无外部依赖时删除。
- `TableService` 降为不超过 250 行、无分支/循环/COM 写入的到期兼容门面。
- `ImageService` 降为不超过 200 行、无领域分支/循环/COM 写入的到期兼容门面。
- `Setup.iss`、`RegisterPlugin.ps1/.bat`、`Installer.Core.ps1`、`automation/scripts/register-release-noninteractive.ps1` 不再包含注册写原语。

---

## 5. 结构预算与闸门

| 指标 | 当前 | 下一闸门 | 最终目标 |
|---|---:|---:|---:|
| 注册写入入口 | 至少 5 | 1 | 1 |
| 编号刷新语义路径 | 3 | 1 | 1 |
| 请求构造点 | 3 | 1 | 1 |
| 非 Adapter Service → Forms | 2 | 0 | 0 |
| `InsertPhotosForm` | 1394 | ≤1391，禁止再放宽（Task 9 实测 **1187**，棘轮已下调） | **判据改定（2026-09-26 裁决 A）**：视图适配器职责达标（只剩布局/控件同步/事件转发）+ 依赖方向达标 + 旧路径物理删除 + 地板值棘轮 1187；原「≤550」硬数字撤销（仅 `#region Layout` 就 551 行，与「布局留在视图文件」互斥） |
| `BatchInsertRunCoordinator` | 920 | ≤700 | ≤350 |
| `NumberingRefreshPipeline` | 934 | 删除 | 删除 |
| `TableService` | 1018 | ≤750 | ≤250/删除 |
| `ImageService` | 820 | ≤600 | ≤200/删除 |
| `Installer.Core.ps1` | 4666 | ≤3200 | ≤1800，且无注册写入 |
| 最终目标结构测试 Skip | 3 | 每波只减不增 | 0 |

任何指标上升或 Skip 增加时，本波次 No-Go；不得修改阈值使测试转绿。

---

## 6. 分阶段执行任务

### Task 0：只读锁定现场与原子提交边界

**文件：**
- 修改：`docs/architecture/wordtools-governance-baseline.md`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**产出：** 当前分支、HEAD、工作树、编译输入、CodeGraph 状态、测试快照，以及“配置波次”和“编号波次”的精确文件归属。Task 0 不修改生产代码，不尝试把共享依赖拆成不可构建的小提交。

- [x] **步骤 1：记录实时现场**

```powershell
git status --short
git rev-parse --abbrev-ref HEAD
git rev-parse HEAD
codegraph explore "current WordTools entry authority writer and god module topology"
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~Architecture
```

- [x] **步骤 2：从两个 `.csproj` 建立真实编译输入清单**

配置波次必须包含全部 `Services/Settings/*`、`WordToolsRuntime`、五个生产调用方、`ConfigService` 删除、替代测试及对应项目项；编号波次必须包含 `NumberingOptionsPolicy`、所有生产调用方、旧 policy 删除、替代测试及对应项目项。

- [x] **步骤 3：记录而不美化冲突证据**

把当前受限环境 HKCU 失败、真实环境 flaky、3 个结构 Skip、Form 预算违规和至少 5 个注册 writer 写入基线；历史“555 通过”只保留为历史记录。

- [x] **步骤 4：提交文档基线**

```powershell
git add docs/architecture/wordtools-governance-baseline.md docs/architecture/architecture-migration-ledger.md docs/superpowers/plans/2026-09-25-architecture-convergence-remediation-v2.md
git commit -m "docs(architecture): refresh convergence execution baseline"
```

### Task 1：原子完成配置、日志与测试隔离波次

**文件：**
- 修改：`WordTools/Services/Settings/IInsertPhotosUserSettingsStore.cs`
- 修改：`WordTools/Services/Settings/IInsertPhotosDocumentSettingsStore.cs`
- 修改：`WordTools/Services/Settings/IInsertPhotosSessionSettingsStore.cs`
- 修改：`WordTools/Services/Settings/ILoggingSettingsStore.cs`
- 修改：`WordTools/Services/Settings/InsertPhotosSettingsSnapshot.cs`
- 修改：`WordTools/Services/Settings/InsertPhotosSettingsResolver.cs`
- 修改：`WordTools/Services/Settings/InsertPhotosSessionSettingsStore.cs`
- 修改：`WordTools/Services/Settings/InsertPhotosSettingsService.cs`
- 修改：`WordTools/Services/Settings/RegistryInsertPhotosSettingsStore.cs`
- 修改：`WordTools/Services/Settings/WordDocumentInsertPhotosSettingsStore.cs`
- 修改：`WordTools/Services/Settings/LoggingSettingsService.cs`
- 修改：`WordTools/Services/Settings/RegistryLoggingSettingsStore.cs`
- 新建：`WordTools/Services/Settings/IRegistryValueStore.cs`
- 新建：`WordTools/Services/Settings/CurrentUserRegistryValueStore.cs`
- 新建：`WordTools/Services/Settings/SettingsWriteException.cs`
- 新建：`WordTools/Services/Settings/InsertPhotosSettingsCommandMapper.cs`
- 新建/修改：`WordTools/WordToolsRuntime.cs`
- 修改：`WordTools/Forms/InsertPhotosForm.cs`
- 修改：`WordTools/RibbonController.cs`
- 修改：`WordTools/ThisAddIn.cs`
- 修改：`WordTools/Services/InsertionResultPresenter.cs`
- 修改：`WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- 删除：`WordTools/Services/ConfigService.cs`
- 删除：三个 `ConfigService*Tests.cs`
- 新建/修改：全部 `InsertPhotosSettings*Tests.cs`、`LoggingSettingsServiceTests.cs`、`RegistryInsertPhotosSettingsStoreTests.cs`、`InsertPhotosSessionSettingsStoreTests.cs`
- 修改：`automation/dotnet/RibbonAuxE2E/LoggingRegistryReader.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**产出：** 配置迁移形成一个可独立构建的提交；默认测试不写生产 HKCU、不显示插件 UI；写失败不伪报成功；日志只有一个有效状态投影；`ConfigService` 物理删除。

- [x] **步骤 1：先写四组 RED 合同**

```csharp
[Fact]
public void SaveEffective_reports_user_store_failure_without_incrementing_user_writes()
{
    var service = new InsertPhotosSettingsService(
        new ThrowingUserStore(new InvalidOperationException("registry denied")),
        new FakeDocStore(),
        new FakeSessionStore());
    var result = service.SaveEffective(null, ValidCommand());
    Assert.False(result.Ok);
    Assert.Equal(0, result.UserWrites);
    Assert.Contains(result.Errors, e => e.Contains("registry denied"));
}

[Fact]
public void Effective_logging_state_disables_benchmark_when_detailed_is_false()
{
    var store = new FakeLoggingStore(false, true);
    var state = new LoggingSettingsService(store).GetEffectiveState();
    Assert.False(state.DetailedLoggingEnabled);
    Assert.False(state.BenchmarkLoggingEnabled);
}
```

另两组合同：默认 registry store 测试只使用内存端口；RibbonAux E2E 能恢复“键原本不存在、原始类型、原始值”，而不是一律恢复为布尔 False。

- [x] **步骤 2：建立可注入注册表端口**

```csharp
internal interface IRegistryValueStore
{
    object Read(string name, object fallback);
    void Write(string name, object value, RegistryValueKind kind);
}

internal sealed class RegistryValueSnapshot
{
    internal bool Exists { get; set; }
    internal object Value { get; set; }
    internal RegistryValueKind Kind { get; set; }
}
```

单元测试使用内存实现；显式 HKCU 集成测试使用 `Software\WordTools\Tests\<run-id>`。RibbonAux 必须在 `finally` 中按 snapshot 精确恢复：原键不存在则删除，存在则恢复原值与原类型。

- [x] **步骤 3：让写失败进入用例结果**

```csharp
public sealed class SettingsWriteException : Exception
{
    public string Scope { get; }
    public string Key { get; }
    public SettingsWriteException(string scope, string key, Exception inner)
        : base($"{scope} setting write failed: {key}", inner)
    {
        Scope = scope;
        Key = key;
    }
}
```

所有 writer 禁止捕获后只写 Debug；`SaveEffective` 只在真实成功后递增计数。Form 必须检查 `InsertPhotosSaveResult.Ok` 并通过注入的 notification port 返回错误；自动化/测试路径使用无界面 notification fake。

- [x] **步骤 4：统一日志有效投影**

```csharp
public LoggingOptionsState GetEffectiveState()
{
    var stored = _store.Load();
    return LoggingOptionsStateController.Normalize(
        stored.DetailedLoggingEnabled,
        stored.BenchmarkLoggingEnabled);
}
```

Ribbon pressed 状态、自动化 JSON、详细日志和 benchmark 写入均使用该投影；原始 `Load()` 仅限迁移诊断。

- [x] **步骤 5：降低 Form 而不是提高预算**

`InsertPhotosSettingsCommandMapper` 接收纯 state 并生成保存命令；从 Form 删除命令字段映射，使编译输入行数 `<=1391`。不得把 ceiling 提高到 1395，也不得用删除 ConfigService 抵消 Form 增长。

- [x] **步骤 6：验证整个配置波次**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~InsertPhotosSettings|FullyQualifiedName~Logging|FullyQualifiedName~Registry|FullyQualifiedName~Architecture"
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools.sln /t:Build /p:Configuration=Release /m /p:UseSharedCompilation=false
rg -n "ConfigService" WordTools WordTools.Tests
```

预期：默认测试不要求 HKCU 权限、不弹 UI；生产源码无 `ConfigService`；Release 构建通过；配置相关结构测试执行且通过。

- [x] **步骤 7：提交完整、可构建的配置波次**

```powershell
git add WordTools/Services/Settings WordTools/WordToolsRuntime.cs WordTools/Forms/InsertPhotosForm.cs WordTools/RibbonController.cs WordTools/ThisAddIn.cs WordTools/Services/InsertionResultPresenter.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/ConfigService.cs WordTools.Tests/ConfigServiceImagesPerRowTests.cs WordTools.Tests/ConfigServiceNativeNumberingTests.cs WordTools.Tests/ConfigServiceRemoveFilenameNumberPrefixTests.cs WordTools.Tests/InsertPhotosSessionSettingsStoreTests.cs WordTools.Tests/InsertPhotosSettingsContractTests.cs WordTools.Tests/InsertPhotosSettingsResolverTests.cs WordTools.Tests/LoggingSettingsServiceTests.cs WordTools.Tests/RegistryInsertPhotosSettingsStoreTests.cs WordTools.Tests/SettingsWriteFailureTests.cs automation/dotnet/RibbonAuxE2E/LoggingRegistryReader.cs docs/architecture
git add -p WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj
git commit -m "refactor(settings): establish truthful isolated authorities"
```

提交前必须用 `git diff --cached --name-status` 确认编号 policy 文件未进入本提交。

### Task 2：固化编号选项单一策略并独立提交

**文件：**
- 修改：`WordTools/Services/Numbering/NumberingOptionsPolicy.cs`
- 修改：`WordTools/Services/BatchInsert/BatchInsertOptions.cs`
- 修改：`WordTools/Services/InsertPhotosNumberingUiState.cs`
- 修改：`WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- 修改：`WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs`
- 修改：`WordTools.Tests/NumberingOptionsPolicyTests.cs`
- 修改：`WordTools.Tests/BatchInsertOptionsTests.cs`

**接口：**
- 产出：`NumberingOptionsPolicy.Normalize(bool useNative, int alignment, int position)` 为唯一决策。

- [x] **步骤 1：补齐入口等价测试**

同一输入必须在 UI state、automation builder、`BatchInsertOptions.Create` 得到完全相同的 alignment/position/normalization 标记；覆盖范围越界和 `native => before-description`。

- [x] **步骤 2：验证旧策略物理删除**

```powershell
rg -n "NativeNumberingPolicy" WordTools WordTools.Tests
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~NumberingOptionsPolicy|FullyQualifiedName~BatchInsertOptions|FullyQualifiedName~Architecture"
```

预期：生产代码零旧策略引用；结构测试 NUM-OPT 为执行态且通过。

- [x] **步骤 3：独立提交编号策略波次**

```powershell
git add WordTools/Services/Numbering/NumberingOptionsPolicy.cs WordTools/Services/BatchInsert/BatchInsertOptions.cs WordTools/Services/InsertPhotosNumberingUiState.cs WordTools/Services/InsertPhotosAutomationRequestBuilder.cs WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs WordTools.Tests/NumberingOptionsPolicyTests.cs WordTools.Tests/BatchInsertOptionsTests.cs WordTools.Tests/TableNumberingNativeWriteTests.cs
git add -p WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj
git commit -m "refactor(numbering): centralize option normalization"
```

### Task 3：建立默认无界面测试门禁

**文件：**
- 新建：`WordTools.Tests/TestInfrastructure/ThrowingUiTestAdapters.cs`
- 新建：`WordTools.Tests/TestInfrastructure/PluginUiFactAttribute.cs`
- 新建：`WordTools.Tests/NoUnexpectedPluginUiTests.cs`
- 修改：`WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs`
- 修改：`WordTools.Tests/InsertPhotosFormLayoutTests.cs`
- 修改：`WordTools/Services/InsertPhotosExecutionServices.cs`
- 修改：`automation/dotnet/RibbonAuxE2E/Program.cs`
- 修改：`automation/dotnet/RibbonAuxE2E/R02AboutRunner.cs`
- 修改：`automation/lib/e2e_tiers.py`
- 修改：`automation/tests/test_e2e_tiers.py`
- 修改：`automation/pytest.ini`

**产出：** 默认自动化只走 COM/headless 方法；任何 MessageBox、Form、进度窗或风险确认调用立即令测试失败。R02 About 等必须显示 UI 的案例移入显式 UI 分组，不进入默认命令。

- [x] **步骤 1：提供抛错 UI 适配器**

```csharp
internal sealed class ThrowingNotificationService : INotificationService
{
    public void ShowInfo(string message, string title) => throw Unexpected("Info", title);
    public void ShowWarning(string message, string title) => throw Unexpected("Warning", title);
    public void ShowError(string message, string title) => throw Unexpected("Error", title);
    private static Exception Unexpected(string kind, string title) =>
        new InvalidOperationException($"Unexpected plugin UI: {kind}/{title}");
}
```

同类 fake 覆盖 progress、failure details 和 risk confirmation；需要确认的测试必须预设返回值，不打开对话框。

真实调用 `Form.Show()` / `ShowDialog()` 的测试使用显式环境闸门，默认全量 xUnit 不创建顶层窗口：

```csharp
internal sealed class PluginUiFactAttribute : FactAttribute
{
    public PluginUiFactAttribute()
    {
        if (!string.Equals(
            Environment.GetEnvironmentVariable("WORDTOOLS_UI_TESTS"),
            "1",
            StringComparison.Ordinal))
        {
            Skip = "Set WORDTOOLS_UI_TESTS=1 to run visible plugin UI tests.";
        }
    }
}
```

`BatchInsertRiskConfirmationDialogLayoutTests` 与 `InsertPhotosFormLayoutTests` 中显示真实窗体的用例改用 `[PluginUiFact]`；不显示窗体的纯状态/测量断言继续作为默认测试执行。

- [x] **步骤 2：把 UI 案例与默认自动化分开**

默认 RibbonAux 命令只运行 R01 等 COM/headless 案例；R02 About 从 `RIBBON_STANDARD` 移出并归入现有 `ui_integration` 标记，使用 `--include-ui` 或独立命令，且执行前输出“将显示 Word/插件窗口”。禁止新增与现有 marker 重复的 `real_ui` 标记。

- [x] **步骤 3：验证默认命令无 UI 并提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~NoUnexpectedPluginUiTests
python -m pytest automation/tests -q -m "not ui_integration"
git add WordTools.Tests/TestInfrastructure/ThrowingUiTestAdapters.cs WordTools.Tests/TestInfrastructure/PluginUiFactAttribute.cs WordTools.Tests/NoUnexpectedPluginUiTests.cs WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs WordTools.Tests/InsertPhotosFormLayoutTests.cs WordTools/Services/InsertPhotosExecutionServices.cs automation/dotnet/RibbonAuxE2E automation/lib/e2e_tiers.py automation/tests/test_e2e_tiers.py automation/pytest.ini
git commit -m "test(automation): keep default validation headless"
```

### Task 4：为全部注册/卸载入口建立无副作用特征集

**文件：**
- 新建：`automation/tests/test_registration_contract.py`
- 新建：`installer/Registration/Registration.Contract.ps1`
- 修改：`WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**接口：**
- 产出：纯 `RegistrationPlan`，字段固定为 `Operation`、`Host`、`Bitness`、`RegAsmPath`、`DllPath`、`RegistryPath`、`Values`。

- [x] **步骤 1：锁定至少五个入口的当前计划差异**

测试扫描整个仓库的真实脚本输入，而不是固定四文件白名单。至少覆盖 `Setup.iss`、`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`Installer.Core.ps1`、`automation/scripts/register-release-noninteractive.ps1`，比较 Word x86/x64 的 ProgID、FriendlyName、Description、LoadBehavior、CommandLineSafe、RegAsm 参数、卸载目标；现有中文/英文元数据差异应作为 RED 证据。

- [x] **步骤 2：运行特征测试确认 RED**

```powershell
python -m pytest automation/tests/test_registration_contract.py -q
```

预期：至少因 FriendlyName/Description 或入口计划结构不一致失败。

- [x] **步骤 3：提交纯特征测试**

```powershell
git add automation/tests/test_registration_contract.py installer/Registration/Registration.Contract.ps1 docs/architecture
git commit -m "test(installer): characterize registration entrypoints"
```

### Task 5：建立唯一注册执行器并删除全部旁路写入

**文件：**
- 新建：`installer/Registration/Registration.Metadata.ps1`
- 新建：`installer/Registration/Registration.Plan.ps1`
- 新建：`installer/Registration/Registration.Execution.ps1`
- 新建：`installer/Registration/Invoke-WordToolsRegistration.ps1`
- 修改：`Setup.iss`
- 修改：`RegisterPlugin.ps1`
- 修改：`RegisterPlugin.bat`
- 修改：`Installer.Core.ps1`
- 修改：`automation/scripts/register-release-noninteractive.ps1`
- 修改：`automation/tests/test_registration_contract.py`
- 修改：`WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`

**接口：**
- 产出：`New-WordToolsRegistrationPlan` 为纯函数。
- 产出：`Invoke-WordToolsRegistrationPlan` 是唯一允许调用 RegAsm/写 Office Addins 的函数。

- [x] **步骤 1：实现唯一元数据和计划函数**

```powershell
function New-WordToolsRegistrationPlan {
    param(
        [ValidateSet('Register','Unregister')] [string] $Operation,
        [ValidateSet('Word','Wps')] [string] $Host,
        [ValidateSet('x86','x64')] [string] $Bitness,
        [string] $DllPath
    )
    # 返回固定形状的 PSCustomObject；本函数不得调用 RegAsm 或注册表写 API。
}
```

元数据只在 `Registration.Metadata.ps1` 定义一次，所有入口只传 Operation/Host/Bitness/DllPath。

- [x] **步骤 2：实现唯一执行函数**

```powershell
function Invoke-WordToolsRegistrationPlan {
    param([Parameter(Mandatory)] $Plan, [switch] $PreviewOnly)
    # PreviewOnly 返回命令与写入清单；Live 模式执行并返回逐步骤结果。
}
```

执行结果必须包含每个 RegAsm/注册表步骤的成功、失败和回滚状态；不允许捕获后返回伪成功。

- [x] **步骤 3：提供所有入口都能调用的稳定 CLI 适配器**

```powershell
param(
    [ValidateSet('Register','Unregister')] [string] $Operation,
    [ValidateSet('Word','Wps')] [string] $Host,
    [ValidateSet('x86','x64')] [string] $Bitness,
    [Parameter(Mandatory)] [string] $DllPath,
    [switch] $PreviewOnly
)
```

`Invoke-WordToolsRegistration.ps1` 只加载 Metadata/Plan/Execution 并调用唯一执行函数。`Setup.iss` 必须把 Registration 脚本作为安装资源打包，并用显式 `powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File ...` 调用该 CLI；安装与卸载参数都进入同一计划器。

- [x] **步骤 4：把全部旧入口降为纯参数适配器并删除旧函数**

删除五个已知入口及全仓扫描发现的其它入口中的 `RegAsm.exe`、`reg add`、`New-ItemProperty`、Office Addins 写入逻辑；`Installer.Core.ps1` 删除 `Invoke-RegAsm32/64` 和注册表写函数的旧实现。automation 注册脚本只负责定位 release DLL 和传参，不得保留自己的写逻辑。

- [x] **步骤 5：把结构测试改为全仓扫描并启用 REG-001**

扫描集合必须来自仓库脚本文件清单，排除 `bin/obj/.git` 和文档，不得再使用固定 `entryFiles` 数组；唯一允许项是 `installer/Registration/Registration.Execution.ps1`。

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~Architecture
python -m pytest automation/tests/test_registration_contract.py -q
```

预期：注册写入入口=1，REG-001 不再 Skip。

- [x] **步骤 6：提交注册收敛**

```powershell
git add installer/Registration Setup.iss RegisterPlugin.ps1 RegisterPlugin.bat Installer.Core.ps1 automation/scripts/register-release-noninteractive.ps1 automation/tests WordTools.Tests/Architecture docs/architecture
git commit -m "refactor(installer): centralize registration execution"
```

### Task 6：建立编号刷新三路径等价性特征集

**文件：**
- 新建：`WordTools.Tests/NumberingRefreshEquivalenceTests.cs`
- 新建：`WordTools.Tests/Fixtures/NumberingRefreshCases.cs`
- 修改：`WordTools.Tests/NumberingRefreshPartialRowPolicyTests.cs`
- 新建：`WordTools/Services/Numbering/NumberingRefreshOperation.cs`
- 修改：`WordTools/Services/Numbering/NumberingRefreshPlan.cs`
- 修改：`WordTools/Services/Numbering/NumberingRefreshPlanner.cs`

**接口：**
- 产出：纯输入 `IReadOnlyList<NumberingRefreshRowSnapshot>`，复用现有 cell/row snapshot，不新增同义快照模型。
- 产出：唯一输出 `NumberingRefreshPlan`，操作只能是 `Clear`、`WriteText`、`WriteNative`、`Skip`、`Failure`。

- [x] **步骤 1：建立覆盖矩阵**

覆盖：纯文本编号、原生列表、SEQ 域、图片行、描述行、孤立编号、合并单元格、缺列、从光标刷新、取消、COM 读取失败。

- [x] **步骤 2：写逐操作序列断言**

```csharp
internal enum NumberingOperationKind
{
    Clear,
    WriteText,
    WriteNative,
    Skip,
    Failure
}

internal sealed class NumberingRefreshOperation
{
    internal NumberingOperationKind Kind { get; set; }
    internal int RowIndex { get; set; }
    internal int ColumnIndex { get; set; }
    internal int? Number { get; set; }
    internal string Reason { get; set; }
}

Assert.Collection(plan.Operations,
    op => Assert.Equal(NumberingOperationKind.Clear, op.Kind),
    op => Assert.Equal(NumberingOperationKind.WriteNative, op.Kind));
```

禁止只断言最终计数；每个案例必须固定目标行列、操作类型和失败策略。

- [x] **步骤 3：运行当前三路径并记录不一致**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~NumberingRefreshEquivalenceTests
```

预期：旧路径不一致必须以明确失败案例保留，不得通过放宽断言隐藏。

- [x] **步骤 4：提交特征集**

```powershell
git add WordTools.Tests/NumberingRefreshEquivalenceTests.cs WordTools.Tests/Fixtures/NumberingRefreshCases.cs WordTools/Services/Numbering/NumberingRefreshPlanner.cs
git commit -m "test(numbering): lock refresh operation semantics"
```

### Task 7：用唯一计划模型取代编号刷新三分支

**文件：**
- 新建：`WordTools/Services/Numbering/NumberingRefreshUseCase.cs`
- 新建：`WordTools/Services/Numbering/NumberingRefreshCommand.cs`
- 新建：`WordTools/Services/Numbering/WordNumberingSnapshotReader.cs`
- 新建：`WordTools/Services/Numbering/WordNumberingPlanExecutor.cs`
- 修改：`WordTools/Services/NumberingRefreshService.cs`
- 修改：`WordTools/Services/TableNumberingService.cs`
- 删除：`WordTools/Services/Numbering/NumberingRefreshPipeline.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`

**接口：**
- `NumberingRefreshUseCase.Execute(NumberingRefreshCommand): NumberingOperationResult`。
- Reader 只读取 COM；Planner 只做纯决策；Executor 只执行计划。

- [x] **步骤 1：先接入 planner 路径但保留旧执行适配器**

所有 Ribbon/自动化入口先进入 `NumberingRefreshUseCase`；临时适配器必须登记删除条件，禁止增加第四条语义。

- [x] **步骤 2：实现快照读取与计划执行**

```csharp
internal sealed class NumberingRefreshCommand
{
    internal Table Table { get; set; }
    internal Document Document { get; set; }
    internal int Alignment { get; set; }
    internal Action<string> Progress { get; set; }
    internal Func<bool> IsCancellationRequested { get; set; }
}

internal sealed class NumberingRefreshUseCase
{
    internal NumberingOperationResult Execute(NumberingRefreshCommand command)
    {
        var snapshot = _reader.Read(command);
        var plan = _planner.CreatePlan(snapshot);
        return _executor.Execute(plan, command);
    }
}
```

- [x] **步骤 3：迁移全部调用方并删除 pipeline**

删除 Regex 快速路径、InlineShapes 回退路径、pipeline 文件和 csproj 项；不得保留死代码作保险。

- [x] **步骤 4：启用 NUM-REF 最终测试**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~NumberingRefresh|FullyQualifiedName~Architecture"
```

预期：语义路径=1，pipeline 文件不存在，NUM-REF 不再 Skip。

- [x] **步骤 5：提交编号刷新收敛**

```powershell
git add WordTools/Services/Numbering WordTools/Services/NumberingRefreshService.cs WordTools/Services/TableNumberingService.cs WordTools/WordTools.csproj WordTools.Tests docs/architecture
git commit -m "refactor(numbering): execute one refresh plan"
```

### Task 8：建立唯一插图请求合同与工厂

**文件：**
- 新建：`WordTools/Services/InsertPhotos/InsertPhotosInput.cs`
- 新建：`WordTools/Services/InsertPhotos/InsertPhotosRequest.cs`
- 新建：`WordTools/Services/InsertPhotos/InsertPhotosRequestFactory.cs`
- 修改：`WordTools/Forms/InsertPhotosForm.cs`
- 修改：`WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- 修改：`WordTools/Services/InsertPhotosOrchestrator.cs`
- 删除：Forms 下旧请求合同文件或旧类型声明
- 新建：`WordTools.Tests/InsertPhotosRequestFactoryTests.cs`
- 修改：`WordTools.Tests/InsertPhotosAutomationGateTests.cs`
- 修改：`WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`

**接口：**
- 产出：唯一 `Create(InsertPhotosInput): InsertPhotosRequest`；模式差异由 `InsertPhotosInput.Mode` 表达，不再提供两个可独立解释规则的 factory 方法。
- 禁止：非 Adapter service 依赖 `WordTools.Forms`。

- [x] **步骤 1：写三入口等价测试**

同一 `InsertPhotosInput` 经文件夹 UI、选文件 UI、自动化适配后必须生成等价请求；覆盖描述模式、目录范围、编号归一和每行图片数。

- [x] **步骤 2：移动合同并实现唯一工厂**

```csharp
internal sealed class InsertPhotosInput
{
    internal InsertPhotosRequestMode Mode { get; set; }
    internal string FolderPath { get; set; }
    internal string[] SelectedFiles { get; set; }
    internal float MinHeight { get; set; }
    internal bool NeedDescription { get; set; }
    internal bool UseFileNameAsDescription { get; set; }
    internal bool RemoveFilenameNumberPrefix { get; set; }
    internal bool UseFolderNameAsDescription { get; set; }
    internal bool IncludeRootImages { get; set; }
    internal bool IncludeSubFolderImages { get; set; }
    internal bool NeedAutoNumbering { get; set; }
    internal bool UseNativeNumbering { get; set; }
    internal int ImagesPerRow { get; set; }
    internal bool ContinueFromCursor { get; set; }
    internal int NumberAlignment { get; set; }
    internal int NumberPosition { get; set; }
}

internal sealed class InsertPhotosRequestFactory
{
    internal InsertPhotosRequest Create(InsertPhotosInput input)
    {
        if (input == null) throw new ArgumentNullException(nameof(input));
        var numbering = NumberingOptionsPolicy.Normalize(
            input.UseNativeNumbering, input.NumberAlignment, input.NumberPosition);
        return new InsertPhotosRequest
        {
            Mode = input.Mode,
            FolderPath = input.FolderPath,
            SelectedFiles = input.SelectedFiles,
            MinHeight = input.MinHeight,
            NeedDescription = input.NeedDescription,
            UseFileNameAsDescription = input.UseFileNameAsDescription,
            RemoveFilenameNumberPrefix = input.RemoveFilenameNumberPrefix,
            UseFolderNameAsDescription = input.UseFolderNameAsDescription,
            IncludeRootImages = input.IncludeRootImages,
            IncludeSubFolderImages = input.IncludeSubFolderImages,
            NeedAutoNumbering = input.NeedAutoNumbering,
            UseNativeNumbering = input.UseNativeNumbering,
            ImagesPerRow = input.ImagesPerRow,
            ContinueFromCursor = input.ContinueFromCursor,
            NumberAlignment = numbering.NumberAlignment,
            NumberPosition = numbering.NumberPosition,
        };
    }
}
```

- [x] **步骤 3：迁移三个构造点并删除 Forms 反向依赖**

Form 与自动化 builder 只产生输入 DTO；Orchestrator 只接收服务层合同。删除所有 factory 外的 `new InsertPhotosRequest`。

- [x] **步骤 4：启用 REQ-001 最终测试并提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~InsertPhotosRequestFactory|FullyQualifiedName~Architecture"
git add WordTools/Services/InsertPhotos WordTools/Forms/InsertPhotosForm.cs WordTools/Services/InsertPhotosAutomationRequestBuilder.cs WordTools/Services/InsertPhotosOrchestrator.cs WordTools.Tests WordTools/WordTools.csproj docs/architecture
git commit -m "refactor(insert): centralize request construction"
```

### Task 9：把 InsertPhotosForm 降为视图适配器

**文件：**
- 新建：`WordTools/Services/InsertPhotos/Presentation/InsertPhotosFormState.cs`
- 新建：`WordTools/Services/InsertPhotos/Presentation/IInsertPhotosViewPort.cs`
- 新建：`WordTools/Services/InsertPhotos/InsertPhotosPresenter.cs`
- 修改：`WordTools/Forms/InsertPhotosForm.cs`
- 新建：`WordTools.Tests/InsertPhotosPresenterTests.cs`

**接口：**
- View port 由应用层定义、Form 实现，只暴露状态读取、状态渲染和事件；Services 不依赖 Forms。
- Presenter 负责编排设置、验证、文件选择结果和 request factory；不得引用具体 WinForms 控件。

- [x] **步骤 1：写 presenter 特征测试**

覆盖加载设置、无效高度、空目录、取消选择、保存失败提示、folder/selected 请求生成和自动化 preset。

- [x] **步骤 2：定义窄视图合同**

```csharp
internal interface IInsertPhotosViewPort
{
    InsertPhotosFormState CaptureState();
    void Render(InsertPhotosFormState state);
    void ShowValidationError(string message);
    void SetPendingRequest(InsertPhotosRequest request);
}
```

实施偏离（已写入 `IInsertPhotosViewPort.cs` XML 注释并在台账登记）：合同实际为 9 成员，多出 `ShowValidationError` 的 `InsertPhotosValidationTarget focusTarget` 参数（聚焦哪个控件是视图知识，校验失败必须移动光标）、`PickFolder`/`PickImageFiles`（模态选择对话框属视图，取消必须对 presenter 可观察）、`AcceptAndClose`（`DialogResult` 是 WinForms 专属，不得外泄给 presenter）、`ShowSaveFailure`（写失败与校验失败是两条不同通道）。

- [x] **步骤 3：逐变化轴迁移并删除 Form 中旧逻辑**

迁移顺序：配置编排 → 校验 → 文件选择结果解释 → 请求构造 → 自动化状态投影。每迁移一项立即删除 Form 中旧实现。

- [x] **步骤 4：验证预算并提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~InsertPhotosPresenter|FullyQualifiedName~Architecture"
```

预期：Form `<=550` 行，只剩布局、控件同步和事件转发。

实测结果（2026-09-26）：步骤 1–3 已真实完成（26 条 presenter 用例 committed-RED→GREEN、窄视图合同 9 成员、Form 三个 Click 降为一行委派并删除全部已搬迁旧逻辑），Form 由 1391 连续降到 **1187**（−204），但 **≤550 未达成**：单是 `#region Layout` 就有 551 行，另含前置字段/ctor/自动化 peek/`InitializeComponent`/`OnLoad`/行收放 349 行、`#region View port` 168 行、`#region Events` 114 行。故本条预期在当前计数口径下与「布局留在视图文件」互斥。**用户裁决（2026-09-26）= 方案 A**：撤销 ≤550 硬数字，Task 9 验收判据改为「视图适配器职责达标 + 依赖方向达标 + 旧路径物理删除 + 地板值棘轮 1187（只可再降）」；本波的 `<=550` 预期不再作为阻断项。未用 partial 拆文件凑数（棘轮按单文件计数，拆分即造假）。过滤测试 50 通过 / 0 失败，全量 652 通过 / 0 失败 / 16 跳过（跳过分仍为门控集合，数量未变），MSBuild Release `/t:Rebuild` EXIT=0 且 0 警告。

第 1 轮合并评审（Spec ✅ / Approved / Critical 0 / Important 2 / Minor 7）后的修复与复跑（2026-09-26）：Important-1「SelectedFiles 入口载荷漂移」以 committed-RED（1 红 / 25 绿）→ GREEN 修复，基线窗体第 1253–1268 行证明该入口从不携带目录范围标志；Important-2「`ImagesPerRow_ValueChanged` 直写会话且吞写失败」按纯搬迁纪律**不改行为**，与视觉反馈归属一并登记为 Task 10 收口项；Minor-1 死接缝 `ApplyAutomationPreset` 删除。复跑实测：presenter 定向 26/26、本步骤计划命令 filter 41/41、扩含写失败与三入口等价 58/58、全量 **652 通过 / 0 失败 / 16 跳过 / 668 总计**、MSBuild Release `/t:Rebuild` EXIT=0 且 error/warning 均 0、16 个改动文件字节级编码审计全清。注释改写一度把窗体推到 1189 行使地板值棘轮立即变红，未上调 ceiling 而是压回 1187。`automation/` 无界面档 474 passed / 65 deselected、无界面 integration 档 39 passed / 1 skipped（两档串行，exit 0）。**未跑** `ui_integration` 与真 Word 档（本波改动面不涉 installer/自动化脚本），真实路径 ACCEPTED 仍归 Task 15。

```powershell
git add WordTools/Forms WordTools/Services/InsertPhotos WordTools.Tests docs/architecture
git commit -m "refactor(ui): reduce insert form to a view adapter"
```

提交完成：**41fbd7a**（16 文件 +1520/−431，基线 a351cdb，用户授权单一提交，未 push）。

### Task 10：统一普通插入与续插运行生命周期

**文件：**
- 新建：`WordTools/Services/BatchInsert/BatchInsertRunSession.cs`
- 新建：`WordTools/Services/BatchInsert/BatchInsertModeExecution.cs`
- 新建：`WordTools/Services/BatchInsert/BatchInsertRunResult.cs`
- 修改：`WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- 修改：`WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- 新建：`WordTools.Tests/BatchInsertRunSessionTests.cs`

**接口：**
- 共同生命周期固定为：resolve → prepare → risk → recovery scope → progress → execute mode → result → audit → cleanup。
- mode executor 只实现 normal/continuation 的差异步骤。

- [x] **步骤 1：写生命周期顺序测试**

使用 recording fakes 断言成功、取消、预检失败、执行异常、回滚失败五类序列；风险确认、审计和 cleanup 每次最多出现一次。

实测（2026-09-26）：新建 `WordTools.Tests/BatchInsertRunSessionTests.cs`（步骤 1 首写 **23** 用例，recording fakes 断言
成功 / 取消 / 预检失败 / 执行异常 / 回滚失败五类序列，且风险确认、审计、cleanup 每次最多一次）。
用例数随评审轮次增长（第 5 轮评审 M-7 跨文档口径更正）：收口 **38** → 第 4 轮 **39** → 第 5 轮 C-1 修复后 **40**，
逐轮读数以治理台账「V2 Task 10」段为准。
committed-RED 成立：新 API 缺失导致 CS0246，先失败后实现。

- [x] **步骤 2：实现唯一 session**

```csharp
internal sealed class BatchInsertRunResult
{
    internal int SuccessCount { get; set; }
    internal int FailureCount { get; set; }
    internal bool Cancelled { get; set; }
    internal string Status { get; set; }
    internal BatchInsertRunAudit Audit { get; set; }
}

internal BatchInsertRunResult Run(BatchInsertRequest request, BatchInsertTarget target)
{
    using (var recovery = _recovery.Begin(request, target))
    {
        var prepared = _preparation.Prepare(request, target);
        _risk.EnsureAccepted(prepared.Risk);
        _progress.Show();
        var result = _mode.Execute(prepared, recovery);
        _audit.Record(result, recovery);
        return result;
    }
}
```

实施偏离（已写入台账「偏离计划的决定」）：① 示例的 `using (var recovery = ...)` 无法区分
`TryComplete`（决定回滚与否，在结果呈现之前）与 `Dispose`（释放 UndoRecord/COM，在结果呈现之后），
session 改为显式两阶段并在 finally 兜底 Dispose；② **非偏离**（第 2 轮评审 I-5 更正本句）：会话
`BatchInsertRunSession.Run` 返回 `BatchInsertRunResult`（审计构造与生命周期用例都必须消费该结果），
对外门面 `BatchInsertRunCoordinator.Run` 维持 `void`，与基线一致；③ 新增文件由 3 个变为
**6 个生产文件 + 2 个测试文件**（另需 `WordBatchInsertRunPorts.cs`、`BatchInsertModeExecution.cs`、
`BatchInsertRunResult.cs` 与两个模式实现），6 个生产文件均已登记 `<Compile Include>`；
④ 计划列出的 `BatchInsertContinuationExecutor.cs` 未改（重复生命周期在 coordinator 层，不在执行器内）。

- [x] **步骤 3：删除 coordinator 中重复生命周期**

`RunBatchInsert` 与 `RunContinuation` 不再各自拥有准备、确认、回滚、进度完成和审计；coordinator 只选择 mode 并调用 session。

实测口径分三段（第 3 轮评审修正本段措辞，完整版见台账「所有权转移」）：
① **生产代码零命中**：`RunBatchInsert`、`RunContinuation`、`ReadColumnCount`、`RecordRunAudit`、`CloseProgressForm`、
`RunAuditState`、`MapColumnPolicy` 及 `BenchmarkLogEntry` 段；② **属搬迁而非删除，故仍有命中**：
`ResolveNumberAlignment` → `BatchInsertExecutorHelpers`（唯一持有），`SafeIgnore` 未在本波收敛
（仍是多模块共用的工具，收敛归 Task 11）；③ **口径限制**：`git grep` 默认不扫未跟踪文件，
本波 6 个新生产文件当时未跟踪，零命中结论以 `ArchitectureSourceInventory.LoadProduction()`
（以 `WordTools.csproj` `<Compile Include>` 为权威）为准。另删除历史死字段 `_saveInterval`。
coordinator 只剩 7 参构造 + 两个 `Run` 重载。
三处历史差异（否决原因是否进基准日志、呈现文案、呈现顺序）按用户裁决**各自保留现状、零行为漂移**，
以 `IBatchInsertModeExecution` 槽位显式建模（`ReportsRejectionReasonInBenchmark` + 各自 `PresentResult`）。

- [x] **步骤 4：验证并提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~BatchInsertRunSession|FullyQualifiedName~BatchInsert"
git add WordTools/Services/BatchInsert WordTools.Tests docs/architecture
git commit -m "refactor(insert): unify batch run lifecycle"
```

预期：coordinator `<=350` 行，共同生命周期关键调用各只有一个生产位置。

实测结果（2026-09-27 **提交前最终冻结树**；本段取代此前所有轮次的读数快照，
逐项台账记录见「第 8 轮合并评审发现与收口」的读数表）：
coordinator **921 → 实测 79 行**（棘轮上限原记 80、第 8 轮 R8-6 下调为 **79 = 实测**，远优于 ≤350），
生命周期单归属与全部门禁转绿。八项棘轮逐项等于上限：**79/478/166/101/245/147/410/188**。
MSBuild Release `/t:Rebuild` **error 0 / warning 0 / EXIT=0**；会话 **43/43**；架构 **48/48**；
定向 Architecture+BatchInsert **281 通过 / 0 失败 / 3 跳过 / 284**；
全量 xUnit **失败 0 / 通过 739 / 已跳过 16 / 总计 755**；
`automation/` 无界面档 **513 passed / 1 skipped / 25 deselected / exit 0**；编码审计 **19 文件 `BAD=0`**。
最终复审补齐三条状态优先级组合合同并完成 RED→GREEN：取消信号与运行级错误、成功回滚的致命失败、
失败回滚并存时，状态分别保持 `Error`、`Rollbacked`、`RollbackFailed`；取消只作为并行事实写入
`Cancelled`，不得把需要人工检查文档的结论降级为普通 `Cancelled`。修复后 session 仍为 **478 行**，未放宽棘轮。
**覆盖边界（非实测通过）**：端口适配器与两个模式实现不在无界面测试的编译输入内（`WordTools.Tests.csproj`
只链接 3 个 COM-free 文件，无 `ProjectReference`），行为级证据只能来自真 Word 端到端 + 源码顺序/字符串门禁 +
会话冻结时序；本波已对其门禁逐条做变异检验（详见台账「门禁判别力」）。第 8 轮评审为 Minor-only，
按用户收口判据走**方案 2**：不再新增文本门禁，端口/模式实现的真实可测性并入 **Task 12**，
其交付判据固化为四类变异（删端口收尾关窗 / 挪 `Freeze` / 改模式槽位取值 / 挪组装位置必须在 headless 各自变红）。
**真机档尚未取得当前树读数**：修复前的树曾报 39 passed / 1 skipped / 499 deselected，该读数**不属于当前冻结树**，
不得作为本波验收依据；当前树需用户按台账「第 8 轮真机收口清单」串行实测后按口述入账（清单 `读数` 列留空）。
提交由本次 `refactor(insert): unify batch run lifecycle` 原子提交落地；`.superpowers/`、`.vscode/` 不纳入提交。

### Task 10b：插图窗体生命周期与写路径收口（新增，2026-09-26 用户裁决）

**来源：** Task 9「视图适配器」波次遗留的收口清单中，属窗体/presenter 侧的 4 项。
归属裁决见台账 `##BLOCK_CLEAR##` 表。本波允许行为变更（不像 Task 9 那样受「纯搬迁」约束），
但每项变更必须独立可归因：先写失败测试，再改，且一次只改一项。

**范围（四项，逐项验收）：**

1. `InsertPhotosForm.UpdateAutoNumberingState()` 内 `ApplyNativeNumberingConstraints()` 的归属裁决：
   控件 Enabled/ForeColor 与「原生时强制勾选编号在描述前」的视觉反馈是否移入 presenter。
   验收判据：无论是否搬迁，`NumberingOptionsPolicy` 仍是唯一归一点，不得出现第二真源。
2. `InsertPhotosForm.ImagesPerRow_ValueChanged`（Task 9 合并评审 Important-2）：
   当前直读控件写会话设置且写失败只 `Debug.WriteLine`（用户侧静默）。
   验收判据：写失败必须进入用户可观察通道（复用 Task 9 的 `ShowSaveFailure`），并由测试钉住
   「写失败 → 视图收到通知、无异常逸出」。
3. 自动化 peek 快照（`CaptureAutomationPeekSnapshot`，Task 9 Minor-2）：布局之外唯一仍留在窗体的投影职责，
   外迁为 presenter/状态投影，窗体只被读取。验收判据：窗体源不再包含键值组装。
4. 可测性缺陷：进程全局物理键盘态充当取消信号 → 改为 `ICancellationSignal` 注入
   （与 Task 10 的端口注入同构）。验收判据：取消语义可在 headless 测试中触发，不再依赖 env 门闩或真机按键。

**验证：** 每项各自的定向测试 + 本波末全量 xUnit、MSBuild Release 零警告、编码审计。
预算：`InsertPhotosFormLineCeiling` 当前 1187，只可再降。

### Task 11：按变化原因拆分 TableService

**本波额外收口（2026-09-26 用户裁决，来自 Task 9 的 9 项清单；定义与理由见台账 `##BLOCK_CLEAR##` 表）：**
- `InsertPhotosRequest` 不可变化（当前 `{ get; set; }` 全开放，工厂产出后任何人可改）。
- `automation/dotnet/*` 三处 `Activator.CreateInstance(requestType)` 改为反射调用 `InsertPhotosRequestFactory`，
  使「唯一构造点」棘轮对自动化入口同样成立。
- cm→pt 双实现收口（`InsertPhotosAutomationRequestBuilder.CmToPoints = 28.35f` vs
  `ImageService.ValidateAndConvertHeight`）、工厂测试硬编码 `4f * 28.35f`、三入口等价性不比较 `MinHeight` 的缺口。
- `InsertPhotosOrchestrator` 那 1 处 Services→Forms 依赖的归属（`NonAdapterServicesFormsDepCeiling = 1` 的唯一在案者）。

**文件：**
- 修改：`WordTools/Services/Tables/TableCellInspector.cs`
- 修改：`WordTools/Services/Tables/TableStructureService.cs`
- 新建：`WordTools/Services/Tables/TableSelectionReader.cs`
- 新建：`WordTools/Services/Tables/TableDescriptionWriter.cs`
- 修改：`WordTools/Services/TableService.cs`
- 修改：三个生产调用文件
- 新建：`WordTools.Tests/TableServiceOwnershipTests.cs`

**接口：**
- 查询只进入 selection/inspector；结构写入只进入 structure；描述写入只进入 description writer；编号留在 Numbering 域。

- [ ] **步骤 1：写所有权与行为测试**

断言合并判断、可用单元格、扩行、标题/描述行、N/A 填充、编号清理分别由目标 owner 提供，且调用方不新增 `TableService` 使用。

- [ ] **步骤 2：逐调用方迁移并删除旧实现**

每移动一个方法，立即删除 `TableService` 中的方法体；临时门面只能单行转发，无分支、循环、COM 写入。

- [ ] **步骤 3：验证例外租约和预算**

若仍保留门面，`EX-ARCH-001` 必须列出剩余调用方、责任人、最晚 1.5.0 删除和退出条件；无外部消费者证据则直接删除。

- [ ] **步骤 4：提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~Table"
git add WordTools/Services/Tables WordTools/Services/TableService.cs WordTools/Services/BatchInsert WordTools.Tests docs/architecture
git commit -m "refactor(table): transfer table operation ownership"
```

### Task 12：分离图片策略与 Word COM 写入

**本波额外收口（2026-09-26 用户裁决，来自 Task 9 的 9 项清单）：**
- `BatchInsertSourceMode` 与 `InsertPhotosRequestMode` 是否合并的裁决（当前两个平行枚举、语义不同、禁止互解）；
  其边界只有在图片策略与 COM 写入分离后才可判定，故归本任务而非 Task 11。

**文件：**
- 新建：`WordTools/Services/Images/ImageDimensionPolicy.cs`
- 新建：`WordTools/Services/Images/WordImageCellWriter.cs`
- 新建：`WordTools/Services/Images/WordImageBatchOperations.cs`
- 修改：`WordTools/Services/ImageService.cs`
- 修改：三个生产调用文件
- 新建：`WordTools.Tests/ImageOwnershipTests.cs`

**接口：**
- `ImageDimensionPolicy` 为纯函数。
- `WordImageCellWriter` 独占 AddPicture、清理与重试。
- `WordImageBatchOperations` 独占批量 resize/add rows/pre-allocation。

- [ ] **步骤 1：写纯策略和 COM 端口合同测试**

覆盖 cm/point 换算、边界高度、异常尺寸清理、重试次数、浮动 shape anchor、批量扩行失败。

- [ ] **步骤 2：迁移并删除旧实现**

调用方按能力注入窄服务；临时 `ImageService` 门面不得保留分支、循环或 COM 写入。

- [ ] **步骤 3：验证例外租约和预算后提交**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter "FullyQualifiedName~Image"
git add WordTools/Services/Images WordTools/Services/ImageService.cs WordTools/Services/BatchInsert WordTools/Forms/InsertPhotosForm.cs WordTools.Tests docs/architecture
git commit -m "refactor(image): separate policy from Word writes"
```

预期：`ImageService <=200` 或删除；若保留，`EX-ARCH-002` 仍有效且有真实剩余消费者证据。

### Task 13：拆分 Installer.Core 的只读职责与执行权限

**文件：**
- 新建：`installer/Discovery/HostDiscovery.ps1`
- 新建：`installer/Decision/HostSupportDecision.ps1`
- 新建：`installer/Evidence/EvidenceReport.ps1`
- 修改：`Installer.Core.ps1`
- 新建：`automation/tests/test_installer_module_ownership.py`

**接口：**
- Discovery 只返回事实；Decision 只消费事实产生决策；Evidence 只格式化投影；Execution 只执行已批准计划。

- [ ] **步骤 1：写模块责任测试**

静态断言 Discovery 无写注册表/启动 RegAsm，Decision 无文件/注册表/进程写入，Evidence 无业务支持判定，Core 不重新定义已迁函数。

- [ ] **步骤 2：按共同变化拆分，而不是按行号切文件**

先迁主机发现，再迁支持决策，再迁证据格式化；每波迁移调用方并删除 Core 中旧函数。禁止创建 `Installer.Utils.ps1` 或 `Installer.Helpers.ps1`。

- [ ] **步骤 3：验证 Core 预算和行为等价**

```powershell
python -m pytest automation/tests/test_installer_module_ownership.py automation/tests/test_registration_contract.py -q
```

预期：Core `<=1800` 行、无注册写原语；发现/决策/证据输出与特征集一致。

- [ ] **步骤 4：提交**

```powershell
git add installer Installer.Core.ps1 automation/tests docs/architecture
git commit -m "refactor(installer): split discovery decision and evidence"
```

### Task 14：收紧棘轮、消除 flaky 并完成静态总闸门

**文件：**
- 修改：`WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`
- 修改：`WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs`
- 修改：`docs/architecture/wordtools-governance-baseline.md`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**接口：**
- 所有最终目标结构测试执行，不得 Skip。
- 默认时间逻辑测试使用可控时钟/调度器；真实焦点与布局测试保留为 `WORDTOOLS_UI_TESTS=1` 的显式可见测试，不进入默认全量命令。

- [ ] **步骤 1：删除错误的跨模块净抵消规则**

把每个模块预算恢复为独立棘轮；删除“ConfigService 删除可批准 Form 增长”的说明。任何仍高于原基线的模块必须先下降或登记完整租约。

- [ ] **步骤 2：为焦点倒计时注入可控时钟**

```csharp
internal interface IMonotonicClock
{
    TimeSpan Elapsed { get; }
}
```

默认测试通过推进 fake clock 精确验证 0、2.9、3.0 秒状态，不依赖 `Thread.Sleep` 或实际焦点计时。原有“真实焦点能推进 Timer”和布局边界用例仍保留，但改用 `[PluginUiFact]`，只在明确 UI 验收时执行。

- [ ] **步骤 3：运行静态总闸门两次**

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools.sln /t:Build /p:Configuration=Release /m /p:UseSharedCompilation=false
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore
python -m pytest automation/tests -q -m "not integration and not ui_integration"
python -m pytest automation/tests -q -m "integration and not ui_integration"
```

预期：两次默认 xUnit 均无失败且不显示顶层插件窗口；架构最终目标 Skip=0（显式 HKCU/UI 测试的环境跳过不计入架构 Skip）；pytest 纯测试与无界面集成测试分别记录。

- [ ] **步骤 4：提交最终静态闸门**

```powershell
git add WordTools.Tests docs/architecture
git commit -m "test(architecture): enforce final convergence gates"
```

### Task 15：真实 Word、COM 与安装器行为验收

**文件：**
- 新建：`docs/architecture/2026-09-25-architecture-convergence-acceptance.md`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**前置条件：** Task 0–14 全部通过；真实宿主操作必须由用户明确授权。

**界面策略：** 优先使用 `Visible=false` 的 Word COM、自动化对象和无界面适配器。只有布局、焦点、可访问性、真实 Ribbon 点击等无法由 headless 证据替代的案例，才设置 `WORDTOOLS_UI_TESTS=1` 或运行 `ui_integration`；执行前必须明确告知用户会显示哪些窗口。

- [ ] **步骤 1：设置往返验收**

在真实 Word 中分别验证用户默认、文档覆盖、显式空高度、文档缺失回退、会话 ImagesPerRow 重启恢复；模拟不可写注册表/只读文档，确认 UI 明确提示而不是伪成功。

- [ ] **步骤 2：三入口等价验收**

分别从 Ribbon、自动化入口和窗体执行同一插图参数；比对请求审计、表格结果、错误映射和保存结果。

- [ ] **步骤 3：编号刷新矩阵验收**

验证文本编号、原生编号、SEQ、图片/描述交替、孤立编号、合并单元格、从光标开始、取消与失败恢复；保存前后重开文档复核。

- [ ] **步骤 4：注册矩阵验收**

对 Word x86/x64 的 register → verify → unregister → verify absent 执行真实验证；WPS 仅在支持矩阵明确允许且用户授权时执行。记录 RegAsm 路径、注册表视图、ProgID、元数据和清理结果。

- [ ] **步骤 5：形成治理验收报告**

报告必须逐项列出入口、权威、写入者、已删除旧路径、结构预算变化、静态证据、动态证据、真实宿主证据、剩余租约和最终结论。没有真实证据的项目保持 `DELETE_DONE` 或 `BLOCKED`，不得标为 `ACCEPTED`。

- [ ] **步骤 6：提交验收证据**

```powershell
git add docs/architecture/2026-09-25-architecture-convergence-acceptance.md docs/architecture/architecture-migration-ledger.md
git commit -m "docs(architecture): record convergence acceptance evidence"
```

---

## 7. 执行顺序与里程碑

1. **M0 证据安全：** Task 0。默认测试不污染真实用户状态。
2. **M1 真源可信：** Task 1–3。配置/日志形成一个原子可构建提交，编号策略独立提交，默认验证无界面。
3. **M2 外部写入收敛：** Task 4–5。注册写入从至少 5 降为 1。
4. **M3 业务决策收敛：** Task 6–8。编号刷新从 3 降为 1，请求构造从 3 降为 1。
5. **M4 所有权转移：** Task 9–13（含 2026-09-26 新增的 Task 10b）。Form、Coordinator、Table、Image、Installer Core 按变化原因拆分并删除旧实现。
6. **M5 证据闭环：** Task 14–15。静态闸门无 Skip、测试稳定、真实宿主签收。

任一里程碑出现以下情况必须停止推进并复审：

- 需要新增第二个 UseCase、第二个 writer 或第二套策略才能继续。
- 只能提高预算或扩大白名单才能通过测试。
- 新 owner 已建立但旧 owner 无法删除，且没有完整例外租约。
- 当前源码无法重新构建。
- 真实路径与纯逻辑特征集结果冲突。
- 修复一个模块必须向另一个上帝模块增加无关职责。

---

## 8. 提交与回滚策略

- 每个 Task 至少一个独立提交；配置、编号、注册、请求、UI、运行生命周期、表格、图片、安装器不得混在同一提交。
- 每次提交前运行本任务定向测试、架构测试和 `git diff --check`。
- 删除旧实现必须与最后一个调用方迁移处于同一提交，避免双实现长期存在。
- 不使用 `git reset --hard`、`git checkout --` 回退用户改动。
- 回滚以任务提交为边界；若回滚会恢复旧 writer，必须同步恢复对应调用方和结构测试，不能形成混合态。

---

## 9. 最终完成定义

只有同时满足以下条件，治理才可声明完成：

- 批量插图、编号刷新、注册/卸载均为“多适配、单业务入口”。
- 每类设置和外部注册只有一个规范 writer，写失败不会伪报成功。
- 默认测试不读写生产 HKCU、真实文档或 COM 注册。
- 日志、编号选项、编号刷新和请求构造各只有一个最终决策 owner。
- REG-001、NUM-REF、REQ-001 等最终结构测试全部执行，Skip=0。
- `NumberingRefreshPipeline.cs` 和所有被替代的旧路径物理删除。
- Form、Coordinator、Table、Image、Installer Core 达到预算，或仅保留符合租约的无逻辑兼容面。
- 所有例外租约都有责任人、最晚删除版本、剩余调用方证据和退出条件。
- Release 构建、两次全量 xUnit、自动化矩阵通过；flaky 测试已消除。
- 真实 Word 设置、插图、编号刷新和授权范围内的安装/卸载验收有独立证据。
- `architecture-migration-ledger.md` 的完成状态与代码、测试和真实宿主证据一致。

---

## 10. 计划自审结论

- **方法论覆盖：** 已覆盖架构不变量、收敛漏斗、权威登记、单写者、责任所有权、依赖方向、最小权限、结构预算、单调下降、棘轮、替代删除、绞杀迁移、例外租约、证据闭环和真实 UI 验收。
- **当前阻塞覆盖：** 保存伪成功、生产 HKCU 测试污染、至少五个注册写者、刷新三语义、请求三构造、日志双投影、默认测试弹窗、五个代码上帝模块、Installer Core、棘轮放宽和 flaky 均有明确任务。
- **类型一致性：** 设置结果沿用 `InsertPhotosSaveResult`；日志统一为 `LoggingOptionsState`；编号刷新统一为 `NumberingRefreshPlan`；请求统一为服务层 `InsertPhotosRequest`；运行生命周期统一为 `BatchInsertRunSession`。
- **删除闭环：** 每个新 owner 都有旧路径删除步骤和结构测试，不允许只新增 wrapper。
- **未验证边界：** 真实 Word/COM/安装器必须在 Task 15 单独授权和执行，不能由静态测试替代。

---

## 11. Grill-me 自主审查与专业复审记录（2026-09-25）

### 11.1 审查方式

- 按 `grill-me` 决策树逐项质询：范围、入口、权威、写入、依赖、迁移顺序、提交原子性、测试隔离、UI 副作用、删除闸门、真实宿主证据。
- 能从当前仓库验证的问题全部自主核对，没有把代码事实反问给用户。
- 只记录会导致不可构建提交、错误完成声明、用户状态污染、默认测试弹窗、旁路漏检或依赖方向倒置的阻塞项。
- 专业复审再次检查了接口是否真实存在、步骤能否独立执行、默认验证是否无界面、结构扫描是否覆盖真实输入，以及新 owner 是否伴随旧路径删除。

### 11.2 阻塞项与写回修订

| ID | 阻塞项 | 阻塞原因 | 已写回修订 | 状态 |
|---|---|---|---|---|
| GRILL-B01 | 原计划把测试隔离、保存修复、日志投影拆成三个提交 | 当前未提交设置迁移共享模型、调用方和 `.csproj`；按原步骤会产生引用未提交类型的不可独立构建提交 | Task 0 改为只读基线；Task 1 合并为一个完整配置/日志/隔离原子波次，并列全调用方、旧文件删除和项目项 | RESOLVED_IN_PLAN |
| GRILL-B02 | 注册 writer 基线少算一条 | `automation/scripts/register-release-noninteractive.ps1` 也直接执行 RegAsm 和 Addins 注册表写入，固定四文件扫描存在盲点 | 当前值改为“至少 5”；Task 4/5 改为全仓脚本扫描并迁移 automation 注册入口 | RESOLVED_IN_PLAN |
| GRILL-B03 | 默认测试会显示真实插件窗体 | `BatchInsertRiskConfirmationDialogLayoutTests` 与 `InsertPhotosFormLayoutTests` 调用 `Form.Show()`；全量 xUnit 可能抢焦点、弹窗并产生 flaky | 新增 INV-TEST-HEADLESS、`PluginUiFactAttribute` 和 throwing UI adapters；默认测试不显示顶层窗口，可见 UI 测试改为显式授权 | RESOLVED_IN_PLAN |
| GRILL-B04 | RibbonAux 的注册表恢复不是无损恢复 | 现有 snapshot 只保存 bool；原键不存在时会被恢复成 False，原始类型也会丢失 | Task 1 增加 `RegistryValueSnapshot`，要求恢复存在性、原始值和 RegistryValueKind | RESOLVED_IN_PLAN |
| GRILL-B05 | UI 拆分方案重新制造 Services → Forms 依赖 | 原计划把 `IInsertPhotosView` 放在 Forms，再让 Services presenter 依赖它，违反 INV-DEPENDENCY | view port 与 form state 移到 `Services/InsertPhotos/Presentation`，Form 只实现应用层定义的端口 | RESOLVED_IN_PLAN |
| GRILL-B06 | 计划引用未定义或不一致类型 | `InsertPhotosInput`、`NumberingRefreshCommand`、`BatchInsertResult` 未定义；factory 同时描述三种签名；请求构造含注释式占位 | 补齐准确文件、属性和返回类型；统一为 `Create(InsertPhotosInput)`；使用现有 `NumberingOperationResult`；新增 `BatchInsertRunResult` | RESOLVED_IN_PLAN |
| GRILL-B07 | 单一注册执行器缺少可部署调用协议 | Inno Setup、bat、PowerShell 和 automation 不能直接以同一种方式 dot-source 模块；只写“降为适配器”不足以执行 | 增加 `Invoke-WordToolsRegistration.ps1` 稳定 CLI，规定 Setup 打包脚本及安装/卸载调用参数 | RESOLVED_IN_PLAN |
| GRILL-B08 | 无界面偏好未进入最终验证分层 | 原 Task 14 直接运行全部 pytest，可能混入 UI integration；真实 UI 与 headless 证据边界不清 | 默认 pytest 排除 `ui_integration`，纯测试和无界面 integration 分开运行；Task 15 只在明确授权后运行最小必要 UI 验收 | RESOLVED_IN_PLAN |

### 11.3 专业复审结论

**结论：APPROVED TO EXECUTE，开放阻塞项 0。**

该结论只批准按本计划开始 Task 0，不代表任何治理项已经完成。执行仍受以下硬闸门约束：

1. Task 0 必须重新核对实时工作树；若文件集合或调用图已变化，先更新基线再实施。
2. Task 1 必须形成一个可独立构建的完整配置波次，不能再次按 `.csproj` hunk 强拆为半成品提交。
3. 默认测试不得显示插件界面；真实 UI 用例必须单独授权、单独运行、单独记录。
4. 任何 writer/入口扫描必须基于真实仓库或编译输入，禁止退回固定四文件白名单。
5. 任一最终目标结构测试仍为 Skip、旧路径仍存在或真实宿主证据缺失时，只能记录中间状态，不能宣布治理完成。
