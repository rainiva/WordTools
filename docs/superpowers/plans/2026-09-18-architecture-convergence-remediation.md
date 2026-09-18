# WordTools 多入口、多真源与上帝模块治理 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在不改变现有 Word 插图、编号、配置与安装行为的前提下，把注册安装、配置持久化、编号策略、编号刷新和批量插图生命周期收敛为“多适配器、单执行入口；多读取投影、单写入权威；一个概念、一个所有者”，并按变更原因拆解现有上帝模块。

**Architecture:** 采用绞杀者迁移而非整块重写。每个治理波次都先冻结新增旁路，再建立唯一权威与兼容适配器，随后迁移调用方、删除旧实现，最后用静态、动态、文档三层证据关闸。模块拆分以变化原因、依赖方向和写权限为边界，不以行数平均切片；兼容门面只能持有带到期条件的临时例外，不能成为永久转发层。

**Tech Stack:** C# 7.3 / .NET Framework 4.8 VSTO COM Add-in、xUnit (`WordTools.Tests`, `net8.0-windows`)、PowerShell 5.1、pytest、Inno Setup、Microsoft Word COM、CodeGraph。

## Global Constraints

- 本计划以 `D:\Project\WordTools`、分支 `main`、提交 `5f5e27c6c8693faa4b794878813c365e862e5664` 为审查起点；现有功能改动已独立固化为 `84b4ad2`，1.4.0 发布元数据已独立固化为 `000f1286ee083aa669e8cfa174dc4378c3871310`，后者是治理执行基线。开始实现前仍须重新记录分支、提交、工作树和 CodeGraph 状态，不能把本计划中的快照冒充实时事实。
- 审查时存在的已跟踪用户改动已经独立提交；`.superpowers/` 与 `.vscode/` 仍是未跟踪的本地过程/IDE 文件，不属于治理提交。实现者不得覆盖、回退或顺带纳入这些文件。每个提交只暂存该任务列出的文件，并在提交前执行 `git diff --cached --check` 与 `git diff --cached --name-only`。
- 仓库含中文源码与资源。所有人工编辑只用精确补丁；禁止 PowerShell/Python/重定向整文件回写。不能根据终端显示判断乱码，涉及编码判断时必须先做字节级或显式编码读取。
- `WordTools.csproj` 使用显式 `<Compile Include>`；新增、移动、删除 C# 文件时必须同步维护该清单。`WordTools.Tests.csproj` 直接链接部分生产源码；被单测引用的新生产文件也必须显式加入测试项目。
- Office COM、注册表和安装器属于高风险边界。纯单测通过不能代替真实 Word、真实注册/注销和安装/卸载验收。
- 本计划只治理已确认的架构问题，不把现有产品入口（Ribbon、窗体、自动化、安装器、命令脚本）误判为重复业务入口。适配器可以多个，但适配器不得复制领域规则或写入实现。
- 旧计划 `2026-06-21-entry-interface-convergence.md`、`2026-06-21-god-module-split-phase2.md`、`2026-09-06-audit-remediation.md`、`2026-09-15-insert-photos-architecture-enablement.md` 仅作为历史背景；本计划是本次治理的可执行基线。冲突时以实时代码、测试和本计划的权威登记为准。
- 不允许以“新增一个 Manager/Helper/Facade，再保留全部旧逻辑”作为完成。每个迁移波次必须给出净删除量、旧写路径归零证据和所有权转移证据。

---

## 1. 当前基线与治理范围

### 1.1 已确认基线

| 对象 | 当前证据 | 本计划结论 |
|---|---:|---|
| 产品入口 | `ThisAddIn -> RibbonController`；UI/自动化插图均进入 `InsertPhotosOrchestrator -> ProgressService -> BatchInsertRunCoordinator` | 已基本收敛，不重做入口层；只禁止新增旁路 |
| 注册/安装写入 | `Setup.iss`、`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`Installer.Core.ps1` 均含独立 RegAsm/注册表写入 | P1，多适配器背后存在四套写实现 |
| 配置权威 | `ConfigService.cs` 同时拥有文档属性、HKCU、会话内存，并在不同键上采用不同回退/双写 | P1，作用域和冲突规则隐含 |
| 编号参数策略 | UI 状态会把“原生编号 + 编号在后”修正为在前；`NativeNumberingPolicy` 会拒绝但生产代码未调用；`BatchInsertOptions.Create` 接受该组合 | P1，同一规则存在互相矛盾的决策点 |
| 编号刷新 | `NumberingRefreshPipeline.cs` 同时存在计划器路径、正则快速路径、InlineShapes 旧回退路径 | P1，三个语义实现并存 |
| `InsertPhotosForm.cs` | 1391 行；布局、状态、配置、文件选择、验证、自动化、请求构造混合；存在两个 UI 请求构造点 | P2，上帝窗体 |
| `BatchInsertRunCoordinator.cs` | 921 行；普通/续插路径重复准备、风险确认、恢复、进度、结果呈现与审计 | P2，上帝协调器 |
| `TableService.cs` | 1018 行；选择读取、单元格判定、表结构修改、描述行、编号清理混合 | P2，领域服务边界过宽 |
| `ImageService.cs` | 820 行；单位换算、输入验证、COM 图片写入、批处理、行预分配混合 | P2，纯逻辑与 COM 写入混合 |
| `Installer.Core.ps1` | 4666 行；本计划只处理其中注册领域所有权，不做无关全文件拆分 | P2 局部治理，防止范围膨胀 |
| 版本来源 | `version.json` 由同步/构建流程投影到其他位置，并有测试约束 | 受控单真源，不列为缺陷 |

### 1.2 当前验证快照

- `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore`：515/515 通过。
- pytest：388 通过，32 个因临时目录 ACL 导致 setup error；这是环境阻塞，不等同于测试失败，也不能宣称 pytest 全绿。
- `dotnet build WordTools.sln --no-restore`：当前 SDK 环境无法解析 Office PIA；不能据此判定源码构建失败，也不能据此宣称真实 VSTO 构建通过。
- 未执行真实 Word/COM UI、真实注册/注销、安装/升级/卸载验收。

### 1.3 明确不在范围内

- 不更换 WinForms/VSTO 技术栈，不做 Web 化或 UI 重设计。
- 不改变批量插图的产品能力、编号文案、默认值和现有自动化 JSON 契约，除非特征测试证明现状本身互相冲突；冲突必须先记录决策再改。
- 不为了降低单文件行数而制造同义 `Manager`、`Helper`、`Coordinator`。
- 不把所有配置强行放入同一介质；“用户默认、文档覆盖、Word 会话状态”是三个不同事实，可以有三个权威存储，但每个事实只能有一个写入所有者。

---

## 2. 架构不变量与权威登记

实现期间在 `docs/architecture/wordtools-governance-baseline.md` 固化以下内容，并由结构测试保护。

### 2.1 不变量

- **INV-ENTRY:** Ribbon、WinForms、COM 自动化、安装器和脚本只是物理适配器；每个用例只有一个业务执行入口。
- **INV-SOURCE:** 每个决策事实只有一个权威来源；其他表示是带来源说明的投影，不得反向成为权威。
- **INV-WRITER:** 每类外部写入只有一个所有者：注册表安装键、Word 文档属性、用户设置注册表、会话状态、Word 表格编号分别独占。
- **INV-OWNER:** 同一领域规则只能由一个模块解释；UI 只能投影规则结果，不能复制规则。
- **INV-DOMAIN:** 模块按变化原因拆分；纯规划、外部读取、外部写入、呈现分别隔离。
- **INV-DEPENDENCY:** 依赖方向为适配器 -> 用例 -> 领域策略/端口 -> 基础设施适配器；领域策略不得引用 WinForms、Word COM、注册表或 Inno Setup。
- **INV-BYPASS:** 除权威写入模块外，不得直接调用 RegAsm、写 Office Addins 注册表键、写自定义文档属性或更改编号单元格。
- **INV-MIGRATION:** 兼容门面必须登记调用方、删除条件、责任人和到期波次；没有无限期例外。
- **INV-EXCEPTION:** 架构例外必须有租约，至少包含原因、范围、所有者、失效条件和最晚删除版本。
- **INV-EVIDENCE:** 关闭治理项必须同时具备静态结构证据、动态行为证据、文档/清单证据；COM/安装场景还要有真实宿主证据。

### 2.2 权威登记目标

| 概念 | 唯一权威/所有者 | 允许的读取投影 | 禁止旁路 |
|---|---|---|---|
| Word/WPS 注册计划与写入 | `installer/Registration/WordTools.Registration.psm1` 对外导出的单一命令；内部按 metadata/plan/execution 分文件 | `Setup.iss`、`RegisterPlugin.ps1/.bat`、`Installer.Core.ps1` 只传参并消费统一结果 | 适配器直接执行 RegAsm 或写 Office Addins 键 |
| 文档插图设置 | `WordDocumentInsertPhotosSettingsStore` | `InsertPhotosSettingsService` 读取文档覆盖 | 窗体直接读写自定义文档属性 |
| 用户插图默认值 | `RegistryInsertPhotosSettingsStore` | `InsertPhotosSettingsService` 读取/写入用户默认 | 其他服务直接访问 `HKCU\Software\WordTools` |
| Word 会话布局状态 | `InsertPhotosSessionSettingsStore` | `InsertPhotosSettingsService` | 注册表持久化 `ImagesPerRow` |
| 日志设置持久化 | `LoggingSettingsService` + `RegistryLoggingSettingsStore` | Ribbon、结果呈现、自动化状态读取 | `ConfigService` 或调用方直接读注册表 |
| 日志开关联动规则 | 现有 `LoggingOptionsStateController` | `LoggingSettingsService` 和 UI 投影 | 新 service 复制“详细日志关闭时基准日志必须关闭”的规则 |
| 有效插图设置 | `InsertPhotosSettingsResolver` + 逐键 `ResolutionPolicy` | UI 状态、请求工厂 | 各调用方自行写 fallback 条件，或把所有键强行套用同一 fallback |
| 编号选项有效性 | `NumberingOptionsPolicy` | UI 状态、自动化请求、`BatchInsertOptions` | UI/执行器自行纠正原生编号位置 |
| 编号刷新语义 | `NumberingRefreshPlanner` 生成完整计划 | COM snapshot reader、COM plan executor | 正则快速语义或 InlineShapes 旧语义独立决策 |
| 插图请求构造 | `InsertPhotosRequestFactory` | 文件夹 UI、选中文件 UI、自动化 builder | 窗体内直接 `new InsertPhotosRequest` |
| 批量插图运行生命周期 | `BatchInsertRunSession` | 普通和续插模式执行器 | 两个模式各自重复风险/恢复/进度/审计生命周期 |
| 表格结构写入 | 现有 `TableStructureService` | 插图执行动作 | `TableService` 新增结构修改 |
| 图片单元格写入 | `WordImageCellWriter` | 普通/续插执行动作 | `ImageService` 继续混合解析与 COM 写入 |

### 2.3 结构预算与棘轮

| 指标 | 当前 | 冻结上限 | 最终目标 | 测量方式 |
|---|---:|---:|---:|---|
| 注册写实现数量 | 4 | 4，禁止增加 | 1 | 对实际安装/脚本文件扫描 RegAsm 与 Office Addins 写入原语 |
| `ConfigService.` 生产调用文件 | 5 | 5，禁止增加 | 0，并删除 `ConfigService.cs` | 从 `WordTools.csproj` 实际编译输入扫描 |
| 编号刷新语义分支 | 3 | 3，禁止增加 | 1 | 结构测试 + `NumberingRefreshPipeline` 删除证据 |
| UI/自动化请求构造规则实现 | 3 个构造点 | 3，禁止增加 | 1 个 `InsertPhotosRequestFactory` | Roslyn/源码结构断言 |
| 非 UI 适配器服务对 `WordTools.Forms` 的依赖 | 2 个文件 | 2，禁止增加 | 0 | 扫描 `WordTools/Services` 实际编译输入，排除明确位于 `Services/Adapters` 的 WinForms 适配器后统计 `using WordTools.Forms` |
| `InsertPhotosForm.cs` | 1391 行 | 1391 | <= 550，且只保留视图/事件/控件同步 | 编译输入行数 + 模块合同测试 |
| `BatchInsertRunCoordinator.cs` | 921 行 | 921 | <= 350，且无模式重复生命周期 | 编译输入行数 + 调用图审查 |
| `NumberingRefreshPipeline.cs` | 934 行 | 934 | 删除 | 项目清单 + 文件不存在断言 |
| `ConfigService.cs` | 535 行 | 535 | 删除 | 项目清单 + 文件不存在断言 |
| `TableService.cs` | 1018 行 | 1018 | <= 250 的临时兼容面；新代码零调用 | 调用图 + 行数 + 例外租约 |
| `ImageService.cs` | 820 行 | 820 | <= 200 的临时兼容面；纯逻辑和 COM 写入分离 | 调用图 + 行数 + 例外租约 |

预算执行规则：每个合并提交的指标只能持平或下降；若某一指标临时上升，提交不得合并，除非治理基线中已有带到期波次的例外租约。LOC 只是报警器，最终验收以所有权、依赖方向和旧路径删除为准。

---

## 3. 执行闸门

每个迁移波次必须依次通过四道闸门：

1. **冻结闸门：** 结构测试先失败，证明能识别新增入口、写入者或超预算模块。
2. **下降闸门：** 新权威落地后，至少一个结构指标下降；不能只有新增抽象。
3. **删除闸门：** 旧决策/写入代码、旧项目清单项和旧测试命名被删除或转移；净新增不能掩盖旧实现仍存活。
4. **行为闸门：** 特征测试、单元/自动化测试以及需要的真实 Word/安装器测试通过。

**立即停止并重新设计的条件：**

- 新模块只是把参数原样转发给旧上帝模块。
- 新旧路径同时具有写权限，且无法证明镜像写入只发生在一次性迁移窗口。
- 为了拆一个上帝模块新增两个以上跨领域协调器。
- 需要在领域层引用 WinForms、Word COM、注册表或脚本全局变量。
- 结构指标上升但没有已批准的例外租约。
- 无法用特征测试解释旧路径差异，或真实 Word 结果与纯逻辑计划不一致。

---

## 4. 分阶段实施任务

### Task 0: 锁定实时基线并保护用户改动

**Files:**
- Create: `docs/architecture/wordtools-governance-baseline.md`
- Create: `docs/architecture/architecture-migration-ledger.md`
- Reference: `.git/`, `.codegraph/`, `WordTools/WordTools.csproj`, `WordTools.Tests/WordTools.Tests.csproj`

- [ ] 运行 `git branch --show-current`、`git rev-parse HEAD`、`git status --short`、`codegraph status`，把时间、分支、提交、工作树路径和 CodeGraph 文件/节点/边数写入基线文档。
- [ ] 对当前已有修改逐项标记为“用户改动/本治理任务新增”；没有明确归属的文件不得由治理提交暂存。
- [ ] 从 `WordTools.csproj` 的 `<Compile Include>` 解析实际生产编译输入；不要只扫磁盘上的 `*.cs`。
- [ ] 从 `WordTools.Tests.csproj` 记录测试项目直接链接的生产文件，建立“新增生产文件是否需要链接”的检查项。
- [ ] 在迁移台账建立固定列：`ID`、`Concept`、`Old owner`、`New owner`、`Old writers`、`New writer`、`Adapter callers`、`Delete condition`、`Evidence`、`Status`、`Exception lease`。
- [ ] 写入本计划第 2 节的不变量、权威登记、结构预算和停止条件；每个条目给出测量命令，不使用“人工确认即可”作为唯一证据。
- [ ] 运行 `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore`，记录精确通过/失败数；运行 pytest 时单独记录通过、失败、setup error、skip，不把 ACL setup error 合并成源码失败。
- [ ] 提交前只暂存两个新文档，执行 `git diff --cached --check`。
- [ ] Commit: `docs(architecture): freeze convergence baseline and migration ledger`

**Go/No-Go:** 工作树归属未澄清、CodeGraph 过期或基线测试结果不可复现时，不进入 Task 1。

### Task 1: 建立可执行的架构棘轮

**Files:**
- Create: `WordTools.Tests/Architecture/ArchitectureSourceInventory.cs`
- Create: `WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `docs/architecture/wordtools-governance-baseline.md`

- [ ] 先写失败测试：`Production_sources_are_loaded_from_csproj_compile_items`，验证测量器以项目清单为准并忽略未编译孤儿文件。
- [ ] 实现 `ArchitectureSourceInventory`，只负责解析项目清单、读取明确编码的源码字节并暴露路径/文本/行数；不得修改文件。
- [ ] 先写失败测试冻结当前预算：注册写实现不超过 4、`ConfigService` 生产调用文件不超过 5、编号刷新语义分支不超过 3、两个 UI 请求构造点不增加、各上帝模块不超过当前行数。
- [ ] 添加语义结构断言而非只看 LOC：适配器不得新增 RegAsm/Office Addins 写入；`NativeNumberingPolicy` 必须有生产调用方；配置读写不得新增到 `ConfigService` 之外；编号刷新不得新增第四条决策路径。
- [ ] 为每个测试写清楚“冻结期允许什么”和“最终关闭时要把阈值改成什么”，避免永远固化坏基线。
- [ ] 运行 `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~Architecture`；预期冻结测试通过，明确标记为最终目标的测试应暂时 `Skip` 并附对应迁移台账 ID。禁止用空断言占位。
- [ ] 更新项目清单，确认新测试文件只加入测试项目，不进入 VSTO 生产程序集。
- [ ] Commit: `test(architecture): add convergence ratchets`

**删除闸门:** Task 1 本身不关闭任何缺陷；它只冻结恶化。若没有后续任务把阈值下降，Task 1 不能被当作治理完成。

### Task 2: 用特征测试锁定注册与卸载行为

**Files:**
- Create: `automation/tests/test_registration_authority_contract.py`
- Modify: `automation/tests/test_register_core.py`
- Modify: `automation/tests/test_integration.py`
- Reference: `Installer.Core.ps1`, `RegisterPlugin.ps1`, `RegisterPlugin.bat`, `Setup.iss`, `automation/ps/Matrix.Register.ps1`, `automation/ps/Matrix.VerifyRegistration.ps1`

- [ ] 对当前四个入口建立行为矩阵：Word/WPS、x86/x64、preview/live、register/unregister、管理员权限、DLL 不存在、RegAsm 不存在、重复注册、部分失败回滚。
- [ ] 固定统一输出契约：`operation`、`intent`、`host`、`bitness`、`dll_path`、`regasm_mode`、`registry_scope`、`success`、`errors`；适配器显示文本可以不同，但结构结果必须一致。
- [ ] 添加测试固定注册元数据：ProgId、FriendlyName、Description、LoadBehavior、CommandLineSafe。先显式记录当前中文/英文漂移，再把“唯一元数据”决策写入台账；不得让测试分别认可两套值。
- [ ] 添加卸载对称性测试：注册计划产生的每个键和 RegAsm 模式都必须在注销计划中有对应删除动作。
- [ ] 添加静态失败测试：最终状态下只有 canonical registration module 可以包含 RegAsm 执行和 Office Addins 写入；此时先标记预期失败并关联 `REG-001`。
- [ ] 运行 `pytest -q automation/tests/test_registration_authority_contract.py automation/tests/test_register_core.py`；保存通过/失败和 ACL 阻塞证据。
- [ ] Commit: `test(installer): characterize registration authority contract`

### Task 3: 建立唯一注册权威并把四个入口降为适配器

**Files:**
- Create: `installer/Registration/Registration.Metadata.ps1`
- Create: `installer/Registration/Registration.Plan.ps1`
- Create: `installer/Registration/Registration.Execution.ps1`
- Create: `installer/Registration/WordTools.Registration.psm1`
- Modify: `Installer.Core.ps1`
- Modify: `RegisterPlugin.ps1`
- Modify: `RegisterPlugin.bat`
- Modify: `Setup.iss`
- Modify: `build-installer.ps1`
- Modify: `automation/ps/Matrix.Register.ps1`
- Modify: `automation/ps/Matrix.VerifyRegistration.ps1`
- Modify: `automation/tests/test_registration_authority_contract.py`
- Modify: `docs/architecture/architecture-migration-ledger.md`

- [ ] 在 `Registration.Metadata.ps1` 定义唯一注册元数据对象；不允许任何适配器复制 FriendlyName/Description/LoadBehavior 常量。
- [ ] 在 `Registration.Plan.ps1` 实现无副作用的 `New-WordToolsRegistrationPlan` 和 `New-WordToolsUnregistrationPlan`，输入为 host、bitness、scope、dll path、intent，输出为完整动作列表。
- [ ] 在 `Registration.Execution.ps1` 实现唯一副作用执行器；它独占 RegAsm 调用和 Office Addins 注册表写入，并逐动作返回结果，不通过 `$LASTEXITCODE` 猜测未执行动作成功。
- [ ] `WordTools.Registration.psm1` 只导出计划、执行、注册、注销四个稳定命令；内部脚本按变化原因分离，模块文件不复制实现。
- [ ] 先把 `Installer.Core.ps1` 的注册/注销 live 与 preview 流程改为调用模块，保持现有 JSON 输出字段兼容；删除 core 内部重复 RegAsm 和 Office Addins 写入函数。
- [ ] 把 `RegisterPlugin.ps1` 改为薄适配器：解析参数、导入模块、调用统一命令、映射退出码。删除其 RegAsm 与 `New-ItemProperty` 实现。
- [ ] 把 `RegisterPlugin.bat` 改为只调用 `RegisterPlugin.ps1`；删除 `reg add` 和 RegAsm 路径选择。批处理只能做参数转发和退出码透传。
- [ ] 修改 `Setup.iss`：安装模块与 PowerShell 适配器，`[Run]`/`[UninstallRun]` 调用统一脚本；删除 `[Registry]` 中 Office Addins 写入和直接 RegAsm 调用。安装器特有的文件复制/快捷方式仍由 Inno Setup 所有。
- [ ] 修改 `build-installer.ps1`，在打包前验证模块、脚本和 DLL 都进入输出目录；缺失即 fail closed。
- [ ] 执行注册合同测试并将结构预算从 4 降到 1；扫描结果必须显示只有 `Registration.Execution.ps1` 含写原语。
- [ ] 运行 preview 矩阵；再在有管理员权限和 Office/WPS 宿主的环境执行真实 register -> verify -> unregister -> verify absent，分别覆盖检测到的 x86/x64 宿主。
- [ ] 更新 `REG-001`：记录旧写入函数删除列表、净删除行数、唯一写入文件、真实验收日志位置。
- [ ] Commit: `refactor(installer): centralize registration authority`

**Go/No-Go:** 统一模块若不能保持卸载对称性或安装器回滚行为，停止；不能以保留 Inno/批处理旧写入作为“保险”。

### Task 4: 用特征测试显式化配置作用域与冲突规则

**Files:**
- Create: `WordTools.Tests/InsertPhotosSettingsResolverTests.cs`
- Create: `WordTools.Tests/InsertPhotosSettingsContractTests.cs`
- Modify: `WordTools.Tests/ConfigServiceImagesPerRowTests.cs`
- Modify: `WordTools.Tests/ConfigServiceNativeNumberingTests.cs`
- Modify: `WordTools.Tests/ConfigServiceRemoveFilenameNumberPrefixTests.cs`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `docs/architecture/wordtools-governance-baseline.md`

- [ ] 在文档中逐键分类，不用“配置”这一笼统概念，并先保持当前可观察语义：
  - 文档值存在时优先、缺失时回退用户默认：图片高度、最后目录；图片高度的 `__EMPTY__` 表示显式空值并阻止回退。
  - 传入文档时只读文档值、文档属性缺失时使用键自身默认值而不回退注册表：描述模式、移除文件名前缀、包含根目录、包含子目录；其中描述相关默认 `false`，包含范围默认 `true`。
  - 未传入文档时，上述键读取用户注册表值。
  - 用户级：自动编号、原生编号、编号对齐、编号位置、详细日志、基准日志。
  - Word 会话级：每行图片数，范围 1..4，Word 进程重启恢复 2。
- [ ] 明确冲突规则：resolver 必须按键选择 `ResolutionPolicy`，不能用一个通用“文档缺失即回退用户值”改变现有布尔设置行为。保存活动文档设置时同一命令更新“当前文档值”和“未来无文档上下文的用户默认”，二者是不同作用域事实，不得描述为两个权威争抢同一值。
- [ ] 先写纯解析测试覆盖：无文档、文档无属性、文档有合法覆盖、文档属性损坏、用户值损坏、会话值越界、文档与用户冲突。
- [ ] 先写保存合同测试：一次保存命令产生明确的 document writes、user writes、session write；日志设置不得混入插图设置快照。
- [ ] 把现有 `ConfigService*Tests` 改名/迁移为目标所有者测试，但在生产迁移前保持兼容断言，防止测试只跟着实现改名而丢失行为。
- [ ] 运行筛选测试，预期新 resolver 合同测试因类型未实现而失败；记录失败是“缺少生产类型”，不是语法/引用错误。
- [ ] Commit: `test(config): define scoped settings authority`

### Task 5: 实现分作用域设置端口和唯一解析器

**Files:**
- Create: `WordTools/Services/Settings/InsertPhotosSettingsSnapshot.cs`
- Create: `WordTools/Services/Settings/InsertPhotosSettingsResolver.cs`
- Create: `WordTools/Services/Settings/IInsertPhotosUserSettingsStore.cs`
- Create: `WordTools/Services/Settings/IInsertPhotosDocumentSettingsStore.cs`
- Create: `WordTools/Services/Settings/IInsertPhotosSessionSettingsStore.cs`
- Create: `WordTools/Services/Settings/RegistryInsertPhotosSettingsStore.cs`
- Create: `WordTools/Services/Settings/WordDocumentInsertPhotosSettingsStore.cs`
- Create: `WordTools/Services/Settings/InsertPhotosSessionSettingsStore.cs`
- Create: `WordTools/Services/Settings/InsertPhotosSettingsService.cs`
- Create: `WordTools/Services/Settings/ILoggingSettingsStore.cs`
- Create: `WordTools/Services/Settings/RegistryLoggingSettingsStore.cs`
- Create: `WordTools/Services/Settings/LoggingSettingsService.cs`
- Reference: `WordTools/Services/LoggingOptionsStateController.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `WordTools.Tests/InsertPhotosSettingsResolverTests.cs`
- Modify: `WordTools.Tests/InsertPhotosSettingsContractTests.cs`

- [ ] `InsertPhotosSettingsSnapshot` 只表达值和来源，不引用 Word `Document`、Registry 或 WinForms 控件；每个可覆盖值携带 `DocumentOverride`/`UserDefault` 来源用于诊断。
- [ ] `InsertPhotosSettingsResolver` 为纯函数，唯一实现逐键 `ResolutionPolicy`、非法值归默认值和来源诊断；它不得把所有键简化为同一回退规则，也不得写任何介质。
- [ ] 三个 store 接口按作用域分开，避免一个大接口重新制造多真源；接口方法使用设置快照/作用域 DTO，不暴露注册表键名或文档属性名。
- [ ] `RegistryInsertPhotosSettingsStore` 独占 `HKCU\Software\WordTools` 中插图默认值；保留现有键名和兼容解析，不做无关迁移。
- [ ] `WordDocumentInsertPhotosSettingsStore` 独占文档自定义属性；COM 异常转换为可诊断的读取/写入结果，不能静默把写失败伪装成成功。
- [ ] `InsertPhotosSessionSettingsStore` 独占每行图片数，默认 2，范围 1..4；不得访问注册表。
- [ ] `InsertPhotosSettingsService` 是读取有效设置和执行显式保存命令的唯一用例入口；保存动作按作用域调用 store，部分失败返回结构化结果。
- [ ] `RegistryLoggingSettingsStore` 单独拥有详细/基准日志键的持久化；`LoggingSettingsService` 编排读写并复用现有 `LoggingOptionsStateController` 的联动规则，不得复制该规则或另建同义 policy。
- [ ] 更新两个项目的显式编译清单；运行 resolver/contract/session/logging 单测。
- [ ] Commit: `refactor(config): introduce scoped settings authorities`

**设计检查:** 如果 `InsertPhotosSettingsService` 开始包含 UI 控件读取、Word 选择区判断或业务请求构造，立即停止；这些不属于配置所有权。

### Task 6: 迁移配置调用方并删除 `ConfigService`

**Files:**
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Modify: `WordTools/RibbonController.cs`
- Modify: `WordTools/ThisAddIn.cs`
- Modify: `WordTools/Services/InsertionResultPresenter.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Delete: `WordTools/Services/ConfigService.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Rename/Delete: `WordTools.Tests/ConfigServiceImagesPerRowTests.cs`
- Rename/Delete: `WordTools.Tests/ConfigServiceNativeNumberingTests.cs`
- Rename/Delete: `WordTools.Tests/ConfigServiceRemoveFilenameNumberPrefixTests.cs`
- Modify: `WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`
- Modify: `docs/architecture/architecture-migration-ledger.md`

- [ ] 为应用组合根建立明确实例：窗体获得 `InsertPhotosSettingsService`，Ribbon/结果呈现获得 `LoggingSettingsService`；不要让每个调用点自行 `new` 注册表 store。
- [ ] 窗体加载时只调用一次 `LoadEffective(document)` 并投影到控件；保存时构造一次保存命令。文件夹选择过程不得绕过服务直接保存用户默认。
- [ ] Ribbon、自动化状态、结果呈现和协调器迁移到 `LoggingSettingsService`；协调器不再知道注册表或通用 ConfigService。
- [ ] 将旧测试迁移为新所有者测试，保留所有有效断言；删除测试名中的 `ConfigService`，避免文档继续指向已删除权威。
- [ ] 删除 `ConfigService.cs` 及两个 csproj 中对应链接；执行 `rg -n "ConfigService" WordTools WordTools.Tests`，预期生产/测试代码零命中，历史文档命中可保留。
- [ ] 把结构预算从 5 降到 0，并启用“文件不存在 + 无生产调用 + 注册表/文档写入只有指定 store”断言。
- [ ] 记录净删除：旧服务和旧调用代码删除行数减去新设置模块行数；若净新增为正，解释新增边界为何不是平移上帝模块，并确认旧写路径确实归零。
- [ ] Commit: `refactor(config): remove ambiguous ConfigService authority`

### Task 7: 把编号选项规则收敛到生产必经路径

**Files:**
- Create: `WordTools/Services/Numbering/NumberingOptionsPolicy.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertOptions.cs`
- Modify: `WordTools/Services/InsertPhotosNumberingUiState.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Delete: `WordTools/Services/Numbering/NativeNumberingPolicy.cs`
- Modify: `WordTools.Tests/BatchInsertOptionsTests.cs`
- Modify: `WordTools.Tests/InsertPhotosNumberingUiStateTests.cs`
- Rename/Delete: `WordTools.Tests/NativeNumberingPolicyTests.cs`
- Modify: `WordTools.Tests/TableNumberingNativeWriteTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] 先把冲突决策写成测试：原生编号只支持“编号在描述前”；任何 UI 或自动化输入的 `native=true, position=after` 都由 `NumberingOptionsPolicy` 归一化为 `before`，并返回 `WasNormalized=true` 供 UI/自动化诊断。
- [ ] `NumberingOptionsPolicy` 同时校验 alignment/position 范围；不要让 `BatchInsertOptions`、UI state 和执行器分别维护数值规则。
- [ ] 让 `BatchInsertOptions.Create` 必经 policy；这是防止 headless/自动化绕过 UI 的关键关口。
- [ ] `InsertPhotosNumberingUiState` 只根据 policy 结果设置 Enabled/Checked，不再拥有纠正规则。
- [ ] 自动化 builder 使用同一 policy，并在响应/日志中暴露是否发生归一化；保持既有请求字段兼容。
- [ ] 删除 `NativeNumberingPolicy` 及其独立结果类型，迁移所有测试到新 policy；执行 `rg` 证明旧类型零命中。
- [ ] 添加执行器防御断言：执行器收到的 options 已合法；不再静默忽略 position。
- [ ] 运行编号/UI/BatchInsertOptions 定向测试和完整 xUnit。
- [ ] Commit: `refactor(numbering): centralize option policy`

### Task 8: 为三条编号刷新路径建立等价性特征集

**Files:**
- Create: `WordTools.Tests/NumberingRefreshCharacterizationTests.cs`
- Create: `automation/tests/test_numbering_refresh_contract.py`
- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/ComN01Runner.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/RibbonN01Runner.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Reference: `WordTools/Services/Numbering/NumberingRefreshPipeline.cs`
- Reference: `WordTools/Services/Numbering/NumberingRefreshPlan.cs`
- Reference: `WordTools/Services/Numbering/NumberingRefreshPlanner.cs`

- [ ] 建立纯快照样例：完整图片/描述配对、部分行、合并单元格不可读、无图片但有编号、孤立编号、文本编号、原生编号、光标在首行/中间/末尾、编号已连续、编号缺失、编号跳号。
- [ ] 对每个样例明确期望操作序列：`Clear`、`WriteText`、`WriteNative`、`Skip`、`Failure`；不能只断言最终计数。
- [ ] 用当前实现捕获三条路径的差异，分类为“必须保留的业务语义”“历史优化导致的偶然差异”“无法确认”；无法确认项进入真实 Word 验证，不猜测。
- [ ] 特别固定当前 planner 回退条件 `!HasImageRows`、`HasStrayNumbering` 的清理结果，确保统一后不会遗失孤立编号清理。
- [ ] 增加性能基线但不把它当正确性替代：记录 COM 读取次数、写入次数、DoEvents 次数和 50/200/1000 单元格耗时。
- [ ] 运行纯单测和 NumberingRefresh E2E 可运行部分；真实 COM 场景未跑时状态必须保持“待验证”。
- [ ] Commit: `test(numbering): characterize refresh semantics`

### Task 9: 用单一计划模型取代编号刷新三分支

**Files:**
- Modify: `WordTools/Services/Numbering/NumberingRefreshPlan.cs`
- Modify: `WordTools/Services/Numbering/NumberingRefreshPlanner.cs`
- Create: `WordTools/Services/Numbering/WordNumberingRefreshSnapshotReader.cs`
- Create: `WordTools/Services/Numbering/WordNumberingRefreshPlanExecutor.cs`
- Create: `WordTools/Services/Numbering/NumberingRefreshUseCase.cs`
- Modify: `WordTools/Services/NumberingRefreshService.cs`
- Delete: `WordTools/Services/Numbering/NumberingRefreshPipeline.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `WordTools.Tests/NumberingRefreshCharacterizationTests.cs`
- Modify: `WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`

- [ ] 扩展 plan，使其完整表达正常重排、孤立编号清理、无图片场景和原生编号写入；plan 必须包含目标坐标、期望编号、操作类型、跳过原因和诊断，不让 executor 再推导业务语义。
- [ ] `WordNumberingRefreshSnapshotReader` 单次读取表格事实并缓存；它可以处理 COM 不可读格，但不得决定编号如何修复。
- [ ] `NumberingRefreshPlanner` 成为唯一语义决策点；它不引用 COM、WinForms、Regex 直接读取或消息框。
- [ ] `WordNumberingRefreshPlanExecutor` 只执行 plan、管理 native session、收集成功/失败和进度；它不得根据 cell 内容选择另一套算法。
- [ ] `NumberingRefreshUseCase` 负责 snapshot -> plan -> execute 的固定流水线；`NumberingRefreshService` 保留对外 API 但只依赖 use case。
- [ ] 从旧 pipeline 删除正则快速分支和 InlineShapes 回退分支，然后删除整个文件及 csproj 项；不能保留死代码作“保险”。
- [ ] 将结构预算从 3 降到 1，并启用 `NumberingRefreshPipeline.cs` 不存在断言。
- [ ] 运行特征集，要求每个已分类行为与 Task 8 决策一致；性能不得超过基线的 20%，否则先优化 snapshot 批量读取，不新增语义分支。
- [ ] 在真实 Word 中覆盖文本/原生、孤立编号、合并表格和中途取消；保存文档后重新打开核验，而非只观察内存对象。
- [ ] Commit: `refactor(numbering): replace refresh branches with one plan`

### Task 10: 建立唯一插图请求工厂

**Files:**
- Create: `WordTools/Services/InsertPhotos/InsertPhotosRequest.cs`
- Create: `WordTools/Services/InsertPhotos/InsertPhotosInput.cs`
- Create: `WordTools/Services/InsertPhotos/InsertPhotosRequestFactory.cs`
- Create: `WordTools/Services/InsertPhotos/InsertPhotosRequestFactoryResult.cs`
- Delete: `WordTools/Forms/InsertPhotosRequest.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs`
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Create: `WordTools.Tests/InsertPhotosRequestFactoryTests.cs`
- Modify: `WordTools.Tests/AutomationAdapterTests.cs`
- Modify: `WordTools.Tests/InsertPhotosAutomationGateTests.cs`
- Modify: `WordTools.Tests/Tests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] 先写表驱动测试覆盖文件夹、选中文件、空路径、文件不存在、无支持图片、重复文件、描述模式、续插、编号归一化和每行图片数。
- [ ] 将 `InsertPhotosRequestMode` 与 `InsertPhotosRequest` 从 `WordTools.Forms` 迁入 `WordTools.Services.InsertPhotos`；更新窗体、自动化 builder、orchestrator 和测试的 namespace 引用。除 `Services/Adapters` 中职责明确的 WinForms 适配器外，生产 service 不得继续依赖 UI namespace。
- [ ] 在删除旧公开类型前检查仓库发布文档、COM 可见面和已知外部程序集消费者；若存在已确认消费者，登记带删除版本的兼容适配器，不允许保留第二套请求模型或复制字段映射。
- [ ] `InsertPhotosInput` 表达来源类型和原始输入；不引用具体 WinForms 控件。
- [ ] `InsertPhotosRequestFactory` 唯一组合设置快照、文件服务结果、编号 policy 与 `InsertPhotosRequest`；失败返回字段级错误，不弹窗。
- [ ] 文件夹按钮、选择文件按钮和自动化 builder 都调用 factory；不同适配器只负责获得原始输入和展示错误。
- [ ] 删除窗体中的两个 `new InsertPhotosRequest` 和自动化 builder 的重复构造规则；最终允许的直接构造只在 factory 内。
- [ ] 修改旧源码字符串断言，改为行为/依赖断言，避免测试强迫上帝窗体保留实现细节。
- [ ] 把请求构造结构预算从 3 降到 1。
- [ ] 把“非 UI 适配器服务对 `WordTools.Forms` 的依赖”预算从 2 降到 0，并启用实际编译输入扫描断言；`Services/Adapters` 必须按允许名单逐文件登记，不能用整目录豁免未来新增旁路。
- [ ] Commit: `refactor(insert): centralize request construction`

### Task 11: 按视图、状态和交互拆解 `InsertPhotosForm`

**Files:**
- Create: `WordTools/Forms/InsertPhotosFormState.cs`
- Create: `WordTools/Forms/InsertPhotosFormPresenter.cs`
- Create: `WordTools/Services/InsertPhotos/InsertPhotosAutomationSnapshotBuilder.cs`
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Create: `WordTools.Tests/InsertPhotosFormPresenterTests.cs`
- Modify: `WordTools.Tests/InsertPhotosFormLayoutTests.cs`
- Modify: `WordTools.Tests/InsertPhotosAutomationGateTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] `InsertPhotosFormState` 只包含可序列化/可测试的视图状态；控件是投影，不是状态权威。
- [ ] `InsertPhotosFormPresenter` 只编排 load/save、编号 policy、请求 factory 和错误反馈；不得直接操作 Word COM 或执行批量插图。
- [ ] 自动化快照 builder 从 state 生成稳定 JSON DTO；窗体不手拼 JSON，也不为自动化保留第二套状态。
- [ ] 窗体仅保留控件创建、布局、事件绑定、state <-> controls 同步和触发 presenter；所有字段校验和请求组合离开窗体。
- [ ] 删除重复的文件夹/文件请求构造、配置逐键读写、编号规则和自动化 JSON 逻辑。
- [ ] 运行 presenter、布局、automation gate 和 request factory 测试；对关键 UI 执行真实 Word 键盘导航、Tab 顺序、启停状态和高 DPI 检查。
- [ ] 检查 `InsertPhotosForm.cs <= 550` 且模块合同只剩“视图/事件/控件同步”；若行数达标但仍拥有业务规则，视为未完成。
- [ ] Commit: `refactor(ui): make insert photos form a thin adapter`

### Task 12: 锁定普通插入与续插生命周期的共同协议

**Files:**
- Create: `WordTools.Tests/BatchInsertRunSessionTests.cs`
- Modify: `WordTools.Tests/BatchInsertNormalExecutorTests.cs`
- Modify: `WordTools.Tests/BatchInsertRecoverySessionTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationStateTests.cs`
- Reference: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Reference: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`

- [ ] 把两种模式的生命周期写成同一状态机：Validate -> ResolveTarget -> Prepare -> ConfirmRisk -> CreateRecovery -> EnterPerformanceMode -> ExecuteMode -> PresentResult -> Audit -> Dispose。
- [ ] 为每个状态固定失败/取消/异常后的清理：ScreenUpdating、状态栏、ESC monitor、undo/recovery、progress form、审计结束事件。
- [ ] 写调用顺序测试覆盖正常、用户取消、风险拒绝、准备失败、执行中异常、部分成功、恢复失败。
- [ ] 证明普通模式与续插模式的差异只在 target/plan/execute 三个策略点；其余生命周期期望完全相同。
- [ ] 运行测试并确认新增 session 测试先因缺少生产类型失败。
- [ ] Commit: `test(batch): define one run lifecycle contract`

### Task 13: 提取唯一运行会话并删除协调器重复生命周期

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertRunSession.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertModeExecution.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs`
- Modify: `WordTools/Services/ProgressService.cs`
- Modify: `WordTools.Tests/BatchInsertRunSessionTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] `BatchInsertRunSession` 独占共同生命周期、资源清理和终态审计；构造时注入已有端口，不自行查找全局服务。
- [ ] `BatchInsertModeExecution` 仅表达模式特有的 resolve/prepare/execute 委托或策略；不要创建包含全部依赖的第二个 coordinator。
- [ ] 普通和续插 executor 只实现模式差异；风险确认、恢复、性能模式、进度和结果呈现全部由 session 调用一次。
- [ ] `BatchInsertRunCoordinator` 保留唯一 `Run(request, resolvedTarget)` 入口，负责选择 mode execution 并启动 session；不再含两段生命周期。
- [ ] 删除重复的 try/finally、风险确认、恢复会话、进度完成和审计终态代码；用测试证明清理顺序不变。
- [ ] 检查 coordinator <= 350 行，且共同生命周期关键调用每个只出现一次。
- [ ] 在普通/续插、取消、错误、恢复场景运行完整单测和可用 E2E；真实 Word 验证状态栏、ScreenUpdating 和撤销栈恢复。
- [ ] Commit: `refactor(batch): centralize run lifecycle`

### Task 14: 把 `TableService` 的写权限迁移到已有边界

**Files:**
- Modify: `WordTools/Services/Tables/TableStructureService.cs`
- Modify: `WordTools/Services/Tables/TableCellInspector.cs`
- Modify: `WordTools/Services/Tables/TableColumnShapeService.cs`
- Modify: `WordTools/Services/Tables/TableRowFormatService.cs`
- Create: `WordTools/Services/Tables/WordTableSelectionReader.cs`
- Create: `WordTools/Services/Tables/TableDescriptionWriter.cs`
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertTargetResolver.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertPlanPreparationSource.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Modify: `WordTools/Services/NumberingRefreshService.cs`
- Modify: `WordTools/Services/Numbering/WordNumberingRefreshSnapshotReader.cs`
- Modify: `WordTools/Services/Numbering/WordNumberingRefreshPlanExecutor.cs`
- Modify: `WordTools/Services/Numbering/NumberingRefreshUseCase.cs`
- Create: `WordTools.Tests/TableServiceOwnershipTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] 先用 CodeGraph 按方法调用方分类：选择读取、cell 可用性、结构修改、格式修复、描述写入、编号清理。每个方法只能迁入一个所有者。
- [ ] 选择/当前表读取迁入 `WordTableSelectionReader`；只读 cell 判定迁入现有 `TableCellInspector`，不得创建同义 inspector。
- [ ] 增删行、合并、标题行和表形状修改迁入现有 `TableStructureService`/`TableColumnShapeService`/`TableRowFormatService`。
- [ ] 描述内容写入迁入 `TableDescriptionWriter`；编号清理迁入编号领域，而不是留在通用表服务。
- [ ] 逐调用方迁移并删除旧方法实现；临时 `TableService` 门面只允许转发尚未迁移的外部兼容 API，登记 `EX-ARCH-001`，最晚在版本 1.5.0 删除，且禁止新调用。
- [ ] 添加所有权测试：新生产代码不得调用 `TableService`；指定写方法只能存在于对应 owner；门面不得包含判断/循环/COM 写入。
- [ ] 将 `TableService.cs` 降到 <= 250 行；如果没有确认的外部兼容消费者，直接删除而非保留门面。
- [ ] 对合并表格、非第一列选择、描述行、标题行、N 列布局执行真实 Word 定向回归。
- [ ] Commit: `refactor(table): transfer responsibilities to focused owners`

### Task 15: 分离图片纯逻辑与 Word COM 写入

**Files:**
- Create: `WordTools/Services/Images/ImageDimensionPolicy.cs`
- Create: `WordTools/Services/Images/WordImageCellWriter.cs`
- Create: `WordTools/Services/Images/WordImageBatchOperations.cs`
- Modify: `WordTools/Services/ImageService.cs`
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Create: `WordTools.Tests/ImageDimensionPolicyTests.cs`
- Create: `WordTools.Tests/ImageServiceOwnershipTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [ ] 把 cm/point 换算、高度解析、范围校验迁入纯 `ImageDimensionPolicy`，使用 invariant/当前文化行为由特征测试明确，不在迁移时悄悄改变小数解析。
- [ ] 把单格插入、替换、尺寸应用、COM 重试和错误分类迁入 `WordImageCellWriter`；它是图片单元格写入唯一 owner。
- [ ] 把批量 resize、批量加行/预分配编排迁入 `WordImageBatchOperations`，表结构写入仍通过 `TableStructureService`，不能重新拥有 Rows.Add。
- [ ] 逐调用方迁移；临时 `ImageService` 门面登记 `EX-ARCH-002`，最晚 1.5.0 删除，且不能包含分支、循环或 COM 写入。
- [ ] 添加所有权测试与纯逻辑测试；将 `ImageService.cs` 降到 <= 200 行，无外部兼容证据时直接删除。
- [ ] 用真实 Word 覆盖损坏图片、超大图片、锁定文件、空单元格、已有图片覆盖、批量预分配和取消。
- [ ] Commit: `refactor(image): isolate policy from Word writes`

### Task 16: 收紧最终预算、删除迁移脚手架

**Files:**
- Modify: `WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs`
- Modify: `docs/architecture/wordtools-governance-baseline.md`
- Modify: `docs/architecture/architecture-migration-ledger.md`
- Modify: `README.md` only if it currently documents affected entry/config/installer contracts
- Delete: all expired compatibility files and obsolete tests identified in Tasks 3-15

- [ ] 把所有冻结阈值改为第 2.3 节最终目标；删除 `Skip`，结构测试必须全部实际执行。
- [ ] 扫描生产编译输入，证明：注册写入 1、ConfigService 0、编号刷新语义 1、请求工厂 1、旧 pipeline 0、生产代码新增 `TableService`/`ImageService` 调用 0。
- [ ] 检查例外租约。若 1.5.0 尚未到但门面仍需保留，必须列出确认过的外部消费者；没有证据则删除门面。
- [ ] 对每个迁移 ID 记录 old owner 删除证据、new owner 生产调用证据、测试证据、真实宿主证据和净删除行数。
- [ ] 生成变更前后 CodeGraph 查询快照，确认调用边从适配器汇聚到唯一用例/owner，而非仅文件变小。
- [ ] 更新 README 时只改受影响的当前事实；历史计划不改写为“已完成”。
- [ ] 运行 `rg -n "TODO|TBD|placeholder|临时保留|后续处理"` 覆盖本次新增/修改文件；任何命中必须解释为真实产品文案，否则删除。
- [ ] Commit: `test(architecture): enforce final convergence budgets`

### Task 17: 静态与自动化验证总闸门

**Files:**
- Verify only; failures are fixed in the owning task, not patched here with bypasses

- [ ] `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore`
- [ ] `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore --filter FullyQualifiedName~Architecture`
- [ ] `pytest -q automation/tests/test_registration_authority_contract.py automation/tests/test_register_core.py automation/tests/test_numbering_refresh_contract.py`
- [ ] `pytest -q automation/tests`；分别报告 pass/fail/error/skip，ACL setup error 未解决时不得写“全绿”。
- [ ] 使用仓库支持的 Visual Studio/MSBuild + Office PIA 环境构建 VSTO；`dotnet build` 的 PIA 解析失败只作为环境诊断，不替代正式构建。
- [ ] `git diff --check`
- [ ] `git status --short`，确认没有误纳入用户原有改动、测试输出、安装包或日志。
- [ ] `codegraph status` 后执行关键查询：registration writer callers、settings writer callers、numbering refresh callers、TableService/ImageService callers。
- [ ] 汇总每个不变量的证据；缺少任何一层时状态写 `BLOCKED` 或 `PARTIAL`，不能写 `DONE`。

### Task 18: 真实 Word、COM 与安装器验收

**Files:**
- Create: `docs/architecture/architecture-convergence-acceptance.md`
- Reference: `automation/dotnet/BatchInsertUIE2E/Program.cs`
- Reference: `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs`
- Reference: `automation/dotnet/BatchInsertUIE2E/DocumentAnalyzer.cs`
- Reference: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Reference: `automation/dotnet/NumberingRefreshE2E/ComN01Runner.cs`
- Reference: `automation/dotnet/NumberingRefreshE2E/RibbonN01Runner.cs`
- Reference: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Reference: `build-installer.ps1`
- Reference: generated installer from `Output/WordToolbox_Setup_*.exe`

- [ ] 在支持的 Word 位数矩阵执行加载：冷启动、禁用后重启、注册后加载、注销后不加载；记录 Office 版本、位数、Windows 版本、安装包哈希。
- [ ] 插图 UI 验收：文件夹/选中文件、1..4 图/行、描述来源、根目录/子目录、续插、取消、错误详情、日志开关。
- [ ] 配置作用域验收：同一文档重开保留文档覆盖；新文档使用用户默认；新 Word 进程 ImagesPerRow 恢复 2；手工更改后同一会话保留。
- [ ] 编号选项验收：UI 与自动化对原生 + after 得到同一归一化结果；执行器不再静默选择另一行为。
- [ ] 编号刷新验收：文本/原生、部分行、孤立编号、合并单元格、光标中段、撤销、保存重开。
- [ ] 安装器验收：全新安装、覆盖升级、修复、卸载、失败回滚；核对文件、COM 注册、Office/WPS Addins 键和卸载残留。
- [ ] 可访问性/交互验收：键盘、焦点、Tab 顺序、高 DPI、屏幕阅读器名称；这与单元测试单独报告。
- [ ] 性能验收：使用同一文档夹具比较基线和新实现，记录中位数/P95、COM 读写次数；性能回归 >20% 时回到 owner 内优化，不恢复第二语义路径。
- [ ] 文档逐项链接日志/截图/结果；未执行项明确写“未验证”，不能推断通过。
- [ ] Commit: `docs(architecture): record convergence acceptance evidence`

---

## 5. 提交与回滚策略

- 每个 Task 独立提交；提交顺序必须保持“测试/合同 -> 新权威 -> 调用方迁移 -> 旧实现删除 -> 闸门收紧”。
- 回滚只能按完整波次回滚，不能只恢复旧写路径而保留新权威，否则会重新产生双写。
- 注册、配置、编号刷新三个 P1 波次不并行修改同一文件；`InsertPhotosForm.cs` 和 `BatchInsertRunCoordinator.cs` 的拆分必须在前置权威迁移后进行，避免反复冲突。
- 每次提交前：`git diff --cached --name-only` 确认范围，`git diff --cached --check` 检查补丁，运行本 Task 定向测试。
- 每个大波次结束：完整 xUnit + 相关 pytest + CodeGraph 调用图；真实宿主验收按 Task 18 单列，不用模拟层代替。

## 6. 推荐执行顺序与里程碑

1. **M0 治理护栏：** Tasks 0-1。只冻结与测量，不宣称修复。
2. **M1 写入权威：** Tasks 2-6。先注册，再配置；关闭多写入者风险。
3. **M2 编号权威：** Tasks 7-9。先收敛选项 policy，再收敛刷新算法。
4. **M3 入口适配器瘦身：** Tasks 10-11。请求工厂先于窗体拆分。
5. **M4 运行生命周期：** Tasks 12-13。先特征状态机，再删除重复流程。
6. **M5 大模块所有权迁移：** Tasks 14-15。优先复用现有 Tables 子模块，避免分布式上帝模块。
7. **M6 关闭治理：** Tasks 16-18。最终预算、自动化、真实 Word/安装器分层验收。

每个里程碑都可暂停发布，但只有完成 M6 且所有 P1 项具备三层证据后，才能把本次治理标记为完成。M0 的测试护栏、M1/M2 的兼容门面或“代码已编译”都不能单独构成完成证据。

## 7. 最终完成定义

- 注册入口仍可有多个，但所有 live/preview 注册与注销动作来自一个计划器和一个执行器。
- 文档、用户、会话设置的作用域和冲突策略可由纯测试解释；`ConfigService` 已删除，直接写入者唯一。
- 编号选项规则在 UI、自动化、BatchInsertOptions 中一致且生产必经；旧 policy 已删除。
- 编号刷新只有 snapshot -> plan -> execute 一条语义路径；旧 pipeline、快速路径和回退算法已删除。
- 插图请求只有一个 factory；窗体只负责 UI 适配，不拥有设置、验证、请求或自动化规则。
- 普通与续插共享一个运行生命周期；协调器不再复制风险、恢复、进度、审计与清理。
- `TableService`/`ImageService` 的职责已实际转移并有删除证据；不是只加同义类。
- 所有架构预算到达最终值，所有例外租约有证据或已删除。
- xUnit、pytest、正式 VSTO 构建、真实 Word、真实注册/安装、可访问性和性能结果分层报告；任何未运行层明确标注未验证。

---

## 8. Grill-me 自主审查与专业复审记录（2026-09-18）

### 8.1 审查方式

- 按 `grill-me` 规则逐个追问计划的前提、依赖方向、所有权和可执行性；能从源码、项目清单、Git 状态或 CodeGraph 回答的问题均已自行核验，没有转交用户回答。
- 第二遍以架构治理、迁移风险、Office/COM 兼容性和计划可执行性复审。
- 本节只记录会阻止安全执行或会把治理导向错误架构的事项；非阻塞优化意见不进入记录。

### 8.2 阻塞项

| ID | 状态 | 阻塞证据 | 处理结果 / 解除条件 |
|---|---|---|---|
| BLK-01 | **RESOLVED WITH BASELINE** | 审查时工作树在安装、窗体、协调器、配置、编号、项目清单和测试上存在相互重叠的未提交修改，无法安全开始治理。 | 已按逻辑边界独立固化：`84b4ad2 fix(insert): preserve session and numbering defaults` 与 `000f128 chore(release): prepare version 1.4.0`。xUnit 515/515、版本相关 pytest 4/4 通过；`.superpowers/`、`.vscode/` 未纳入。治理从 `000f1286ee083aa669e8cfa174dc4378c3871310` 起算。 |
| BLK-02 | **RESOLVED IN PLAN** | 原计划把全部文档设置统一定义为“文档缺失即回退用户默认”，但当前 `ConfigService` 只有图片高度和最后目录这样回退；描述/前缀/目录范围布尔项在传入文档时不回退注册表，并分别使用 `false`/`true` 默认值。原方案会在重构中静默改变产品行为。 | Task 4-5 已改成逐键 `ResolutionPolicy`，先保持现有可观察语义；任何统一 fallback 都必须作为独立产品行为变更审批和验收。 |
| BLK-03 | **RESOLVED IN PLAN** | 原计划让 service 层的 `InsertPhotosRequestFactory` 构造位于 `WordTools.Forms` 的 `InsertPhotosRequest`，继续造成领域/用例层反向依赖 UI；这与 `INV-DEPENDENCY` 自相矛盾。 | Task 10 已改为把请求契约迁入 `WordTools.Services.InsertPhotos`，删除旧 Forms 文件，并增加非 UI 适配器 service 对 `WordTools.Forms` 零依赖预算；现有三个 WinForms adapter 逐文件列入允许名单，公开类型删除前增加外部消费者检查。 |
| BLK-04 | **RESOLVED IN PLAN** | 原计划新增 `LoggingSettingsService`，但没有说明与现有 `LoggingOptionsStateController` 的关系，可能产生第二套“详细日志关闭时基准日志关闭”规则权威。 | 权威登记和 Task 5 已拆清：`RegistryLoggingSettingsStore` 只拥有持久化，`LoggingSettingsService` 只编排，现有 `LoggingOptionsStateController` 继续唯一拥有联动规则。 |
| BLK-05 | **RESOLVED IN PLAN** | Task 11 引用了不存在的 `WordTools/Forms/InsertPhotosRequestEventArgs.cs`，执行时会直接中断。实际请求类型位于 `WordTools/Forms/InsertPhotosRequest.cs`。 | 已删除错误路径，并把真实请求类型迁移纳入 Task 10 的精确文件清单。 |

### 8.3 专业复审结论

**结论：APPROVED TO START TASK 0。** 计划中的内部架构阻塞已在原文修正，BLK-01 已通过两个独立基线提交解除。Task 0 仍必须重新记录实时分支、提交、工作树、CodeGraph 和测试证据；该要求是执行闸门，不授权纳入 `.superpowers/`、`.vscode/` 或其他未列明文件。
