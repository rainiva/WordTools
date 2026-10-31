# WordTools 架构治理基线（冻结）

> 本文件是 `docs/superpowers/plans/2026-09-18-architecture-convergence-remediation.md` 治理工作的实时基线与不变量登记表。
> 结构测试 `WordTools.Tests/Architecture/ArchitectureConvergenceTests.cs` 以本文件的预算为准。
> **本文件记录的是执行 Task 0 时实测的实时状态，不是计划正文中的历史快照。**

## 2026-10-07 当前口径补充

以下修订优先于早期快照：生产源目录的所有 C# 文件必须被 Compile 清单登记；`ImageService.cs` 与 `TableService.cs` 必须实际不存在。`InsertPhotosForm` 所有编译 partial 合计上限 1191，主文件上限仍为 1104；布局职责保留在视图。仅 Word x64 允许产品注册，WPS 探测/适配及矩阵删除，Word x86 只保留拒绝验证和旧安装清理。到期租约的关闭依据与未运行验收见 `architecture-migration-ledger.md` 的当前修复状态。

## 1. 实时基线（Task 0 采集）

| 项 | 实测值 |
|---|---|
| 采集日期 | 2026-09-18 |
| 分支 | `main` |
| HEAD 提交 | `194b0387e382374d2bb5de2dee04f25c380e76bd`（`docs(architecture): add convergence remediation plan`） |
| 治理执行基线提交 | `000f128 chore(release): prepare version 1.4.0`（计划正文指定的功能/发布基线；HEAD 在其之上仅多了计划文档本身） |
| 工作树 | 干净；仅 `.superpowers/`、`.vscode/` 为未跟踪本地文件，**不属于治理提交范围** |
| CodeGraph | **不可用**（当前环境 `codegraph` 命令不存在）。Task 0 起降级为「显式 csproj 编译清单解析 + Grep 结构断言」；后续任务在恢复 CodeGraph 前，调用图审查以源码引用扫描替代，并如实标注为降级证据 |

### 1.1 测试与验证快照（实时）

| 验证 | 命令 | 实测结果 | 判定 |
|---|---|---|---|
| xUnit 完整（Task 0 基线，未含治理测试） | `dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore` | 首跑 通过 514 / 失败 1 / 总计 515；复跑同命令 通过 515 / 失败 0 | 唯一失败为 `BatchInsertRiskConfirmationDialogLayoutTests.Primary_button_becomes_confirmable_after_three_seconds_of_focus`。倒计时依赖真实窗口焦点泵，非交互环境**间歇性**失败（同一提交两次运行结果不同）。**属 flaky 环境性测试，非源码回归**；不得为凑数删除/跳过它，真实宿主下应稳定通过。 |
| xUnit 完整（Task 1 加入架构棘轮后） | 同上 | 通过 528 / 失败 0 / 跳过 5 / 总计 533 | 新增 `ArchitectureConvergenceTests` 13 通过 + 5 Skip（最终目标，附台账 ID）；flaky 焦点测试本次通过 |
| pytest | `python -m pytest -q automation/tests` | 通过 388 / 错误 32 / 去选 59（2.06s） | 32 个 setup/error 计数与计划快照一致；计划归因为临时目录 ACL 环境阻塞。本次仅复现计数，未逐项重验根因。**不得合并计为源码失败，也不得宣称 pytest 全绿** |
| VSTO 正式构建 | `dotnet build WordTools.sln --no-restore` | 当前 SDK 无法解析 Office PIA | **环境诊断**，不替代 Visual Studio/MSBuild + PIA 的正式构建，也不能据此判定源码构建失败 |
| 真实 Word/COM、注册/注销、安装/卸载 | 未执行 | — | **未验证**，留给 Task 18 |

> 结论：治理开始前，行为基线为「xUnit 514 通过 + 1 个焦点计时环境性失败」。任何后续任务不得通过删除/跳过该焦点测试来伪造全绿；如要处理必须在真实宿主下验证。

## 2. 架构不变量（INV）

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

## 3. 权威登记目标

| 概念 | 唯一权威/所有者 | 允许的读取投影 | 禁止旁路 |
|---|---|---|---|
| Word/WPS 注册计划与写入 | `installer/Registration/Registration.*.ps1`（按 `Metadata` 元数据 / `Plan` 纯规划 / `Execution` 唯一写入 分文件；`Invoke-WordToolsRegistration.ps1` 为唯一 CLI 适配器） | `Setup.iss`、`RegisterPlugin.ps1/.bat`、`Installer.Core.ps1`、`register-release-noninteractive.ps1` 只传参并消费统一结果 | 适配器直接执行 RegAsm 或写 Office Addins 键 |
| 文档插图设置 | `WordDocumentInsertPhotosSettingsStore` | `InsertPhotosSettingsService` 读取文档覆盖 | 窗体直接读写自定义文档属性 |
| 用户插图默认值 | `RegistryInsertPhotosSettingsStore` | `InsertPhotosSettingsService` 读取/写入用户默认 | 其他服务直接访问 `HKCU\Software\WordTools` |
| Word 会话布局状态 | `InsertPhotosSessionSettingsStore` | `InsertPhotosSettingsService` | 注册表持久化 `ImagesPerRow` |
| 日志设置持久化 | `LoggingSettingsService` + `RegistryLoggingSettingsStore` | Ribbon、结果呈现、自动化状态读取 | `ConfigService` 或调用方直接读注册表 |
| 日志开关联动规则 | 现有 `LoggingOptionsStateController` | `LoggingSettingsService` 和 UI 投影 | 新 service 复制「详细日志关闭时基准日志必须关闭」规则 |
| 有效插图设置 | `InsertPhotosSettingsResolver` + 逐键 `ResolutionPolicy` | UI 状态、请求工厂 | 各调用方自行写 fallback，或对所有键套用同一 fallback |
| 编号选项有效性 | `NumberingOptionsPolicy` | UI 状态、自动化请求、`BatchInsertOptions` | UI/执行器自行纠正原生编号位置 |
| 编号刷新语义 | `NumberingRefreshPlanner` 生成完整计划 | COM snapshot reader、COM plan executor | 正则快速语义或 InlineShapes 旧语义独立决策 |
| 插图请求构造 | `InsertPhotosRequestFactory` | 文件夹 UI、选中文件 UI、自动化 builder | 窗体内直接 `new InsertPhotosRequest` |
| 批量插图运行生命周期 | `BatchInsertRunSession` | 普通和续插模式执行器 | 两个模式各自重复风险/恢复/进度/审计生命周期 |
| 表格结构写入 | 现有 `TableStructureService` | 插图执行动作 | `TableService` 新增结构修改 |
| 图片单元格写入 | `WordImageCellWriter` | 普通/续插执行动作 | `ImageService` 继续混合解析与 COM 写入 |

## 4. 结构预算与棘轮（当前实测）

| 指标 | 当前实测 | 冻结上限 | 最终目标 | 测量方式 |
|---|---:|---:|---:|---|
| 注册写实现入口文件 | **1**（仅 `installer/Registration/Registration.Execution.ps1`，V2 Task 5 收敛：五个入口的 RegAsm / Office Addins 写入与安装状态记录写入全部内聚于此） | 1 | 1 | 扫描安装/脚本文件中的 RegAsm 与 Office Addins 写入原语（`RegAsm\.exe` / `New-ItemProperty` / `Set-ItemProperty` / `Remove-ItemProperty` / `reg add "HK` / `Registry.SetValue`），命中集合恰为唯一执行器 |
| `ConfigService.` 生产调用文件 | 0（Task 6 已全部迁移到 `WordToolsRuntime` 下的 `InsertPhotosSettingsService`/`LoggingSettingsService`） | 0 | 0，并删除 `ConfigService.cs`（**已达成**） | 从 `WordTools.csproj` 编译输入扫描 |
| 编号刷新语义分支 | **1**（唯一计划路径 `NumberingRefreshUseCase`：snapshot reader → planner → plan executor，V2 Task 7 收敛） | 1 | 1 | 结构测试：生产侧 `new WordNumberingPlanExecutor` 构造点恰为 1（`Services/Numbering/NumberingRefreshUseCase.cs`），且旧 regex/InlineShapes 路径进度文案（`正在快速更新编号`/`正在检查表格结构`/`正在重新编号`）零命中 |
| UI/自动化请求构造点 | **1**（仅 `Services/InsertPhotos/InsertPhotosRequestFactory.cs`，V2 Task 8 收敛：窗体两处与自动化入口一处自建合同全部改为「产出 `InsertPhotosInput` → 交给唯一工厂」） | 1 | 1（**已达成**） | 结构测试：对 `WordTools.csproj` 编译项逐文件跑正则，命中面含三类新建形态——裸名/限定名 `new ( qualified.)?InsertPhotosRequest\b` 与反射 `Activator.CreateInstance(typeof(InsertPhotosRequest)/"…InsertPhotosRequest")`；词边界用于区分 `new InsertPhotosRequestFactory()`。命中文件集合必须恰为上述工厂路径，且工厂内构造语句数锁为 1。扫描口径只含生产编译项，`WordTools.Tests` 与 `automation/dotnet/*` 各自工程不在口径内（属「口径不含」，非「已证明为零」） |
| 非 UI 适配器服务对 `WordTools.Forms` 依赖 | 0（Task 11 将窗体创建迁入 `InsertPhotosRequestDialogAdapter`；`Services/Adapters/*` 按允许名单豁免） | 0 | 0 | 扫描 `WordTools/Services` 编译输入，排除 `Services/Adapters`；命中集合必须为空 |
| `InsertPhotosRequest` 合同声明位置 | Forms 下合同声明文件数 **0**（合同现位于 `Services/InsertPhotos/InsertPhotosRequest.cs`；`Forms/InsertPhotosRequest.cs` 源文件与两处 csproj 编译项已删除） | 0 | 唯一服务层合同（**已达成**） | 项目清单 + 「`Forms/InsertPhotosRequest.cs` 不在编译项」+ **生产编译输入**内 `Forms.InsertPhotosRequest` 零命中（docs/ 与日志里的历史文本不在口径内） |
| `InsertPhotosForm.cs` | **1104**（V2 Task 9 为 1187；2026-10-02 Task 10b 把编号状态、会话保存反馈和自动化投影移出窗体，再减 83 行） | 1104 | 判据改定（2026-09-26 裁决 A）：只剩布局/控件同步/事件转发 + 旧逻辑物理删除 + 地板值棘轮只可再降；原「≤550」硬数字撤销 | 编译输入行数 + 模块合同测试 |
| `BatchInsertRunCoordinator.cs` | 79（Task 10 已将生命周期移入唯一会话；本行修正过期快照） | 79 | <=350 且只做请求分流与装配，无重复生命周期 | 生产编译输入行数独立棘轮 + 生命周期所有权测试 |
| `NumberingRefreshPipeline.cs` | 已删除（V2 Task 7 移除源文件与 csproj 编译项，生产侧零引用） | 0 | 删除（**已达成**） | 项目清单 + 文件不存在 + 生产源码零引用断言 |
| `ConfigService.cs` | 已删除（Task 6 移除源文件与两处 csproj 编译项） | 0 | 删除（**已达成**） | 项目清单 + 文件不存在断言 |
| `TableService.cs` | 已删除（2026-10-07 迁移最后一个已知反射消费者） | 0 | 禁止重新引入；EX-ARCH-001 关闭 | Compile 项、物理文件及生产调用删除门禁 |
| `ImageService.cs` | 已删除（2026-10-02 单图片写入迁入 WordImageCellWriter；生产与自动化源码无剩余消费者） | 禁止重新引入 | 门面删除已达成；尺寸计算进一步分离与行为验收另计 | 源文件/Compile 项删除门禁；EX-ARCH-002 关闭 |
| `Installer.Core.ps1` | 1431（2026-10-07 删除 WPS 探测/适配，统一产品准入） | 1431 | 编排无独立准入决策；注册写原语仍仅归 Registration.Execution | 模块所有权、独立行数棘轮、Word 只读 Probe/Plan/预览 |

**预算执行规则：** 每个提交指标只能持平或下降；临时上升即不得合并，除非本文件已登记带到期波次的例外租约。LOC 只是报警器，最终验收以所有权、依赖方向和旧路径删除为准。

> **V2 修订（2026-09-25）：** `InsertPhotosForm.cs` 冻结上限由本表第 4 节的 1394 **收紧为 1391，禁止再放宽**（V2 计划 §5）；Task 1 必须通过 `InsertPhotosSettingsCommandMapper` 把 Form 降回 ≤1391，不得以 ConfigService 删除抵消 Form 增长。注册写入口实测为 **5**（见第 7 节），本表第 4 节旧值 4 为 9-18 快照，已被 V2 全仓扫描证据取代。

> **V2 Task 5 修订（2026-09-25，INV-RATCHET 下调）：** 注册写实现入口冻结上限 **4 → 1**，实测同为 **1**。全仓唯一含写原语文件为 `installer/Registration/Registration.Execution.ps1`；`Setup.iss`、`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`Installer.Core.ps1`、`automation/scripts/register-release-noninteractive.ps1` 五个入口降级为纯参数适配器，只构造 `RegistrationPlan` 并消费统一结果，不再自带 RegAsm/注册表写入。REG-001 结构 Skip 已解除，第 7.2 节的 13 通过 / 3 跳过为 Task 0 历史快照。

> **V2 Task 7 修订（2026-09-25，INV-RATCHET 下调 + 口径变更）：** 编号刷新语义分支冻结上限 **3 → 1**。测量口径同时变更：旧口径在 `NumberingRefreshPipeline.cs` 内检测三条分支文案，该文件已随收敛删除，新口径以「生产侧 `new WordNumberingPlanExecutor` 构造点 = 1」+「旧路径进度文案零命中」为准（INV-OWNER / INV-DEPENDENCY）。同时删除该文件 934 行 LOC 棘轮项，NUM-REF 结构 Skip（`Numbering_refresh_pipeline_is_deleted`）已解除；第 7.3 节「编号刷新语义路径 3 / 934 行」为 Task 0 历史快照，不回改。等价性证据：`automation/tests/test_numbering_refresh_path_equivalence_e2e.py` 6 个 AC-EQ-* 案例全 GREEN，Task 6 的 4 条 `xfail(strict=True)` committed-RED 已翻正。

> **V2 Task 8 修订（2026-09-25，INV-RATCHET 下调 + 口径变更）：** 「UI/自动化请求构造点」实测与冻结上限 **3 → 1**，唯一构造点为 `Services/InsertPhotos/InsertPhotosRequestFactory.cs`；测量口径同时改为词边界正则 `new\s+InsertPhotosRequest\b`（旧口径会把合法工厂自身误计为构造点），扫描面仅 `WordTools/WordTools.csproj` 生产编译项 —— `WordTools.Tests`（Link 再编译）与 `automation/dotnet/*`（独立工程、反射构造）**在口径之外**，属「口径不含」而非「已证明为零」。`InsertPhotosRequest` 合同声明从 `WordTools.Forms` 迁到 `WordTools.Services`（命名空间未用 `WordTools.Services.InsertPhotos`：`InsertPhotosForm.cs` 处于 1391 行天花板，多一条 using 即破棘轮，先例见 `Services/BatchInsert/*`）。非适配器 Service 对 `WordTools.Forms` 依赖冻结上限 **2 → 1**（仅剩 `InsertPhotosOrchestrator`，归 Task 9/10）。REQ-001 最终目标断言 `Request_construction_owned_by_single_factory` 解除 Skip。

> **V2 Task 9 修订（2026-09-26，INV-RATCHET 下调 + 预算冲突登记）：** `InsertPhotosForm.cs` 冻结上限 **1391 → 1187**（测量口径不变：`WordTools/WordTools.csproj` 编译项物理行数 / 换行符计数）。本波为连续缩减、无文件拆分：决策与编排迁入 `Services/InsertPhotos/InsertPhotosPresenter.cs`，窗体实现应用层定义的窄合同 `IInsertPhotosViewPort`（9 成员，相对计划 §5.2 四成员示例的三处偏离理由已写入合同 XML 注释：聚焦目标是视图知识、模态选择对话框归视图、`DialogResult` 不得外泄给 presenter）。同时闭合两项既有登记待办：控件读取收敛为单一 `CaptureState()`（自动化 peek 由它投影），编号归一的加载期二次应用随窗体降级消失（presenter 原样传值，归一唯一点回到工厂内的 `NumberingOptionsPolicy`，由 `Non_native_numbering_keeps_the_number_after_the_description` 钉住；`UpdateAutoNumberingState()` 内的 `ApplyNativeNumberingConstraints()` 仅留作控件视觉反馈，委托同一 policy，归属裁决归 Task 10）。
>
> **##BLOCK_CLEAR## 预算冲突（2026-09-26 用户裁决 = 方案 A）：** 计划 §5 原要求 `InsertPhotosForm.cs` ≤ 550，真实抽取后的实测地板值为 **1187**，按 region 精确构成为「前置 1–349（字段与 DPI 常量 51、`S()`/ctor 25、自动化 peek 投影 53、`InitializeComponent` 48、`OnLoad` 26、行收放 machinery 120）+ `#region Layout` 551 + `#region View port` 168 + `#region Events` 114」。即单是 Layout 区（551）就超过整文件预算 550，「≤550」与「布局留在视图文件」在当前单文件计数口径下互斥。裁决后判据改为职责与所有权达标（窗体只剩布局/控件同步/事件转发、Services 不依赖 Forms、旧逻辑物理删除）+ 地板值 1187 棘轮只可再降，与 §4 预算执行规则「LOC 只是报警器」一致。选项 B（布局外迁 partial/Builder + 改计数口径）登记为后续可选优化，前置条件是 `InsertPhotosFormLayoutTests` 9 条门控 skip 先补成默认可跑的布局回归覆盖。本波未拆文件（棘轮按单文件计数，拆分即造假）、未放宽任何判据。

## 5. 执行闸门（每个波次依次通过）

1. **冻结闸门：** 结构测试先失败，证明能识别新增入口/写入者/超预算模块。
2. **下降闸门：** 新权威落地后至少一个结构指标下降；不能只有新增抽象。
3. **删除闸门：** 旧决策/写入代码、旧项目清单项、旧测试命名被删除或转移；净新增不能掩盖旧实现存活。
4. **行为闸门：** 特征测试、单元/自动化测试及需要的真实 Word/安装器测试通过。

**立即停止并重新设计的条件：**
- 新模块只是把参数原样转发给旧上帝模块。
- 新旧路径同时具有写权限，且无法证明镜像写入只发生在一次性迁移窗口。
- 为拆一个上帝模块新增两个以上跨领域协调器。
- 需要在领域层引用 WinForms、Word COM、注册表或脚本全局变量。
- 结构指标上升但没有已批准的例外租约。
- 无法用特征测试解释旧路径差异，或真实 Word 结果与纯逻辑计划不一致。

## 7. V2 计划 Task 0 实时刷新（2026-09-25 采集，未美化冲突证据）

> 对应 `docs/superpowers/plans/2026-09-25-architecture-convergence-remediation-v2.md` Task 0。本节为执行 V2 时的实时现场；第 1 节保留为 9-18 历史记录。

### 7.1 现场

| 项 | 实测值 |
|---|---|
| 分支 / HEAD | `main` / `194b0387e382374d2bb5de2dee04f25c380e76bd` |
| 工作树 | **不干净**：9-18 计划的配置波次（Task 4/5/6）与编号波次（Task 7）已落地但**未提交**（`WordTools/Services/Settings/`、`WordToolsRuntime.cs`、`NumberingOptionsPolicy.cs`、`WordTools.Tests/Architecture/`、`docs/architecture/` 等为未跟踪；`ConfigService.cs`、`NativeNumberingPolicy.cs` 等删除未提交）。V2 的 Task 1/2 将其分两个原子提交收编 |
| CodeGraph | 仍不可用（无 MCP 服务器、无 CLI）。证据方式维持降级：csproj 编译清单解析（`ArchitectureSourceInventory`）+ 全仓源码文本扫描 |

### 7.2 验证快照（本次实时运行）

| 验证 | 结果 | 判定 |
|---|---|---|
| MSBuild Release（`WordTools.sln -t:Build -p:Configuration=Release -m`） | 通过，构建完成，输出无警告/错误显示 | 当前源码可构建（含未提交改动） |
| 架构测试 `--filter FullyQualifiedName~Architecture` | **13 通过 / 3 跳过 / 0 失败**；Skip = `Only_canonical_registration_module_contains_write_primitives`(REG-001)、`Numbering_refresh_pipeline_is_deleted`(NUM-REF)、`Request_construction_owned_by_single_factory`(REQ-001) | 3 个治理项未完成 |
| 全量 xUnit `--no-restore` | **554 通过 / 1 失败 / 3 跳过 / 558 总**；失败为 `BatchInsertRiskConfirmationDialogLayoutTests.Primary_button_becomes_confirmable_after_three_seconds_of_focus`（FocusedTime 停滞，非交互环境焦点泵） | flaky **本轮实时复现**，未消除；V2 Task 3/14 处理，不得删除凑数 |
| 受限环境真实 HKCU | 本环境 HKCU 可写，`RegistryInsertPhotosSettingsStoreTests` 等直写生产 `HKCU\Software\WordTools` 的用例全部通过——这**证实测试正在污染用户状态**而非证明其安全。V2 计划记录的「受限环境 9 个 HKCU 失败」与当前环境表现一致（写权限差异），两类表现均登记 | INV-TEST-ISOLATION 违规，Task 1 消除 |

### 7.3 结构指标实测（与 V2 §1.1/§5 对照）

| 指标 | 实测 | V2 计划值 | 结论 |
|---|---:|---:|---|
| 注册写入入口（含写原语的脚本文件） | **5**：`Setup.iss`、`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`Installer.Core.ps1`、`automation/scripts/register-release-noninteractive.ps1` | ≥5 | 一致。`UnregisterPlugin.ps1`、`automation/ps/Matrix.Register/Unregister.ps1` 仅消费 Core 的 `RegAsmResult`，无独立写原语，不算入口 |
| 元数据分歧（Task 4 RED 证据） | `RegisterPlugin.ps1/.bat/automation` 写中文 `FriendlyName=Word工具箱 / Description=Word工具箱插件`；`Installer.Core.ps1` 写英文 `WordTools / WordTools COM Add-in for Microsoft Word`；两者 LoadBehavior=3、CommandLineSafe=0 一致 | — | 已登记为特征测试预期失败依据 |
| 编号刷新语义路径 | 3（`NumberingRefreshPipeline.cs` 内 planner/Regex 快速/InlineShapes 回退），934 行 | 3 | 一致 |
| `new InsertPhotosRequest` 构造点 | 3（Form:1251、Form:1323、`InsertPhotosAutomationRequestBuilder`:62） | 3 | 一致 |
| 非 Adapter Service → `WordTools.Forms` | 2（`InsertPhotosOrchestrator`、`InsertPhotosAutomationRequestBuilder`；`Services/Adapters/*` 3 个按允许名单豁免） | 2 | 一致 |
| `InsertPhotosForm.cs` | **1394 行（超出 V2 上限 1391，属预算违规现场，Task 1 步骤 5 必须降回）** | 1394 | 一致（Task 0 快照；Task 1 已降回 1391，现值见 §4） |
| `BatchInsertRunCoordinator.cs` | 920 行 | 920 | 一致 |
| `TableService.cs` / `ImageService.cs` | 1018 / 820 行 | 1018 / 820 | 一致 |
| `Installer.Core.ps1` | 4666 行 / 90 个 `^function` | 4666 / 90 | 一致 |
| Task 1 尚缺的既定新文件 | `SettingsWriteException.cs`、`IRegistryValueStore.cs`、`CurrentUserRegistryValueStore.cs`、`InsertPhotosSettingsCommandMapper.cs`、`InsertPhotosSettingsPresenter.cs`、`WordTools.Tests/TestInfrastructure/*`（含 `InMemoryRegistryValueStore`、`RegistryIntegrationFactAttribute`、`ThrowingUiTestAdapters`）均不存在；`SaveEffective` 已是「真实成功后计数」，但 store 层写失败吞噬与 Form 伪成功检查待 Task 1 核实 | — | V2 Task 1 增量范围 |

### 7.4 波次文件归属（Task 1 配置提交 vs Task 2 编号提交）

- **Task 1（配置波次）**：`WordTools/Services/Settings/*`（含新增 5 文件）、`WordToolsRuntime.cs`、`Forms/InsertPhotosForm.cs`、`RibbonController.cs`、`ThisAddIn.cs`、`Services/InsertionResultPresenter.cs`、`Services/BatchInsert/BatchInsertRunCoordinator.cs`、删除 `Services/ConfigService.cs` 与 3 个 `ConfigService*Tests.cs`、测试 `InsertPhotos{Session,Contract,Resolver}*/Logging/RegistryInsertPhotos/SettingsWriteFailure*Tests.cs`、`automation/dotnet/RibbonAuxE2E/LoggingRegistryReader.cs`、两个 `.csproj` 中配置相关 hunk。
- **Task 2（编号波次）**：`Services/Numbering/NumberingOptionsPolicy.cs`（新）与删除 `NativeNumberingPolicy.cs`、`Services/BatchInsert/BatchInsertOptions.cs`、`InsertPhotosNumberingUiState.cs`、`InsertPhotosAutomationRequestBuilder.cs`、`BatchInsertExecutorHelpers.cs`、测试 `NumberingOptionsPolicyTests.cs`、`BatchInsertOptionsTests.cs`、`TableNumberingNativeWriteTests.cs`、删除 `NativeNumberingPolicyTests.cs`、两个 `.csproj` 中编号相关 hunk。
- **`WordTools.Tests/Architecture/`（未跟踪，含 CFG-ALL+NUM-OPT 双波棘轮）**：计划两个任务的 add 清单均未列出——协调决定随 **Task 2** 提交（该提交完成后其全部非 Skip 断言才有完整代码支撑），Task 1 期间本地运行验证即可。此为对计划文件清单缺口的填补，不改变计划语义。
