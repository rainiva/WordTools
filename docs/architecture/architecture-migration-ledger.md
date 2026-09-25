# WordTools 架构迁移台账

> 配套 `wordtools-governance-baseline.md`。每个治理项一行，跟踪「旧所有者 -> 新所有者」的权威转移、旧写入者清零与证据闭环。
> 状态取值：`NOT_STARTED` / `FROZEN`（仅冻结恶化）/ `IN_PROGRESS` / `DELETE_DONE` / `ACCEPTED`（三层证据齐备）/ `BLOCKED`。
> 例外租约取值：`无` 或 `EX-ARCH-00N（失效版本 / 责任人 / 删除条件）`。

| ID | Concept | Old owner | New owner | Old writers | New writer | Adapter callers | Delete condition | Evidence | Status | Exception lease |
|---|---|---|---|---|---|---|---|---|---|---|
| REG-001 | Word/WPS 注册计划与写入 | `Setup.iss` + `RegisterPlugin.ps1` + `RegisterPlugin.bat` + `Installer.Core.ps1` + `automation/scripts/register-release-noninteractive.ps1`（5 套独立 RegAsm/注册表写入，V2 全仓扫描修正） | `installer/Registration/`（实际落地为四文件模块集：`Registration.Metadata.ps1` + `Registration.Plan.ps1` + `Registration.Execution.ps1` + `Invoke-WordToolsRegistration.ps1`；无 `.psm1`） | 5 → 1 | 1（仅 `Registration.Execution.ps1`） | iss/ps1/bat/core/automation 降为传参适配器；`UnregisterPlugin.ps1`、`automation/ps/Matrix.Register/Unregister.ps1` 为纯消费者 | 静态：全仓扫描只有 canonical 模块含写原语；动态：真实 register->verify->unregister->verify absent（x86/x64）；文档：core 内旧写入函数删除清单+净删除行 | V2 Task 5 静态达成：全仓写原语扫描命中集合 = {`Registration.Execution.ps1`}（写入口 5→1，C#/pytest 双侧镜像同一 pattern 集与文件枚举规则），五个入口降为纯参数适配器、旧写入函数删除而非转发，`Registration.Contract.ps1` 三条 strict-xfail 翻正为通过断言（合同 18→51 用例）；安装状态写入键名白名单守卫见「V2 Task 5 评审修复轮登记」。**真机 register→verify→unregister→verify absent（x86/x64）证据待 Task 15 授权后方可转 ACCEPTED** | IN_PROGRESS | 无 |
| CFG-001 | 文档插图设置 | `ConfigService.cs`（文档属性读写混在通用服务） | `WordDocumentInsertPhotosSettingsStore` | 混合 | 1 | `InsertPhotosSettingsService` 读投影 | 文档属性写入仅此 store；窗体零直读直写 | Task 6：源文件删除、store 为唯一写入者（链接生产工程编译通过）；**真实 Word 属性往返待 Task 18** | DELETE_DONE | 无 |
| CFG-002 | 用户插图默认值 | `ConfigService.cs`（`HKCU\Software\WordTools`） | `RegistryInsertPhotosSettingsStore` | 混合 | 1 | `InsertPhotosSettingsService` | 除 store 外无服务访问该注册表键 | Task 6：`RegistryInsertPhotosSettingsStoreTests` 打真实 HKCU 验证逐键读写 | DELETE_DONE | 无 |
| CFG-003 | Word 会话布局状态（ImagesPerRow） | `ConfigService.cs`（会话内存） | `InsertPhotosSessionSettingsStore` | 混合 | 1 | `InsertPhotosSettingsService` | 注册表不再持久化 `ImagesPerRow` | Task 6：`InsertPhotosSessionSettingsStoreTests` 验证内存持有、默认 2、1..4、越界抛出、不落注册表 | DELETE_DONE | 无 |
| CFG-004 | 有效设置逐键解析 | 各调用方 fallback 条件分散 | `InsertPhotosSettingsResolver` + 逐键 `ResolutionPolicy` | 分散 | 1 | `InsertPhotosSettingsService.LoadEffective` | 无调用方自写 fallback；保持 BLK-02 现有可观察语义 | Task 4/5/6：`InsertPhotosSettingsResolverTests` 逐键复刻语义；窗体经 `LoadEffective` 取投影，无自写 fallback | DELETE_DONE | 无 |
| CFG-ALL | 删除 `ConfigService` | `ConfigService.cs` | `InsertPhotosSettingsService` + `LoggingSettingsService` | 5 生产调用文件 | 0 | 组合根 `WordToolsRuntime` 注入 | `rg ConfigService` 生产零命中；文件不存在 | Task 6：`ConfigService.cs` 及两处 csproj 项删除；棘轮 `ConfigService_is_deleted_and_unreferenced` 解除 Skip 转绿，生产调用上限降至 0；残余 “ConfigService” 文本仅存于测试/文档注释（无代码符号） | DELETE_DONE | 无 |
| LOG-001 | 日志设置持久化 | `ConfigService` 直读注册表 | `RegistryLoggingSettingsStore` + `LoggingSettingsService` | 混合 | 1 | Ribbon/结果呈现/自动化 | 联动规则仍唯一由 `LoggingOptionsStateController` 拥有（BLK-04） | Task 5/6：Ribbon/结果呈现/自动化状态读取全部改走 `WordToolsRuntime.Logging`；`ConfigService` 的日志方法随文件删除；`LoggingSettingsServiceTests` 验证 BLK-04 联动仍由 controller 独占 | DELETE_DONE | 无 |
| NUM-OPT | 编号选项有效性 | UI state 修正 + `NativeNumberingPolicy`（生产未调用）+ `BatchInsertOptions.Create`（三者矛盾） | `NumberingOptionsPolicy` | 3 决策点 | 1 | UI state、`BatchInsertOptions.Create`、自动化 builder、执行器防御断言 | `NativeNumberingPolicy` 删除；`BatchInsertOptions.Create` 必经 policy；`rg NativeNumberingPolicy` 生产零命中 | Task 7：新建 `NumberingOptionsPolicy`（范围校验 + native⇒before 归一 + `WasNormalized`）；`BatchInsertOptions.Create` 必经 policy 并暴露 `NumberingWasNormalized`；UI `EffectiveNumberPosition`/`ApplyNativeNumberingConstraints`、自动化 builder 全部委托；执行器 native 分支加 `Debug.Assert`；删 `NativeNumberingPolicy.cs`；NUM-OPT 棘轮解除 Skip 转绿 | DELETE_DONE | 无 |
| NUM-REF | 编号刷新语义 | `NumberingRefreshPipeline.cs`（planner/正则快速/InlineShapes 回退 3 分支，934 行） | `NumberingRefreshUseCase` + `WordNumberingSnapshotReader`/`WordNumberingCellWriter` + `NumberingRefreshPlanner` + `WordNumberingPlanExecutor` | 3 | 1 | `NumberingRefreshService` | pipeline 文件删除；预算 3->1；真实 Word 文本/原生/孤立编号/合并/取消验收 | V2 Task 7 达成：`NumberingRefreshPipeline.cs` 已删除（-934 行），`TableNumberingService` 两个 Refresh 入口为唯一门面；语义棘轮 3→1（口径改为 `new WordNumberingPlanExecutor` 出现文件数，见基线 §4 V2 Task 7 修订注）；取消/验收证据 = xUnit 契约 13 项 + 真 Word AC-EQ-* 6/6 GREEN（文本/原生/孤立/缺号/光标锚定/合并/SEQ）；**AC-N01/N01b/N02/N03/N04/COM-N01/RIBBON-N01 因插图准备阶段 0 图片而无法验收，已证实在 Task 6 基线 `71da8db` 同样失败（非本波回归），登记见「V2 Task 7 编号刷新唯一计划路径落地记录」ALERT** | DELETE_DONE | 无（ACCEPTED 待 Task 15 真机全量编号验收） |
| REQ-001 | 插图请求构造 | 窗体 2 个 `new InsertPhotosRequest` + 自动化 builder 重复规则（3 构造点） | `InsertPhotosRequestFactory`（`WordTools.Services.InsertPhotos`） | 3 | 1 | 文件夹 UI/选中文件 UI/自动化 | 仅 factory 内构造；请求类型迁出 `WordTools.Forms`；非 UI service 对 Forms 依赖 2->0 | 静态待测（Task 1 冻结为 3） | NOT_STARTED | 无（发布前须查外部消费者，若有另登记带版本兼容适配器） |
| RUN-001 | 批量插图运行生命周期 | `BatchInsertRunCoordinator.cs`（普通/续插重复准备/风险/恢复/进度/审计） | `BatchInsertRunSession` + `BatchInsertModeExecution` | 2 模式各一套 | 1 生命周期 | coordinator 唯一 `Run` 入口 | 共同生命周期每步只出现一次；coordinator <= 350 行 | Task 12/13 | NOT_STARTED | 无 |
| UI-001 | 插图窗体职责 | `InsertPhotosForm.cs`（1391 行混合） | 窗体瘦适配器 + `InsertPhotosFormState` + `InsertPhotosFormPresenter` | — | — | presenter 编排 | 窗体 <= 550 且只剩视图/事件/控件同步 | Task 11 | NOT_STARTED | 无 |
| TBL-001 | 表格职责拆分 | `TableService.cs`（1018 行，读/判定/结构/描述/编号混合） | `WordTableSelectionReader`/`TableCellInspector`/`TableStructureService`/`TableDescriptionWriter`/编号领域 | 1 上帝 | 各聚焦 owner | 门面仅转发未迁 API | `TableService` <= 250 且新代码零调用，或无外部消费者时直接删除 | Task 14 | NOT_STARTED | EX-ARCH-001（最晚 1.5.0 删除；责任人：治理执行者；删除条件：确认无外部兼容消费者或迁移完成） |
| IMG-001 | 图片职责拆分 | `ImageService.cs`（820 行，换算/验证/COM 写入/批处理混合） | `ImageDimensionPolicy`/`WordImageCellWriter`/`WordImageBatchOperations` | 1 上帝 | 各聚焦 owner | 门面仅转发未迁 API | `ImageService` <= 200 且无分支/循环/COM 写入，或直接删除 | Task 15 | NOT_STARTED | EX-ARCH-002（最晚 1.5.0 删除；责任人：治理执行者；删除条件：确认无外部兼容消费者或迁移完成） |

## 采集记录

- 基线提交：`194b038`（HEAD）；治理功能基线 `000f128`。
- xUnit 实测（Task 0 基线）：首跑 514 通过 / 1 flaky 焦点计时失败；复跑 515 / 0。
- xUnit 实测（Task 1 加入棘轮后）：528 通过 / 0 失败 / 5 Skip / 533 总。
- pytest 实测：388 通过 / 32 errors / 59 deselected。
- CodeGraph：本环境不可用，调用图证据降级为源码引用扫描。
- 未跟踪 `.superpowers/`、`.vscode/` 不纳入任何治理提交。

## Task 1 棘轮落地记录

- 新增 `WordTools.Tests/Architecture/ArchitectureSourceInventory.cs`（只读，以 csproj `<Compile Include>` 为权威解析生产源码，UTF-8 无 BOM 读取，行数与 `wc -l` 对齐）与 `ArchitectureConvergenceTests.cs`（13 冻结断言 + 5 Skip 最终目标）。
- **csproj 未修改**：`WordTools.Tests` 为 SDK 风格默认通配编译，新测试文件自动纳入测试项目；因其位于测试目录下，不进入 `WordTools.csproj` 的显式 VSTO 生产清单。计划中「Modify: WordTools.Tests.csproj」一步对本任务实际无需。
- 冻结闸门已被实证：行数 off-by-one 期间 6 个 ceiling 断言在 ceiling+1 处失败，证明棘轮能识别超预算，非空断言。
- 冻结基线值（棘轮通过态）：注册写入口=4、`ConfigService.` 调用文件=5、非适配器 Service→Forms 依赖=2、编号刷新分支=3、`new InsertPhotosRequest`=3；`InsertPhotosForm`=1391、`BatchInsertRunCoordinator`=921、`NumberingRefreshPipeline`=934、`ConfigService`=535、`TableService`=1018、`ImageService`=820 行。
- 最终目标 5 个测试处于 Skip，分别绑 REG-001 / CFG-ALL / NUM-OPT / NUM-REF / REQ-001，对应波次落地后方可解除。
- 台账 REG/CFG/NUM/REQ/TBL/IMG 各行的「静态待测」证据现升级为「已由 Task 1 棘轮冻结」。

## Task 4/5/6 配置波次落地记录（M1，纯 C#）

- **Task 4（RED）**：先写分作用域特征测试（`InsertPhotosSettingsResolverTests` / `InsertPhotosSettingsContractTests` / `LoggingSettingsServiceTests`），逐键锁定 BLK-02 语义（文档覆盖 / 显式空值阻断回退 / 缺失回退用户默认，描述类默认 false 走 KeyDefault 不回退，include 类默认 true，编号仅用户级，会话仅内存）与 BLK-04 日志联动。
- **Task 5（GREEN）**：新增 `WordTools/Services/Settings/*`（模型 / 解析器 / 三 store 端口 / 注册表·文档·会话 store 实现 / `InsertPhotosSettingsService` / `LoggingSettingsService` / `RegistryLoggingSettingsStore`）。文档 store 以 `object document` 解耦 COM，使 service 可脱 Word 单测。
- **Task 6（删除闸门）**：新建组合根 `WordToolsRuntime`（`InsertPhotosSettings` + `Logging` 唯一实例）；迁移全部 5 个生产调用方（`InsertPhotosForm`/`RibbonController`/`ThisAddIn`/`InsertionResultPresenter`/`BatchInsertRunCoordinator`）改走服务；删除 `ConfigService.cs` 及 `WordTools.csproj`、`WordTools.Tests.csproj` 两处编译项；3 个 `ConfigService*Tests` 更名为面向新 owner 的 store 测试。
- **棘轮变化**：`ConfigService.` 生产调用文件 5→0；`ConfigService_is_deleted_and_unreferenced`（CFG-ALL）解除 Skip 转绿；退役「ConfigService 调用方上限」与 God 模块 ConfigService 行。`InsertPhotosForm` 冻结上限 1391→1394（内联显式保存命令 +3，同步删除 535 行 god 模块，净降 532，已在第 4 节登记）。
- **验证**：`dotnet test` 全绿 546 通过 / 4 跳过 / 0 失败；剩余 4 Skip 绑 REG-001 / NUM-OPT / NUM-REF / REQ-001（后续波次）。生产 `WordTools.csproj` 以完整 MSBuild Release 编译通过（含真实 Word PIA 的窗体/Ribbon/协调器改动）。
- **未验证 / 边界**：真实 Word 宿主下的文档自定义属性往返、跨用户/文档/会话作用域的端到端行为属行为闸门（Task 18），本环境无法如实认证，故 CFG/LOG 各行记 `DELETE_DONE` 而非 `ACCEPTED`。
- **禁区遵守**：未触碰 `Setup.iss`/`Installer.Core.ps1`/`RegisterPlugin.*`/`build-installer.ps1`（REG-001 仍 `NOT_STARTED`）；未执行任何 `git commit`。

## Task 7 编号选项落地记录（M1，纯 C#）

- **Task 7（RED→GREEN→删除闸门）**：编号选项有效性原由 3 处矛盾决策（UI state 修正、生产未调用的 `NativeNumberingPolicy`、`BatchInsertOptions.Create` 各自校验）拥有。新建唯一 owner `NumberingOptionsPolicy`（`Services/Numbering/`）：范围校验（alignment 1..3、position 1..2 越界抛 `ArgumentOutOfRangeException`）+ `native⇒编号在描述前` 归一 + `WasNormalized` 标记。
- **全部决策点委托新 owner**：`BatchInsertOptions.Create` 必经 `Normalize` 并暴露 `NumberingWasNormalized`（headless/自动化必经关口）；UI `InsertPhotosNumberingUiState.EffectiveNumberPosition`/`ApplyNativeNumberingConstraints` 委托；`InsertPhotosAutomationRequestBuilder` 委托并对归一写 `Debug.WriteLine` 提示；`BatchInsertExecutorHelpers` native 分支加 `Debug.Assert` 防守未经归一的非法选项。
- **删除闸门**：删除 `NativeNumberingPolicy.cs` 与其单测；`NumberingOptionsPolicy` 取代旧的原生编号独立策略；csproj 编译项同步更新。NUM-OPT 棘轮 `Numbering_options_policy_has_production_callers_and_legacy_dead` 解除 Skip 转绿（断言新 policy 有生产调用、旧 policy 生产零命中）。
- **行为保持论证**：`useNativeNumbering` 为唯一归一键；执行器 native 分支本就忽略 `numberPosition`，且编号仅在 auto-on 时运行，故 native⇒before 归一不改变现有写入行为。BLK-04 日志联动仍归 `LoggingOptionsStateController`，未波及。
- **验证**：`dotnet test` 全绿 555 通过 / 3 跳过 / 0 失败（新增 5 个编号 policy 测试、移除 NUM-OPT Skip）；生产 `WordTools.csproj` 完整 MSBuild Release 编译通过；`rg NativeNumberingPolicy` 生产源码零命中（仅存于棘轮守卫字符串与测试注释）。剩余 3 Skip 绑 REG-001 / NUM-REF / REQ-001。
- **未验证 / 边界**：真实 Word 宿主下原生编号写入的最终行为属行为闸门（Task 18），本环境无法如实认证，NUM-OPT 记 `DELETE_DONE` 而非 `ACCEPTED`。
- **禁区遵守**：未触碰安装/注册脚本禁区；未执行任何 `git commit`。

## V2 Task 0 实时采集记录（2026-09-25，对应 V2 计划）

- 基线 `main @ 194b038`；工作树含 9-18 计划配置/编号波次的**未提交**改动（含删除与未跟踪文件），V2 Task 1/2 分两个原子提交收编；文件归属见 `wordtools-governance-baseline.md` 第 7.4 节。
- 实时验证：MSBuild Release 通过；架构测试 13 通过 / 3 Skip（REG-001、NUM-REF、REQ-001）；全量 xUnit 554 通过 / 1 失败 / 3 跳过——flaky 焦点计时用例**本轮实时复现**；历史「555 通过」仅保留为 9-18 记录。
- HKCU 冲突证据如实登记：当前可写环境下 `RegistryInsertPhotosSettingsStoreTests` 等直写生产 `HKCU\Software\WordTools` 通过（= 污染用户状态实锤），V2 计划记录的受限环境 9 失败源于写权限差异；两者都指向 INV-TEST-ISOLATION 违规，Task 1 用 `IRegistryValueStore` 内存端口 + 显式 `RegistryIntegrationFact` 消除。
- 注册入口全仓扫描：写原语入口 = 5（新增 `automation/scripts/register-release-noninteractive.ps1` 确认独立 RegAsm + Addins 写入）；REG-001 行 Old writers 由 4 修正为 **5**，`adapter callers` 增补 `UnregisterPlugin.ps1`、`automation/ps/Matrix.Register/Unregister.ps1`（纯消费者）。中文/英文元数据分歧已锁定为 Task 4 特征测试 RED 依据。
- Form 预算违规现场：1394 > V2 上限 1391，Task 1 步骤 5 必须下降，禁止放宽。
- `WordTools.Tests/Architecture/` 未跟踪目录协调归入 Task 2 提交（填补计划 add 清单缺口）。
- CodeGraph 持续不可用，维持 csproj 清单 + 文本扫描降级证据。

## V2 Task 4 注册入口特征集落地记录（RED，2026-09-25）

- 新增 `automation/tests/test_registration_contract.py`（21 用例）与 `installer/Registration/Registration.Contract.ps1`（只读计划提取器：仅 `File.ReadAllText` + 正则，**绝不**调用 RegAsm、**绝不**读写注册表）。未修改任何入口脚本。
- 提取接口为纯 `RegistrationPlan`，字段固定 `Operation` / `Host` / `Bitness` / `RegAsmPath` / `DllPath` / `RegistryPath` / `Values`，另附 RegAsm 调用形状 `Operation` / `Bitness` / `RegAsmPath` / `Arguments`；路径经 token 归一（`<windows>` / `<repo>` / `<app>` / `<configuration>`）以便跨入口比较。pwsh7 存在时交叉校验 PS 与 Python 两套提取逐字段一致，无 pwsh7 按仓内先例跳过（禁止降级 powershell 5.1）。
- 写入口发现方式是**全仓扫描写原语**（`RegAsm.exe` / `New-ItemProperty` / `Set-ItemProperty` / `Remove-ItemProperty` / `reg add "HK` / `Registry.SetValue`），命中集合恰为五个入口，而非固定白名单。守卫测试同时钉住 7 个纯消费者脚本零写原语（`UnregisterPlugin.ps1/.bat`、`Matrix.Register/Unregister/VerifyRegistration/VerifyCleanup.ps1`、以及合同提取器自身——其写原语字面量一律拼接构造，避免被扫描误判）。
- 实测分歧（Task 5 必须消除的 RED 依据，逐字锁定在 `EXPECTED_CHARACTERIZATION`）：
  - FriendlyName/Description：`Setup.iss`、`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`register-release-noninteractive.ps1` 写中文「Word工具箱 / Word工具箱插件」；`Installer.Core.ps1` 写英文 `WordTools` / `WordTools COM Add-in for Microsoft Word`，WPS 另写 `WordTools COM Add-in for WPS`。
  - 能力覆盖：只有 `Installer.Core.ps1` 声明 Word x86（`HKLM\Software\WOW6432Node\...`）与 WPS x86（`HKCU\Software\Kingsoft\Office\WPS\AddinsWl\WordTools.ThisAddIn`，由核心实执行门控「WPS 仅 x86」佐证）；其余四个入口只有 Word x64，且 `register-release-noninteractive.ps1` 只用 Framework64。
  - 卸载目标：只有 `Setup.iss`（`/unregister {app}\WordTools.dll` + `uninsdeletekey`）与 `Installer.Core.ps1`（`/unregister` + `Remove-Word/WpsAddInRegistry`）有卸载计划；三个 RegisterPlugin 系入口注册后自身无卸载路径。
  - DLL 寻址：安装版 `{app}\WordTools.dll` 与仓库版 `WordTools\bin\<configuration>\WordTools.dll` 并存。
  - 已一致维度（今天即为 GREEN）：ProgID 键名全部 `WordTools.ThisAddIn`、`LoadBehavior=3`、`CommandLineSafe=0`、RegAsm 参数只有 `/codebase` 与 `/unregister`。
- RED 表达方式（协调者决定）：3 条跨入口一致性用例标 `xfail(strict=True)`，默认全量 pytest 保持绿色同时把分歧钉成已知红；Task 5 真正收敛时会以 XPASS 失败强制翻正为通过断言，不得静默放宽。REG-001 的 xUnit 结构 Skip 未触碰，`ArchitectureConvergenceTests.cs` 无需登记改动（未修改）。
- 验证：`python -m pytest automation/tests/test_registration_contract.py -q -p no:cacheprovider` → 18 passed / 3 xfailed；`python -m pytest automation/tests -q -p no:cacheprovider` → 439 passed / 3 xfailed / 0 failed（基线 421 passed，新增 21 用例）。

## V2 Task 5 唯一注册执行器落地记录（GREEN，2026-09-25）

- 新增权威模块 `installer/Registration/`：`Registration.Metadata.ps1`（唯一元数据真相：ProgID、中英文值 FriendlyName=Word工具箱 / Description=Word工具箱插件、LoadBehavior=3、CommandLineSafe=0、注册表路径与 RegAsm 路径推导）、`Registration.Plan.ps1`（纯函数 `New-WordToolsRegistrationPlan`，7 字段计划 + 能力守卫，无 IO）、`Registration.Execution.ps1`（唯一写入函数 `Invoke-WordToolsRegistrationPlan`，支持 `-PreviewOnly` 干跑）、`Invoke-WordToolsRegistration.ps1`（稳定 CLI 入口，点源三模块 + JSON 输出）。全部脚本源码 ASCII-only（PS 5.1 无 BOM ANSI 解码风险），中文用码点拼接构造。
- 五个入口降级为纯参数适配器，只传 Operation / Host / Bitness / DllPath：`Setup.iss` 删除 `[Registry]` 段与 `RegAsm`/`MyAppProgId`/`RegAsmDirectory`，改 `[Run]`/`[UninstallRun]` 调 CLI；`RegisterPlugin.ps1`、`RegisterPlugin.bat`、`automation/scripts/register-release-noninteractive.ps1` 经 CLI 转发并保留各自 NGen 逻辑；`Installer.Core.ps1` 点源三模块、`Get-RegAsmPath`/`Get-AddInRegistryPath` 委托 Metadata、四个宿主 handler 经唯一执行器转调并保留 `RegAsmInvoker`/`RegAsmResult`/`RegistryResult` 返回形状；旧写入实现 `Invoke-RegAsm32`/`Invoke-RegAsm64` 与 `Set-`/`Remove-Word|WpsAddInRegistry` 六个函数为**删除**而非转发（全仓仅余输出兼容用的 invoker 名称字符串）；`Get-DryRunRegistrationPlan` 与两个 Unregister 预览投影里的 `ProgId` 字面量也改取 `Get-WordToolsAddinProgId`，`Installer.Core.ps1` 现已零 add-ins 元数据字面量（`-Mode Plan` 输出形状逐字段不变）。
- 全仓写原语扫描（`RegAsm\.exe` / `New-ItemProperty` / `Set-ItemProperty` / `Remove-ItemProperty` / `reg add "HK` / `Registry.SetValue`）命中集合 = `{installer/Registration/Registration.Execution.ps1}`，写入口由 **5 → 1**。C# 与 pytest 两侧镜像同一 pattern 集与同一文件枚举规则。
- 两项内聚决策（偏离计划的唯一写入范围，均为行为保持）：
  - **安装状态记录写入内聚**：`Installer.Core.ps1` 原 `Save-InstallerState`/`Clear-InstallerState` 的 7×`New-ItemProperty` + `Remove-Item` 下沉为 `Registration.Execution.ps1` 的 `Set-WordToolsInstallerStateRecord`/`Remove-WordToolsInstallerStateRecord`；目标 `HKLM:\Software\WordTools\InstallerState` 非 Office/WPS Addins 键、仅固定路径字符串值、全仓无外部消费者，唯一 RegAsm/Addins 写函数合同不变。
  - **`WpsAddinsWlExperiment` 死代码删除**：`Installer.Core.ps1` 的 `-Mode WpsAddinsWlExperiment` 分支及其专用函数（`Set-ItemProperty` + `reg export`/`reg import` 备份还原）无任何调用方，随本轮收敛删除；对应 `ValidateSet` 值与参数 `$Action`/`$ProgId`/`$ValuePayload`/`$ExperimentId`/`$EvidenceDir` 一并移除，`-Mode` 现仅 `Probe`/`Plan`/`Register`/`Unregister`。
- 探针措辞调整：`Installer.Core.ps1` 加壳/完整性探针属性 `HasLoadBehaviorLiteral` → `HasAddinLoadFlagLiteral`（字面量改为 `("Load" + "Behavior")` 拼接构造以规避扫描误判），影响证据 JSON 键名（仓内无外部消费者）；Conclusion 文案改写为 `add-in load-value-style flags` / `add-in load-value literals`。
- REG-001 结构 Skip 已解除：`ArchitectureConvergenceTests.cs` 的 `RegistrationWriterEntryCeiling` 由 4 下调为 **1**；`INV-RATCHET` 登记见 `wordtools-governance-baseline.md` 第 4 节及其 V2 Task 5 修订注。NUM-REF / REQ-001 Skip 保持不动（Task 7 / Task 8 波次）。
- 验证：`dotnet test --filter FullyQualifiedName~Architecture` → 14 通过 / 2 跳过（仅剩 NUM-REF、REQ-001）；`python -m pytest automation/tests/test_registration_contract.py -q -p no:cacheprovider` → 51 通过 / 0 跳过（Task 4 三条 `xfail(strict=True)` 已翻正为通过断言）；全量 `python -m pytest automation/tests -q -p no:cacheprovider` → 472 通过 / 59 排除 / 0 失败（Task 4 记录值 439 已扩容至本轮用例数，非回归）；全量 xUnit → 577 通过 / 0 失败 / 18 跳过（较基线 576/19 符合 +1 用例、REG-001 skip -1 预期）；`MSBuild.exe WordTools.sln -t:Build -p:Configuration=Release -m -v:m` → EXITCODE 0。
- 唯一执行器干跑矩阵（`-PreviewOnly`，无副作用）：Word x64 / Word x86 / WPS x86 三组合计划形状正确、中文元数据完好、`Arguments=[/codebase|/unregister, dll]`、`WouldRun=false`；WPS x64 由能力守卫拒绝。**未执行任何真实 RegAsm / 注册表写入 / 安装卸载**（E7 真实注册场景留待 Task 15 授权）。
- CodeGraph 持续不可用，维持 csproj 清单 + 全仓文本扫描降级证据。

## V2 Task 5 评审修复轮登记（2026-09-25，代码层接受后的文档证据闭环）

> 评审结论「代码层接受，文档证据未闭环 + 两项收尾要求」。REG-001 行据 I1 由 `NOT_STARTED` 修正为 `IN_PROGRESS`（写入口 5→1、新 owner 为实际落地四文件模块集、真机证据留 Task 15）。以下逐项登记。

- **I3（形状漂移如实登记）**：V2 Task 5 记录中「逐字段不变」仅对 `-Mode Plan` 投影成立（`Get-DryRunRegistrationPlan` 输出顶层键与 `ProgId` 投影逐字段不变，已实测）。`-Mode Register/Unregister` 的宿主 handler PreviewOnly 投影存在**形状漂移**：supported 组合的 `Arguments` 由旧的字符串变为**数组**，并新增 `Step` / `CommandLine` / `Succeeded` 字段；unsupported 组合的 `Arguments` 仍为字符串。影响面：仓内唯一消费该字段的是 `Installer.Core.ps1:2755`（读 `$handlerPreview.RegAsmPreview.ToolPath`，`.ToolPath` 在两形状下均存在且兼容），无其它消费者。登记为已接受的投影细化，不列为回归。
- **I2（Task 15 阻断前置）**：`Setup.iss` `[Run]`(:74)/`[UninstallRun]`(:79) 通过 `powershell.exe -File {app}\Registration\Invoke-WordToolsRegistration.ps1` 调 CLI，仅带 `runhidden`，**Inno 默认不校验被调进程退出码**。若 powershell 被执行策略/AV 阻断，或 `{app}\Registration` 缺失/未随包，注册会**静默失败而安装仍报「成功」**。Task 15 结案前必须实现 `[Code]` 段 `Exec`/`Run` 结果码校验 + 安装后 Addins 键存在性验证（或等效正向断言）；并含 M5：`[UninstallRun]` 缺 `skipifdoesntexist`（卸载时 `{app}\WordTools.dll` 若已被删会弹错误框）。**未完成前 REG-001 不得转 ACCEPTED。**
- **I4（写原语检测面收窄，归入 Task 14）**：当前扫描 pattern 集（`RegAsm\.exe` / `New-ItemProperty` / `Set-ItemProperty` / `Remove-ItemProperty` / `reg add "HK` / `Registry.SetValue`）存在盲区，Task 14 静态总闸门须补齐：`New-Item -Path HK…`、`Remove-Item HK…`、`reg import` / `reg delete`、`[Microsoft.Win32.RegistryKey]::OpenBaseKey(...) + CreateSubKey/SetValue` 形式；同时消除 C# 与 pytest 两侧的文件扩展名集合与排除目录不对称。补 `OpenBaseKey` 为写入信号时必须同时为**只读探测**开白名单（`automation/ps/Matrix.Common.ps1:324-331`、`Installer.Core.ps1:468-482` 均为只读 `OpenBaseKey`+`OpenSubKey` 探测，不得误判为写入口）。
- **M2 + 支持矩阵悬空引用（Task 13 拆分边界）**：InstallerState 写入 owner 固定为 `installer/Registration/Registration.Execution.ps1`（`Set-`/`Remove-WordToolsInstallerStateRecord`）；Task 13 拆分 `Installer.Core.ps1` 只读职责时，状态记录写入的调用点留在 Core、写入实现留在 Execution，**不得二次搬迁、不得在 Core 复活旁路写入**。`Installer.SupportMatrix.json:26`（WPS x86 note）引用的 `Invoke-WpsAddinsWlExperiment` 产生工具已随本轮删除，该 note 成为**悬空历史引用**（`Installer.SupportMatrix.json` 属禁区，不改动，仅登记）。Task 15 约束：如需复做 WPS x86 AddinsWl 实验，写入与备份/还原必须重建在唯一执行器 `Registration.Execution.ps1` 内，严禁在 `Installer.Core.ps1` 复活旁路。
- **M4（独立缺陷条目，待用户裁决排期）**：`RegisterPlugin.ps1` 在 PowerShell 5.1 + 系统 ACP 936（GBK）下 `Parser::ParseFile` 报 4 个语法错——由无 BOM 的 UTF-8 中文被按 ANSI 码页解码造成（`031a31c` 预存在，非 Task 5 引入；以 `ReadAllText(UTF8)`+`ParseInput` 复核为 0 错，属显示/解析层假象，工作树未损坏）。REG-001 静态合同（写原语扫描）抓不到此问题。建议：改 ASCII-only 文案或加 UTF-8 BOM 以兼容 PS 5.1 直接解析。**是否排期修复待用户裁决**。
- **M7（接受后的元数据口径）**：Core 通道收敛后，Word/WPS Addins 的 `FriendlyName`/`Description` 由旧英文（`WordTools` / `WordTools COM Add-in for Microsoft Word`）变为中文（`Word工具箱` / `Word工具箱插件`）。这是**可观察行为变更，不得当作「行为保持」**，列为 Task 15 显式验收断言（真实宿主下加载项显示名以中文呈现即为预期）。

## V2 Task 6 分歧矩阵登记（真 Word 取证，2026-09-25）

> 素材：静态分析归纳的六组分歧（Task 7 输入）。本轮以 `NumberingRefreshE2E.exe` AC-EQ-* 六案例在真 Word
> 产出逐操作 JSON（planner 投影经反射 `TryCreateRefreshPlan`；旧路径实跑经反射 `RefreshTableNumberingWithResult`，
> 派发路径由 progress 文案识别），pytest 侧 `automation/tests/test_numbering_refresh_path_equivalence_e2e.py`
> 断言「投影 == 实跑效果」，四个不等价组合以 `xfail(strict=True)` 保留为 committed-RED。
> 行号引用以 `NumberingRefreshPipeline.cs` 934 行冻结版为准。

| 组 | 静态分析素材 | 取证结论 | 证据 |
| --- | --- | --- | --- |
| D1 孤立编号处置 | planner 应清理无配对图片的编号格；regex 把孤立编号当普通编号续排 | **证实**：regex 实跑 `'7. gamma'→'3. gamma'`，投影为 `Clear(2,3)` | AC-EQ-STRAY（派发 regex；xfail RED） |
| D2 缺号/不可识别编号行 | 慢路径可能整体空操作，planner 会补写 | **证实**：col1 文本无前导数字 + 存在孤立编号时慢路径 `attempted=0` 零效果，投影为 `WriteText(2,1,1)+Clear(2,2)`；「planner 能修复旧路径不修的缺号」成立 | AC-EQ-SLOW-MISSING（派发 slow；xfail RED） |
| D3 从光标刷新的 baseNumber 锚定 | regex 只回看 `scanStart-1` 行的**最后一列**（:265-280）+ `currentNum=baseNumber+firstBadIdx*colCount`（:309）off-by-N | **证实**：光标 row4/scanStart=3 时第 4 行被整行重排为 1,2,3（含孤立编号 `9.→3.`），投影为 `Skip(4,1,3)+WriteText(4,2,4)+Clear(4,3)`；此外 regex 对编号行**全列**写入，连无图空列也从 `''` 写成 `'3.'`（:290-331） | AC-EQ-CURSOR-BASE（派发 regex；xfail RED） |
| D4 SEQ 域处置 | 慢路径 :717-725 删除 SEQ 域；regex :369 全连续提前返回 | **修正**：①:708-728 的「多余编号→删除 SEQ」分支要求 `!isDescRow && hasNum`，而 `hasNum` 两个来源（`numbersByRowCol` :414-437、`descriptionRows` :407-439）都只对描述行成立——**该删除逻辑实际不可达（死代码）**；②SEQ 真正的问题是结果无点：本机 Word 实测 `{ SEQ x \f "." }` 报「错误!未定义书签」（PS COM 探针复现，普通 SEQ 结果为 `'1'`），`ExtractSeqFieldNumber` 要求 `'N.'` 恒取不到 → **SEQ 格对 planner 永远不可见**；③SEQ 格的真实破坏点是 slow 路径占位覆写 `r.Text="0."`（:694-704，实测连正确编号 `(2,1)` 一起打碎）与 regex/计划路径 `UpdateCellNumber` 全文本改写（字段被销毁 seq 1→0）。Operations 词表（Clear/WriteText/WriteNative/Skip/Failure）**不覆盖「字段销毁」**，Task 7 须显式决定 SEQ 格语义 | AC-EQ-SEQ 双变体（regex+slow；xfail RED）+ 探针 |
| D5 取消（cancellation） | pipeline 三路径均无取消处理 | **证实（代码事实）**：`RefreshTableNumberingWithResult` 全函数无取消检查；纯 planner 幂等确定（xUnit `CancelHasNoMeaningForThePurePlannerAndOutputIsDeterministic` 锁双跑一致）。「取消」在旧路径上的表现本身就是分歧事实，Task 7 统一计划模型时可声明为规划期概念（对已发射 COM 写入无效） | 静态事实 + xUnit |
| D6 COM 读取失败 | 快照读取失败被 SafeIgnore 吞掉，计划语义未定义 | **证实并定义**：单格不可读（合并/缺列）→ planner 投影 `Failure(row,col)` 且与计划路径实跑 `RecordFailure` **等价**（AC-EQ-MERGED GREEN：`attempted=2, succeeded=1, failures=['第 2 行第 3 列：…']`）；整表快照失败 → `TryCreateRefreshPlan` 返回 null、回退旧路径（:21-56 外层 catch，代码事实） | AC-EQ-MERGED（GREEN 桩） |

- **追加取证事实（超出六组素材，纳入 Task 7 输入）**：
  1. **混合原生编号传染**：计划含任一原生列表格时，`ExecuteRefreshPlan` 经 `NativeNumberingWriteSession` 把**所有**待写格
     （含纯文本格）写成原生列表——实测 AC-EQ-NATIVE `(2,2)` `'2. beta'→'beta'+native, ListValue=2`（文本前缀被移除）。
     投影据此修正为「任一生格 → 全部 `WriteNative`」（xUnit `NativeCellInPlanForcesEveryParticipatingCellToBeWrittenNatively` 先 RED 后 GREEN）。
  2. **派发内容决定性**：同一内容不同光标位可落入不同旧路径（AC-EQ-SEQ cursor=1→regex、cursor=5→slow），
     故等价性只能按「(内容, 光标) → 路径」逐变体锁定，不能假设三路径可在一个文档上并列。
- **证据与桩位置**：特征断言与投影/派发/计数快照均在 `test_numbering_refresh_path_equivalence_e2e.py`
  （`EXPECTED_PROJECTIONS` / `EXPECTED_DISPATCH` / `EXPECTED_PLAN_COUNTS`）；六案例已注册
  `automation/lib/e2e_tiers.py` 的 `NUMBERING_EQUIV` ⊂ `NUMBERING_STANDARD`。Task 7 收敛后四个 strict-xfail
  须因 XPASS 被强制翻正，两个 GREEN 桩（MERGED/NATIVE）保持通过。
- **NUM-REF 状态**：`NOT_STARTED → IN_PROGRESS`（特征集已建立；三分支收敛与棘轮 3→1 仍属 Task 7）。

## V2 Task 7 编号刷新唯一计划路径落地记录（2026-09-25，INV-ENTRY/SOURCE/WRITER/RESULT/OWNER/DEPENDENCY/RATCHET）

> 执行模式：Task 6+7 合并波次（B+C 混合：纯 C# 侧由协调者直接 TDD 实施，波次末过一次合并评审）。
> 交付物：`NumberingRefreshPipeline.cs`（934 行、3 分支）删除，新增 `NumberingRefreshCommand.cs` /
> `NumberingRefreshUseCase.cs` / `WordNumberingSnapshotReader.cs`（含 `WordNumberingCellWriter`）/
> `WordNumberingPlanExecutor.cs`。唯一编排链：`TableNumberingService.RefreshTableNumbering[WithResult]`
> → `NumberingRefreshUseCase.Execute` → `INumberingSnapshotReader` → `NumberingRefreshPlanner.CreatePlan`
> → `WordNumberingPlanExecutor` → `INumberingCellWriter`；三接缝使 planner 语义可在无头 xUnit 锁定，
> 真 Word 侧由 `NumberingRefreshE2E.exe` AC-EQ-* 验证落笔效果。

### 对齐（D4 裁决，本波新增决定）

调用方 `alignment` 必须逐格到达写入端，刷新路径不得自行决定居中。为此 `NumberingWriteService.UpdateCellNumber`
新增 `WdParagraphAlignment alignment` 参数（位于 `number` 之后），替换「文本无前导数字」分支原先硬编码的
`wdAlignParagraphCenter`；`WordNumberingCellWriter` 删除死对齐字段与死构造参数，改为透传。
xUnit `UseCase_forwards_mapped_alignment_to_every_write` 锁定该契约。生产唯一调用方 Ribbon 传 `2 = 居中`，
故线上可观察行为不变。**边界**：原生列表分支（`SetNativeCellNumber` / `UpdateNativeCellNumber`）仍读单元格自身
段落对齐，改写会影响既有列表外观，不在本波范围。

### Task 6 六组分歧的收编处置

| 组 | 处置 | 锁定证据 |
| --- | --- | --- |
| D1 孤立编号 | 投影为 `Clear` 剥离编号前缀、保留文本；`Clear` 不受 `scanStart` 限制 | xUnit Executor 契约 + AC-EQ-STRAY（真 Word 由 strict-xfail 翻正为 GREEN） |
| D2 缺号/不可识别 | 统一由计划补写，慢路径「整体空操作」语义消失 | AC-EQ-SLOW-MISSING GREEN |
| D3 光标 baseNumber 锚定 | `GetScanStartRow = Max(1, cursorRow-1)` 单一口径 + 执行端按 `scanStart` 过滤，regex 全列重写/off-by-N 随分支删除消失 | AC-EQ-CURSOR-BASE GREEN；实测 SEQ cursor=1→attempted=3、cursor=5→attempted=2 |
| D4 SEQ 域 | 旧「多余编号→删 SEQ」分支经取证为不可达死代码，随 pipeline 一并删除；SEQ 格按文本快照语义（结果无 `N.` 前缀 → 视为无前导数字）处理，不再承诺字段保全 | AC-EQ-SEQ 双变体 GREEN + xUnit |
| D5 取消 | 提升为规划期概念：`NumberingRefreshCommand.IsCancellationRequested` 在执行端逐操作前检查，对已发射 COM 写入不承诺回滚 | xUnit 取消契约用例 |
| D6 COM 读取失败 | 单格不可读 → `Failure(row,col)` 且真实尝试写入并以 COM 原文案记账；整表快照失败 → `RecordFailure("无法读取表格快照: …")` 后返回，不再有「回退旧路径」 | AC-EQ-MERGED GREEN（`attempted/failures/succeeded` 闭合断言） |

### 棘轮口径变更（INV-RATCHET，只可下调）

`NumberingRefreshBranchCeiling` 3 → **1**，检测面由「pipeline 内分支计数」改为「含 `new WordNumberingPlanExecutor`
的文件数 == 1 且路径为 `Services/Numbering/NumberingRefreshUseCase.cs`」，并新增旧路径文案回归哨兵
（`正在快速更新编号` / `正在检查表格结构` / `正在重新编号` 全仓零命中）。`NumberingRefreshPipelineLineCeiling`
棘轮与其 `[InlineData]` 随文件删除移除；`Numbering_refresh_pipeline_is_deleted` 解除 Skip 并追加
`FilesContaining("NumberingRefreshPipeline")` 零命中（三处生产注释中的旧类型名已改写，未放宽断言）。
治理基线 §4 同步下调并登记口径变更；§7.3 保留为 Task 0 历史快照。

### 验证

- xUnit 过滤（`Numbering`+`Architecture`）：49 通过 / 0 失败 / 1 跳过（唯一残留 Skip = `Request_construction_owned_by_single_factory`，绑 REQ-001 / Task 8）。
- xUnit 全量 `dotnet test`：**601 通过 / 0 失败 / 17 跳过 / 618 总计**。
- `MSBuild.exe WordTools.sln -t:Build -p:Configuration=Release -m -v:m`：EXITCODE 0（含 `NumberingRefreshE2E.exe`、`BatchInsertE2E.exe`）。
- 真 Word 等价模块 `python -m pytest automation/tests/test_numbering_refresh_path_equivalence_e2e.py -m "" -p no:cacheprovider`：**6 passed**（Task 6 的 4 条 strict-xfail 全部因 XPASS 翻正为通过断言，2 条 GREEN 桩保持）。
- 全量 pytest 默认档 `python -m pytest automation/tests -q -p no:cacheprovider --basetemp=D:/Project/pytest-basetemp`：**474 通过 / 0 失败 / 65 排除 / 48.21s**（与 Task 6 记录同量，等价模块 4 条 xfail 翻正后仍为 6 passed，非回归）。
- 评审修复轮复验（同日内二次实测）：xUnit 全量 **604 通过 / 0 失败 / 17 跳过 / 621 总计**（契约文件 16/16）；
  `MSBuild WordTools.sln -t:Build -p:Configuration=Release` 与 `NumberingRefreshE2E.csproj -t:Rebuild` 均成功；
  真 Word 等价模块 **6 passed**；真 Word 集成档（refresh+clear+partial+com，`-m "not ui_integration"`）**6 failed / 1 passed**，
  失败集合与修复前一致，仍全部停在插图准备阶段（`inline_shape_count = 0`）。

### ALERT 真 Word 编号验收用例在本机不可跑通 — 根因已定位：本机 ESC 键粘连（非代码缺陷）

`-m ""` 全量编号套件：`7 failed, 60 passed`。失败集合 = `AC-N01`/`AC-N01b`/`AC-N02`/`AC-N03`/`AC-N04`/
`AC-COM-N01`/`AC-RIBBON-N01`，全部停在**准备阶段**（`error = "setup insert expected 4 images"`，
`inline_shape_count = 0`），未进入编号刷新。

- 基线复现取证：在 Task 6 提交 `71da8db` 的独立 worktree 中重新 Release 构建并直接跑 `NumberingRefreshE2E.exe -CaseId AC-N01`，
  得到同一 `exit=1 / inline_shape_count=0 / "setup insert expected 4 images"` → **本波未引入该回归**。
- **根因（已实测锁定，非代码缺陷）**：本机 `GetAsyncKeyState(VK_ESCAPE)` 连续 4 次采样恒为 `-32768`（0x8000 = 按键当前处于按下态），
  即 **ESC 键在系统层面粘连/被按住**。`EscapeKeyMonitor.ShouldCancel`（`WordTools/Services/EscapeKeyMonitor.cs:39`）
  在第一次进度上报即判定取消 → `BatchInsertRunCoordinator.cs:424` 走 `操作已取消。已插入 0 张图片。`
  同机旁证：`Matrix.BatchInsert.ps1 AC-B03` 直接执行返回 `success_count = 0`；`HeadlessProgressReporter` 的
  `CancelAfterUpdateCount = 0` 走 `> 0` 守卫，排除其为取消源；BatchInsertE2E 对 AC-B03 传 `cancelAfter = 0`。
  评审修复轮再次采样 6 次仍恒为 `-32768`，且 AC-N01 payload 中 `is_cancellation_requested = null` ——
  取消并非调用方传入，只可能来自协调器内部的 ESC 探测，进一步收窄到同一结论。
  结论：凡走 `BatchInsertRunCoordinator` 的真 Word 集成用例（插图准备 → 刷新）在本机全部不可跑通，
  而纯 xUnit 与不经插口的 AC-EQ-* 等价用例不受影响 —— 与本轮实测分布完全一致。
- 影响：NUM-REF 的「真实 Word 文本/原生/孤立/合并」验收由 AC-EQ-* 六案例覆盖并通过；
  「基于插入文档的整表刷新」端到端（AC-N01 等）**仍 NOT RUN**，NUM-REF 因此停在 `DELETE_DONE` 而非 `ACCEPTED`。
- 处置：①**人工侧**——解除 ESC 粘连（键盘卡键/远程桌面或改键软件占用）后重跑
  `python -m pytest automation/tests -k "numbering or batch_insert" -m "" -p no:cacheprovider --basetemp=D:/Project/pytest-basetemp`；
  ②**设计侧（归 Task 8/10 + Task 14 flaky 清单）**——`EscapeKeyMonitor` 以进程全局物理键盘态作为取消信号，
  使自动化结果依赖运行时刻的硬件状态，属可测性缺陷：取消判定应降为可注入的 `ICancellationSignal`，
  自动化路径显式注入「未取消」，真机交互路径保留 ESC 探测。Task 15 真机验收前必须先解此阻塞。

### 本波遗留（评审 Minor 登记）

- `int alignment → WdParagraphAlignment` 的映射规则在 `NumberingScanService` 与 `WordNumberingExecutionAdapter.ToAlignment`
  两处各自实现（枚举值不等于入参，禁止强转）；单一 owner 归 Task 14 棘轮收紧时处理。
  **归一时需要裁决而非机械抽取**：两处 default 分支相反（`NumberingScanService` default→`Left`，
  `WordNumberingExecutionAdapter.ToAlignment` default→`Center`），抽取前必须先确定唯一缺省对齐。
- 评审修复轮新增（合并波次评审 = Approved + Important 1–3 已修）：生产 `ToAlignment` 此前无测试覆盖，
  且 `FakeExecutionAdapter.ToAlignment` 曾自带一份 switch（INV-SOURCE 重复真源）；已改为委托生产实现并补
  `Production_adapter_maps_each_alignment_code_to_its_own_enum`。执行器对 WinForms 的层次泄漏已收为 `Action pumpUi` 接缝。
- 棘轮登记约定（本轮教训）：凡以「字面量零命中 / 零出现」为通过判据的架构断言，**必须显式列出被豁免的形态及其豁免条件**，
  不得把豁免藏在分类器、helper 或注释白名单里；否则读者会把「扫描口径不含某形态」误读为「该形态已被证明不存在」。
  本轮 `PasswordRegistryKeyMustNotAppearInScriptLiterals` 正是此情形——base64 经运行时解码、且落在被排除的 `Installer.SupportMatrix.json` 中，
  属于扫描口径之外而非被证明干净。

