# WordTools 架构迁移台账

> 配套 `wordtools-governance-baseline.md`。每个治理项一行，跟踪「旧所有者 -> 新所有者」的权威转移、旧写入者清零与证据闭环。
> 状态取值：`NOT_STARTED` / `FROZEN`（仅冻结恶化）/ `IN_PROGRESS` / `DELETE_DONE` / `ACCEPTED`（三层证据齐备）/ `BLOCKED`。
> 例外租约取值：`无` 或 `EX-ARCH-00N（失效版本 / 责任人 / 删除条件）`。

## 当前修复状态（2026-10-07，优先于历史登记）

本次修复针对 `reports/architecture-audit-20261007/audit.md` 的 F1–F8、R1–R3；当前候选、测试及真实 Word 定向证据见同目录 `repair-results.md`。未提交、未安装、未执行当前候选的正式注册/卸载，也不据此声明可发布。

- 用户追加裁决：删除探针及适配代码，项目仅支持 Microsoft Word；WPS 发现、采样、注册路径、CLI 分支和共存矩阵已删除。Word x64 是唯一注册准入；Word x86 只保留探测、拒绝验证与旧安装清理。
- `EX-ARCH-001` **CLOSED_DELETE_DONE**：最后一个仓库反射消费者改用 `TableCellInspector.GetCellAvailability`，`TableService.cs` 及 Compile 项删除，结构门禁检查实际文件不存在。旧 public 门面不再出现在候选 DLL；仓库外消费者需要迁移，不推断其不存在。
- `EX-ARCH-002` **CLOSED_DELETE_DONE**：补删未编译的 `ImageService.cs` 实体，并禁止生产源目录出现未登记的 C# 孤儿。尺寸规则集中到 `WordImageSizing`，旧报告的“删除”状态不作为本次实体删除的证据。
- `EX-ARCH-003` **CLOSED_STRUCTURAL**：兼容入口仅消费唯一准入/计划/执行结果；Core 减至 1431 行、Discovery 减至 160 行。原租约因等待不受支持宿主而无限保留的条件撤销；当前候选的安装与已注册 COM/Ribbon 验收单列为未运行，不延长结构例外。
- 窗体门禁保留主文件上限 1104，同时将所有 `InsertPhotosForm` 编译 partial 合计冻结为 1191。目录选项 partial 仅含布局与控件同步；追加 partial 不再绕开类级预算。
- 标题携带在过滤后的不可变计划中；描述与尺寸写入共用所有者；自动化从正式会话返回回执；宿主实例解绑旧事件；编号捕获行号、文档身份并与插图共用重入保护。

## 历史验收状态（2026-10-02）

当前产品候选哈希 `2151178B...`；完整测试构建 `A0593780...`，二进制证据分列。
最终权威/写入者、删除路径、入口与证据逐项汇总于 `2026-09-25-architecture-convergence-acceptance.md` 的“当前治理项、权威与证据索引”。
下表 ACCEPTED 仅指报告中明列的 Word x64 案例；没有真实证据的宿主分支继续 BLOCKED。

| 治理项 | 当前状态 | 当前证据 / 保留条件 |
| --- | --- | --- |
| REG-001 | BLOCKED（完整矩阵） | x64 正式安装/加载/卸载/恢复通过；x86 缺失 |
| CFG-001–004、CFG-ALL | ACCEPTED（Word x64 已测范围） | 9 项真实往返，真实只读 HKCU/文档失败提示，唯一 writer 与删除门禁 |
| LOG-001 | ACCEPTED（Word x64 已测范围） | 既有 CSV 实际落盘、开关联动、运行时及键值恢复 |
| NUM-OPT、NUM-REF | ACCEPTED（Word x64 已测范围） | 当前原生/文本/SEQ/光标/合并矩阵与取消、Undo、保存重开 |
| REQ-001 | ACCEPTED（同参数本例） | 实际 CSV 观察字段和表格/错误/保存等价；不声称完整请求对象序列化 |
| RUN-001、UI-001 | ACCEPTED（已测范围） | 生命周期合同、真实取消/恢复、三入口及显式布局/焦点证据；OS Esc 范围限制保留 |
| TBL-001 | ACCEPTED（已测范围） | 表格合同及真实批插/编号/合并；EX-ARCH-001 保留 |
| IMG-001 | ACCEPTED（已测范围） | 图片合同与真实批插/保存；EX-ARCH-002 仅 CLOSED_DELETE_DONE |
| INS-001 | BLOCKED（完整宿主） | 只读职责与当前 x64 闭环通过；x86 缺失，EX-ARCH-003 保留 |

Task14 已提交 `2c56a85`，Task15 三入口取证已提交 `3dd5023`；最终只读复核与 17 组证据核验见 `final-state-fullcontext.json`、`final-evidence-audit.json`。
整体未完成，不标为可发布。下方长表及各波记录是迁移当时的历史状态，不能覆盖本节当前结论。
2026-10-02 用户确认 x86 暂无对应环境；REG-001/INS-001 的完整宿主验收继续 BLOCKED。该确认仅记录环境现状，不作为验收通过或要求豁免。

## 历史迁移登记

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
| REQ-001 | 插图请求构造 | 窗体 2 个 `new InsertPhotosRequest` + 自动化 builder 重复规则（3 构造点） | `InsertPhotosRequestFactory`（`Services/InsertPhotos/`，命名空间 `WordTools.Services`，见 V2 Task 8 偏离登记） | 3 | 1 | 文件夹 UI/选中文件 UI/自动化 三处只产出 `InsertPhotosInput` | 仅 factory 内构造；请求类型迁出 `WordTools.Forms`；非 UI service 对 Forms 依赖 2->0 | V2 Task 8 达成：棘轮口径 = 裸名/限定名/反射三类新建形态的生产文件集合，命中 = {`Services/InsertPhotos/InsertPhotosRequestFactory.cs`} 且工厂内构造语句数锁为 1；`Forms/InsertPhotosRequest.cs` 源文件+两处 csproj 编译项删除、`Forms.InsertPhotosRequest` 在**生产编译输入**内零命中（docs/ 历史文本仍含该字面量，属口径不含）；最终目标断言 `Request_construction_owned_by_single_factory` 解除 Skip 转绿；三入口等价含两个真实 UI 入口的行为门禁（`InsertPhotosUiEntryEquivalenceTests`，变异检验：只改一侧 handler 的对齐映射 → 6/6 转红）；真 Word 侧串行权威值 = 编号 66 passed + 批插 244 passed | DELETE_DONE | 无外部消费者：`AssemblyInfo.cs:21` `[assembly: ComVisible(false)]`，请求类型未进 COM 公开面，消费者仅本仓 `WordTools.Tests`（Link 再编译）与 `automation/dotnet/*`（反射，已迁移）；残留「依赖 2->0」一条由 Task 9/10 的 `InsertPhotosOrchestrator` 收口完成，见基线 §4 V2 Task 8 修订注 |
| RUN-001 | 批量插图运行生命周期 | `BatchInsertRunCoordinator.cs`（基线冻结 921 行，普通/续插重复准备/风险/恢复/进度/审计） | `BatchInsertRunSession`（唯一时序）+ `IBatchInsertModeExecution`（7 成员差异槽，第 5 轮 C-1 后由 8 降为 7）+ `WordBatchInsertRunPorts`（COM/提示/审计/收尾） | 2 模式各一套 | 1 生命周期 | coordinator 唯一 `Run` 入口（降为 79 行装配门面） | 共同生命周期每步只出现一次；coordinator <= 350 行 | V2 Task 10 达成（静态）：coordinator 921→**79**（棘轮冻结 **79**）；生命周期单归属 needle 10 例、协调器第二写入路径门禁、端口收尾顺序门禁、模式槽位/呈现口径门禁、组装期异常运行级门禁全部转绿并经变异实测；`BatchInsertRunSessionTests` **43** 例冻结共同生命周期及状态优先级（取消不得覆盖 `Error`/`Rollbacked`/`RollbackFailed`）。2026-09-27 真 Word 首轮发现普通链一次 Ctrl+Z 不能整批撤销；根因修复后所有写入统一建立撤销边界，`ICancellationSignal` 也已注入，自动验证为 xUnit **740/0/16/756**、无界面 pytest **475 passed / 65 deselected**、权威 Release 成功。修复后的真实 Word 无界面补验中，普通插图 4/4、普通取消保留完成项、接续取消整次回滚均通过；普通链一次 `Document.Undo()` 的执行前后语义指纹相同。人工物理 Esc 与接续窗口完整观察仍待真实 UI 复验，故不得转 `DELETE_DONE`/`ACCEPTED` | IN_PROGRESS | 无 |
| UI-001 | 插图窗体职责 | `InsertPhotosForm.cs`（基线冻结 1391 行混合；Task 9 为 1187；2026-10-02 Task 10b 之后实测与棘轮均为 **1104**） | 窗体瘦适配器 + `InsertPhotosFormState` + `InsertPhotosPresenter` | — | — | presenter 编排 | 原判据「窗体 ≤ 550」已于 2026-09-26 撤销（方案 A：单是 `#region Layout` 就 551 行，与「布局留在视图文件」互斥）；改为「所有权/依赖/职责达标 + 本地板值棘轮只可下调」 | Task 9 与 Task 10b 窗体职责实现已落地；编号展示、会话保存反馈和自动化投影均已迁出。Task 10b 第 4 项沿用 2026-09-27 实现；本轮默认 xUnit 755/0/16。残余跨模块收口仍归 Task 11/12，真实 UI 验收未完成，详见末尾 2026-10-02 记录 | IN_PROGRESS | 无 |
| TBL-001 | 表格职责拆分 | `TableService.cs`（基线 1018 行；实测 242 行） | `TableSelectionReader`/`TableCellInspector`/`TableStructureService`/`TableDescriptionWriter`/编号领域 | 1 上帝 | 各聚焦 owner | 仅单行转发；没有分支、循环或 COM 写入 | `TableService` <= 250 且新代码零调用，或无外部消费者时直接删除 | 已提交 baf5a48；独立构建与130项检查通过；当前DLL真实Word批插18例通过，完整宿主签收继续执行 | IN_PROGRESS | EX-ARCH-001（剩余消费者：BatchInsertE2E.Program 的 GetCellAvailability(Cell, context) 反射；最晚 1.5.0 删除；责任人：治理执行者；退出条件见末尾租约记录） |
| IMG-001 | 图片职责拆分 | `ImageService.cs`（基线 820 行，现已删除） | `ImageDimensionPolicy`/`WordImageCellWriter`/`WordImageBatchOperations` | 1 上帝 | 各聚焦 owner | 旧单图片实现迁入写入器；两个执行调用方通过 IWordImageCellWriter 注入 | `ImageService` <= 200 且无分支/循环/COM 写入，或直接删除 | 已提交 e7a69a5；35条策略、19条批处理、17条写入、7条呈现、4条实际装配合同通过；当前DLL真实Word批插18例通过，完整宿主签收待完成 | IN_PROGRESS | EX-ARCH-002 CLOSED_DELETE_DONE（旧门面源文件及两处 Compile 项删除，已知生产/自动化消费者迁移后为空） |
| INS-001 | 安装器发现、证据与决策职责 | `Installer.Core.ps1`（基线 4666 行，注册收敛后 4277→现 1622 行） | `installer/Discovery/HostDiscovery.ps1` + `installer/Decision/HostSupportDecision.ps1` + `installer/Evidence/EvidenceReport.ps1` | 1 上帝 | 各聚焦 owner | Core 点源三个模块；旧函数与历史 Markdown 投影删除，IO 保留在编排层 | <=1800 且无注册写原语，编排不重新声明迁出函数 | 已提交6c5f5aa；7个模块及53个注册合同通过，只读预览与历史Markdown五组输出一致；真实注册卸载未验收 | IN_PROGRESS | EX-ARCH-003：责任人治理执行者；最晚删除版本 1.5.0；剩余消费者为现有 CLI/矩阵脚本；退出条件为只读职责迁移完成、兼容入口无独立决策且 Task 15 宿主验收通过 |

## 采集记录

**2026-10-02 当前提交与首批宿主证据：** 窗体 `e34434e`、取消/撤销 `79be801`、
表格 `baf5a48`、不可变请求 `ee58823`、图片 `e7a69a5`、安装器 `6c5f5aa`、
时钟 `57b634d` 均已独立提交和验证。最新完整纯 pytest 479/0/3（65 排除）；
三个跳过是外部真实图片目录缺失。完整暂存树两次 xUnit 各 930/0/16。
用户已授权真实验收，当前 DLL 的 Word x64 首批插图/普通取消/接续回滚三例通过，
其中普通插图后一次真实 Undo 恢复原语义；后续18项无界面批插及独立期望层均通过。
报告 `reports/task15-20261002/batch-smoke.json`、`batch-matrix.json`、
`batch-matrix-evaluation.json`。保存重开、设置、完整编号、可见 UI、物理 Esc 与安装验收
尚未闭合，治理项继续 IN_PROGRESS；表中较早的“提交未完成”快照以本记录为准。

**2026-10-02 Task 14 最新静态证据：** 主工程 Release 重建成功；默认 xUnit 两次均
930 通过 / 0 失败 / 16 显式跳过，架构检查 56/0/0。pytest 纯档
478 通过 / 0 失败 / 3 历史图片目录缺失跳过 / 65 排除；新增 Markdown 行投影合同另跑通过。
只读集成三项通过（注册 PreviewOnly、注册状态读取、配置检查）。
全体 integration 仍含真实 Word/Live 注册，尚未执行，不以只读子集代替整档。
Task 12 的实际装配与尺寸策略已完成无宿主验证（35 条策略、19 条批处理、17 条写入、
7 条模式呈现、4 条实际装配；详见 Task 12 报告），IMG-001 表中较早的数量及未完成装配
为历史快照，以本记录为准。没有新增真实宿主 ACCEPTED 状态，提交仍待按任务分组完成。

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

> **V2 Task 8 复测更新（2026-09-25 实测）**：处置① 的人工侧已解除 —— 在**串行、单进程、干净产物**下重跑处置① 指定口径，
> 编号档 66 passed、批插档 244 passed，两档 0 failed / 0 skipped，`AC-N01/N01b/N02/N03/N04`、`AC-COM-N01`、
> `test_batch_insert_e2e.py` 不再复现上一波失败集合（明细见「V2 Task 8 …验证 / ALERT 解除」节）。
> 注意：本条结论不依赖早先那批被并发运行污染的读数；处置① 命令里的 `-m ""` 在本机被 pytest 拒收，
> 实际口径是 `-m "not ui_integration"`，故 ui_integration 档 **NOT RUN**，仍归 Task 15。
> 处置② 已于 2026-09-27 落地：物理 ESC 读取封装为 `PhysicalEscapeCancellationSignal`，
> headless 由 `InsertPhotosExecutionServices.CreateHeadless` 显式注入 `NeverCancellationSignal`；
> 该改造只解除自动化对硬件瞬时状态的依赖，NUM-REF 状态及人工物理 Esc 验收结论不因此自动变化。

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

## V2 Task 8 唯一插图请求合同与工厂落地记录（2026-09-25，REQ-001，INV-ENTRY/SOURCE/OWNER/DEPENDENCY/RATCHET）

> **提交记录**：本波以单一提交 `a351cdb refactor(insert): centralize request construction` 落地
> （基线 `01785b7`，19 文件 / +971 / −79；`.superpowers/`、`.vscode/` 为 scratch，未纳入）。两轮评审均 Approved 后才提交，未 push。

### 收敛内容

- 合同迁出窗体层：`WordTools/Forms/InsertPhotosRequest.cs` → `WordTools/Services/InsertPhotos/InsertPhotosRequest.cs`
  （含 `InsertPhotosRequestMode`），源文件与两处 csproj 编译项删除，全仓 `Forms.InsertPhotosRequest` 零命中。
- 新增输入 DTO `Services/InsertPhotos/InsertPhotosInput.cs`（16 个 internal 字段、无默认值）与唯一构造点
  `Services/InsertPhotos/InsertPhotosRequestFactory.cs`：编号归一（`NumberingOptionsPolicy.Normalize`）与合同组装只在此处发生。
- 三个构造点全部改为「产出 Input → 交工厂」：`InsertPhotosForm` 文件夹路径与选中文件路径各一处、
  `InsertPhotosAutomationGate.TryBuildRequest` 一处（预设映射降为 `CreateInputFromPreset`，只保留 cm→pt 与预设语义）。
- `InsertPhotosAutomationGate` 生产侧 `using WordTools.Forms` 解除；非适配器 Service 对 Forms 的依赖 2 → 1
  （仅剩 `InsertPhotosOrchestrator` 创建窗体，归 Task 9/10）。
- 自动化反射绑定同步迁移：`automation/dotnet/BatchInsertE2E/Program.cs`（2 处）、
  `automation/dotnet/NumberingRefreshE2E/Program.cs`（1 处）的类型名改为 `WordTools.Services.InsertPhotosRequest` /
  `WordTools.Services.InsertPhotosRequestMode`。

### 偏离计划的决定（登记备查）

1. **namespace 用 `WordTools.Services` 而非计划隐含的 `WordTools.Services.InsertPhotos`**：`InsertPhotosForm.cs` 处于
   1391 行冻结天花板，新增 using 会顶破棘轮；目录名 ≠ 命名空间在 `Services/BatchInsert/*` 已有先例。
2. **删除自动化入口的「描述来源三布尔 OR」派生**（`NeedDescription || UseFileNameAsDescription || UseFolderNameAsDescription`
   → `NeedDescription`）。这是语义收敛而非行为变更：唯一消费点 `InsertPhotosOrchestrator.ResolveDescriptionMode`
   （`:144`）按 FileName → FolderName → Manual 的优先级折叠，三者在窗体上是互斥单选，故 OR 只在「既非文件名也非目录名」
   时才可能生效，而那正是 `NeedDescription` 本身 —— 真值表逐项相同，等价测试
   `InsertPhotosRequestFactoryTests.Automation_entry_matches_ui_entry_for_the_same_logical_options` 钉住。

### 棘轮口径变更（INV-RATCHET，只可下调）

- 「UI/自动化请求构造点」实测与冻结上限同时 **3 → 1**；口径由「包含 `new InsertPhotosRequest` 字面量的文件」改为
  「对 `WordTools.csproj` 编译项逐文件跑词边界正则 `new\s+InsertPhotosRequest\b`」，词边界是必要的：旧口径会把唯一合法构造点
  `new InsertPhotosRequestFactory()` 误计为构造点（首跑即因此产生 1 条假红灯）。命中集合必须恰为工厂路径，否则失败。
- **豁免形态显式列出（本波教训条款）**：本棘轮的扫描口径只含 `WordTools/WordTools.csproj` 的生产编译项；
  `WordTools.Tests`（以 Link 方式再编译生产文件）与 `automation/dotnet/*`（独立工程、反射构造）**不在口径内**，
  属「口径不含」而非「已证明为零」。工厂自身是唯一被允许含 `new InsertPhotosRequest` 的生产文件。
- `NonAdapterServicesFormsDepCeiling` **2 → 1**；`Request_construction_owned_by_single_factory`（REQ-001 最终目标断言）
  解除 Skip，断言工厂外构造数 0 + `Forms/InsertPhotosRequest.cs` 不在编译项 + 全仓 `Forms.InsertPhotosRequest` 零命中。
- 窗体侧结构断言由 `Assert.DoesNotContain("new InsertPhotosRequest ")` 升级为词边界正则（旧断言被
  `new InsertPhotosRequestFactory` 前缀误命中即假绿灯），并保留正向断言 `Contains("PendingRequest = new
  InsertPhotosRequestFactory().Create(new InsertPhotosInput")`。

### 验证

- xUnit 定向（`InsertPhotosRequestFactoryTests|InsertPhotosFormSourceTests|NumberingOptionsEntryEquivalenceTests|ArchitectureConvergenceTests`）：
  **42 通过 / 0 失败 / 0 跳过**，此为删除窗体侧弱断言并改用词边界正则后的最终复跑。
- xUnit 全量 `dotnet test WordTools.Tests/WordTools.Tests.csproj`：**618 通过 / 0 失败 / 16 跳过 / 634 总计**；
  构建 **0 警告**（本波一度出现 `xUnit2013` —— 架构棘轮用 `Assert.Equal(1, constructors.Count)` 断言集合长度，已改 `Assert.Single`）。
  **口径疑点已闭合（替换本节的「口径待核」旧登记）**：Task 7 登记值为 604/17/621，本波新增 13 条工厂用例执行 + 解除 1 条 Skip，
  预期值恰为 `621+13=634`、`604+13+1=618`、`17-1=16`，与实测逐位吻合。
  因此本波中段那次「与上波逐位相同的 621」读数判定为**过时测试程序集的采样假象**（该判定是推理，非回放实证），
  以本条 634 为权威值；Task 14 仍需以干净 worktree 复核一次。
- `MSBuild.exe WordTools.sln /p:Configuration=Release`：**0 错误 0 警告**（`WordTools.dll/.sln` 全绿）；
  `BatchInsertE2E.csproj`、`NumberingRefreshE2E.csproj` 用 **MSBuild `/t:Rebuild`** 重建各自 **0 错误**（1 条既存 `.vsto` CopyLocal 警告，非本波引入）
  —— 反射类型名迁移在编译期与运行期均已被消费。
- **E2E 工程的构建工具是门禁的一部分（本波实测踩坑）**：曾用 `dotnet build -c Release` 建 E2E，加载项产物被落到
  `WordTools/bin/Release/net48/WordTools.dll`，矩阵 `preflight_artifacts` 随即报 `Required artifact missing` 使 AC-F01/AC-F02 全灭。
  改用 MSBuild 后 `preflight_dll_exists=True`、`net48_dir_exists=False`。E2E 工程必须用 `MSBuild.exe`，不得用 `dotnet build`。
- 编码字节级核验：本波 16 个改动/新增文件全部 `bom=no`、严格 UTF-8 可解码、`replacement_chars=0`，
  非 ASCII 计数逐文件登记（如 `InsertPhotosForm.cs` 2496、`Tests.cs` 275、新工厂 119）。
- 真 Word **权威复跑**（本机实跑，`-m "not ui_integration"`；**严格串行、单进程、每档一条命令**，
  执行前后 `WINWORD` 进程数均为 0，产物由 MSBuild 重建，回执 `.superpowers/sdd/logs/task8-serial.txt`）：
  - 编号档 `-k "numbering"`：**66 passed / 0 failed / 0 skipped / 473 deselected / 162.80s**，exit 0；
  - 批插档 `-k "batch_insert"`：**244 passed / 0 failed / 0 skipped / 295 deselected / 223.58s**，exit 0。
  - ui_integration 档 **NOT RUN**（口径即 `-m "not ui_integration"`），归 Task 15 真机验收。
- 本波早先的分档定向实跑（已被上面的权威复跑取代，仅作过程留痕保留）：等价档 6 passed、批插档 18 passed、编号集成档 7/7 passed；
  其中「上一波 6 failed / 1 passed → 本波 7/7 passed」的对比结论成立，但**样本来自被污染的并发运行，不记为权威**。

### ALERT 解除：真 Word 编号/插图集成档恢复可跑通

上一波登记的「本机 ESC 键粘连导致 `BatchInsertRunCoordinator` 真 Word 用例全灭」在本波串行权威复跑中消失：
批插档 244 passed、编号档 66 passed，均 0 skipped，失败集合不再复现。
本波未改动 `EscapeKeyMonitor` 或协调器取消判定，因此这是**环境状态变化 + 采样方式更正**，不是代码修复：
可测性缺陷（进程全局物理键盘态充当取消信号）已由 Task 10b 的 `ICancellationSignal` 注入改造解除；
人工物理 Esc 是否在真实 Word 长任务中可靠触发仍是独立真机验收项。
**flaky 源归因更正（替换本波早先登记的「ROT/Word 句柄未即刻释放」）**：真正原因是主代理**并发**启动了多个真 Word 档，
它们互相抢占同一 Word 实例，产生 `Word is already running` 整档 skip 与 `Unexpected Word process started` 假失败，
并遗留 `WINWORD /Automation -Embedding` 孤儿进程（实测污染读数：**274 passed / 35 skipped / 16.01s**、
**7 failed / 274 passed / 28 skipped / 180.84s**，均非有效结果）。
登记进 Task 14 门禁清单的约束因此是：真 Word 档**必须串行、单进程执行**，且 skip 掩盖真结果属假绿灯风险，
必须区分「环境占用」与「用例通过」，孤儿进程需在确认命令行含 `/Automation` 且 0 文档后按 PID 精确停止。

### 评审修复轮（Task 8 合并评审 = Needs fixes → 本轮修复）

评审结论：spec 合规 ✅（两处「偏离计划」经独立复核成立）、Critical 0、**Important 1**、Minor 8。

- **Important-1 已修（计划步骤 1 的覆盖漏项）**：步骤 1 要求「同一输入经文件夹 UI、选文件 UI、自动化适配」三入口等价，
  而本波早先只有自动化入口 + 手搓 `InsertPhotosInput`，两个真实 UI 入口仅由源码字符串断言守护；
  窗体两个 handler 各自逐字复制控件读取段（`InsertPhotosForm.cs:1229-1239` 与 `:1303-1311`），单侧改动不会转红。
  新增 `WordTools.Tests/InsertPhotosUiEntryEquivalenceTests.cs`：不 Show() 的无头窗体、反射取**私有控件字段**
  （按 Name 在控件树搜会因描述来源一行四个同名单选而假失败）、反射 `Control.OnClick` 驱动真实 Click 订阅链
  （.NET 8 `PerformClick` 在窗体未显示时短路，沿用 `SettingsWriteFailureTests` 已验证出口）、比对两个入口与自动化入口产出。
  **变异检验**：只把文件夹入口的 `optAlignCenter.Checked ? 2 : 1` 改成 `? 1 : 2` → 等价 6/6 转红（恢复后全绿）。
  通知桩改为记录型：处理器静默 early-return 会被断言抓出（首跑即由此暴露「目录不存在被前置校验拦下」）。
- **Minor-1/2 已修（棘轮判别力）**：构造点口径由「裸名 + 文件数」扩为「裸名/限定名/反射三类形态 + 文件集合恰为工厂
  + 工厂内构造语句数锁 1」；`NonAdapterServicesFormsDepCeiling` 由「≤1」升级为「命中恰为 `Services/InsertPhotosOrchestrator.cs`」，
  否则「一处解除 + 一处新增」的等价替换会以 1 通过。
- **Minor-3/4/5 已修（口径措辞与证据）**：架构断言注释、本台账 REQ-001 行与基线 §4 一律把「全仓零命中」改为
  「生产编译输入零命中，docs/ 历史文本仍含该字面量（口径不含 ≠ 已证明为零）」；基线 §4「合同声明位置」行的
  「当前实测填路径 / 上限填 0」列不自洽已改为「Forms 下合同声明文件数 = 0」；
  REQ-001 例外列补回「已核 `AssemblyInfo.cs:21` `[assembly: ComVisible(false)]`，无外部消费者」的证据，
  不再把该条件静默删掉。
- **Minor-6/7/8 登记为待办（本波不改代码）**：
  ① `automation/dotnet/*` 三处 `Activator.CreateInstance(requestType)` + 逐属性 `Set` 是工厂之外的第二构造形态，
     一旦 Task 9/10 把请求不可变化，这三个 harness 全灭；替代方案是反射调 `InsertPhotosRequestFactory.Create`
     （internal 类型经 `Assembly.GetType` + `Activator`）。编号语义不会因此漂移，`BatchInsertOptions` 仍必经同一 policy。
  ② 窗体两个 handler 的 `ApplyNativeNumberingConstraints()` + `EffectiveNumberPosition` 在工厂归一之后是幂等二次应用；
     两处都委托 `NumberingOptionsPolicy`（非第二真源），但按「UI 不拥有领域决策」应在 Task 9/10 随视图适配器降级撤掉。
  ③ 证据文件 `.superpowers/sdd/tmp/t8-red3.txt` 是合法 UTF-8 但内容为 ACP936 二次解码的 mojibake，
     RED 证据可读性受损：后续捕获测试输出须先设 `[Console]::OutputEncoding = UTF8`，或改用 `--logger trx`。
- **Minor-9（Important-1 修法派生的真实缺陷，已修）**：新增的等价类与既有 `InsertPhotosAutomationGateTests`
  都写**进程级**环境变量门闩 `WORDTOOLS_UI_AUTOMATION`（/ `..._SELECTED_FILES`），而 xUnit 默认按测试类并行；
  并发时另一集合在 `finally` 里把门闩清零，窗体的选文件入口就落回真实 `OpenFileDialog` 模态框，
  整次 `dotnet test` 挂死（实测：filter `Architecture|InsertPhotos` 超 2 分钟无输出，
  按命令行核对后精确停止 PID 43740/47692/48176 的本次进程树，未触碰无关进程）。
  修法是把两个类都并入既有串行集合 `[Collection(WinFormsUiCollection.Name)]`（复用 `DisableParallelization = true`，
  不新增抽象），并在集合的文档注释里补上「共享进程级 env 门闩」这条与「抢前台」并列的串行理由。
  **不是放宽判据**：门闩本身仍是生产判定入口，被串行的只是宿主执行调度。
  同源风险登记 Task 14：`NumberingAutomationGateTests` 操作 `NumberingAutomationGate.EnableEnvVar`（不同键，当前无交叉），
  但任何新增的「进程全局 env/config 探测」都属同类竞态，需在静态总闸门里落成可执行检查。
- **16 个 skipped 的显式审计（针对「是否静默跳过了 3 秒等待用例」的质询）**：默认全量运行的 16 个 skip
  **全部是设计上的门控豁免，不是本波删除或弱化断言**，构成为
  ① `PluginUiFact`/`PluginUiTheory` 门控 12 条（`InsertPhotosFormLayoutTests` 9 + `BatchInsertRiskConfirmationDialogLayoutTests` 3，
  含被质询的 `Primary_button_becomes_confirmable_after_three_seconds_of_focus`），门闩 `WORDTOOLS_UI_TESTS=1`；
  ② `RegistryIntegrationFact` 门控 4 条（`RegistryInsertPhotosSettingsStoreTests` 1 + `LoggingRegistrySnapshotRestoreTests` 3），
  门闩为独立 HKCU 隔离键变量。两类都是 Task 3 的 INV-TEST-HEADLESS 门禁（默认套件不许弹窗/写注册表），
  且 skip 数在本波前后恒为 16（618/16/634 → 626/16/642，增量 8 全是通过项）。
  **开门闩实跑取证**：`WORDTOOLS_UI_TESTS=1` + filter `LayoutTests` → **17 通过 / 0 失败 / 0 跳过**，
  即 3 秒前台倒计时判据在本波代码下仍被真实执行并通过，未靠 skip 凑绿。
- **该门禁用例的 flaky 仍未消除（实测留证，归 Task 14）**：同一命令首次调用出现 1 次
  `Primary_button_becomes_confirmable_after_three_seconds_of_focus [FAIL]`，随后连续 5 次均为 17/17 通过（1/6 失败率）。
  该类在本波之前就已挂 `[Collection(WinFormsUiCollection.Name)]`，故本次闪败是基线 §「Task 0 基线」既登记的
  「倒计时依赖真实窗口焦点泵」环境性 flaky，**不是本波引入的回归**，也不是产品缺陷。
  Task 14 的可执行门禁需覆盖：显式区分「门控 skip」与「失败」，并把该用例的开门闩实跑纳入必经检查而不掩盖闪败。
- **第 2 轮再评审（re-review）结论：Spec 合规 ✅、Task quality Approved、Critical 0、Important 0、Minor 4**。
  评审员独立复现（非采信转述）：全量 626/0/16/642、定向 113/0/10/123、门闩开 `LayoutTests` 首跑 17/0/0、
  测试工程与 `msbuild WordTools.sln /p:Configuration=Release` 均 0 警告；并**自行做了变异检验**
  （只翻转文件夹入口对齐三元 → `失败: 6，通过: 2`，随后逆向补丁恢复，`InsertPhotosForm.cs` SHA256 逐字节复原、
  `git diff --stat` 零残留）；追加 4 次门闩开跑复现到「第 4 次 1 failed / 16 passed」，
  与上面披露的 1/6 闪败量级一致 → **评审员判定披露诚实、未粉饰**。
- **第 2 轮 Minor 处置**：
  ① （已修）棘轮注释过度声称——原注释称口径覆盖「反射形态」，实际正则只匹配 `CreateInstance(` **实参位置内联**
     `typeof(X)` 或类型名字面量；「先 `GetType` 存入变量再 `CreateInstance(t)`」（恰为 `automation/dotnet/*` 现存形态）不命中。
     注释已改为把该盲区显式登记为「口径不含 ≠ 已证明为零」，收紧时机绑定 Task 9/10 请求不可变化。
  ② （登记待办，归 Task 9/10）**cm→pt 换算有两份实现**：`InsertPhotosAutomationRequestBuilder.cs:5,47` 的
     `CmToPoints = 28.35f` 与 `ImageService.ValidateAndConvertHeight` 的 UI 校验路径各写一处；且三入口等价测试不比对 MinHeight，
     `InsertPhotosRequestFactoryTests` 用硬编码 `4f * 28.35f` 断言（复制常量而非驱动换算）。
     简报步骤 1 未要求覆盖高度，故不计本波缺项，但它与上面 ②（窗体二次归一化幂等应用）同属「换算/归一真源」问题，
     Task 9/10 必须一并裁决，防止出现第三份实现。
  ③ （已修）基线 §4 `InsertPhotosForm.cs` 行仍写「1394 / 冻结 1394」，与代码棘轮常量 1391 和实测 1391 不符；
     已改为「1391（Task 1 降回，本波零增长）/ 上限 1391」，并在 §7.3 的 Task 0 快照行标注「现值见 §4」，
     避免历史快照被读成当前违规。
  ④ （已修）`ClickButton` 中对未 Show 窗体调用 `Application.DoEvents()` 无必要（生产 handler 经反射直调、同步返回），
     按 01-com-office「DoEvents 必须必要且位置合理」删除；删除后 `InsertPhotosUiEntryEquivalence` 8/8 仍绿。
  ⑤ （评审员列出的跨任务不可判定项，原样转入 Task 14/15 清单）真 Word 两档串行权威值与「WINWORD 进程前后为 0」
     只能采信回执；「上波 621 读数 = 过时程序集采样假象」仍是推理非实证，需干净 worktree 复核；
     `automation/dotnet/*` 反射类型名在矩阵运行期的行为未实测；REQ-001 `DELETE_DONE → ACCEPTED` 依赖 Task 15 真机验收。
- **本波主动选择不做（避免侵入 Task 9 范围）**：评审给的另一种修法「把窗体两段重复控件读取收敛为单一
  `BuildInsertPhotosInput(mode, source)`」属重构，与 Task 9「窗体降为视图适配器」重叠，留到 Task 9 做；
  本波只补上能钉住重复段漂移的行为测试（上面的 Important-1）。


- `InsertPhotosRequest` 仍是可变 DTO（`{ get; set; }` 全开放），工厂产出后任何人可改；不可变化归 Task 9/10（与窗体降适配器同波，避免二次搬家）。
- `BatchInsertSourceMode` 与 `InsertPhotosRequestMode` 仍是两个平行枚举（语义不同、禁止互解），是否合并由 Task 10 生命周期收敛时裁决。
- 「全量 xUnit 总数」口径疑点已在本节闭合为 634（= 上波 621 + 新增 13 条），Task 14 仍需用干净 worktree 复核一次并确认无第二处漂移。
- 评审修复轮后的全量复跑（实测，串行门闩修复后）：xUnit 全量 **626 通过 / 0 失败 / 16 跳过 / 642 总计**
  （= 修复前 634 + Important-1 新增的 8 条 UI 入口等价用例）；定向 `Architecture|InsertPhotos` filter **113 通过 / 10 跳过 / 123 总计**，
  且不再挂死。构建 0 警告（`xUnit2013` 已按建议改 `Assert.Single`）。
- 真 Word 档的「串行 + 单一 MSBuild 口径」两条约束尚未进入任何自动门禁，目前只以本台账文本存在；Task 14 需把它们落成可执行检查。

## V2 Task 9 插图窗体降为视图适配器落地记录（2026-09-26，INV-ENTRY/SOURCE/OWNER/DEPENDENCY/TEST-HEADLESS/RATCHET）

> **状态**：已提交 **41fbd7a**（用户在会话内授权单一提交；未 push）。基线 `a351cdb`。
> 本波同时带上一处未提交文档增量：本台账第 237 行起的「Task 8 提交记录」3 行（评审轮之后写入，随本波一并提交，非本波产物）。

### 所有权转移（连续缩减，无文件搬家）

- 新增 `Services/InsertPhotos/Presentation/InsertPhotosFormState.cs`（状态 DTO + `InsertPhotosDescriptionSource` /
  `InsertPhotosValidationTarget` 两个视图意图枚举；`FromSnapshot` 内收敛「目录不存在即丢弃」与描述来源唯一优先级链）。
- 新增 `Services/InsertPhotos/Presentation/IInsertPhotosViewPort.cs`（应用层定义、窗体实现的窄合同）。
- 新增 `Services/InsertPhotos/InsertPhotosPresenter.cs`（加载投影、校验、选择结果解释、保存编排、请求委派、自动化 preset）。
- `Forms/InsertPhotosForm.cs` 三个 Click 处理器降为一行委派；`LoadConfiguration`/`SaveConfiguration` 区整体替换为
  `#region View port`（私有 `CaptureState()`/`Render()` + 9 个显式接口实现，`PickFolder`/`PickImageFiles` 承载模态对话框）。
- 删除窗体侧旧逻辑：`ApplyExistingNativeNumberingDefaults`、`ApplyAutomationFormPreset`、`SaveLastFolderUserDefaultSafe`、
  `SelectFolder`、`SelectImageFiles`。行数 **1391 → 1187（−204）**，棘轮同步下调。
- 三处 csproj 登记（生产与测试工程都逐文件包含生产源码，缺登记即测试侧 CS0246）。

### 两项既有登记待办在本波闭合

- 上波 Minor「窗体两段重复控件读取」：收敛为单一私有 `CaptureState()`，自动化 peek 快照由它投影，键与值不变。
- 上波 Minor-② 「窗体二次编号归一化」**部分**闭合：加载期那一次（`ApplyExistingNativeNumberingDefaults` 读表格默认值再回写单选）
  已随窗体降级消失，presenter 原样传递 `NumberPosition`/`NumberAlignment`，归一唯一点回到工厂内的 `NumberingOptionsPolicy`；
  由 `Non_native_numbering_keeps_the_number_after_the_description` 钉住「非原生 + 编号在描述后」必须原样进合同
  （否则该判据会被静默抹平）。**仍保留** `UpdateAutoNumberingState()` 里的 `ApplyNativeNumberingConstraints()`：
  它只做 Enabled/ForeColor 与「原生时强制勾选编号在描述前」的控件视觉反馈，委托同一 policy，非第二真源；
  是否连视觉反馈一并移入 presenter 属 Task 10 生命周期收敛时裁决（本波不擅自扩大窗体职责搬迁）。
- cm→pt 换算双实现（Task 8 第 2 轮 Minor-②）**未处理**，仍归 Task 10。

### Task 10 收口清单（截至本波登记，Task 10 开工时按此核对，勿散落在各波记录里）

1. `InsertPhotosRequest` 不可变化（当前 `{ get; set; }` 全开放，工厂产出后任何人可改）。
2. `BatchInsertSourceMode` 与 `InsertPhotosRequestMode` 是否合并的裁决（当前两个平行枚举，语义不同、禁止互解）。
3. `automation/dotnet/*` 三处 `Activator.CreateInstance(requestType)` 绕过工厂 → 改为反射调用
   `InsertPhotosRequestFactory`，使「唯一构造点」棘轮对自动化入口同样成立。
4. cm→pt 双实现收口（`InsertPhotosAutomationRequestBuilder.CmToPoints = 28.35f` vs
   `ImageService.ValidateAndConvertHeight`）与工厂测试硬编码 `4f * 28.35f`；三入口等价性目前不比较 `MinHeight`。
5. `InsertPhotosOrchestrator` 那 1 处 Services→Forms 依赖的归属（`NonAdapterServicesFormsDepCeiling = 1` 的唯一在案者）。
6. `InsertPhotosForm.UpdateAutoNumberingState()` 内 `ApplyNativeNumberingConstraints()` 视觉反馈的归属。
7. `InsertPhotosForm.ImagesPerRow_ValueChanged` 直读控件写会话设置、写失败仅 `Debug.WriteLine`（本波评审 Important-2）。
8. 自动化 peek 快照（`CaptureAutomationPeekSnapshot`）外迁候选——布局之外唯一仍留在窗体的投影职责（本波 Minor-2）。
9. 可测性缺陷：进程全局物理键盘态充当取消信号 → `ICancellationSignal` 注入改造（见本台账前文第 311 行）。


### 合同相对计划 §5.2 示例的偏离（9 成员 vs 4 成员）

`ShowValidationError` 增 `InsertPhotosValidationTarget focusTarget`（校验失败必须移光标，聚焦目标是视图知识）；
新增 `PickFolder`/`PickImageFiles`（模态对话框属视图，取消必须对 presenter 可观察）；
新增 `AcceptAndClose`（`DialogResult` 是 WinForms 专属，不得外泄给 presenter）；
新增 `ShowSaveFailure`（写失败与校验失败是两条不同通道，混用会让「保存失败却显示校验文案」通过）。
理由同步写入该合同的 XML 注释。

### 搬迁暴露的两处弱断言已改写为行为断言（未为迁就旧断言而动生产代码）

- `Tests.cs` 的请求构造检查原钉在窗体源字符串上：改钉 presenter 源含 `_view.SetPendingRequest(_requestFactory.Create(`，
  并新增窗体源 `new InsertPhotosInput` / `new InsertPhotosRequest` 双零命中 + presenter 源 `new InsertPhotosRequest` 零命中。
- `SettingsWriteFailureTests` 的浏览目录写失败用例原靠反射调用窗体私有 `SaveLastFolderUserDefaultSafe`（方法已随搬迁消失）：
  改为驱动 `presenter.BrowseFolder()`，底层仍是真实注册表链（`InMemoryRegistryValueStore{WriteFailure=UnauthorizedAccessException}`），
  断言「无异常逸出 + `view.SaveFailures` 含 registry denied」。窗体级通知通道由
  `Form_surfaces_save_failure_through_injected_notification_without_messagebox`（反射 `Control.OnClick` 打真实按钮）继续覆盖。

### 证据

- committed-RED：新 API 缺失导致 5 个类型 CS0246（先失败后实现）。
- 计划命令 `--filter "FullyQualifiedName~InsertPhotosPresenter|FullyQualifiedName~Architecture"` → **41 通过 / 0 失败**。
- 扩含写失败三项的同族 filter → **50 通过 / 0 失败 / 0 跳过**。
- 全量 xUnit → **失败 0，通过 652，已跳过 16，总计 668**（跳过集合与前后波次恒为 16，仍全是门控豁免项）。
- `MSBuild.exe WordTools.sln /t:Rebuild /p:Configuration=Release` → **EXIT=0，warning 计数 0**。
- 变异检验（单变异保证可归因）：把 `SaveLastFolderUserDefaultSafe` 的 catch 体改为只写 Debug 日志 →
  恰好 1 条红（改写后的浏览用例），恢复后全绿。绕过工厂的形态由源码字符串断言按构造拦截，未额外跑变异。
- 工具链事实（新登记，归 Task 14「单一 MSBuild 口径」）：本机 `dotnet build -c Release` 无法解析 Office interop
  引用（MSB3245 → 203 个 CS0246/CS0234，全在未触碰文件），`C:\Windows\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe`
  因编译器版本过旧（C# 5）报 CS1519/CS1518。权威 Release 闸门只有 `D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe`。
  两者失败均与本波改动无关，属基线工具链歧义。

##BLOCK_CLEAR## 预算冲突（2026-09-26 用户裁决 = 方案 A）：计划 §5 原要求 `InsertPhotosForm.cs` ≤ 550，
真实抽取后的实测地板值为 **1187**，按 region 构成为「前置 1–349（字段与 DPI 常量 51、`S()`/ctor 25、
自动化 peek 投影 53、`InitializeComponent` 48、`OnLoad` 26、行收放 machinery 120）+ `#region Layout` 551 +
`#region View port` 168 + `#region Events` 114」，即**单是 Layout 区（551）就超过整文件预算 550**，
「≤550」与「布局留在视图文件」在当前单文件计数口径下互斥。
裁决内容：撤销 ≤550 硬数字，Task 9 验收判据改为「窗体只剩布局/控件同步/事件转发（职责达标）+ Services 不依赖 Forms
（依赖方向达标）+ 窗体旧逻辑物理删除（所有权达标）+ 地板值 1187 棘轮只可再降」；与基线 §4 预算执行规则
「LOC 只是报警器，最终验收以所有权、依赖方向和旧路径删除为准」一致。
被否决的选项 B（把布局外迁到 partial/Builder 并改单文件计数口径）登记为后续可选优化，其前置条件是
`InsertPhotosFormLayoutTests`（9 条门控 skip）先补成默认可跑的布局回归覆盖，否则属在低覆盖区做批量重构。
本波未拆文件、未放宽任何判据、未削减断言。

### 第 1 轮合并评审发现与处置（2026-09-26，Spec ✅ / Approved / Critical 0 / Important 2 / Minor 7）

评审员独立复现了本波全部关键读数（1187 地板值与三个 region 的构成、16 条 skip 全为门控豁免、
被删旧方法名 `git grep` 零命中），并自行施加 2 枚单变异（删除 `ShowSaveFailure` 上报 → 恰好 2 条红；
改动「请选择文件夹！」文案 → 恰好 1 条红），事后按 md5 逐字节恢复、零残留。

- **Important-1（已修，committed-RED → GREEN）SelectedFiles 入口载荷漂移**：迁移后 `BuildInput` 用
  `state.Include*` 填充全部入口，使 SelectedFiles 请求的目录范围标志由基线的 false 漂成 true。
  基线证据：`git show a351cdb:WordTools/Forms/InsertPhotosForm.cs` 第 1253–1268 行的 SelectedFiles
  输入对象根本不含这两个成员（留默认即 false）。修法：`BuildInput` 增
  `includeRootImages`/`includeSubFolderImages` 两形参，Folder 入口传界面勾选、SelectedFiles 入口传
  `false, false`，保持载荷逐字节等价；未「顺手统一」两个入口的差异。
  RED 实测「失败 1 / 通过 25」（`Assert.False(request.IncludeRootImages)` Expected False, Actual True）。
- **Important-2（登记，本波不改行为）**：`InsertPhotosForm.ImagesPerRow_ValueChanged`（窗体 548–558 行）
  仍直读控件写会话设置，且写失败只 `Debug.WriteLine`（用户侧静默）。改它属行为变更，会与本波
  「纯搬迁、零行为漂移」的验收判据混淆归因，故与 `UpdateAutoNumberingState()` 的视觉反馈一并归 **Task 10**
  生命周期收敛时裁决。本波只改掉失真的注释：`CaptureState()` 上方不再声称「设置保存从这里取状态」，
  改为「校验、设置保存与请求构造的状态一律由 presenter 经端口向这里取，窗体只剩自动化 peek 直接调用」。
- **Minor-1（已修）死接缝**：删除 presenter 的 `ApplyAutomationPreset`（生产零调用，预设投影已在
  `Initialize()` 内由门闩完成）。
- **Minor-2/3/4/5/7（登记，不动代码）**：① 自动化 peek 快照是布局之外唯一仍留在窗体的投影职责，外迁候选；
  ② 可加「presenter 源不含 `NumberingOptionsPolicy`」零命中断言以钉死归一唯一点；③ `FakeInsertPhotosViewPort`
  未记录 `PickImageFiles` 的 `initialPath`，该参数暂无断言；④ `BrowseFolder` 的异常面比另外两个入口窄；
  ⑤ `InsertPhotosForm.cs` 的 `using System.Linq` 为基线既有孤儿引用，归 Task 14 静态检查。
- **Minor-6**：两处测试改写（`Tests.cs` 源码字符串断言、`SettingsWriteFailureTests` 浏览用例）经评审确认为增强，无需动作。
- **一次棘轮自触发的处置（记为判别力证据）**：注释改写一度把窗体推到 1188/1189 行，
  `God_module_line_count_does_not_exceed_frozen_ceiling(Forms/InsertPhotosForm.cs, 1187)` 立刻变红。
  未上调 ceiling，而是压缩注释回到 1187，地板值棘轮方向保持不变。

修复轮复跑证据（实测）：presenter 定向 **26 通过 / 0 失败**；`InsertPhotosPresenter|Architecture`
**41 通过 / 0 失败**；扩含 `SettingsWriteFailure|InsertPhotosUiEntryEquivalence` **58 通过 / 0 失败**；
全量 xUnit **652 通过 / 0 失败 / 16 跳过 / 668 总计**；`MSBuild.exe WordTools.sln /t:Rebuild /p:Configuration=Release`
**EXIT=0，error 0，warning 0**；编码审计 **16 个改动文件全部 UTF-8 无 BOM、replacement 0、疑似乱码 0**；
`automation/` 无界面档 **474 passed / 65 deselected（exit 0）**、无界面 integration 档 **39 passed / 1 skipped /
499 deselected（exit 0，两档串行运行）**。

**未验证项（显式披露，非实测通过）**：`ui_integration` 档与真 Word 插入/注册/卸载档本波未运行——改动面为窗体/presenter/
测试与文档，未触碰 installer 与自动化脚本；真实插入路径的行为等价性仍只有 Task 8 之前的真机证据 + 本波
headless 合同证据支撑，最终 ACCEPTED 归 **Task 15**（需再次授权）。

### Task 9 提交记录

- **41fbd7a** `refactor(ui): reduce insert form to a view adapter`（16 文件，+1520/−431，基线 `a351cdb`；
  用户会话内授权单一提交，未 push；`.superpowers/`、`.vscode/` 刻意保持未跟踪）。
- 该提交同时带入本台账「Task 8 提交记录」的 3 行未提交文档增量（评审轮之后写入，非 Task 9 产物）。
- 本段（状态行改为已提交 + 本提交记录）属提交之后的文档增量，随下一波提交。

## V2 Task 10 唯一运行生命周期收口记录（2026-09-26，INV-OWNER/SOURCE/DEPENDENCY/RATCHET/EVIDENCE）

### 所有权转移（coordinator 921 → 实测 79 行，棘轮冻结 79；计划目标 ≤350）

| 职责 | 旧归属（重复点） | 新唯一归属 |
|------|------------------|------------|
| 运行时序 acquire→prepare→risk→recovery→enter-scope→progress→write-started→execute→exit-scope→complete→result→dispose-recovery→audit→cleanup | `RunBatchInsert` 与 `RunContinuation` 各一份 | `BatchInsertRunSession.Run` |
| 模式差异（**7 个成员** = 取消策略、`NewRowShape`、进入段、退出段、写入执行、结果呈现、否决原因是否进基准日志；第 5 轮 C-1 前为 8 个，`DescribeException`「异常口径」槽位随二次捕获网一并物理删除） | 同一对方法内的 if/else 与两套私有方法 | `IBatchInsertModeExecution` + `BatchInsertNormalModeExecution` / `BatchInsertContinuationModeExecution` |
| COM 读取、恢复边界创建、提示、审计落盘、收尾（含 `WriteBenchmarkLog` 逐字段复刻） | coordinator 私有 `ReadColumnCount`/`MapColumnPolicy`/`RecordRunAudit`/`SafeIgnore`/`CloseProgressForm`/`BenchmarkLogEntry` 段 | `WordBatchInsertRunPorts` |
| `BatchInsertContext` 组装（历史上两模式各一份、字段逐条重复） | 两模式各一份 | `BatchInsertExecutorHelpers.NewBatchInsertContext`（第 3 轮评审 I-2） |
| coordinator 自身 | 921 行编排 + 两条生命周期 | 79 行门面：创建端口 → 选择模式 → 交给 session |

旧路径物理删除的口径（第 3 轮评审修正本段措辞）：

- **旧 coordinator 符号在生产编译输入内零命中**（第 6 轮评审 M-2 把口径收窄到能被证伪的范围；
  实测方式：`Grep` 扫 `WordTools/**/*.cs`，判据以 `ArchitectureSourceInventory.LoadProduction()` 为准）：
  `RunBatchInsert` 0、`RunContinuation` 0（该字面量在源码中 0 命中，此前记的「1 处命中」是架构门禁
  自己的断言字符串，属测试侧，不算生产残留）、`ReadColumnCount` 0、`CloseProgressForm` 0、`RecordRunAudit` 0。
- **属搬迁而非删除，故仍有命中（第 6 轮评审 M-2 补正：此前把这两个符号写进「零命中」清单是不实的）**：
  `RunAuditState`（3 处）与 `MapColumnPolicy`（4 处）在 `BatchInsertRunSession.cs:144/:180/:184/:394/:414/:416/:434`
  以**会话私有形态**重建，是旧 coordinator 私有的审计状态载体与列形映射的归宿，不是未删净的残留；
  coordinator 门面不复活任何私有实现这一点由门禁 `Batch_insert_coordinator_no_longer_owns_a_second_write_path`
  （`ArchitectureConvergenceTests.cs:274`，含 `RunContinuation`/`BatchInsertRecoverySession`/`ShowWarning` 等
  逐项 `DoesNotContain`）钉住。`SafeIgnore` 同理属唯一实现 + 私有副本并存。
- **属搬迁而非删除，故仍有命中**：`ResolveNumberAlignment` 现由 `BatchInsertExecutorHelpers.cs:122` 唯一持有；
  `SafeIgnore` 在本波之后仍有 56 处命中（`BatchInsertExecutorHelpers` 为批插侧唯一实现，
  `NumberingScanService`/`NumberingClearService`/`NumberingWriteService`/`NumberingRefreshUseCase`/
  `WordNumberingSnapshotReader`/`TableService`/`InsertionResultPresenter` 各留私有副本，归 Task 11/14）。
- **口径限制（不可忽略）**：`git grep` 默认不扫未跟踪文件，而本波 6 个新生产文件与 2 个新测试文件当时均未跟踪；
  因此「零命中」结论一律以 `ArchitectureSourceInventory.LoadProduction()`（以 `WordTools.csproj`
  `<Compile Include>` 为权威）为准，`git grep` 只作旁证。docs/ 下的历史文本仍含这些字面量，属口径外。


### 历史差异显式建模（用户裁决 2026-09-26 = 全部保留各自现状，零行为漂移）

- **差异 a**：风险确认被否决时是否把原因写进基准日志 `ErrorMessage` → `IBatchInsertModeExecution.ReportsRejectionReasonInBenchmark`
  （普通 `true`、接续 `false`）。
- **差异 b/c**：结果呈现的文案与顺序 → 各自 `PresentResult` 实现，会话只保证「每次运行最多调用一次」，
  不统一两条链的呈现。呈现段的关进度窗次数是历史差异的一部分：普通链 3 次、接续链 0 次
  （基线 `RunBatchInsert` 的三个提前返回分支各调一次 `CloseProgressForm`；`RunContinuation` 整段 0 次命中）。
  **收尾的关闭不属于该差异**：基线 `RunContinuation` 是从 `RunBatchInsert` 的 `try`（`:112`）内部于 `:163` 调用后
  `return`，因此两条链都经过同一个 `finally`（`:476`）并各关一次进度窗（`:531`）——
  新结构里这一次由 `WordBatchInsertRunPorts.CompleteRun:326` 唯一执行，等价而非新增行为。
- **接续模式的进入段不是空实现**：它承担编号起始值扫描（基线位置 `:669-673`，在进度窗 `:708` 之前、
  执行器 `try`（`:713`）之外）。第 3 轮修复前它被放在 `Execute` 内，读取失败会从「运行级错误 + 原始消息 + 整次回滚」
  变成「执行期分类结论」，属未经裁定的行为漂移，已移回进入段并由源码顺序门禁钉住。
  接续仍不开高性能模式、不建编号撤销会话。


### 偏离计划的决定（登记备查）

> 本段第 1 项的文件行号与 csproj 链接行号是**第 1 轮落地时的快照**，终态行数见「棘轮口径变更」的冻结值表
> （79/478/166/101/245/147/410/188），csproj 链接现为 `WordTools.Tests.csproj:141-143`（第 6 轮评审 M-5 补注）。

1. 计划「文件」只列 3 个新文件，实际新增 **6 个生产文件 + 2 个测试文件**：
   `BatchInsertRunSession.cs`(493)、`BatchInsertRunResult.cs`(166)、`BatchInsertModeExecution.cs`(108，含
   `IBatchInsertModeExecution`/`IBatchInsertRunPorts`/`IBatchInsertWriteMarker` 等合同)、
   `WordBatchInsertRunPorts.cs`(410)、`BatchInsertNormalModeExecution.cs`(251)、
   `BatchInsertContinuationModeExecution.cs`(152)；测试侧新增 `BatchInsertRunSessionTests.cs`(1178) 与
   `BatchInsertModeOutcomeTests.cs`(104)。
   端口适配器是「共同生命周期只有一处」的必要条件：若把 COM 读取/审计/收尾留在 coordinator，
   session 就得回调 coordinator，等于第二条真源。6 个新生产文件全部登记 `WordTools.csproj` `<Compile Include>`
   （评审实测 `:222/:225/:231/:234/:237/:243`）；测试工程只链接 3 个 COM-free 文件
   （`WordTools.Tests.csproj:48/49/50` = `BatchInsertRunResult.cs`、`BatchInsertModeExecution.cs`、
   `BatchInsertRunSession.cs`），这正是 INV-TEST-HEADLESS 所需，见「覆盖边界」。
2. 计划要求修改 `BatchInsertContinuationExecutor.cs`，实际未改。该执行器本身已是单一写入路径，
   重复的生命周期在 coordinator 层，差异切走后它无需变动。
3. 计划步骤 2 示例把恢复边界写成 `using (var recovery = _recovery.Begin(...))`。
   历史语义要求区分两个时点：`TryComplete`（决定回滚与否）在结果呈现**之前**。`Dispose`（释放
   UndoRecord/COM）的时点**分链不同**（第 8 轮评审 R8-1 更正：此前写成「两链都在呈现之后」，只对普通链成立）：
   ① 普通链基线 `Dispose` 在 `baseline-coord-git.cs:479`（finally，晚于呈现 `:399-418`）；
   ② 接续链基线 `recoverySession.Dispose()` 在 `:750`，**早于**该链全部呈现 `:752-795`，
   且回滚失败分支 `:740-743` 在 `:750` 之前就 `return`。
   `using` 无法表达任一链条的次序，故 session 显式管理两阶段，并在 finally 兜底 Dispose。
   统一 14 步时序（`dispose-recovery` 固定在 `result` 之后、`audit` 之前）把接续链这一步**后移到呈现之后**，
   是相对基线的次序差异，不是相对普通链的差异；净零证明见「行为刻意变更」第 8 轮登记条。
4. 计划示例的 `Run` 返回 void。实现改为 `BatchInsertRunSession.Run` 返回 `BatchInsertRunResult`
   （会话用例需要断言结果对象本身，否则状态/计数只能靠副作用反推），
   而对外合同未变：`BatchInsertRunCoordinator.Run` 仍是 void 并丢弃该返回值
   （基线两条路径历史上都不向调用方返回结果）。


### 行为刻意变更（非纯搬迁，逐项登记）

- **纠正集合只有这三条**「首次写入之前停止」路径（第 5 轮评审 M-4 更正：此前把「大批量否决」也算进来，
  与基线逐行复核不符，现按证据收窄；本节改动历史读数不删、只标注）：
  ① 目标解析失败（基线 `:118-123` ShowWarning + `return`）、② 未找到任何图片文件（基线 `:129-133`）、
  ③ 写前复核失败（基线 `:150-155`）——三处都让基线 `:95 string benchmarkStatus = "Completed";` 的默认值
  原样落盘，新代码转为真实 `Rejected`。这是 INV-EVIDENCE 要求的「读数必须是真源」，且历史值本身是错的。
  **不属于纠正集合（行为无漂移）**：大批量开工否决（基线 `:144 _escapeMonitor.Cancel()` → 外层 finally
  `:497-500` 把状态覆盖为 `"Cancelled"`）历史净读数本就是 `Cancelled`，新代码经 `_ports.IsCancelled`
  得到同一结果；准备失败 / 结构变更未确认 / 恢复边界建立失败（基线 `:185`、`:209`、`:234`）历史即写
  `"Rejected"`，与新代码一致。
  **下游消费者实测（第 2 轮评审 §6 + 本轮独立复核）**：全仓 `status` 消费点只有
  `scripts/lib/BenchmarkCsv.ps1:199-208` 的 `Test-BenchmarkRowEligible`（判据 `$status -eq 'Completed' -and $cancelled -ne 'True'`），
  其消费者为 `scripts/capture-benchmark-baseline.ps1` 与 `scripts/compare-benchmark.ps1`（两处后者自建模板行恒写 `'Completed'`）。
  CSV 表头与列序未变。净效果是「以前混进基线池的脏行现在被正确排除」。
  **必须向使用方交代两点**：① 历史基线 CSV 与新采集 CSV 的行池分布不再可比，跨波对比前需重跑
  `capture-benchmark-baseline.ps1`；② `total_seconds` 的停表点是**两条链各自的历史口径**，本波逐行核对基线后
  确认未被改动（详见「收尾停表点」条），因此新旧 CSV 在该字段上仍可比，但**普通链与接续链之间**本来就不可互比。
  **未验证项（不以推测补全）**：本轮没有真机跑过「解析失败 / 未找到文件」并核对落盘的 CSV `Status` 列，
  该逐路径映射留待 Task 15 真机验收取信。
- 编号起始值读取与上下文组装的相对位置（第 6 轮 I-1 + 第 7 轮 N-1 两次按用户裁定复位，2026-09-26 = 均采纳「复位基线序」）：
  **普通链**在 `BatchInsertNormalModeExecution.Execute` 顶部、上下文组装与写入声明之前
  （对应基线 `:262 Performance.Enter` → `:263 进度窗 Show` → `:270-272 扫描` → `:280 组装`）；
  **接续链**在 `EnterRunScope` 内完成「扫描 → 组装上下文 → 构造执行器」三步
  （对应基线 `:669-673 扫描` → `:677-702 组装` → `:704 执行器构造` → `:708 进度窗 Show`）。
  ~~两链落在不同成员里不是合流不彻底，而是基线次序本来就不同：接续先扫描后开窗，普通先开窗后扫描。~~
  **第 7 轮 N-1 更正该措辞**：基线两链的次序本来就不同（接续三步全在开窗之前，普通的扫描在开窗之后），
  新结构复位后与各自基线一致；两步落在不同成员是「基线差异保留」的结果，不是合流不彻底。
  两者都在高性能模式 Enter/Exit 作用域内、都在执行器 `try` 之外，读取或组装失败仍是
  「运行级错误 + 原始消息 + 整次回滚」。这也不是「纯 UI 时序」——读取与组装都是真实 COM 调用，
  位置决定失败时走运行级错误还是执行期分类结论，并把进度窗是否出现过暴露给用户。
  口径由源码顺序门禁钉住：`Start_number_scan_reads_the_table_inside_the_high_performance_scope`
  （普通链：`Performance.Enter()` < `Execute` 起点 < 扫描 < 上下文组装；接续链：进入段起点 < 扫描 < `Execute` 起点；两链各恰好一次）、
  `Continuation_builds_its_context_and_executor_before_the_progress_window`（第 7 轮 N-1 新增：接续进入段起点 < 上下文组装 < 执行器构造 < `Execute` 起点，执行器构造恰 1 次）、
  `Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level`（两模式：组装锚点 < 写入声明 < 执行期 catch，且写入声明处前缀 catch 计数 0 + 未闭合 try 深度 0）。
  合同 `EnterRunScope` 因此增形参 `BatchInsertPreparedRun prepared`（接续组装需要 prepared.Plan/映射），
  归属点 5 处同步（合同、两实现、会话调用、替身），编译一致由权威 Release `-t:Rebuild` 证明。
  第 5 轮曾把它写成「两条模式上互换」的措辞不实（仅普通链变过），第 6 轮复位普通链，第 7 轮复位接续链，
  现在次序层面与基线零漂移；历史措辞不删、就地标注。
- **接续链另有两处「被统一时序挪位」的次序差异，行为净零**（第 8 轮评审 R8-1/R8-2 登记；此前只登记了普通链，
  这两条跨轮未登记，属台账不完整，不是新发现的缺陷）：
  ① **`Dispose` 相对结果呈现后移一次**。基线接续链 `recoverySession.Dispose()` 在 `baseline-coord-git.cs:750`，
  早于该链全部呈现 `:752-795`；新结构统一为 `dispose-recovery` 步落在 `result` 之后、`audit` 之前
  （`BatchInsertRunSession.cs` finally 内的 `boundary.Dispose()`，次序由 `BatchInsertRunSessionTests` 的
  `FrozenLifecycle` 数组钉住）。**净零证明**：`TryComplete` 两条分支都置 `_finished = true`
  （`BatchInsertRecoverySession.cs:155`、`:184`），`Dispose` 只调 `TryDispose`（`:244-247`），后者在
  `_disposed` 或 `_finished` 任一为真时直接返回（`:230-239`）⇒ 呈现前释放与呈现后释放的净效果相同；
  异常路径两侧也都是「弹窗之后释放」。**未验证项**：Word 侧 `UndoRecord` 关闭早晚是否可观察，静态判不了，
  留 Task 15 真机收口（见「覆盖边界」）。
  ② **`RecordWrite` 声明点从执行器 `try` 内移到 `try` 外**。基线 `:713-718` 是
  `try { recoverySession.RecordWrite(); … Execute }`，新树 `BatchInsertContinuationModeExecution.cs:77` 在
  `try :81` 之前（普通链基线 `:318-320` 本来就在 try 外，新 `:107` 与之一致）。
  **净零证明**：`RecordWrite` 只做 `_hasWrites = true`（`BatchInsertRecoverySession.cs:121-124`，无 COM 调用、不可抛），
  会话侧 `WriteTrackingScope.RecordWrite` 只做 `_audit.WriteStarted = true` + 转发，故两种位置在当前实现下等价。
  **前瞻差异（必须记账）**：若将来该声明变成可抛，基线语义是「执行期分类结论」，新语义是「运行级错误 + 整次回滚」。
  该位置不是意外，而是门禁 `Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level`
  的硬要求（写入声明处前缀 catch 计数 0 + 未闭合 `try` 深度 0 + `writes.RecordWrite();` 恰 1 次）。
- **`total_seconds` 的停表点是两条链的历史差异**（第 4 轮以 git HEAD 逐行复核后更正本条，见「流程事实登记」）：
  基线普通链在呈现段**之前**停总表（`:399 stopwatch.Stop();` → `:400 double seconds = stopwatch.Elapsed.TotalSeconds;`），
  基准日志 `:550 TotalSeconds = stopwatch.Elapsed.TotalSeconds` 取的是那个已停的读数 → **不含**用户停留在结果对话框的时间；
  基线接续链只拿到分段表 `sw`（`:163` 传参，全程不碰 `stopwatch`），总表由外层 finally `:502-504`
  在接续呈现**之后**停 → **含**该时间。fatal/回滚/错误的提前返回分支（`:362/:388`）同样不经 `:399`，也含呈现耗时。
  新结构的落点：普通链在 `BatchInsertNormalModeExecution.cs:150` 调 `telemetry.Freeze()` 后再读秒数（`:151`，
  第 8 轮评审 R8-3 ① 校正：原写 `:156/:157` 是历史快照），
  接续链与其提前返回分支不调，停表统一发生在 `WordBatchInsertRunPorts.CompleteRun` 的 `Freeze()`。
  `ElapsedTotalSeconds` 保持纯读（不含停表副作用），停表权由调用点显式决定。口径由源码门禁
  `Normal_chain_freezes_the_total_watch_before_presenting` 钉住（含「接续链不得提前 Freeze」的反向断言）。
  **对 `compare-benchmark.ps1` 的影响**：普通链与基线同口径；接续链与基线同口径；两链之间不可互相比较。

- **接续链在「恢复边界已开启、写入尚未发生」窗口抛异常时的收口**（第 2 轮评审 I-1，本条为精确补披露，替换原第 8 项口径）：
  基线 `RunContinuation` 自有 try/catch（`:713-723`）只包住 `RecordWrite()`+`Execute`，恢复边界创建于 `:657`，
  而 `:657 → :713` 之间（起始号扫描 `:669-673`、`ResolveNumberAlignment` `:675`、`new BatchInsertContext` `:677-691`、
  执行器构造 `:704`、进度上报 `:708`）**不在任何 handler 内**；异常因此逃逸到 `RunBatchInsert` 的 catch（`:454-475`），
  而那里的 `recoverySession` 是**普通路径的局部**（`:106` 声明、只在 `:227` 赋值），接续路径下恒为 null
  → `:460` 的回滚与 `:479` 的 `Dispose` 双双跳过，边界既不回滚也不释放（UndoRecord 留在打开状态）。
  新会话在该窗口执行 `boundary.TryComplete(false, true, …)` + finally `Dispose()`，即**实际会整次回滚**，
  不只是「补一次 Dispose」。
  **净效果核对**：① 文档内容无差异——该窗口内不可能有写入（`RecordWrite` 在 `:715`，晚于窗口），
  回滚调用对空改动是幂等收口；② 用户提示文案与基线逐字一致（基线 `:474` = `处理过程中发生错误: {0}`，
  新代码 `BatchInsertRunSession.cs:317` 同串（R8-3 ② 校正，原 `:316` 为历史快照）；回滚失败时两者同样输出「且未能恢复到执行前状态」串），
  评审所称「用户看不到已恢复说明」不成立——基线在该情形下同样不给这句说明；③ 差异只在撤销记录是否被收口。
  **覆盖**（第 6 轮评审 M-3 更正本条：此前引用的用例名 `Continuation_execution_exception_rolls_back_the_whole_run_and_keeps_write_started`
  在当前树已不存在，且期望状态写成 `Rollbacked` 与红因日志互斥）：现行用例是
  `BatchInsertRunSessionTests.cs:455` 的
  `A_continuation_exception_escaping_the_execution_step_is_a_run_level_error_not_a_failed_continuation_prompt`，
  断言 `Status=Error`、`ErrorMessage` 为原始消息、`Errors == ["处理过程中发生错误: 接续上下文组装失败"]`、
  `result` 恰 0 次、`UiActions` 空、`complete` 恰一次、失败位 true / 取消位 false、`Audit.WriteStarted == false`
  （组装窗口内还没有声明写入）。C-1 之前该用例期望 `Rollbacked`，C-1 把组装期异常改道为运行级错误后期望改为
  `Error`（红因证据 `t10-c1-red.txt`）。**该用例是补覆盖，不是 RED→GREEN**：被测行为在上一轮 I-3 修复时已落地，
  本轮先写测试即通过；判别力改用变异证明（见「证据」）。
- 端口实例改为每次 `Run` 新建。真正修掉的跨运行残留是历史 coordinator 的**进度/状态栏间隔字段**
  （`_refreshInterval`、`_memoryCleanInterval`、`_saveInterval`、`_fullGcInterval`、`_statusBarUpdateInterval`，
  基线 `:29-33` 声明、`:253-259` 按文件数写入、`:303-305` 注入执行上下文）：单实例跨运行复用，
  上一次大批量运行的间隔参数会漏进下一次小批量运行。`_deferredCleanup` **不是**基线字段，
  它是新端口类自己的延迟释放列表（基线无对应物），不构成跨运行残留。
- 删除历史死字段 `_saveInterval`（普通模式原声明/赋值但从未读取；保留会触发 CS0414 打破零警告门禁）。
- `ResolveNumberAlignment` 提取到 `BatchInsertExecutorHelpers` 供两条模式共用，避免第 4 份重复副本。
  **同向（int→`WdParagraphAlignment`、1=Left/3=Right/default=Center）现场实为 1 份**：
  `NumberingRefreshUseCase.cs:189-196` 的 `ToAlignment(int)`，映射与 `BatchInsertExecutorHelpers.cs:122-129`
  逐字相同（归 Task 11 合并）。其余三处**形态不同，不算同型副本**，此前记为「另有 3 份」是口径错误（第 2 轮评审 M-14）：
  `NumberingScanService.cs:44-55`（default→**Left**、2→Center、3→Right，语义不同）、
  `NumberingClearService.cs:110/207`（**enum→int** 反向映射）、
  `InsertPhotosNumberingUiState.cs:97`（enum→UI 勾选态投影）。
- `BatchInsertRecoverySession` 直接实现 `IBatchInsertRecoveryScope`，删除原端口内的 `WordRecoveryScope` 包装类：
  包装类的 `.TryComplete(` 转发会让架构单归属 needle 出现第二个定义点。放宽 needle 还是删包装，选后者。

### 分层与收尾隔离裁定（第 2/3 轮评审 I-4 / I-5 / I-6）

- **I-4（端口收尾顺序与提示标题归属）**：不改结构，改由两条源码门禁钉住 ——
  `Run_wrap_up_sequence_is_pinned_in_the_ports_adapter`（收尾段内 `Freeze();`/`CloseProgress();`/`WriteBenchmarkLog(`
  各恰一次，且停表早于高性能退出、关窗早于写日志）与 `Mode_implements_do_not_own_prompt_titles`；
  变异实测见「证据」③。
- **I-5（模式实现持具体端口类 = 已裁定的分层折中，非疏漏）**：会话只依赖 `IBatchInsertRunPorts`
  （`BatchInsertRunSession.cs:117`），两个模式实现刻意持 `WordBatchInsertRunPorts` 具体类
  （`BatchInsertNormalModeExecution.cs:16`、`BatchInsertContinuationModeExecution.cs:15`），
  因为它们要用适配器上不属于会话合同的 COM 侧窄面（`App`/`Table`/`Target`/`Performance`/`Telemetry`/`DeferCleanup`）；
  把这些成员抬进接口只会让会话看见它不该看见的东西。**折中以白名单门禁显式登记**：
  `Concrete_batch_insert_ports_dependency_stays_within_the_registered_set` 断言 `Assert.Equal` 精确三元素
  （两个模式实现 + 创建端口的 coordinator），`WordBatchInsertRunPortsConcreteDependencyFileCeiling = 3` 只可下调；
  要消除该折中须先把高性能模式/遥测/延迟释放拆成独立端口，归 **Task 12 / Task 14**。
- **I-6（会话 finally 的收尾链不做逐句隔离 = 继承基线，本波不改）**：会话 `:344-351`（R8-3 ③ 校正值）
  的 `audit.Build(ReadTargetColumnCount())` → `RecordAudit` → `CompleteRun` 逐句裸露，
  任何一句抛异常都会让后续句子跳过（审计不落、进度窗不关、基准日志不写）并由 finally 异常掩盖原始异常。
  基线同形：`finally`（`:476`）的 `RecordRunAudit(audit, tbl)`（`:495`）与 `TryWriteBenchmarkLog`（`:533`）
  同样不包 `SafeIgnore`，基线只对消息泵与域代码两句做了隔离（`:511-529`）。
  **本波已比基线多隔离一处**：`boundary.Dispose()` 包进 try/catch（`:325-332`，R8-3 ④ 校正值），避免释放失败吞掉整条收尾链。
  进一步逐句隔离会改变「收尾失败时用户看到什么」的可观察行为，属行为变更，归 **Task 15 真机验收后**的独立波次裁定。

### 第 2 轮评审 Minor 残留处置（M-6 / M-11，本波最后闭合）

- **M-6「14 步时序中 `acquire` 无断言」= 前提已部分过期 + 残留已闭合**：评审时 `FrozenLifecycle` 为 13 步、
  端口替身不记 `acquire`。当前树里替身 `TryAcquireTarget` 已记 `acquire`（`BatchInsertRunSessionTests.cs:802`，
  R8-3 ⑤ 校正值；原写 `:754`，第 8 轮评审给出的 `:794` 经我本波 Grep 复核亦不符，以本值为准），
  `FrozenLifecycle` 为 14 步且被两条成功链逐条 `Assert.Equal` 核对，故「13 步」不再成立。
  **残留部分是列数活读**：`ReadTargetColumnCount()` 是真实 COM 调用，审计的 `ColumnsBefore`（会话 `:173`）
  与 `ColumnsAfter`（收尾 `Build(...)`，`:343`）分别取自写前与收尾两次活读；替身原先返回常量，
  把写前读取删掉、挪到收尾之后、或多读一次都不会让任何用例变红。
  处置：替身改为**按调用次序返回**（`ColumnReadSequence`）并计次（`ColumnReads`），新增用例
  `The_column_count_is_live_read_once_before_the_writes_and_once_at_the_end` 钉住次序（2→5）、
  `StructureChanged` 派生、次数恰为 2 且 `audit` 恰一次。
  **该用例是补覆盖，不是 RED→GREEN**（被测行为本已正确）；判别力以变异实测：
  删 `:173` 的写前活读 → 该用例红（`Expected: 2, Actual: 0`，测试文件 `:125`，R8-3 ⑥ 校正值，原 `:121`）；
  在 `:173` 之后多加一次活读 → 同一用例红（次数断言 3≠2）。两次变异均已复原，复原后
  `BatchInsertRunSession.cs` 回到 493 行 / 21233 字节、无 `MUTATION-CHECK` 残留。
- **M-11「`isContinuation` 两处判定 = 第二真源」= 前提已不成立，但据其新增门禁防回归**：
  评审所指 coordinator `:73` 与会话 `:130` 在当前树分别为 `BatchInsertRunCoordinator.cs:72` 与
  `BatchInsertRunSession.cs:145`，两处都读同一个命名谓词 `BatchInsertRequest.IsContinuation`
  （唯一定义 `BatchInsertRequest.cs:46`，`= Options.ContinueFromCursor`），生命周期层内已无重新推导，
  故「第二真源」不成立；评审建议的「在 `IBatchInsertModeExecution` 暴露 `IsContinuation`」**不采纳**——
  模式由该谓词**选出**，让被选出的对象再自报身份会引入「请求与模式不一致」这一新失败模式（无对应历史行为）。
  为防回归，新增源码门禁 `The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle`：
  谓词表达式在请求合同里恰 1 处、两个生命周期文件必须用 `request.IsContinuation` 且 `Options.ContinueFromCursor`
  命中 0 次。判别力双向变异实测：会话改回 `request.Options.ContinueFromCursor` → 门禁红；
  在请求合同里加第二个同向谓词 → 同一门禁红（`Assert.Equal()`）。两处变异均已复原
  （`BatchInsertRequest.cs` 回到 61 行 / 2166 字节，会话回到 493 行 / 21233 字节）。

### 棘轮口径变更（INV-RATCHET，只可下调）

`BatchInsertRunCoordinatorLineCeiling` 921 → **80**（实测 79）。本波拆出的归属点全部纳入地板值棘轮，
并在评审轮次中持续下调（下调链本身即证据：每一轮的净删除量都落进上限，未放宽过一次）：

| 归属点 | 第 2 轮评审时 | 第 4 轮冻结值 | **第 5 轮冻结值** | 第 5 轮实测 |
|--------|--------------|--------------|-----------------|------------|
| `BatchInsertRunSession.cs` | 510 | 493 | **478** | 478 |
| `WordBatchInsertRunPorts.cs` | 412 | 410 | **410** | 410 |
| `BatchInsertNormalModeExecution.cs` | 281 | 251 | **245** | 245 |
| `BatchInsertContinuationModeExecution.cs` | 181 | 152 | **147** | 147 |
| `BatchInsertExecutorHelpers.cs` | —（未覆盖） | 188 | **188** | 188 |
| `BatchInsertModeExecution.cs`（合同） | —（未覆盖） | 108 | **101** | 101 |
| `BatchInsertRunResult.cs` | —（未覆盖） | 166 | **166** | 166 |

第 5 轮的四处下调全部来自 C-1 修复的物理删除（二次捕获网 + `DescribeException` 槽位 + `HasWrites` 死成员），
其中 `HasWrites` 在第 5 轮实际未删（第 6 轮评审 M-1 指出该表述与树不符），本轮才物理删除，见「第 6 轮合并评审发现与处置」。
端口因「删参数未减行」保持 410。

- `BatchInsertRunResult.cs` 的第 3 轮冻结值原为 **171**，第 2 轮评审 I-2 修复（`ElapsedTotalSeconds` 由「读时停表」
  改为纯读，停表唯一权归 `Freeze()`）后净删 5 行，**下调为 166**；上限常量 `BatchInsertRunResultLineCeiling` 同步。

- 合同与结果载体在第 3 轮评审前**没有任何棘轮覆盖**，本轮补齐；`BatchInsertExecutorHelpers` 因 I-2 合流成为
  新的唯一归属点，同步纳入地板值。
- `God_module_line_count_does_not_exceed_frozen_ceiling` 的 `[Theory]` 由 4 例增至 **11 例**。
- 单归属 needle `[Theory]` 由 4 例增至 **10 例**（含新增的 `new BatchInsertContext(` → `BatchInsertExecutorHelpers.cs`，
  该 RED 实测报 `Assert.Single() Failure: The collection contained 2 items`）。
- 依赖扩散门禁 `WordBatchInsertRunPortsConcreteDependencyFileCeiling = 3`（第 2 轮评审 I-5 的过渡保护）。
- 行数口径与既有棘轮一致：`ArchitectureSourceInventory.LineCount` = `\n` 计数（末尾无换行时 +1）≡ `wc -l`。
- 接续模式在 I-6 修复后一度 154 行 > 152，处理方式是压缩注释与内联局部变量回到 152，**没有放宽上限**。


### 证据（第 4 轮冻结树实测快照）

> 第 5 轮 C-1 修复后的读数见下方「第 5 轮合并评审发现与处置」一节；本节历史数字保留不删。
> 冻结树 = 该轮 `git status` 的 11 改 + 8 未跟踪新增，之后无生产代码净改动；M-6/M-11 为证明判别力对生产文件做过
> 临时变异，均已按行数+字节数复原并核对无 `MUTATION-CHECK` 残留，见「判别力」⑨。

- committed-RED：生命周期单归属架构门禁与 `BatchInsertRunSessionTests`（收口时 **38 用例**，其中生命周期时序由
  recording fakes 断言成功/取消/预检失败/执行异常/回滚失败五类序列，风险确认、审计、cleanup 每次最多一次）先失败后实现；
  后续评审轮次补的用例若被测行为已存在（I-1、M-6 各一条），改以变异证明判别力，不冒充 RED。
  **该类现为 39 用例**（+1 = M-6 的列数活读次序/次数用例）。
- 新 API 缺失导致 CS0246（`IBatchInsertModeExecution`/`WordBatchInsertRunPorts` 等），先失败后实现。
- **MSBuild Release `-t:Rebuild`**（M-6/M-11 闭合后的最终树）：`: error ` 命中 **0**、`: warning ` 命中 **0**，
  日志尾行含 Rebuild 完成行（`.superpowers/sdd/logs/t10-final-build.txt`，命令
  `D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe WordTools.sln -t:Rebuild -p:Configuration=Release -v:n -nologo`）。
  **第 5 轮评审 M-6 更正（原称日志可证 `EXIT=0`，不可证）**：`t10-build.ps1` 把 MSBuild 输出写入日志，
  而 `EXIT=`/`ERR=`/`WARN=` 三个令牌由 `Write-Output` 只回显到终端 stdout，**不在日志文件内**。
  因此该轮 `EXIT=0` 的依据是当时的终端回显，未被落盘，事后不可复核。按本节自设的「三方对账方可入账」纪律，
  后续构建证据必须把 stdout 一并落盘（`t10-build.ps1` 第 5 轮起改为 stdout 与日志同时保留），
  否则只允许申报日志可复核的口径（error/warning 命中数 + 完成行）。
- **全量 xUnit**（最终冻结树复跑）：失败 **0** / 通过 **730** / 已跳过 **16** / 总计 **746**，`EXIT=0`
  （读数链：725/0/16/741 → 727/0/16/743（I-1 补覆盖 + `WriteStarted` 断言拆分）→ 728/0/16/744（I-2 回正的新门禁）
  → 729（M-6 列数活读用例）→ 730（M-11 单一真源门禁）；跳过集合自始至终恒为 16 条门控豁免，无新增豁免）。
- **定向 Architecture + BatchInsert**：272 通过 / 0 失败 / 3 跳过 / 275 总计。
- **architecture 单跑**：**43 / 43 通过**；**会话单跑**：**39 / 39 通过**；两者合跑 **82 / 82 通过**。
- **`automation/` 无界面档**（`python -m pytest -q`，走 `pytest.ini` 默认 `-m "not integration and not ui_integration"`）：
  **474 passed / 65 deselected / 58.11s / EXIT=0**。
- **编码审计**（M-6/M-11 改动后复跑）：19 个改动/新增文件全部 `bom=False`、`utf8strict=True`、乱码标记 0，
  `TOTAL=19 BAD=0`（`.superpowers/sdd/encoding-audit.ps1`，文件清单由 `.superpowers/sdd/t10-enc-audit.ps1` 固定）。
- **行数实测与棘轮逐项相等**：79 / 493 / 166 / 108 / 251 / 152 / 410 / 188
  （`.superpowers/sdd/logs/t10-linecounts.ps1`）。
- **门禁判别力（变异实测，逐次复原）**：
  ① 把接续链起始号扫描从 `EnterRunScope` 挪进 `Execute` → `Start_number_scan_reads_the_table_inside_the_high_performance_scope`
  转红（38 例中 1 失败），复原后 38/38 绿；首轮变异「只在 `Execute` 里新增一次读取」因门禁取首个 `IndexOf` 命中而 38/38 仍绿，
  已改为中和 `EnterRunScope` 内的唯一读取，证明「挪位」与「加一份」都必须红。
  ② 把接续 `ReportsRejectionReasonInBenchmark` 由 `false` 改 `true` 且把回滚失败的 `ShowCompletion(0, 0,` 改为真实计数 →
  新增两个门禁同时转红（41 例中 2 失败），复原后 41/41 绿、行数回到 152。
  ③ 端口收尾顺序与提示标题门禁（I-4/I-5）由第 2、3 轮评审的变异实测确立，本轮沿用。
  ④ **I-1 补覆盖的判别力**（因该用例写入时被测行为已存在，无法走 RED→GREEN，改用变异证明）：
  把 `BatchInsertRunSession.cs:241` 改为 `audit.WriteStarted = scope.HasWrites && outcome.Succeeded;` →
  `Continuation_execution_exception_rolls_back_the_whole_run_and_keeps_write_started` 转红（2 例中 1 失败），
  `Execution_exception_is_classified_by_the_mode_and_rolls_back_exactly_once` 亦单独转红（1 例中 1 失败）；
  复原补丁后 79/79 绿（会话 38 + 架构 41）。
  ⑤ **I-2 停表点**：`Reading_the_elapsed_total_does_not_stop_the_total_watch` 在修复前实测 1 失败（读取即停表），
  修复（getter 改纯读）后转绿；该用例是真 RED→GREEN。
  ⑥ **I-2 前提否证后的回正（第 4 轮）**：新增门禁 `Normal_chain_freezes_the_total_watch_before_presenting`
  先写即红（42 例中 1 失败，红因 = 普通链没有呈现前停表），加 `telemetry.Freeze()` 后 80/80 绿（会话 38 + 架构 42）；
  两个方向的变异实测：a) 把 `Freeze()` 挪到读秒数**之后** → 该门禁转红；b) 在接续链呈现段加一次 `Freeze()`
  （同行替换，行数不变）→ 同一门禁的 `Assert.Equal()` 转红；复原后 80/80 绿。
  ⑦ **M-6 列数活读次序/次数**（补覆盖，写入即绿，故用变异定论）：a) 删会话 `:173` 的写前活读 →
  `The_column_count_is_live_read_once_before_the_writes_and_once_at_the_end` 转红（1 例中 1 失败，
  `Expected: 2, Actual: 0`，`t10-m6-mutA.txt`）；b) 在 `:173` 之后多加一次活读 → 同一用例转红，
  **第 5 轮评审 M-5 更正红因登记**：日志 `t10-m6-mutB.txt` 的首个失败断言是
  `BatchInsertRunSessionTests.cs:122`（`Assert.Equal(5, result.Audit.ColumnsAfter)`，`Expected: 5 / Actual: 2`），
  **不是**此前登记的「`ColumnReads` 3≠2」；机理 = 多余的活读把 `ColumnReadSequence = {2, 5}` 的第二个读数消耗掉，
  收尾列数拿到 2。`Assert.Equal(2, ports.ColumnReads)`（`:124`）在同一用例内但因先红于 `:122` 而未及执行，
  故当时无法从日志证到；复原后 39/39 绿。
  ⑧ **M-11 单一真源门禁**（同样写入即绿）：a) 会话 `:145` 改回 `request.Options.ContinueFromCursor` →
  `The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle` 转红（1 例中 1 失败）；
  b) 在 `BatchInsertRequest.cs` 加第二个同向谓词 → 同一门禁的 `Assert.Equal(1, ...)` 转红；复原后 43/43 绿。
  ⑨ 变异复原的对账方式：每次复原后核 `LINES` 与 `BYTES` 回到变异前读数（会话 493/21233、请求 61/2166），
  并核 `MUTATION-CHECK` 命中 0 次；不依赖记忆判定「已复原」。

### 流程事实登记（不粉饰，供 Task 14 与后续波次参考）

- **并发违规一次**：本波曾把一条 `python -m pytest -q -m "not word_required"` 误判为「无界面档」并在其后并发执行 Release Rebuild。
  实际 `word_required` 不是 `pytest.ini` 注册的 marker（只是 `automation/lib/expectations.py` 的局部变量），
  该表达式等于跑全档含真 Word；`bin/Release/WordTools.dll` 被 `NumberingRefreshE2E`(PID 50424) 锁定，
  构建产出 3 条 `MSB3061/MSB3026`，且那次测试结果不可归属。
  处置：`stop-pytest.ps1` 停止（`residual=0`）→ 确认无 WINWORD/E2E 残留 → 冻结树串行重跑全部证据（即上一节读数）。
  **教训**：`automation` 档的「无界面」判据只能是 `pytest.ini` 里真实注册的 marker 表达式
  （`not integration and not ui_integration`），且真 Word 档与 build/`dotnet build` 严禁并发。
- **评审自述对账纪律**：第 1 轮合并评审因「评审对象错位 + 声称的修复与 md5 复原在 git 中毫无痕迹 + 读数不符」被整轮作废，
  处置见下一节。任何「已修复/已复原」类自述必须以 `git status` + 行数 + 测试读数三方对账后方可入账。
- **第 2 轮评审 I-1 的前提更正**（登记以免后续照错误前提返工）：其「基线 `RunContinuation` 无自身 try、
  `recoverySession` 是普通路径局部变量，因此既不回滚也不释放」只对 `:657 → :713` 的组装窗口成立；
  进入执行段后基线自有 try/catch（`:713-723`）与 `TryComplete`（`:734`）、`Dispose`（`:750`）。
  该窗口内不可能有写入（`RecordWrite` 在 `:715`），故新代码的整次回滚对文档内容是幂等收口，
  且两侧用户提示串逐字相同（基线 `:474` / 新 `BatchInsertRunSession.cs:317`，R8-3 ②' 校正值）。
  据此**不改动代码**，只做补披露与补覆盖（见「行为刻意变更」与「证据」）。
- **第 2 轮评审 I-2 的前提不实 + 本波据此引入的漂移（第 4 轮发现并回正）**：评审称「基线在呈现处
  `stopwatch.Elapsed.TotalSeconds` 不停表，停表发生在 finally，因此新代码的 `total_seconds` 系统性变小」。
  以 `git show HEAD:WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs` 逐行复核后否证：
  普通链在呈现前**就**停表（`:399` Stop → `:400` 读），日志 `:550` 取已停读数。
  本波当时照该前提把 getter 改成纯读，结果让普通链的停表点后移到收尾，**反而把结果对话框的停留时间计入
  `total_seconds`** —— 一次由错误评审前提驱动的、真实引入的行为漂移（影响 `compare-benchmark.ps1` 阈值判据字段）。
  现按基线口径回正：普通链在呈现段显式 `Freeze()`，接续链不调；getter 仍为纯读（保留评审的样式诉求）。
  **教训**：评审发现的「与基线不同」必须以基线原文行号复核后方可动生产代码；评审条目的证据行号若来自评审包
  （含 diff 头），偏移不可直接引用。本轮另据此复核了 I-1，同样只否证了其范围（见上）。
- **行尾状态登记（第 2 轮评审 M-16）**：`git diff --stat` 对 **10 个**受改文件提示
  `LF will be replaced by CRLF the next time Git touches it`
  （`ArchitectureConvergenceTests.cs`、`BatchInsertOptionsTests.cs`、`WordTools.Tests.csproj`、
  `BatchInsertExecutorHelpers.cs`、`BatchInsertOptions.cs`、`BatchInsertRecoverySession.cs`、
  `BatchInsertRequest.cs`、`BatchInsertRunCoordinator.cs` 及台账、计划两份 docs）。这是**仓库既有行尾状态**（`.gitattributes`/
  autocrlf 组合造成），非本波引入，本波未做行尾归一化；登记在此以免后续把行尾噪声误读成本波改动。


### 第 5 轮合并评审发现与处置（2026-09-26，Spec ❌ / Needs fixes / Critical 1 + Important 3 + Minor 7）

评审报告 `.superpowers/sdd/v2/task-10-review-round5.md`。其行号引用逐条以 `git show HEAD` 基线取证文件
`.superpowers/sdd/logs/baseline-coord-git.cs`（920 行）与新树实际行号复核后成立，方可动生产代码（沿袭「评审自述对账纪律」）。

**C-1（Critical，行为漂移，已修复）**：会话在执行段之外另设第二层捕获网，并把异常交回模式做「二次分类」。
基线两条链都只在 `executor.Execute` 外面套 try（普通 `:324-332`、接续 `:713-723`），
**「组装上下文 + 构造执行器」位于该 try 之外**（普通 `:280-314`、接续 `:677-704`），
所以组装期异常在基线走**运行级错误**：外层 catch `:454-474` → `Status="Error"`（`:456`）、
`ShowError("处理过程中发生错误: {原始消息}", "错误")`（`:474`）、**不调 ShowCompletion**、关窗在 finally（弹窗之后）。
新代码的二次捕获网把同一异常改判为「致命回滚分支」，产生四处可见漂移：提示文案/标题（`提示` + 「…本次接续失败。文档已恢复到执行前的状态…」，接续基线 `:762-765`）、
`ShowCompletion` 多调用一次（基线致命分支 `:387-388` 只在该分支自有语义下成立）、基准 `Status` 由 `Error` 变 `Rollbacked`、
关窗时序前移到弹窗之前。台账此前断言「与基线逐字一致」——**不实**，随本轮一并更正。
- 修法：删除会话对 `Execute` 的第二层捕获网（会话现 `:232` 单点调用、`:289` 唯一外层 catch、`:317` 原始消息口径），
  并删除合同里的 `DescribeException` 槽位（模式不再持有异常口径权）。
- 连带修复本轮自身引入的回归：`audit.WriteStarted` 原由执行段之后的 `scope.HasWrites` 回填，异常路径直接丢失该事实；
  改为「声明写入的那一刻即落账」（`WriteTrackingScope.RecordWrite` → 会话 `:425`），与基线 `:318-320`（`RecordWrite()` 紧邻
  `audit.WriteStarted = true;`）同位。~~`HasWrites` 成员随之删除~~（第 6 轮评审 M-1 更正：该成员第 5 轮并未删除，
  台账当时写强了；第 6 轮才物理删除，见「第 6 轮合并评审发现与处置」M-1 行）。
- 行为用例：新增 3 条（普通/接续组装期异常 = 运行级错误且呈现面为空；写入声明后抛异常仍保留 `WriteStarted` 且整次回滚），
  改写 1 条回滚失败用例。committed-RED 实测 `t10-c1-red.txt`：**4 失败 / 36 通过 / 40 总计**，红因
  `Expected: "Error" / Actual: "CompletedWithFailures"`（`:417`、`:446`、`:470`）与
  `Expected: "RollbackFailed" / Actual: "CompletedWithFailures"`（`:546`）。
  删网后复跑 `t10-c1-green.txt` 剩 1 失败 = `Assert.True(result.Audit.WriteStarted)`（`Expected: True / Actual: False`，`:447`），
  即上条回归；落账时机修复后 `t10-c1-green2.txt` **40/40 绿**。

**Important 三项 = 门禁判别力，全部以变异实测闭合**（续上节「判别力」①–⑨，本轮新增 ⑩–⑭，日志同目录）：

> **行号口径（第 7 轮评审 N-3 整改，第 8 轮评审 R8-3/R8-4 扩围并校正自指指针）**：
> **本台账内所有** `文件:行号` 引用（不限某个文件），除紧邻标注「当轮实测」者外一律视为**历史快照**；
> 因为每轮都会插入新断言与新登记条目，声明行与段落行号必然整体漂移。定位一律以**方法名 / 条目名**为准，
> 不以行号为准。当前树的生产/测试/门禁声明行现值，登记在「第 7 轮合并评审发现与处置」节的 **N-3 处置行**
> 与「第 8 轮收口」节的读数表里；历史段落中的旧行号不回填、只就地校正为本节口径下的当轮实测值。
- **I-1** `Normal_chain_freezes_the_total_watch_before_presenting` 原判据取首个命中，
  「把 `Freeze()` 上提到 `_ports.ShowError(` 之前」可静默绕过；现补唯一性断言 + 「最后一次 `_ports.ShowError(` 必须早于冻结点」。
  变异 ⑩：普通链新增一次提前 `Freeze()` → 该门禁转红（`Expected: 1 / Actual: 2`，`t10-r5-mutBC.txt`，架构 46 例中 4 失败，
  另 2 项为注入行触发的行数棘轮 250>245 / 150>147，属预期的连带红）。
- **I-2** `The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle`（`:436`）原扫描面不含端口与模式实现，
  宣称口径大于验证口径；现把合同、结果载体、端口、两模式、`BatchInsertExecutorHelpers` 全部纳入 `.Options.ContinueFromCursor` 0 命中断言。
  变异 ⑪：在普通模式实现加一处同向谓词 → 转红（`Expected: 0 / Actual: 1`，`:470`，`t10-r5-mutD.txt`）。
- **I-3** `Start_number_scan_reads_the_table_inside_the_high_performance_scope`（`:297`）只钉次序不钉唯一，
  「复制一份读取」恒绿（第 4 轮台账已自认）；现补两模式各 `CalculateNextSequenceNumber` 恰好 1 次。
  变异 ⑫：与 I-1 同批注入重复读取 → 转红（`Expected: 1 / Actual: 2`，`:321`，`t10-r5-mutBC.txt`）。
- 新增两条 C-1 防回归门禁：`The_session_does_not_reclassify_exceptions_that_escape_the_execution_step`（`:482`，
  会话内 `DescribeException` 0 命中、`mode.Execute(` 恰 1 次、原始消息串恰 1 次）与
  `Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level`（`:505`，`[Theory]` 2 例，
  判据 = 组装锚点 < `writes.RecordWrite();` < `catch (Exception ex)` 且 RecordWrite 恰 1 次）。
  变异 ⑬：把普通链组装挪进执行器 try → Theory 的普通例转红
  （断言消息「组装与执行器构造必须早于写入声明、且整体位于执行器 try 之外（基线两条链同形）」，`:520`，`t10-r5-mutA.txt`，45/1/46）。
- M-3 一并闭合：`Mode_implements_do_not_own_prompt_titles`（`:335`）补 `Assert.DoesNotContain("MessageBox.", text)`，
  堵住模式直达第二呈现路径。变异 ⑭：接续模式加一处 `MessageBox.Show` → 该门禁转红（`t10-r5-mutE.txt`，2 失败含行数连带）。
  门禁注释已声明：字面型门禁防「无意漂移」，不防「蓄意伪装」（串拼接/注释复述仍可绕过）。
- 全部变异复原后对账：`t10-r5-restored-arch.txt` **46/46 绿**，行数/字节数回到变异前读数，`MUTATION-CHECK` 命中 0。

**Minor 处置**：
- **M-1 已修**：端口 `ConfirmRisk(riskSummary, isContinuation)` 的 `isContinuation` 从未被使用（服务缺失一律拒绝与模式无关），
  参数删除（合同 `BatchInsertRunSession.cs:45`、端口 `:211`、会话调用 `:191` 同步），替身改由 `riskSummary.IsContinuation` 记录接续位。
- **M-2 登记为「已接受的与基线差异」，不改代码**：会话收尾无条件读一次列数（`BatchInsertRunSession.cs` 审计段），
  基线在 sink 为空时早退不读（`:883`），净效果 = 多一次只读 COM 调用，无用户可见差异、无写入。
  理由：审计列数的单一归属在会话侧，按 sink 是否存在分支会把「审计事实来源」重新分散到两个所有权层；
  端口 `ReadTargetColumnCount` 自带 `try/catch → 0`（`:166-182`），只读失败不影响收尾。
- **M-4/M-5/M-6/M-7 为文档不实更正**，逐条落在本节上方对应登记处（「行为刻意变更」纠正集合收窄、
  判别力⑦b 红因改写、构建证据 `EXIT=` 可证口径改写、报告 §4.4 与计划用例数对齐）。

**棘轮下调（INV-RATCHET，只可再降）**：会话 493→**478**、普通模式 251→**245**、接续模式 152→**147**、合同 108→**101**；
端口 410 不变（删参数未减行）。`[Theory]` 行数例的 ceiling 实参随常量同步，实测逐项目标相等。

**第 5 轮冻结树读数**（本机实测，日志落盘）：全量 xUnit **失败 0 / 通过 734 / 已跳过 16 / 总计 750**
（`EXIT=0`，`.superpowers/sdd/logs/t10-full-run.txt`）；会话 **40/40**、架构 **46/46**；
Release `-t:Rebuild` **`EXIT=0` / `ERR=0` / `WARN=0`**，stdout 摘要已落盘
`.superpowers/sdd/logs/summary-t10-r5-build.txt`（M-6 纪律整改后的新采集方式）。
**第 6 轮评审 M-4b 更正本行口径**：`t10-full-run.txt` 内当时**没有** `EXIT=` 令牌（脚本只把它打到 stdout），
所以该 `EXIT=0` 是由「失败: 0」推得、非落盘直证；`t10-full.ps1` 已改为将 `EXIT=<code>` 追加进同一日志文件，
第 6 轮档 `t10-r6-full-run.txt` 尾部含 `EXIT=0` 令牌，属落盘直证。

**本轮主动披露的两处残余事项（不粉饰，交第 6 轮评审与用户裁决）**：
1. **起始号扫描与进度窗的相对次序**：新代码的接续/普通链起始号读取位于 `EnterRunScope`（14 步时序的 enter-scope 步），
   在 progress 步之前；基线普通链的对应读取在 `_progressReporter?.Show()`（`:263`）之后的 `:272`。
   净影响面 = 「扫描失败时进度窗是否曾出现过一瞬」。这是本波冻结 14 步时序时已定的次序选择（第 4 节「行为刻意变更」第 2 条），
   本轮未擅自改动；是否需要按基线逐链复位，请评审与用户裁定。
   **→ 第 6 轮已裁定并执行**（见下节 I-1）：用户 2026-09-26 裁定「复位基线序」，普通链扫描移入 `Execute` 顶部。
2. **`BatchInsertModeOutcome.FromContext(null)` 的空上下文兜底在生产路径已不可达**
   （C-1 修复后组装期异常不再进模式结论）；保留为防御，列 **Task 14 死代码候选**，本轮不删以维持棘轮只降不改口径。


### 第 6 轮合并评审发现与处置（2026-09-26，Spec 有条件通过 / Critical 0 + Important 3 + Minor 7）

评审报告：`.superpowers/sdd/v2/task-10-review-round6.md`（评审对象 = 第 5 轮修复后的冻结树，base `41fbd7a`）。
本轮逐条独立复核后处置如下；**每条的「成立/不成立」判定都给出当前树或基线的行号证据**，未按评审结论盲改。

| 项 | 评审判定 | 本轮复核 | 处置 |
|----|----------|----------|------|
| **I-1** | 普通链起始号扫描相对进度窗的位置与基线不同 | **成立**：会话 `BatchInsertRunSession.cs:227-228` 是 `EnterRunScope` → `ShowProgress`，扫描原在第 5 轮的 `EnterRunScope` 尾部；基线 `:262 Enter` → `:263 Show` → `:272 扫描`。**本条「接续链 `:669-673 < :708` 与基线一致，不受影响」口径过强（第 7 轮评审 N-1 证伪）**：该半句只核对了「扫描」一步，未核对基线接续链的上下文组装 `:677-702` 与执行器构造 `:704` 相对进度窗 `:708` 的位置 —— 那两步在第 5 轮已被挪进 `Execute`（即晚于进度窗），接续链同样存在次序漂移，只是本轮没查到。见下节 N-1 | **用户裁定 = 复位基线序（2026-09-26）**。扫描移到 `BatchInsertNormalModeExecution.Execute` 顶部（`telemetry.T2` 之前、`:100` 组装之前、executor `try` 之外），仍在会话保证的 `Performance.Enter/Exit` 作用域内，异常继续逃逸到会话 `:289` 外层 catch（运行级语义不变）。RED 先行：`t10-r6-red-i1.txt` 该门禁按新序转红（`:314` 断言，1 失败 / 46 通过）→ 移动后 `t10-r6-green-arch2.txt` **47/47**。同步：接口文档 `BatchInsertModeExecution.cs:24` 措辞回调（进入段不再声明扫描），「行为刻意变更」第 2 条按裁定改写；第 5 轮「两条模式上互换」的不实措辞一并纠正（实际只有普通链变过） |
| **I-2** | `Mode_assembly_sits_outside_the_executor_try_…` 对「写入声明之前新增 catch」静默放行 | **成立**：原 `:517` 从 `writeMarker` 起找 catch，只钉「之后有执行期 catch」，不钉「之前零 catch」 | 补 `Assert.Equal(0, CountOccurrences(text.Substring(0, writeMarker), "catch (Exception"))`（两个 `[InlineData]` 均生效）。判别力变异 **MutF**：在普通链 `writes.RecordWrite();` 之前注入 `if (false) { try … catch (Exception ex) … }` → `t10-r6-mutF.txt` 该 Theory 转红（另 1 例失败是行数连带 248>245，符合棘轮口径）；复原后回绿 |
| **I-3** | 端口 `_runStarted` 是基线「未选文件 → 不写审计、不写基准日志」（基线 `:85-89`）的唯一持有者，无门禁无 headless 覆盖 | **成立**：`WordBatchInsertRunPorts.cs:51/:122/:282/:292`，端口不在 headless 编译输入（`WordTools.Tests.csproj:141-143`），本轮前无任何门禁引用 `_runStarted` | 新增源码门禁 `The_run_started_gate_is_the_only_barrier_a_rejected_run_meets`（开工标记恰 1 次 + 「未选择任何图片文件」早于它 + `if (!_runStarted` 恰 2 次 + 两处早退分别落在 `RecordAudit`/`CompleteRun` 体内）。判别力 **MutG**：删 `CompleteRun` 的早退 → `t10-r6-mutG.txt` **恰好 1 例红**（计数断言），证实评审「删此行全量仍绿」的推断已被封堵。**MutH**：把 `_runStarted = true;` 移到无文件否决之前 → `t10-r6-mutH.txt` 同一门禁转红（位置断言）。**披露**：第三条「方法体内位置」断言未单独变异验证（前两条已覆盖同一场景的主要后果），登记为未证面板 |
| **M-1** | 台账称 `HasWrites` 已删除，实际 `BatchInsertRecoverySession.cs:80` 仍在 | **成立**：本轮 Grep 全库，生产侧无消费方，只有基线快照与历史文档引用 | 物理删除该属性（`_hasWrites` 内部仍用于 `:123/:195`），`BatchInsertRecoverySession.cs` 实测 **251→249** 行（该文件不在棘轮表内，无需改冻结值）；台账 :737 与第 5 轮处置段的原表述就地标注「第 5 轮实际未删，第 6 轮补删」，不静默改写历史。删除后全库 `HasWrites` 在生产 `.cs` 0 命中 |
| **M-2** | 「零命中」清单含当前树存在的 `RunAuditState`/`MapColumnPolicy`，`SafeIgnore` 自述有 56 处命中却列入删除清单 | **成立**：`RunAuditState` 3 处 + `MapColumnPolicy` 4 处均在 `BatchInsertRunSession.cs:144/:180/:184/:394/:414/:416/:434` | 「旧路径物理删除的口径」一节收窄为「旧 coordinator 符号在生产编译输入内零命中」，并把两个符号改登记为**在会话内以私有形态重建的搬迁归宿**（附行号与钉住它们的门禁名）；`SafeIgnore` 从删除清单移出 |
| **M-3** | 台账 :653 引用的用例名不存在，且期望状态写成 `Rollbacked` 与同段 `Error` 口径互斥 | **成立**：现树实际用例是 `BatchInsertRunSessionTests.cs:455` 的 `A_continuation_exception_escaping_the_execution_step_is_a_run_level_error_not_a_failed_continuation_prompt`，断言 `Status=Error` | 该条改写为真实用例名 + 逐条真实断言（含 `complete` 恰一次、失败位 true、`Audit.WriteStarted == false`），并注明 C-1 前期望是 `Rollbacked`、红因证据 `t10-c1-red.txt` |
| **M-4a** | 编码审计「20 个文件全部通过」不实：`MISSING` 条目被计入 `TOTAL=20` | **不成立（评审误判）**：`summary-t10-r5-verify.txt:7` 是 `--- LINECOUNTS ---` 段标记、`:19` 是 `--- ENCODING ---`，`MISSING` 在 `:18`（属行数清单段）；编码段 `:20-39` 恰 20 行 `OK` 且 `:40 TOTAL=20 BAD=0`。故「20 个文件 UTF-8 严格解码通过」与树一致 | 不改结论，只登记误判理由。**但其中有一条真实子问题**：`t10-linecounts.ps1:13` 的旧路径 `.superpowers\logs\review10-baseline-coordinator.cs` 已失效（快照早改名），本轮重指向 `.superpowers\sdd\logs\baseline-coord-git.cs` 并补入 `BatchInsertRecoverySession.cs`；第 6 轮读数额无 `MISSING` |
| **M-4b** | 全量运行的 `EXIT=0` 在 `t10-full-run.txt` 内无对应令牌，属「表述强于证据」 | **成立**：旧 `t10-full.ps1` 只把 `EXIT=` 打到 stdout，未落盘 | `t10-full.ps1` 已改为把 `EXIT=<code>` `Add-Content` 进同一日志文件；第 6 轮全量档 `t10-r6-full-run.txt` 尾部含 `EXIT=0` 令牌，报告 §12 的「由 失败:0 推得」措辞作废（改为落盘直证） |
| **M-5** | 报告/台账的行号与计数引用簇过期（报告 §2 表、台账偏离登记的行数与 csproj 链接行号） | **成立** | 台账「偏离计划的决定」段首加快照声明引用块（终态行数与 `WordTools.Tests.csproj:141-143` 指向冻结值表）；报告 §2 同类过期在 §13 统一声明「§2 为第 1 轮快照」 |
| **M-6** | `BatchInsertModeExecution.cs:74` 注释「上下文为 null 表示进入段自身出错」已被 C-1 推翻 | **成立** | 注释改为「防御分支：现生命周期下进入段出错直接落会话的运行级 catch，生产不可达」。分支本体仍由 `BatchInsertModeOutcomeTests.cs:57-71` 钉住，删除留 Task 14 |
| **M-7** | `BatchInsertNormalModeExecution.cs:96 var target = _ports.Target;` 死局部变量 | **成立** | 随 I-1 的扫描搬迁一并删除（扫描直接用 `_ports.Target.RowIndex`），普通模式维持 **245** 行不动 |

**变异复原三方对账**：`MUTATION-CHECK` 在 `WordTools/**/*.cs` 命中 **0**；八项生产行数回到冻结值
（79/478/166/101/245/147/410/188）；架构档 `t10-r6-restored-arch2.txt` **47/47 绿**。
**流程事实（不粉饰）**：MutH 复原时曾漏回原 `_runStarted = true;` 行，导致第一次「复原确认」档
`t10-r6-restored-arch.txt` 出现 1 例红（锚点消失断言）；补回该行后重跑才得到 47/47。
即「已复原」结论第 6 轮再次由门禁而非记忆判定，且判定过程含一次真实失败。

**第 6 轮冻结树读数**（本机实测，全部落盘）：权威 Release `-t:Rebuild`
`EXIT=0 / ERR=0 / WARN=0`（`summary-t10-r6-build.txt`）；定向 **277 通过 / 3 跳过 / 280**；
会话 **40/40**；架构 **47/47**（+1 = 新端口门禁）；全量 **失败 0 / 通过 735 / 已跳过 16 / 总计 751**
且 `EXIT=0` 令牌已落盘（`t10-r6-full-run.txt`）。编码审计 20 文件 `TOTAL=20 BAD=0`，行数清单无 `MISSING`。


### 第 7 轮合并评审发现与处置（2026-09-26，Spec 有条件通过 / Critical 0 + Important 1 + Minor 3）

评审报告：`.superpowers/sdd/v2/task-10-review-round7.md`（评审对象 = 第 6 轮修复后的冻结树）。
评审员自报本轮**零写入、零变异**，其重跑读数只有控制台回显、未落盘 ⇒ 其 277/47/40 不作为证据档，
本章所有读数由我按第 7 轮当前树重跑并落盘（见末段）。

| 项 | 评审判定 | 本轮复核 | 处置 |
|----|----------|----------|------|
| **N-1** | 接续链「进度窗 vs 上下文组装/执行器构造」次序与基线相反，且未登记为刻意变更（Important） | **成立**。我先独立对读基线 `baseline-coord-git.cs:648-727`：接续扫描 `:669-673` → 组装 `:677-702` → 执行器构造 `:704` → **进度窗 `:708`（全链唯一一次，且在三步之后）**；第 5 轮树把组装与构造放在 `Execute` 内，而会话 `BatchInsertRunSession.cs:227→:228` 是 `EnterRunScope` → `ShowProgress`，净次序为「开窗早于组装」，与基线相反。本波第 6 轮只核了扫描一步（见上节 I-1 行的就地标注），**这是我自己漏查的镜像漂移**，不是评审扩大解释 | **用户裁定 = 复位基线序（2026-09-26，与 I-1 同方案）**。接续的「组装 + 执行器构造」上移进 `EnterRunScope`（`_executor` 成为该实现字段），`Execute` 收窄为 `RecordWrite` + 执行器 `try/catch`。合同 `EnterRunScope` 增形参 `BatchInsertPreparedRun prepared`（组装需要 `prepared.Plan`/映射），5 个归属点同步（合同、两实现、会话调用、替身）。**committed-RED 先行**：新门禁 `Continuation_builds_its_context_and_executor_before_the_progress_window` 转红 `t10-r7-red-n1.txt` **1 失败 / 47 通过 / 48**（堆栈 `:560`，`EXIT=1` 落盘）→ 搬迁后 `t10-r7-green-n1.txt` **48/48**。接口文档 `BatchInsertModeExecution.cs:24` 与「行为刻意变更」第 2 条按裁定改写。**编译一致性由权威 Release `-t:Rebuild` 证明**（模式实现与端口不在 headless 编译输入） |
| **N-2** | I-2 的「写入声明之前零 catch」仍可被「外层 try 起在组装之前、catch 落在写入声明之后」绕过（Minor·门禁残余） | **成立**。评审员自述该形状未经变异实测（其 §4.4 标注 unverified），我复核索引推理后接受前提，但把结论等级留给自己的变异实测 | 前缀计数升级为**配对检查**：在原 `Assert.Equal(0, CountOccurrences(prefix, "catch (Exception"))` 之后补 `Assert.Equal(0, OpenTryDepthAt(text, writeMarker))`（新私有 helper：截断行内注释后按 `try/catch/finally` 词边界配对计数）。判别力变异 **MutI**：在普通链组装之前起一层未闭合 `try`、把 `catch` 落在 `writes.RecordWrite();` 之后 → `t10-r7-mutI-run.txt` **恰好 1 例红**（只命中新断言，`Expected: 0 / Actual: 1`，堆栈 `:537`），且为行内改写、行数保持 245，未触发行数棘轮连带红。复原对账 `t10-r7-mutI.txt`：BEFORE/AFTER **同 `LINES=245` / `BYTES=11300` / `SHA256=993F8DB8…542`**、`MUTATION-CHECK=0`；复原后 `t10-r7-restored-arch.txt` **48/48**。**披露**：`[Theory]` 的接续例未单独注入变异（其锚点形状与普通例同源），登记为未证面板 |
| **N-3** | 台账第 5 轮处置段的门禁行号在本轮插入后整体错位约 10 行（Minor·文档过期） | **成立**。评审给的 `:900/:904/:910/:913/:916` 我实测确为过期行号 | 取评审提供的第二方案（**不回填历史段落冒充现值**）：在第 5 轮「Important 三项」段首加「行号口径」引用块，声明历史行号为当轮快照、定位一律以门禁方法名为准、现值只在第 7 轮读数段给出。**第 7 轮当前树声明行实测**（`ArchitectureConvergenceTests.cs`，Grep 逐名核对）：`Batch_insert_lifecycle_calls_have_exactly_one_production_owner` `:265`、`Batch_insert_coordinator_no_longer_owns_a_second_write_path` `:274`、`Start_number_scan_reads_the_table_inside_the_high_performance_scope` `:297`、`Mode_implements_do_not_own_prompt_titles` `:345`、`Normal_chain_freezes_the_total_watch_before_presenting` `:414`、`The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle` `:446`、`The_session_does_not_reclassify_exceptions_that_escape_the_execution_step` `:492`、`Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level` `:515`、`Continuation_builds_its_context_and_executor_before_the_progress_window` `:553`（本轮新增）、`The_run_started_gate_is_the_only_barrier_a_rejected_run_meets` `:602` |
| **N-4** | 第 6 轮变异复原对账缺「字节数/哈希」维度；`logs/` 残留两份同轮构建档（`t10-r6-build.txt` 与怪名 `r6`）（Minor·证据卫生） | **成立**。r6 的 `t10-r6-mut*.txt` 只有测试读数与 `EXIT=` 令牌，无 SHA256/字节数；重复档属实 | ① 从第 7 轮起把**哈希纳入变异对账口径**：新增 `.superpowers/sdd/logs/t10-r7-hash.ps1`（参数 `-Path -Log -Label`，ASCII-only，`Add-Content -Encoding ascii` 落 BEFORE/AFTER 的 `FILE/LINES/BYTES/SHA256` + `MUTATION-CHECK`），MutI 已按该口径出档；② **不追溯伪造 r6 哈希**（注入现场已不可复现，只能承认口径弱一档），r6 的复原结论改由「行数 + 门禁」限定表述；③ 权威档注明：第 6 轮 Release 构建的权威日志 = `logs/t10-r6-build.txt`（`summary-t10-r6-build.txt` 的 `LOG=` 令牌指向它），`logs/r6` 与 `logs/summary-r6` = 同轮早跑的**作废重跑档**，仅留存不删（不是我本轮创建，不擅自删他人证据）；④ 评审附带指出的 `t10-full.ps1` 用 `-Encoding utf8`（Windows PowerShell 下带 BOM）只影响**证据档自身**，被评审源码 20 文件在编码审计里全部 `bom=False`，本波不改脚本以免破坏已落盘档的可比性 |

**评审 §4「无法从静态输入判定」五项的归属**：①真 Word 当前树读数（N-1 后接续进度窗可见性、普通链开窗时机、
收尾消息泵/关窗现场感受、`total_seconds` 新旧 CSV 可比性）= **待用户串行实测后口述入账，禁止预填**；
②`UiActions` 行为级验证 = 真 Word 档；③M-7「注释未用来挤行数」的历史逐行比对 = 承认无法证明（文件未跟踪、无 git 历史可比），
只保留「现文注释皆为设计意图」的当轮判定；④N-2 绕过形状的「确实全绿」= 本轮已由 MutI 实测升级为事实（评审的 unverified 标注作废）；
⑤r6 变异的操作过程 = 不可复核，台账只登记红因与日志文本。

**第 7 轮冻结树读数**（本机实测，全部落盘）：权威 Release `-t:Rebuild` **`EXIT=0 / ERR=0 / WARN=0 / DONE=4`**
（`summary-t10-r7-build.txt`，原始档 `t10-r7-build.txt`）；定向 **278 通过 / 3 跳过 / 281**（`t10-r7-directed.txt`，
较第 6 轮 +1 = N-1 新门禁）；会话 **40/40**；架构 **48/48**；全量 **失败 0 / 通过 736 / 已跳过 16 / 总计 752**
且尾部含 `EXIT=0` 令牌（`t10-r7-full-run.txt`）。八项生产行数回到冻结值 **79/478/166/101/245/147/410/188**
（`summary-t10-r7-verify.txt:18-25`，逐行实测相等；`BatchInsertRecoverySession.cs` 249、会话替身档 1192、
`BatchInsertModeOutcomeTests.cs` 104、基线快照 920）；编码审计 20 文件 `TOTAL=20 BAD=0`，行数清单无 `MISSING`。
**注**：`summary-t10-r7-verify.txt` 的中文行在读取端显示为乱码，属显示层解码错误（同一文件 `TOTAL=20 BAD=0`、
`bom=False utf8strict=True` 为 ASCII 直读），按仓库规则不据此改文件。



### 覆盖边界（显式披露，非实测通过）

- **机制（第 3 轮评审 I-5）**：`WordTools.Tests.csproj` 是 SDK 风格工程，靠手工 `<Compile ... Link=...>` 挑选
  生产文件且**无 `ProjectReference`** —— 本波只链接 3 个 COM-free 文件（`BatchInsertRunResult.cs`、
  `BatchInsertModeExecution.cs`、`BatchInsertRunSession.cs`）。因此 `WordBatchInsertRunPorts.cs` 与两个模式实现
  **根本不在无界面测试的编译输入内**：删掉端口收尾的关进度窗、把停表点后移、改模式槽位取值，
  都不会让任何无界面测试变红（评审与本波均以变异实测确认）。
- **为何不在本波补链接**：把两个模式实现纳入 headless 编译会被 COM 执行器闭包
  （`BatchInsertContinuationExecutor`/`BatchInsertNormalPlanActions` 等）与 SDK 隐式 using 造成的
  `Application` 二义性挡住，属结构改造而非补 using，归 **Task 12（图片 COM 写入拆分）/ Task 14（静态总闸门）** 闭合。
  该判断已写入 `WordTools.Tests.csproj` 注释，避免后人重复尝试。
- **过渡保护（当前非实测通过的等价物）**：① 源码字符串/顺序门禁 **7 条**，逐条点名如下：
  `Batch_insert_lifecycle_calls_have_exactly_one_production_owner`（单归属 needle `[Theory]` 10 例）、
  `Batch_insert_coordinator_no_longer_owns_a_second_write_path`、
  `Start_number_scan_reads_the_table_inside_the_high_performance_scope`、
  `Mode_implements_do_not_own_prompt_titles`、
  `Mode_implementations_keep_their_adjudicated_slot_values_and_prompt_shape`（`[Theory]` 2 例）、
  `Continuation_rollback_failure_presentation_reports_zero_counts`、
  `Run_wrap_up_sequence_is_pinned_in_the_ports_adapter`；
  另有两条第 4 轮新增、同属该保护网：`Normal_chain_freezes_the_total_watch_before_presenting`（I-2 回正）与
  `The_continuation_predicate_has_exactly_one_source_in_the_run_lifecycle`（M-11 防回归），共 **9 条**；
  **第 5 轮 C-1 后再补 2 条**（`The_session_does_not_reclassify_exceptions_that_escape_the_execution_step`、
  `Mode_assembly_sits_outside_the_executor_try_so_its_failure_stays_run_level`，`[Theory]` 2 例），
  **第 6 轮 I-3 再补 1 条**（`The_run_started_gate_is_the_only_barrier_a_rejected_run_meets`，端口 `_runStarted` 门禁），
  源码级门禁 **12 条**；另有 3 条第 6 轮就地强化（扫描位置、写入前零 catch、`MessageBox.` 口径归入既有门禁）；
  **第 7 轮 N-1 再补 1 条**（`Continuation_builds_its_context_and_executor_before_the_progress_window`，
  接续组装/执行器构造早于进度窗），源码级门禁合计 **13 条**；第 7 轮就地强化 1 条
  （写入声明前由「catch 前缀计数」升级为「未闭合 try 深度配对」，封堵跨声明绕过）；
  **第 8 轮不新增源码门禁**（用户裁定 = 方案 2 收口，判据见「第 8 轮合并评审发现与收口」节）：
  门禁数仍 13 条，动能判力改动两处 —— 一条行为断言补进既有会话用例（进入段收到 `prepared` 的实例同一性，
  已用生产侧变异证明），一处棘轮下调（coordinator 80→79）；R8-7 的四类绕过形状**以门禁注释显式登记为盲区**，
  不写成断言、也不静默忽略；
  ② 权威 Release 构建 0 error/0 warning；
  ③ 会话侧 **40** 条冻结时序用例约束端口调用序列（含 14 步时序与列数活读次序/次数）；
  ④ 真 Word 端到端档承担行为验证。2026-09-27 已实测清单 **#2、#3、#5（普通失败/接续通过）、#6**；
  **#1、#4** 仍只有局部观察；**#7** 已先后执行 CUA 与 Kimi Computer Use Esc，但两类短按均未在轮询瞬间形成可观测的物理按下态；
  Kimi 通道还会被 Word 的同步插入调用串行化，不能替代按住态或并发窗口观察，故该项仍为验收证据阻塞；
  **#8** 无法稳定制造。其中 #5 的普通链撤销差异构成已确认阻塞项，#7 构成验收证据阻塞项（收口清单见「第 8 轮真机收口清单」）。
- **`UiActions` 断言缺口（第 2 轮评审 M-8）**：`RecordingRunPorts.UiActions` 在 headless 只能由 `ScriptedMode` 触达，
  真实呈现参数（「接续不关进度窗」「回滚失败显示 0/0」）此前无任何保护；本轮以源码门禁钉住口径，
  行为级验证仍留真 Word 档。
- **当前冻结树无界面宿主档**（2026-09-27）：`python -m pytest automation/tests -q -p no:cacheprovider
  --basetemp=<仓库内全新目录> -m "not ui_integration"` → **513 passed / 1 skipped / 25 deselected / EXIT=0 / 766.23s**；
  命令结束后 `WINWORD` 进程为 0。本次 `-q` 回执未展开唯一 skip 的用例身份，因此只登记计数，不把该 skip 推断成既有管理员门控。
- **状态优先级阻塞修复（2026-09-27，TDD）**：新增三条组合合同，分别覆盖「取消 + 回滚失败」、
  「取消 + 运行级异常」、「取消 + 已成功回滚的致命失败」。撤回修复时三条均以实际状态 `Cancelled` 变红；
  恢复修复后 **3/3 GREEN**，完整 `BatchInsertRunSessionTests` **43/43**。最终不变量为
  `RollbackFailed` / `Rollbacked` / `Error` 优先于并行取消信号，`Cancelled` 事实仍单独保留；session 保持 **478 行**。
- 当前树的 Task 10 真 Word 收口于 2026-09-27 经用户明确授权后由 CUA 串行观察并据实入账；未观察到的窗口时序不作推断。
  `ui_integration` 与真实安装/注册/卸载档本波未运行，最终 ACCEPTED 仍归 **Task 15**（需再次授权）。


##BLOCK_CLEAR## Task 10 收口清单 9 项归属已裁决（2026-09-26 用户裁决 = **拆并入 Task 11/12 + 新建 Task 10b**；
用户选项文案含 Task 14，但逐项分配后无项落在 Task 14，故未给 14 增派收口项）：
本波做的是计划 §Task 10 的「统一运行生命周期」，而清单里那 9 项是 Task 9 视图适配器波次遗留的**插图请求/窗体侧**
收口项，两者同名不同物。裁决后的逐项归属（唯一定义点见计划 §Task 10b / §Task 11 / §Task 12 的新增条目）：

| # | 收口项 | 新归属 | 理由 |
|---|--------|--------|------|
| 1 | `InsertPhotosRequest` 不可变化 | Task 11 | 下游要往这个对象上继续搭写入侧，先冻构造再拆才不返工 |
| 2 | automation 三处 `Activator.CreateInstance` 绕过工厂 | Task 11 | 「唯一构造点」棘轮必须对自动化入口同样成立，属请求侧 |
| 3 | cm→pt 双实现（builder `28.35f` vs `ImageService.ValidateAndConvertHeight`） | Task 11 | 与图片写入同轴，三入口等价性目前不比较 `MinHeight` |
| 4 | `InsertPhotosOrchestrator` 的 1 处 Services→Forms 依赖 | Task 11 | 依赖方向收敛与请求/编排拆分同批做 |
| 5 | `BatchInsertSourceMode` 与 `InsertPhotosRequestMode` 合并裁决 | Task 12 | 两个平行枚举的语义边界由图片策略/COM 写入拆分才能判定 |
| 6 | `UpdateAutoNumberingState()` 内 `ApplyNativeNumberingConstraints()` 视觉反馈归属 | **Task 10b** | 窗体生命周期收敛 |
| 7 | `ImagesPerRow_ValueChanged` 直读控件写会话、写失败仅 `Debug.WriteLine`（Task 9 Important-2） | **Task 10b** | 属行为变更，不能混进纯搬迁波次 |
| 8 | 自动化 peek 快照（`CaptureAutomationPeekSnapshot`）外迁 | **Task 10b** | 布局之外唯一仍留在窗体的投影职责 |
| 9 | 进程全局物理键盘态充当取消信号 → `ICancellationSignal` 注入 | **Task 10b（2026-09-27 已实现，真机复验待办）** | 可测性缺陷，与 Task 10 的端口注入同构 |

第 1 项之外的其余项在 Task 9 台账段的原文描述继续有效，本表只登记归属，不重述内容。
`NonAdapterServicesFormsDepCeiling = 1` 的唯一在案者（第 4 项）在 Task 11 之前保持现状。

### 第 1 轮合并评审：**作废**（结论未采信，发现清单未登记）

评审员返回「Spec ✅ / Approved / Critical 0 / Important 2 / Minor 7」，但三条可核验矛盾使它不可采信：

1. **评审对象错误**：其全部核验点与发现都落在 `InsertPhotosForm.cs`、`IInsertPhotosViewPort` 9 成员、
   `ImagesPerRow_ValueChanged`、presenter、26 条 presenter 用例——这些是**已提交且已评审过的 Task 9** 主题，
   与本波改动面（`Services/BatchInsert/**`）无交集。
2. **声称的动作与 git 真相冲突**：它声称对自己评审的代码施加变异并改动生产文件
   （"applied fixes ... 1189/1191"、"fix commit pending"、"4 new test cases added by this wave"）。
   实测：`git status --porcelain` 仍是本波自身的 8 改 + 7 新增，`WordTools/Forms/InsertPhotosForm.cs`
   **未出现在改动列表**且仍为 **1187** 行（`wc -l`），协调器 80 行。即其声称的修复与 md5 复原**均不存在**。
3. **读数不符**：它报全量 700/0/16/716；本波两次实测均为 **696/0/16/712**。
   它把 +44 条通过归因于"本波新增 4 条用例"，实际是 `BatchInsertRunSessionTests` 30 条 + 架构门禁 14 条。
4. 其承诺写入的交付物 `.superpowers/sdd/task-10-review.md` 最终**不存在**（`find`/`ls`/`Read` 三方核验），
   报告本体无法复核。

处置：不登记其任何发现，不据此改代码；重派第 2 轮评审并在派发词里显式列明本波文件范围、
把 Task 9 主题列为「不在范围」、**禁止写文件与禁止变异检验**（判别力只许靠阅读推理判断，
需变异才能定论的项必须写成"未验证：需单独授权"）。第 2 轮派发目标交付物 = `.superpowers/sdd/v2/task-10-review-round2.md`。

**流程事实登记（供 Task 14 参考）**：评审子代理可以声称自己改了代码而工作树毫无痕迹，因此
**任何「已修复 / 已复原」类自述都必须用 `git status` + 行数 + 测试读数三方对账后才能入账**。
本轮正是靠这一步拦下了不可采信的结论。

### 第 8 轮合并评审发现与收口（2026-09-26，Spec 有条件通过 / Critical 0 + Important 0 + Minor 8）

评审报告 = `.superpowers/sdd/v2/task-10-review-round8.md`。第 7 轮四项处置（N-1..N-4）经评审独立复核
**全部成立**（N-1 闭合、N-2 现树判定准确、N-3 十声明行 10/10 相等、N-4 哈希对账升级为「日志↔现树互相对」）。
收口方式经用户裁定 = **方案 2（真机收口）**：本波只做下列 8 项登记/文档/断言动作，
不再扩结构；方案 1（补 headless 可测面）未触发其前提条件，其工作并入 **Task 12**。

| 项 | 评审判定 | 主控处置 | 落点 |
|----|----------|----------|------|
| **R8-1** | 台账「偏离计划的决定 3」把接续链 `Dispose` 写成普通链次序，且接续该步后移未登记（行为净零） | 采纳。决定 3 改为**分链表述**（普通链基线 `baseline-coord-git.cs:479` 在呈现后；接续链基线 `:750` 在呈现前），并在「行为刻意变更」新增登记条含净零证明（`_finished` 使 `TryDispose` 成空操作：`BatchInsertRecoverySession.cs:155/:184/:230-239/:244-247`） | 「行为刻意变更」第 8 轮条 |
| **R8-2** | 接续链 `RecordWrite` 相对执行器 `try` 的位置与基线相反，由门禁要求但未登记 | 采纳。与 R8-1 并入同一条目登记，并显式记账**前瞻差异**：若该声明将来可抛，基线判「执行期分类结论」、新结构判「运行级错误 + 整次回滚」 | 同上 |
| **R8-3** | 行号口径只覆盖 `ArchitectureConvergenceTests.cs`，7 处生产/测试行号仍以现值口径过期引用 | 采纳（扩围 + 就地校正 6 项）。口径改为「本台账内所有 `文件:行号`，除标注当轮实测者外一律视为历史快照」；校正值见各处内联标注 | 「行号口径」块 + ①–⑥ |
| **R8-4** | 口径声明的自指指针不实（声称现值在「第 7 轮冻结树读数」段，实际在 N-3 处置行） | 采纳。声明改为指向 N-3 处置行与本节读数表 | 「行号口径」块 |
| **R8-5** | 门禁注释把基线行数写成 921（实测 920，`git hash-object` 与 HEAD blob 同源） | 采纳。注释改 920（纯注释，不动棘轮、不增行） | `ArchitectureConvergenceTests.cs` RUN-LIFECYCLE 注释 |
| **R8-6** | coordinator 上限 80 而实测 79，「八项逐项相等」对该项弱 1 行 | 采纳修法一：上限**下调为 79**（符合棘轮只可下调），下调后八项全部等于实测，表述重新成立 | `BatchInsertRunCoordinatorLineCeiling` |
| **R8-7** | `OpenTryDepthAt` + 前缀计数仍可被 4 类形状绕过（现树四类均无触发面；评审未注入变异） | **不升级**（用户裁定）。在门禁内显式登记四类盲区 ①块注释 ②行内字符串含 `//` ③只认 `catch (Exception` ④物理位置=语义位置假设，并给出现树无触发面的实测依据；真实行为覆盖归 Task 12 + 真 Word 档 | `Mode_assembly_sits_outside…` 注释 |
| **R8-8** | 会话把 `prepared` 传给进入段这一事实**无任何断言**（`BatchInsertRunSession.cs` 在 headless 编译输入内 ⇒ 可补的缺口，非已登记边界） | 采纳修法 ①（行为断言，非文本门禁）：替身记 `PreparedSeenFromEnterScope`，普通成功链加 `Assert.Same(ports.PreparedRun, …)`。判别力以**生产侧变异**证明（调用点改传 `null` ⇒ 恰该断言红） | `BatchInsertRunSessionTests.cs` |

**R8-8 的 RED 说明（不以推测补全）**：被测行为（会话把 prepared 交给进入段）在第 7 轮 N-1 时已正确落地，
因此补断言后先绿、无法 committed-RED。这与台账既有口径一致（第 2 轮评审 I-1 条：补覆盖 ≠ RED→GREEN，
判别力改用变异证明）。红/绿/复原三份日志见本节末尾读数。

**Task 12 交付判据登记（方案 1 的形态，本波不做）**：若下列四类变异中任何一类在无界面测试下**全绿**，
说明文本门禁路线已到收益边界，Task 12 必须补对应的 headless 可测面（执行器构造注入缝 + 端口行为替身），
不得再以源码顺序门禁交差：
① 端口/模式实现类（`WordBatchInsertRunPorts.cs`、两模式 `.cs`）内的 COM 写入口径被删或挪位；
② 进入段收到的 `prepared` 与执行段使用的 `prepared` 被换成不同实例（本波已钉住会话调用点，模式内部仍不可判）；
③ `BatchInsertRecoverySession.Dispose` 与结果呈现的相对次序在真实 Word 侧的差别（静态只能判 .NET 侧空操作）；
④ 组装路径上新增捕获结构（R8-7 四类形状的任一变体）。

**第 8 轮冻结树读数（2026-09-26 21:4x–21:51 本机实测，全部落盘）**：

| 命令 / 度量 | 读数 | 档 |
|-------------|------|----|
| MSBuild Release `-t:Rebuild`（权威构建） | `EXIT=0` / `ERR=0` / `WARN=0`；原始输出仅 3 行（`WordTools -> bin\Release\WordTools.dll` + 构建完成提示）。**披露**：本轮脚本的 `DONE` 令牌正则（`'--> Project'`）在该 MSBuild 版本输出下命中 0，故 `DONE=0` 是**脚本口径失效**，不是「没构建」；不再据此推断项目数 | `logs/summary-t10-r8-build.txt`、`logs/t10-r8-msbuild-out.txt` |
| 全量 xUnit | 失败 **0** / 通过 **736** / 已跳过 **16** / 总计 **752**，`EXIT=0` | `logs/t10-r8-full-run.txt:39-40` |
| `~BatchInsertRunSessionTests` | **40 / 40**（本轮未新增用例，R8-8 是把断言加进既有用例） | `logs/t10-r8-session-r88.txt` |
| `~ArchitectureConvergenceTests` | **48 / 48**（本轮未新增门禁，R8-6/R8-7 改常量与注释） | `logs/t10-r8-arch-r88.txt` |
| 定向 `~Architecture\|~BatchInsert` | **278 / 0 失败 / 3 跳过 / 281 总计** | `logs/t10-r8-directed-r88.txt` |
| R8-8 判别力变异（会话进入段调用点改传 `null`） | **恰好 1 例红**：`Assert.Same() Failure: Values are not the same instance / Expected: BatchInsertPreparedRun / Actual: null`，堆栈 `BatchInsertRunSessionTests.cs:line 71`，`EXIT=1`；变异态 BEFORE/AFTER 同 `LINES=478`/`BYTES=21093`/`SHA256=CC3A5164…BB12`、`MUTATION-CHECK=0` | `logs/t10-r8-red-r88.txt` |
| 复原后哈希（本轮改动面） | `BatchInsertRunSession.cs` LF=478 BYTES=21097 `66CDC1E2…2483`；`BatchInsertRunSessionTests.cs` LF=1197 BYTES=52815 `E2127A2B…E62`；`ArchitectureConvergenceTests.cs` LF=826 BYTES=56110 `2257700F…DF9F`；本台账 LF=1171 `DE026DE3…7FC2`；四档全 `bom=False CR=0`。**台账自指口径**：`DE026DE3…7FC2/1171` 是本节写入**之前**的快照；台账自身在后续各节写入中持续增长，
故**不声明台账自身的「最新」哈希**（任何自指哈希在写完的下一秒即过期）。三个代码文件的哈希在收尾复跑
（同一档 `FINAL-R8-CHECK` 段）与本表逐字相同，故生产/测试净零结论不受台账自身变动影响 | `logs/summary-t10-r8-hash.txt` |
| 八项行数 vs 棘轮 | **79 / 478 / 166 / 101 / 245 / 147 / 410 / 188 逐项等于上限**（R8-6 下调后 coordinator 由「实测 79 < 上限 80」变为相等；本轮无其他下调）；`BatchInsertRecoverySession.cs` 249（未入门禁） | `logs/summary-t10-r8-verify.txt:11-19` |
| 编码审计 | `TOTAL=20 BAD=0`，全部 `bom=False utf8strict=True`，行数清单无 `MISSING` | `logs/summary-t10-r8-verify.txt:24-50` |

**R8-8 复原对账的口径披露（不把弱证据写成强证据）**：本轮**未**在注入变异前先取一次基线哈希，
因此「复原 = 回到变异前状态」的证明强度是：① Edit 工具按精确字符串反向替换（`null` → `prepared`）；
② 复原地 LF=478 与变异态 LF=478 相等且字节数 +4 与「`prepared` 比 `null` 多 4 字符」一致；
③ 复原后全量 736/0 与第 7 轮同读数。哈希三方对账（BEFORE=未变异态）从下一轮起恢复执行。
`logs/t10-r8-green-r88-stdout.txt`（可读，40/40）与 `logs/t10-r8-red-r88-stdout.txt`（UTF-16 乱码）
是脚本迭代期间的作废回显，**不作证据档**，仅说明该次运行未落总结文件。

**本轮改动面（3 文件，零生产行为变更）**：`ArchitectureConvergenceTests.cs`（注释 921→920、coordinator 上限 80→79、
R8-7 四类盲区注释）、`BatchInsertRunSessionTests.cs`（替身记 `PreparedSeenFromEnterScope` + 普通成功链 1 条 `Assert.Same`）、
本台账（R8-1~R8-4 分链登记 / 口径扩围 / 6 处行号校正 / 本轮读数与判据）。
`WordTools/Services/BatchInsert/**` 生产代码本轮**净零改动**（唯一写入是一次已复原的变异）。

### 第 8 轮真机收口清单（方案 2 的收口动作，2026-09-27 用户授权 CUA 串行观察）

**执行约束**：真 Word 档必须单进程串行跑（一次只开一个 Word），每观测点独立记录；
`读数` 列只接受用户口述或用户明确授权后的 CUA 现场观察，禁止代填或推断（台账口径见「流程事实登记」）。
判据口径 = 与 `baseline-coord-git.cs` 的历史行为一致；凡「静态已可判为净零」的项若现场出现差异，即升级为待裁项并重开处置。

| # | 观测点 | 操作 | 预期（基线口径） | 读数（2026-09-27） |
|---|--------|------|------------------|--------------------|
| 1 | 接续链开窗时机 | 光标放在表格某行，选若干图片，勾选「从光标处续插」，点开始 | 点击后**先有一段无窗期**（读起始编号 + 组装上下文 + 构造执行器），随后才出现进度窗（基线 `:669-704` 早于 `:708`） | **部分观察，未判定**：风险确认框出现前未见进度窗；确认后四张小图完成过快，未采样到进度窗。 |
| 2 | 普通链开窗时机 | 同上但不勾续插 | 进度窗**几乎立即出现**，起始号扫描在窗之后（基线 `:263 Show` 早于 `:270-272`） | **通过**：改用 120 张临时固定夹具后，确认开始约 350 ms 内已出现进度窗，首次捕获为 `0/120 (0%)`。 |
| 3 | 接续组装失败时窗口是否闪现 | 续插时目标行处于会让编号扫描/组装失败的状态（如选中区域非表格单元格、或表被保护） | 进度窗**一次都不出现**，直接弹运行级错误「处理过程中发生错误: …」 | **通过（等价前置失败）**：空白文档启用接续后选择一张固定夹具，只出现「请先选中一个表格」，全程未见进度窗，文档未修改。提示文案发生在目标获取阶段，早于预期示例中的运行级错误。 |
| 4 | 收尾观感 | 任一链跑完到对话框消失后 | 结果对话框**先**关闭进度窗再弹 / 或按基线口径：完成呈现时进度窗仍在，关窗发生在收尾链；实测记录「是否出现双窗并存」「关闭顺序」 | **普通链通过；接续链仍为部分观察。** 普通链已捕获进度窗 `0/120`、`75/120`，完成时进度窗先消失、随后单独出现成功对话框，未见双窗并存。接续链完成时同样未见双窗并存，但此前未捕获其进度窗，不能独立证明接续链关闭顺序。 |
| 5 | 撤销记录收口（R8-1 挪位） | 一次普通批量插入完成后按 Ctrl+Z 一次；再做一次接续插入同样操作 | 两条链都应**一次撤销整次回滚**到执行前状态；若接续出现「只能撤销一部分」或 Word 报撤销栈异常，即 R8-1 的挪位在真实侧非净零 ⇒ 升级待裁 | **真实撤销栈通过，人工快捷键观察未跑。** 原始读数为普通失败、接续通过；修复后 `AC-B03` 在真实 Word、`Visible=false` 下插入 4/4，再仅调用一次 `Document.Undo()`，结构化收据 `restored_after_one_undo=true`，执行前后语义指纹一致。该证据验证原子撤销行为，但不读取撤销菜单文案，也不证明键盘输入事件本身。 |
| 6 | `total_seconds` 可比性 | 用 `scripts/capture-benchmark-baseline.ps1` 采集一轮，与同规模历史行比对 | 普通链读数**不含**结果对话框停留时间；接续链**含**；两链之间不可互比（见「收尾停表点」条） | **通过（口径确认）**：同四张夹具普通链显示 0.4 秒，接续链显示 35.6 秒；接续读数包含风险确认框的人为停留，印证两模式计时边界不同，读数不得横向比较。 |
| 7 | Esc 取消路径 | 大批量执行中按 Esc | 取消后进度窗关闭、状态栏复原、基准日志 `Cancelled=True`；不再残留打开的撤销记录 | **Kimi Computer Use 未闭合，维持阻塞**：在真实前台 Word 中使用 120 张临时固定夹具。一次串行短按复测最终 `120/120` 全部成功（30.1 秒，其中初始化 25056 ms、插图 5006 ms）；随后将确认点击与 12 次 Kimi Esc 并发发起，仍因 Word 同步插入期间 Kimi 操作通道串行化而在完成后才交付，最终 `120/120` 成功（33.5 秒，其中初始化 28210 ms、插图 5279 ms）。源码核验确认 `PhysicalEscapeCancellationSignal` 只读取 `GetAsyncKeyState(VK_ESCAPE) & 0x8000`，必须在轮询瞬间保持物理按下；Kimi 当前仅提供完整按键事件、没有 key-down/key-up 保持能力，且同步阶段无法取得可操作的进度窗快照。因此这些结果只证明 Kimi 不能替代该时序验收，不能证明取消逻辑失效；`Cancelled=True`、取消后状态栏复原和撤销记录收口仍未取得。 |
| 8 | 回滚失败分支 | 现场难以稳定制造 | 允许标注「无法实测」，该项维持静态判定 + 源码门禁，不计入已实测通过 | **无法实测**：未人为注入 COM/回滚故障，维持静态判定与源码门禁，不计入真 Word 通过项。 |

**当前判定**：已按授权写回读数并同步「覆盖边界」条目 ④；#5 的原子撤销已由真实 Word 单次 `Document.Undo()`
和执行前后语义指纹闭环，人工 Ctrl+Z 仅剩输入路径/菜单观察。#1/#4/#7 经 Kimi Computer Use 复核后仍未闭环，Task 10 维持 `IN_PROGRESS`，
不得转 `DELETE_DONE`。最终 ACCEPTED 仍归 **Task 15**。
提交、安装、注册各自单独取授权（授权只覆盖当波）。

### 第 9 轮阻塞修复记录（2026-09-27，默认无插件界面）

- **普通链原子撤销：** `BatchInsertRunSession` 不再把撤销记录与结构变更绑定；普通、接续两种写入都必须先通过
  `TryBeginRecovery`，编号撤销仍由同一恢复边界覆盖，避免嵌套 `UndoRecord`。普通取消继续使用
  `PreserveCompleted`，致命失败则可整次回滚。先将无结构普通链测试改为期待完整冻结生命周期并取得 RED，
  再实施最小修复；`BatchInsertRunSessionTests` 43/43 GREEN。
- **取消信号单一边界：** 新增 `ICancellationSignal`；真实交互只由
  `PhysicalEscapeCancellationSignal` 读取 `GetAsyncKeyState`，headless 明确注入 `NeverCancellationSignal`。
  进度窗取消仍由 `IProgressReporter.IsCancelled` 负责，两类信号只在 `EscapeKeyMonitor` 汇合并记忆本次运行状态。
  专业复审后又将默认选择上移到公共组合边界，内部 coordinator/ports 强制非空注入，避免深层静默回退。
- **验证分层：** 定向架构/生命周期/取消测试 101/101；全量 xUnit 740 通过、0 失败、16 跳过；
  Visual Studio MSBuild Release 成功（`WordTools.dll` 产出）；无界面 pytest 475 通过、65 排除、0 失败。
  `dotnet build WordTools.sln` 仍因 SDK 无法解析 Office PIA 失败，按基线只记环境诊断，不替代正式构建。
- **真实 Word 无界面补验：** 在沙箱外以 `Visible=false` 串行运行当前 Release 生产 DLL，`AC-B03` 4/4 插图通过；
  `AC-B06` 普通取消保留 1 张已完成图片；`AC-CONT-CANCEL` 接续取消已验证图片、行数和下游内容全部恢复，
  `rollback_attempted=true`、`rollback_succeeded=true`。三例均为 `execution_mode=headless`，未显示插件窗体。
  同一 `AC-B03` 在受限沙箱内两次稳定失败于 Word COM 类工厂启动，错误
  `0x80080005 (CO_E_SERVER_EXEC_FAILURE)`；沙箱外同参数通过，故判定为运行令牌边界，不记生产逻辑回归。
- **真实 Word 单次撤销补验：** `AC-B03` 已升级为强制撤销门禁：插入结果与生产审计采集完成后只调用一次
  `Document.Undo()`，再比较执行前后语义快照；本轮结构化收据为 `restored_after_one_undo=true`。期望层有独立负向测试，
  字段缺失或 false 均判失败。此证据闭合普通链原子撤销行为，但不读取 Word 撤销菜单文案，也不替代人工快捷键输入观察。
- **仍未验收：** 物理 Esc 按住态、接续开窗/关窗完整观察均未取得可判定证据。
  用户截图已确认 Word 在桌面前台正常显示，且「Word工具箱」选项卡已加载；但本轮 Codex 原生应用清单仍为空，
  系统进程查询同时返回 `MainWindowHandle=0`，说明该字段与当前 UI 控制通道都不足以判断 Word 是否在前台可见，
  只能判定为「Codex 未发现或连接该窗口」，不得再表述为「Word 不可见」；
  为避免遗留后台 Office 进程，已终止本轮启动的测试实例且未保存文档。不得据此把 RUN-001 或 Task 10b 整体标为完成；
  Task 10b 仅第 4 项完成，第 1–3 项仍在案。

### 第 10 轮 Kimi Computer Use 替代人工验收记录（2026-09-27）

- **真实宿主与夹具：** Kimi 启动前台 Word，确认「Word工具箱」加载；以 120 张仓库内临时图片执行普通批插。
  每轮结束后均撤销批插，测试文档未保存；临时目录已删除。
- **Esc 结论：** 两轮可记录执行均为 `120/120` 成功。后一轮尝试把确认点击与 12 次 Esc 并发发起，
  但 Kimi 对同一应用的输入/状态读取在 Word 同步调用期间被串行化，操作完成前无法取得进度窗快照或投递保持态按键。
  由于生产适配器只认 `GetAsyncKeyState` 的 `0x8000` 当前按下位，Kimi 的完整短按事件不满足验收前提；不得据此判失败或通过。
- **窗口时序结论：** 同一串行化边界也使 Kimi 只能在同步调用返回后看到「完成」窗口，不能证明接续进度窗何时出现、
  何时关闭，故 #1/#4 仍为证据阻塞。若坚持全自动收口，需先提供可保持键按下的输入能力，或增加独立于 Word UI 线程的
  黑盒观测/取消驱动；这属于验收基础设施变更，不在本轮治理源码范围内。

### Task 10b 窗体收口记录（2026-10-02）

- 第 1–3 项现已实现并通过默认测试：编号展示投影归 presenter、会话保存失败经视图反馈、
  自动化键值与 JSON 投影归状态对象；窗体保留原反射入口，只做转发和控件呈现。
  `NumberingOptionsPolicy` 仍是编号有效性的唯一策略，未引入第二份原生编号归一。
- 窗体行数与棘轮 **1187 → 1104**；所有权门禁新增一条。全量 xUnit **755/0/16**，
  默认 pytest **472 通过 / 3 跳过 / 65 排除**，报告路径 `reports/task10b-20261002/`。
  pytest 三项跳过来自旧机器 `Desktop/test2` 夹具缺失，16 条 xUnit 环境门闩跳过集合未扩大。
- 两条保存失败合同的反向变异均 RED，恢复后 2/2 GREEN；恢复前后 presenter SHA256 一致。
  新测试先写，但首次执行晚于实现；本轮不把变异 RED 声称为实现前的 RED。
- 当前生产工程经临时 SDK MSBuild + 官方 net48 引用包 + 外部 Office 引用 targets 完成 Release 重建，
  无警告/错误；这是替代工具链证据，计划指定 Visual Studio 构建与真实宿主验收仍未执行。
- 本轮不改 RUN-001 的真实 UI 结论，不将 UI-001 标为 ACCEPTED。物理 Esc 按住态与接续窗口时序仍在案；
  第 4 项沿用 2026-09-27 的实现记录，Task 11–15 未完成。既有未提交改动保留，未提交或推送本轮修改。

### Task 11 首批请求与选择区迁移（2026-10-02）

- 请求合同已不可变：只读属性、内部构造、文件数组防御性复制。两条测试先 RED 后 GREEN。
  三个 E2E 请求入口迁为「内部输入 → 唯一工厂」；预检覆盖在构造前完成，删除构造后的请求写入。
  两个重新编译的 E2E 工程与当前生产 DLL 的离线反射构造 **41/41** 通过。
- 高度换算删除自动化 builder 的第二份倍率，调用现有换算所有者；三入口合同新增 `MinHeight` 比较。
  `ImageService` 的图片职责拆分仍归 Task 12，本轮未提前宣称完成。
- `TableSelectionReader` 接收三个只读方法；两个生产调用方迁移，旧公开 API 只留兼容转发，
  查询异常仍由调用方原边界处理。六条 DispatchProxy 行为测试不启动 Word，覆盖空值/短路/首对象/异常。
  结构门禁证明生产调用方不再经 TableService 查询选择区。TableService 行数和棘轮 **1018 → 1009**。
- 当前全量 xUnit **764/0/16**，默认 pytest **472 通过 / 3 历史图片目录缺失跳过 / 65 排除**。
  当前主工程 Release 重建和两个 E2E 工程构建均通过、无警告/错误；使用临时替代工具链，
  Visual Studio、真实 Word 写入和可见 UI 仍未验证。报告 `reports/task11-20261002/`。
- Task 11 仍 IN_PROGRESS：表格大部分职责和 ≤250 行目标尚未迁完。
- 本次结构/描述迁移：补行与固定列宽写入由结构所有者负责；标题结构准备和文本写入分开，
  文件名描述与 N/A 写入由描述所有者负责；文本比较与列数判据归 inspector。
  生产源码直接调用 TableService 已为零，旧查询/搜索仍在门面内，712 行目标尚未达成。
  35 条无宿主行为测试和主工程构建通过，实测/冻结 LOC 917→712。
  全量 xUnit 822 通过 / 1 失败 / 16 跳过 / 839 总计；唯一失败为完整门面目标（712 > 250）。
  原临时工具链文件消失后恢复同版官方 SDK 并校验 SHA512，重新还原依赖后得到上述结果。
- 编号清理迁入 `Numbering/TableCellReplacementService`，两个生产调用方改用新所有者；
  旧清理方法体删除，TableService 1009→917 行，棘轮同步下调。
  21 条无宿主行为测试通过，含保护对象拒绝覆盖及 SEQ 域倒序删除；主工程构建通过。
  本次全量 xUnit 786 通过 / 1 失败 / 16 跳过 / 803 总计，唯一失败为完整表格目标（917 > 250）。
- 编排服务的最后一处 Services→Forms 依赖迁入 `InsertPhotosRequestDialogAdapter`，
  应用层以 `IInsertPhotosRequestDialog` 收集请求；原构造签名保留。
  依赖棘轮 1→0，针对性门禁通过，主工程重新构建通过；真实模态取消/确认待验收。
- 完整表格所有权目标门禁实际运行转红：TableService 仍 1009 行。
  `reports/task11-20261002/task11-ownership-progress.trx` 记录中旧 Forms 身份断言导致的额外失败
  已改为空集合断言，并由 `task11-dialog-dependency.trx` 单独验证通过；表格目标失败仍未解决。
  Task 12–15 未实施；未提交或推送，OrbiAct 排除。既有未提交取消/撤销修复与开发同步文件均保留。

## Task 11 门面收敛记录（2026-10-02，代码与无宿主验证达成）

- 只读的单元格可用性、浮动图片索引与合并检测迁入 `TableCellInspector.LegacyAvailability`；
  旧查询/搜索中实际会补行的兼容行为迁入 `TableStructureService.LegacySearch`，
  内部接口显式命名为 `GetProvisioned*`，与新候选巡检的只读接口区分。
  没有移除旧补行行为，也没有把结构变更藏进 inspector。
- 所有旧方法体删除，TableService 仅单行转发：**712→242 行**（原基线 1018），
  实测与冻结上限同步降至 242；没有分支、循环或 COM 写入，生产直接调用为零。
  两条旧源码守卫迁到实际新所有者，避免检查已经为空的门面。
- 全量 xUnit **844 通过 / 0 失败 / 16 跳过 / 860 总计**，其中架构检查 **54/0/0**；
  查询与搜索的 20 条测试覆盖读取失败、缓存浮动图片、缓存复用、1/2/4 列补行、
  超过 20 行的搜索及合并行去重。完整门面目标从实际 RED 转 GREEN。
  主工程重新构建通过；在新产品 DLL 上重跑 41 个离线 E2E 请求构造档全部通过，未启动 Word。
  证据：`reports/task11-20261002/task11-final-full.trx`、`request-builders.json`。
- 提交和真实宿主签收仍待完成。真实模态窗体、文档写入和安装注册验收不得由这些结果替代。

**EX-ARCH-001 当前租约：**

- 剩余已知消费者：`automation/dotnet/BatchInsertE2E/Program.cs:2555` 的
  `RunScanReadOnlyCase` 反射查找 `TableService`，并在 2566 行查找
  `GetCellAvailability(Cell, ImageInsertionBatchContext)`；该自动化工程不在生产编译输入计数中。
  生产直接调用集合为空；不据此推断仓库外的 DLL 消费者不存在。
- 责任人：治理执行者；最晚删除版本：**1.5.0**。
- 兼容范围：旧 public 签名保留；旧表格级读取/搜索的补行与缓存行为保留，
  只允许经旧门面进入结构所有者。新代码不得调用旧门面或 `GetProvisioned*` 兼容入口。
- 退出条件：迁移上述反射消费者并通过真实 Word 回归，确认外部兼容消费者已迁移或不存在，
  然后删除门面、移除生产 Compile 项并将租约标记关闭。

## Task15 当前真实宿主进展（2026-10-02）

当前产品候选为 `e7a69a5` 的隔离 Release DLL，SHA256
`1D8DF99D64F997C079B8FAE7A6396058AA666F19419E82F5325394CE3A9981DC`；
后续 `504c1d2` 仅扩展验收 E2E，不改变产品 DLL。
18 项批插、六项原编号、六项特征集七变体、两项上下文保护及设置真实保存重开已通过。
特征集七变体再经保存重开逐格核验，原有投影/派发/执行期望层亦通过。
已注册 COM 和真实 Ribbon 编号刷新通过；同四张仓库夹具的三入口插图实际结果一致。
首次 Ribbon 插图调用拒绝保留为失败，单独重跑通过，不据此声明修复。
Word x64 安装器注册、验证、卸载及快照恢复通过；正式设置及临时配置已恢复。

完整签收仍 IN_PROGRESS：不可写介质 UI 提示、三入口请求审计/错误映射/保存等价、
取消与恢复后的保存复核、物理 Esc 及真实 x86 宿主证据未齐。
EX-ARCH-001/003 租约继续保留；EX-ARCH-002 的物理删除状态不扩大为完整真实行为 ACCEPTED。
详细入口、权威、写入者及证据见 `2026-09-25-architecture-convergence-acceptance.md`。

## Task15 设置只读边界闭合（2026-10-02）

真实只读 Word 文档仍允许内存自定义属性修改，原 store 因此返回成功。
修正 `6620d20` 将只读拒绝放入唯一文档写入者并结构化反馈；实际 RED→GREEN，
两次完整默认 xUnit 932/0/16。新候选哈希为
`2151178B37A4E5B24EADC42403C2F9178DBF45E7131B7ECFADD4F54F5EF90D1F`。
9 项正常设置往返、真实只读 HKCU 及真实只读文档的默认失败提示通过，
计数与失败作用域一致；设置条目在 Word x64 范围 ACCEPTED。
`c716f1f` 的四项批插取消/失败回滚/Undo 后保存重开及独立期望层通过。
旧候选的安装、编号和三入口记录不自动扩大为新候选完整签收；
编号特有取消/恢复、三入口审计与保存等价、物理 Esc、x86 仍待验。

## Task15 当前候选编号验收（2026-10-02）

同一 `2151178B...` DLL 的原编号矩阵六例、上下文保护两例、特征集六例七变体，
以及已注册 COM/真实 Ribbon 两例均通过原有独立期望层；七变体保存重开逐格一致。
执行前取消、写一项后取消、真实合并格部分失败，各覆盖 ScreenUpdating=true/false，
六变体的停止/计账、单次 Undo、保存重开和再次执行通过，编号条目 Word x64 范围 ACCEPTED。
取消使用生产命令操作边界；失败重试前显式拆分临时夹具合并格，不扩大为物理 Esc 或自动修复。
当前 DLL 的正式 Core 注册→入口验证→卸载后注册/偏好快照完全恢复，Word 已退出。
证据 `numbering-current-evaluation.json`、`numbering-recovery-evaluation.json` 和 `numbering-current-entry-*.json`。
整体仍 IN_PROGRESS：三入口插图审计/错误映射/保存等价、物理 Esc、真实 x86 与完整 Task14/15 闸门未闭合。

## Task15 当前候选三入口保存取证（2026-10-02）

同一 `2151178B...` 产品 DLL 的真实自动化、窗体、Ribbon 三入口，以相同四图和参数完成插入。
各自保存、关闭原文档、只读重开后，正文、逐格表格、图片尺寸/类型、对齐/列表/域快照与原状态一致，
三入口保存后快照完全相等。仅修改 E2E 取证；最终构建定向再验自动化入口亦通过。
两次正式注册→入口运行→卸载后注册与偏好快照完全恢复，随机临时文档已清理。
证据 `entry-persistence-evaluation.json`、`batch-current-reopen-*.json`。
三入口请求审计及错误映射仍缺证据，步骤2不标 ACCEPTED；整体 IN_PROGRESS 和其他未验证边界继续保留。

## Task15 列数冲突提示边界（2026-10-02）

当前 DLL 的真实窗体与 Ribbon 列数冲突提示正文、单一“确定”按钮、文档不变指纹和保存重开状态一致，
原窗体期望层与 Ribbon 独立字段核验通过。自动化提示取证失败原样保留：正式入口使用内部 headless 捕获器，
公开方法返回 void；调用后文档不变不能替代内部错误收据。注册与设置快照均恢复。
证据 `entry-mismatch-evaluation.json`；步骤2仍待真实请求审计、自动化错误反馈及其他错误类别，整体 IN_PROGRESS。

## Task15 OS Esc 取消执行路径（2026-10-02）

新增测试工程仅引用当前 `2151178B...` DLL：OS Esc 按键状态由真实生产适配器读取，进度 IsCancelled 恒为 false。
普通/接续与 ScreenUpdating=true/false 四组合，最终探针两次通过；普通保留 1 图，接续实际回滚完整采集基线，
生产取消警告、写入/回滚审计及保存重开一致。按键释放、Word 自行退出及临时文档清理核验通过。
初始三项失败、一次退出期间预检拦截原样保留，只调整测试激活方式，不声明产品问题修复。
证据 `os-escape-evaluation.json`；不扩大为人手硬件按键或真实 Ribbon/进度窗键盘路由，整体 IN_PROGRESS 保持。

## Task14 完整构建与测试总闸门（2026-10-02）

Matrix.Common 支持显式 `WORDTOOLS_MATRIX_DOTNET`，保留原 VS MSBuild 默认路径；配置路径不存在返回 127，不回退为跳过构建。
两个实际 SDK 构建合同及两个无效路径合同 4/4，候选 AC-N01 确认 build_required=true、skip_build=false。
完整纯 pytest 481/0/3（外部图片目录缺失），完整非 UI integration 40/0/2；COM 未注册及管理员要求的跳过明确保留。
当前产品修正后的两次默认 xUnit 各 932/0/16，架构 56/0/0。总闸门执行项闭合，不等于整个真实宿主矩阵 ACCEPTED。
主工作树实际重建 DLL 为 `A059378027164F2DA365FB1ADE100A4F594725A401582D2C9BD73569D5C9B5D6`；隔离宿主候选仍为 `2151178B...`，二进制证据不混用。
本机缺少 VS MSBuild，使用 SDK、现有本地 Office/FlaUI 引用和离线缓存，NU1900 仍保留；不声明原 VS 命令或联网依赖检查通过。
证据 `reports/task14-20261002/pytest-{pure,integration}-sdk.xml`、`matrix-sdk-build-all.xml`、`sdk-matrix-real-numbering.json`。

## Task15 三入口实际日志与错误取证（2026-10-02）

仅新增 E2E 取证，不修改当前 `2151178B...` 产品 DLL。既有生产 CSV 的十个请求字段及十个结果字段在同参数成功案例三入口完全相同；保存重开完整采集快照亦相同。
同一列数冲突的三入口生产错误原文、拒绝状态、零写入、列策略和保存快照完全一致；窗体/Ribbon 正文包含同一原文，headless 自动化无窗口。
原自动化窗口期望失败保持不变，独立错误日志核验通过；不将 headless 改成有窗口，也不伪造原用例通过。
本步骤 Word x64 的这两组同参数案例 ACCEPTED；不声称所有错误类别、所有请求字段均被序列化。
CSV 未直接记录高度、原生编号、接续标志和选中文件顺序，具体观察字段清单保存在 `entry-benchmark-evaluation.json`。
四次正式安装/入口/卸载完整快照恢复，运行时日志标志恢复，专属目录和 Word 均已清理；第一次日志联动配置失败保留，仅修正测试配置。
证据 `entry-benchmark-mismatch-evaluation.json`、`entry-benchmark-source-encoding.json`、`batch-current-benchmark-*.json`。
完整 x86 注册矩阵、最终报告和整体签收仍未完成；EX-ARCH-001/003 租约继续保留。
