# 架构收敛验收证据

更新时间：2026-10-02。范围：WordTools 架构治理 Task 0–15；排除 OrbiAct。

当前结论：**IN_PROGRESS，不能声明治理完成或可发布。**
Task 0–14 已闭合；Task15 设置、同参数三入口及编号步骤已在 Word x64 范围签收。
注册矩阵的 Word x64 分支已通过，Word x86 宿主缺失，完整注册矩阵保持 BLOCKED；不把本机分支替代完整目标。
2026-10-02 用户确认：x86 暂无对应测试环境，记录为环境缺口；x86 真实验收继续未验证，未豁免该要求，也未改为通过。
本页开头的当前汇总优先于后面的历史执行记录。旧候选宿主证据不自动作为新候选签收。

当前隔离宿主候选对应产品修正 `6620d20`，SHA256
`2151178B37A4E5B24EADC42403C2F9178DBF45E7131B7ECFADD4F54F5EF90D1F`。
Task14 主工作树实际重建 DLL SHA256
`A059378027164F2DA365FB1ADE100A4F594725A401582D2C9BD73569D5C9B5D6`；两组二进制证据分列。
测试及日志取证提交 `2c56a85`、`3dd5023` 没有修改产品源代码。

已形成独立代码提交：Task13 `6c5f5aa`（安装器发现/决策/证据拆分）、
Task14 `57b634d`（单调时钟注入）。Task13 提交前合同 60/0/0、架构 56/0/0；
Task14 暂存树独立导出后 Release 构建成功，时钟/状态/架构 63/0/0。
Task10b 窗体收口亦已独立构建验证：Release 成功、定向及架构 93/0/0；
取消/撤销已提交 `79be801`，独立 Release 构建及 103 项检查通过。
Task11 表格迁移提交 `baf5a48`，独立 Release 构建及 130 项检查通过。
Task11 请求迁移亦已独立验证：主工程和两个 E2E 工程构建通过，
70 项 xUnit、128 项 pytest、41 个生产 DLL 离线请求档通过。
Task12 图片迁移已提交 `e7a69a5`；暂存树独立 Release 构建成功，
两次全量默认 xUnit 均为 930/0/16，当前 DLL 的 41 个离线请求档通过。
代码任务均已形成独立提交；当前完整测试与真实宿主证据见下表，完整 x86 注册签收仍待完成。
隔离测试还原出现 NU1900（无法联网获取 NuGet 漏洞数据），包还原及测试执行成功；
该警告不作为依赖安全检查已完成的证据。

请求迁移 E2E 工程最初因缺少 FlaUI 与 Framework 元包缓存还原失败；
改用已有本地 FlaUI 输出程序集和已校验的 net48 引用程序集完成离线重建。
覆盖文件 `reports/task11-20261002/LocalE2EReferences.targets` 仅用于验证，
不改变工程依赖声明，不替代联网还原或真实宿主验收。
请求验证收据 `request-builders-staged.json` 与 `task11-staged-request.trx` 位于同一报告目录。

| 验收项 | 权威 / 写入者 | 当前证据 | 当前状态 |
| --- | --- | --- | --- |
| 设置往返、空高度、缺失回退、会话重启及写失败 | 设置 resolver / 唯一 settings store | 新候选 9 项真实设置往返、真实只读 HKCU/Word 文档的失败提示通过；两次完整默认 932/0/16 | Word x64 设置范围 ACCEPTED |
| Ribbon、自动化与窗体三入口等价 | InsertPhotosRequestFactory / 插图执行器 | 当前 DLL 同参数成功及列数冲突的实际日志字段、结果/错误与保存重开快照一致；完整请求序列化不在 CSV 取证范围 | Word x64 本例范围 ACCEPTED |
| 编号刷新、合并单元格、取消与失败恢复 | NumberingRefreshPlan / WordNumberingPlanExecutor | 当前 DLL 的六项原矩阵、两项保护、七个特征变体及 COM/Ribbon 通过；取消/失败六变体的撤销、重试和保存重开通过 | Word x64 编号范围 ACCEPTED |
| 图片 COM 写入与尺寸行为 | ImageDimensionPolicy / WordImageCellWriter | 当前工作树完整集成含 18 项批插；隔离候选三入口及取消/恢复保存重开通过；不同构建哈希分列 | Word x64 已测案例通过 |
| 安装注册与卸载 | Registration.Plan / Registration.Execution | 当前候选 Word x64 Live 注册、实际加载/入口验证、卸载及完整快照恢复；x86 宿主缺失 | x64 ACCEPTED，完整矩阵 BLOCKED |
| 最终结构门禁 | 生产编译输入扫描 | xUnit 架构 56 通过、0 失败、0 跳过 | 静态通过 |

Release 主工程重建通过。使用已校验的官方临时 SDK 与本机 Office 引用；
计划中的 Visual Studio MSBuild 路径不存在，未声称该工具链验证成功。
只读文档修正后连续两次默认 xUnit 均为 932 通过、0 失败、16 显式 UI/HKCU 跳过；
报告位于 `reports/task15-20261002/readonly-full-first.trx` 和 `readonly-full-second.trx`。

当前完整 pytest 纯档 **481 通过、0 失败、3 外部真实图片目录缺失跳过、67 排除**；
完整非 UI integration **40 通过、0 失败、2 环境跳过、509 排除**。三个纯测试跳过针对外部图片根目录，不是仓库生成夹具不足；
不能生成替代图片冒充该真实数据集验收。
报告：`reports/task14-20261002/pytest-pure-sdk.xml`、`pytest-integration-sdk.xml`。
两项集成跳过为未注册 COM 编号及非管理员 Live 注册，独立正式安装闭环的成功不改写这些跳过。

结构预算独立收紧：Form 1391→1104、Coordinator 921→79、
TableService 1018→242、Installer Core 4666→1622。ImageService、ConfigService、
NumberingRefreshPipeline 源文件及编译项已删除；不以删除某模块抵消其他模块增长。

## 当前治理项、权威与证据索引

下表为最终报告汇总；ACCEPTED 均限于列出的 Word x64 案例，不表示任意输入或全部宿主通过。默认架构 56/0/0 同时约束唯一所有者、生产编译输入、旧路径删除与各模块预算，真实证据不得由这些静态断言替代。

| ID / 入口 | 权威与写入者 | 已删除或降级的旧路径 | 动态与真实证据 / 当前结论 |
| --- | --- | --- | --- |
| REG-001 / iss、ps1、bat、Core、自动化 | Registration.Metadata/Plan；唯一注册写入 Registration.Execution | 五套独立 RegAsm/注册表写入降为传参适配器 | 注册合同与当前 x64 正式闭环、已安装入口通过；x86 缺失，完整项 BLOCKED |
| CFG-001 / 文档设置 | WordDocumentInsertPhotosSettingsStore | ConfigService 文档属性读写删除 | 9 项设置往返及只读文档真实提示；ACCEPTED |
| CFG-002 / 用户默认 | RegistryInsertPhotosSettingsStore；底层注册表端口 | ConfigService 用户设置直写删除 | 隔离真实 HKCU 往返与不可写键失败提示；ACCEPTED |
| CFG-003 / 会话布局 | InsertPhotosSessionSettingsStore | 注册表持久化 ImagesPerRow 旧规则删除 | 新 Word 会话恢复默认 2，内存合同通过；ACCEPTED |
| CFG-004 / 设置投影 | InsertPhotosSettingsResolver；各 scope store 写入 | 调用方分散 fallback 删除 | 文档覆盖、空高度阻断回退、缺失回退；ACCEPTED |
| CFG-ALL / 所有设置消费者 | InsertPhotosSettingsService、LoggingSettingsService；组合根提供实例 | ConfigService 源文件及生产/测试 Compile 项删除 | 删除/依赖架构门禁及设置、日志真实路径；ACCEPTED |
| LOG-001 / Ribbon、自动化、结果日志 | LoggingOptionsStateController；RegistryLoggingSettingsStore 唯一存储 | ConfigService 日志直写删除 | 实际开关联动、CSV 落盘、运行时及键值恢复；ACCEPTED |
| NUM-OPT / UI、自动化、批插 | NumberingOptionsPolicy；执行器写编号 | NativeNumberingPolicy 及重复有效性规则删除 | 工厂归一合同、原生/文本编号真实矩阵；ACCEPTED |
| NUM-REF / COM、Ribbon、服务 | NumberingRefreshUseCase/Planner；WordNumberingPlanExecutor/CellWriter | NumberingRefreshPipeline 及快速/回退独立语义删除 | 当前原矩阵、特征七变体、保护、取消/合并失败与重开；ACCEPTED |
| REQ-001 / Ribbon、自动化、窗体 | InsertPhotosRequestFactory；请求仅工厂构造 | Forms 请求类型及三处重复构造删除 | 工厂/入口合同、同参数三入口生产日志十项请求字段及保存等价；ACCEPTED 本例范围，完整对象序列化未声称 |
| RUN-001 / 普通、接续批插 | BatchInsertRunSession 唯一生命周期；WordBatchInsertRunPorts 执行 COM/提示/收尾 | Coordinator 重复时序降级，普通/接续仅差异槽 | 当前 Undo、普通保留/接续回滚、失败恢复及 OS Esc；ACCEPTED 已测范围 |
| UI-001 / 插图窗体 | InsertPhotosPresenter/FormState；窗体为窄视图适配器 | Form 中决策、构造与多处控件读取迁出 | 默认 presenter/入口合同、17 项显式布局/焦点、真实设置失败及三入口；ACCEPTED 已测范围 |
| TBL-001 / 表格服务 | TableSelectionReader/CellInspector；TableStructureService/DescriptionWriter 与编号领域各持自身写入 | TableService 原组合实现迁出，保留受租约约束兼容门面 | 表格合同、真实批插/编号/合并边界；ACCEPTED 已测范围，EX-ARCH-001 保留 |
| IMG-001 / 图片服务 | ImageDimensionPolicy；WordImageCellWriter、WordImageBatchOperations | ImageService 门面及 Compile 项物理删除 | 写入/尺寸合同，完整集成批插及隔离候选取消/保存；ACCEPTED 已测范围，EX-ARCH-002 仅删除关闭 |
| INS-001 / 安装 CLI | HostDiscovery/HostSupportDecision/EvidenceReport；Core 仅编排与证据 IO | Core 旧发现/决策/Markdown 投影函数删除 | 合同、只读投影、当前 x64 正式注册闭环；完整宿主项 BLOCKED，EX-ARCH-003 保留 |

证据分层：默认 xUnit 两次 932/0/16，架构 56/0/0；pytest 纯档 481/0/3，非 UI integration 40/0/2；真实宿主分别见 `real-settings.json`、`settings-write-failure-ui.json`、`numbering-current-evaluation.json`、`numbering-recovery-evaluation.json`、`os-escape-evaluation.json`、`entry-benchmark-evaluation.json`、`entry-benchmark-mismatch-evaluation.json`。未记录的字段、硬件按键、进度窗键盘路由等边界继续保留在原收据 scope，不以表格摘要扩充其证明范围。

## 最终注册矩阵与环境边界

| 宿主 | RegAsm / 注册表视图 | ProgID 与元数据 | 实际结果 |
| --- | --- | --- | --- |
| Word x64 16.0.20430.20092 | `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe`；Registry64 | WordTools.ThisAddIn；FriendlyName=Word工具箱，Description=Word工具箱插件，LoadBehavior=3，CommandLineSafe=0 | 当前候选正式 register→注册核验→已安装入口→unregister→两视图 absent，完整偏好恢复；ACCEPTED |
| Word x86 | 预期 Framework RegAsm / Registry32，仅计划规则已测 | 真实宿主元数据与加载尚无收据 | 本机未检测到 x86 Word；BLOCKED，Task15 步骤4未勾选 |
| WPS | 仅支持且授权时执行 | 无当前真实宿主 | 本轮未检测到 WPS，条件分支未执行；不声称签收 |

注册/卸载真实执行与元数据见 `batch-current-benchmark-final-registration-{register,installed,unregister}.json`；CLSID/TypeLib/InstallerState 与 HKCU/HKLM 两视图清理由完整 before/after 快照证明。
最终只读复核 `final-state-fullcontext.json` 再次确认快照一致、零 Word/探针进程、零三入口临时文件，并直接核验两个 DLL 哈希。
首次受限执行的 `final-state.json` 无法读到原偏好树，比较为 false，原样保留；随后在与真实验收一致的完整主机上下文只读重查通过，没有为使对比变绿而写注册表。
`final-evidence-audit.json` 重新读取 TRX、JUnit、真实收据、源码/Compile 删除和物理行数，共 17 组核验通过，明确记录 full_goal_achieved=false 及剩余 x86 真机闭环要求。
本报告形成与证据提交不代替该宿主要求；整体继续 IN_PROGRESS。下一步需要可用的 Word x86 测试环境，不应为本次验收擅自更换本机 Office。

x86 补证应继续使用同一已记录产品 DLL，并先保存完整注册/偏好快照、确认无已有 Word 文档或注册需要保留；通过 canonical Core 的 `-Architecture x86 -RequestedHost Word -ExecutionIntent Live` 执行注册和卸载。
回执必须包含实际 Framework RegAsm 路径与成功退出码、PE 确认的 Word x86 宿主、Registry32 Add-in/CLSID/ProgID/TypeLib、中文元数据、实际加载对象，以及卸载后 absent 和完整状态恢复。若原状态非空，应保留原状态，不能沿用当前“初始注册为空”的测试假设。
仅在本机写入 Registry32、纯计划合同或重新打一个 x86 标签均不能补齐缺口；新环境回执应经独立核验后再改 Task15 步骤4与整体结论。

剩余租约：

- EX-ARCH-001：TableService 保留自动化反射消费者兼容面；责任人治理执行者，
  最晚 1.5.0 删除；消费者迁移并通过真实 Word 回归后关闭。
- EX-ARCH-002：ImageService 门面删除，CLOSED_DELETE_DONE；真实图片行为签收另计。
- EX-ARCH-003：Installer Core 保留 CLI 编排与证据文件 IO；发现、决策、投影已迁出；
  责任人治理执行者，最晚 1.5.0；兼容入口无独立决策且宿主验收通过后关闭。

Task15 最初验收清单与旧候选（历史记录，当前结论见页首）：

本轮验收候选为提交 `e7a69a5` 的隔离 Release 构建：
`%TEMP%/wordtools-task12-staged-final-20261002/WordTools/bin/Release/WordTools.dll`，
SHA256 `1D8DF99D64F997C079B8FAE7A6396058AA666F19419E82F5325394CE3A9981DC`。
当前四组 HKCU/HKLM × Registry32/Registry64 的
`Software/Microsoft/Office/Word/Addins/WordTools.ThisAddIn` 均不存在；
未发现 WINWORD 进程。以上是只读预检，正式注册前仍须重新采集完整 COM/设置快照。

1. 在隔离临时文档验证设置往返和失败反馈。
2. 用同一参数验证三入口请求、表格结果、错误与保存结果。
3. 执行编号完整矩阵，保存后重开复核取消及失败恢复。
4. Word x86/x64 分别 register → verify → unregister → verify absent；
   记录 DLL、RegAsm、注册表视图、ProgID、元数据及清理结果。
5. 仅对有当前真实证据的项改为 ACCEPTED；缺少宿主的矩阵项保持待验。

用户已明确授权完整验收，包括临时 Word 文档、可见 Word/插图/风险确认窗口、
注册卸载及验收前状态恢复；执行授权不等同于验收已通过。
当前机器仅探测到 Word x64；Word x86 与 WPS 的支持决策合同不能替代真实安装验收。

## Task15 首批真实 Word 证据

2026-10-02，在 `Visible=false` 的真实 Word 中运行当前候选 DLL：
AC-B03 插入 4/4，随后一次真实 Document.Undo() 恢复执行前语义指纹；
AC-B06 取消后保留已完成 1 张图片；AC-CONT-CANCEL 将图片、行数及下游内容恢复。
三例均通过，回执 DLL SHA256 与上述候选相同。
证据 `reports/task15-20261002/batch-smoke.json`。
这三例不替代设置往返、保存重开、完整编号矩阵、物理 Esc、可见入口或安装验收。

随后当前 DLL 的 **18 项真实 Word 无界面批插矩阵全部通过**，
覆盖 AC-B01–B12、空目录/拒绝预检、列数不匹配/无法判定以及合并行后插图/无模板拒绝。
项目独立期望层 `evaluate_headless_batch_run` 对同一回执再次核验通过。
证据 `batch-matrix.json` 与 `batch-matrix-evaluation.json`，均位于上述 Task15 报告目录。
默认案例回执 `saved_docx_path=null`，因此本轮尚不证明保存重开结果。

六项真实 Word 编号案例 AC-N00-LIST-PROBE、AC-N01、AC-N01B、AC-N02、
AC-N03、AC-N04 全部通过；独立编号期望层亦为 6/6。
证据 `numbering-*.json` 和 `numbering-evaluation.json` 位于 Task15 报告目录。
这些案例不替代其余 SEQ/孤立编号/合并边界/光标/保存重开矩阵。

可见插件布局与焦点测试已按授权执行：**17 通过 / 0 失败 / 0 跳过**。
实际显示插图窗体与风险确认对话框，确认当前 DPI 下控件边界、提示折行、布局切换、
前台焦点及真实三秒确认行为。证据 `task15-visible-layout-focus.trx`。
这不是 Word Ribbon 点击、物理 Esc 保持态或接续进度窗全时序的验收。

## Task15 设置、保存与安装闭环补充

同一候选 DLL 的真实 Word 设置探针 **9/9 通过**：无文档用户默认、
文档缺失布尔键默认、缺失高度回退用户值、三个作用域写入计数、
显式空高度及文档描述覆盖保存重开、独立注册表适配器重读、
新 Word 会话 ImagesPerRow 恢复 2、非文档对象写入失败反馈。
注册表使用实际生产适配器，路径隔离在 `Software/WordTools/Tests/<GUID>`；
正式用户设置未写入。成功运行及首次失败运行的专属测试键均已清理，
临时文档已删除。证据 `real-settings.json`、`verify-real-settings.ps1`、
`WordSettingsProbeInterop.cs`。不可写注册表/只读文档的 UI 明确提示仍待验。
显式 HKCU 定向套件 **12/0/0**，证据 `task15-isolated-registry.trx`。

AC-B03 实际保存后，用新 Word 实例只读重开，确认 4 张图片、12 行表格、
`1. 01` 和 `3. 03` 编号描述；临时输出已清理。
保存发生在 E2E 单次 Undo 前，因此该证据证明插图结果持久化，
不替代取消/失败恢复后的保存重开矩阵。
证据 `batch-save.json`、`batch-reopen.json`、`verify-batch-reopen.ps1`。

Word x64 Live 闭环已通过：通过 UAC 提权执行唯一 `Installer.Core.ps1`
注册与卸载路径，核验 Registry64 Add-in、CLSID 和 LoadBehavior=3；
卸载后 HKCU/HKLM 两视图的 Add-in、ProgID、CLSID、TypeLib、InstallerState
及用户设置快照与执行前完全一致。原注册不存在，未覆盖已有注册。
证据 `registration-before.json`、`registration-installed.json`、
`registration-register.json`、`registration-unregister.json`、
`registration-after.json`、`registration-loop.json` 和 `verify-registration-loop.ps1`。
该闭环不证明 Word 实际加载、Ribbon 点击或不存在的 x86 宿主验收。

## Task15 编号保存与已安装入口补充

同一产品 DLL 的 `AC-EQ-STRAY`、`AC-EQ-SLOW-MISSING`、`AC-EQ-SEQ`、
`AC-EQ-CURSOR-BASE`、`AC-EQ-MERGED`、`AC-EQ-NATIVE` 全部通过，
SEQ 包含两个光标变体，共 **6 场景 / 7 变体**。
仓库原有 pytest 断言独立比对投影、派发、执行计数、失败计账和逐格实际效果，全部通过。
无文档、无表格保护案例 `AC-N01a-NODOC`、`AC-N01a-NOTABLE` 亦通过。
回执 `numbering-AC-EQ-*.json`、`numbering-AC-N01a-*.json`；
复核脚本 `evaluate-numbering-equivalence.py`，结果 `numbering-equivalence-evaluation.json`。

验收自动化提交 `504c1d2` 增加可选 `WORDTOOLS_E2E_VERIFY_REOPEN=1`，
并为 Ribbon 插图失败增加异常堆栈；产品 DLL 未改动。
两个 E2E 工程离线构建成功，仍有 NU1900，未作为依赖安全证据。
编号特征集再次实际保存、关闭、只读重开，逐格比较坐标、可读性、文本、
解析编号、原生列表及值、SEQ 域数、图片数；**6 场景 / 7 变体全部通过**，
独立期望层复核亦通过。随机临时文档已清理。
证据 `numbering-reopen-AC-EQ-*.json`、`numbering-reopen-evaluation.json`。
该证据不替代取消后的保存、单次 Undo 恢复后的保存或物理 Esc 行为。

真实加载的插件 COM 刷新 `AC-COM-N01` 与真实 Ribbon 点击 `AC-RIBBON-N01`
均将 `1,9,3,4` 修正为 `1,2,3,4`，实际完成提示出现，独立期望层通过。
插图自动化执行、窗体点击、Ribbon 点击使用同四张仓库夹具，
实际结果均为 4 张图、12 行、2 列，编号、对齐及描述呈现一致。
这不是缺失的外部真实图片目录验收，也没有据此证明请求审计、错误映射、保存等价或进度时序。

首次组合运行的 Ribbon 插图收到 `RPC_E_CALL_REJECTED`，回执保留为失败。
增加取证堆栈后，单独重跑 Ribbon 成功；产品代码未修改，不能声明该间歇失败已修复。
两轮 finally 均成功卸载，并按快照恢复本轮变动的十二个设置键及临时自动化配置；
相关注册和完整用户设置树与执行前一致，未遗留 Word 进程。
证据 `batch-entry-*.json`、`batch-ribbon-retry-*.json`、`installed-entry-evaluation.json`；
复核脚本 `evaluate-installed-entries.py`。

对应纯期望层及进程清理合同 **43/0/0**，证据 `entry-numbering-pure.xml`。
两个含中文的 E2E 源文件经严格 UTF-8 字节解码及 Git 原始 blob 比对：
BOM 状态保持，全部非 ASCII 字符序列未变；证据 `source-encoding.json`。

## Task15 只读文档修正与当前候选

真实只读文档探针发现：Word 允许在只读文档内存对象上修改自定义属性，
原设置存储因此返回成功并计入 DocumentWrites=1，不能证明对原文件持久化。
修正前回执 `settings-write-failure-ui-before-fix.json` 保留该事实。
提交 `6620d20` 在唯一文档写入者中先检查 `Document.ReadOnly`，
只读或只读状态读取失败均沿现有 SettingsWriteException 通道反馈，禁止访问属性后伪成功。
两条回归实际 RED（2 失败）→ GREEN，设置相关定向 16/0/0。
当前完整默认 xUnit 连续两次均为 **932/0/16，共 948**。
证据 `readonly-document-red.trx`、`readonly-document-green.trx`、`readonly-full-first.trx`、`readonly-full-second.trx`。

**当前产品候选已更新**：同一隔离目录中的新 Release DLL 对应上述只读修正，
SHA256 `2151178B37A4E5B24EADC42403C2F9178DBF45E7131B7ECFADD4F54F5EF90D1F`。
此前 `1D8DF99D...` 的旧 DLL 原字节保存在 `%TEMP%/wordtools-e7a69a5-acceptance.dll`。
本报告前面按旧哈希记录的安装、编号及三入口证据是历史候选证据，
没有自动扩大为新候选的完整真实签收。

新候选已通过实际只读 HKCU 句柄、实际只读 Word 文档的窗体点击：
使用生产 store、service、form 及默认 MessageBox，真正显示“保存失败”，
分别指出 LastImageHeightCM、ReadOnly；拒绝的作用域写入计数为 0，
另一作用域的成功写入保留原有部分成功语义。文档失败没有注入假异常。
临时文档及隔离测试键均已清理；证据 `settings-write-failure-ui.json`、`SettingsFailureUiProbe.cs`。
同一新候选再跑设置正常保存重开 **9/9**、离线请求构造 **41/41**；
证据 `real-settings.json`、`request-builders-readonly-candidate.json`。
Task15 设置往返条目在 Word x64 的上述范围内通过，整体治理仍 IN_PROGRESS。

提交 `c716f1f` 为批插 E2E 增加显式最终状态保存重开，发生在恢复及单次 Undo 之后，
与原先的 Undo 前保存钩子分开。新候选 AC-B03、AC-B06、AC-CONT-CANCEL、
AC-CONT-DESC-DEFAULT-ROLLBACK **4/4** 通过，保存后只读重开的现有语义快照哈希一致，
原有批插期望层亦通过。分别证明单次撤销后的状态、普通取消保留已完成图片、
接续取消回滚及描述写失败回滚的持久化。随机临时文件已清理。
证据 `recovery-final-state-reopen.json`、`recovery-reopen-evaluation.json`、`evaluate-recovery-reopen.py`。
设置脚本退出时 Word 曾仍在退出，随后矩阵预检拒绝启动；
确认进程消失后才执行矩阵，保留 `recovery-reopen-preflight-word-exiting.json`。
这些批插恢复证据不替代编号特有取消/恢复或物理 Esc，完整三入口审计与保存等价仍待验。

## Task15 当前候选编号边界闭合

本节全部真实宿主回执使用当前产品 SHA256 `2151178B37A4E5B24EADC42403C2F9178DBF45E7131B7ECFADD4F54F5EF90D1F`，没有修改生产 DLL。
六项原编号矩阵、两项上下文保护、六项特征集七变体均通过，原有 pytest 期望层独立核验。
七个特征变体实际保存后只读重开，逐格文本、编号、列表值、SEQ、图片数及可读性一致。
证据 `numbering-current-AC-*.json`、`numbering-current-evaluation.json`；使用预构建 SDK 测试程序及 SkipBuild，不代替 Task14 的完整 pytest integration 构建闸门。

新增真实编号恢复探针，仅扩展测试工程：执行前取消及写一项后取消各覆盖 ScreenUpdating=true/false。
前者计数 0/0 且逐格不变；后者计数 1/1，保留已完成项并停止后续项。
部分状态保存重开、真正单次 Undo 恢复后保存重开、继续完成后保存重开全部通过。
取消来自生产 NumberingRefreshCommand 的 Func<bool> 操作边界，不冒充物理 Esc 或 Ribbon 取消按钮。
真实合并单元格造成部分失败，两个变体均为尝试 2、成功 1、失败 1，ScreenUpdating 恢复。
单次 Undo 恢复基线，部分状态和恢复状态保存重开一致；显式拆分临时夹具合并格后重试并持久化成功。
该操作证明失败后的恢复与再次执行，不表示产品会自动修复合并格。
上述六变体由独立脚本核验预期编号、文本、图片数、计数及恢复回执，证据 `numbering-recovery-evaluation.json`。
首次取消探针误将 Word 重开前 ScreenUpdating 作为下一次执行基准，失败回执 `numbering-cancel-reopen-baseline-failure.json` 保留。
已改为每次执行前设置并核验对应初始状态，不把验收脚本基准错误当产品修复。

当前候选已安装 COM 和真实 Ribbon 编号入口亦通过原有独立期望层。
正式 Core 注册、Registry64 核验、入口运行、卸载后完整注册/偏好快照完全相等，Word 已退出。
新前缀 `numbering-current-entry-` 保留旧候选回执；正式用户设置无新增改动。
源码严格 UTF-8/BOM/原有非 ASCII 序列核验通过，新探针为 ASCII；测试工程 Release 构建通过。
构建 NU1900（漏洞服务不可达）保留，不视为依赖安全验证。
Task15 步骤3在 Word x64 的上述范围 ACCEPTED；物理 Esc、三入口插图审计/错误映射/保存等价、真实 x86 及完整治理仍未完成。

## Task15 当前候选三入口保存等价

本节仍使用当前 `2151178B...` 产品 DLL，仅扩展 BatchInsertUIE2E 的显式保存取证钩子。
同四张仓库图片、同一参数经实际自动化、窗体及真实 Ribbon 入口执行，三者均为 4 图、12 行、2 列。
各自保存随机临时文档、关闭原文档、只读重开后，完整采集快照与保存前完全相等，三入口的保存后快照亦完全相等。
快照覆盖正文文本、全部表格逐格行列/宽度/文本、行内图片尺寸和类型、段落对齐/列表类型和值、域代码和结果。
不声称 DOCX 二进制相同，也不覆盖所有任意格式属性；本例为相同参数、相同夹具的真实语义保存等价。
生产 DLL 没有改动；最终测试构建增加保存探针失败时置 pass=false 的保护，并定向再验一次自动化入口，快照仍一致。
证据 `batch-current-reopen-*.json`、`batch-current-reopen-final-*.json`、`entry-persistence-evaluation.json`。
正式 Core 的两次安装/入口执行/卸载闭环均恢复完整注册与偏好快照，临时配置亦按原字节恢复。
Word 已退出，专属随机临时文档无残留；严格 UTF-8/BOM/既有非 ASCII 序列核验通过，测试 Release 构建通过。
NU1900 服务不可达仍保留。进度标志存在原有推断逻辑，不扩大为真实进度窗口时序验收。
历史候选的首次 Ribbon 调用拒绝继续保留；本轮成功不表示该间歇问题已修复。
步骤2仍未完成：生产请求审计和三入口错误映射尚待验。物理 Esc、真实 x86、完整 Task14/15 闸门与最终签收仍待完成。

## Task15 三入口列数冲突取证

本轮产品 DLL 仍为 `2151178B...`，只扩展既有 E2E 和验收脚本。
窗体及真实 Ribbon 执行同一 AC-UI-COLUMN-MISMATCH：实际提示正文相同，包含原因、未修改声明与调整后重试指引；
正文操作按钮均只有“确定”，没有继续入口，未观察到风险确认框。
表格行列、零图片和既有语义指纹保持不变，实际保存关闭后只读重开快照一致，两入口保存后快照亦相等。
原有窗体期望层保持不变并通过；Ribbon 模式单独核验真实点击与同等提示/文档字段，不伪改回执模式来套用窗体断言。
证据 `batch-current-mismatch-ui-*.json`、`entry-mismatch-evaluation.json`。

正式自动化入口首次按提示窗口取证返回失败，回执 `batch-current-mismatch-automation.json` 保留。
源码核对表明 ExecuteFromAutomationConfig 使用 CreateHeadless，通知服务是内部 CapturingNotificationService；
公开自动化方法返回 void，没有暴露该捕获器。实际调用返回，文档指纹和保存重开状态未变，未观察到提示窗口。
这与 headless 设计一致，但现有回执不能证明内部错误原文，更不能声称三入口错误映射全部通过。
失败及两项 UI 验收的正式安装/卸载闭环均恢复完整注册与设置快照；Word 已退出，专属临时文档无残留。
测试 Release 构建及严格 UTF-8/BOM/既有中文序列核验通过；NU1900 服务不可达仍保留。
步骤2继续未完成：真实请求审计、自动化内部错误反馈证据以及其他错误类别仍待补齐，整体 IN_PROGRESS。

## Task15 OS Esc 按键状态路径

新增独立 PhysicalEscE2E 测试工程，引用当前已提交产品 DLL，生产代码未改。
在自有 Word 窗口核验焦点后发送 OS Esc 按下/释放事件，使用真实 PhysicalEscapeCancellationSignal；
进度替身的 IsCancelled 恒为 false，不用模拟取消标志替代按键状态。
普通与接续模式分别覆盖 ScreenUpdating=true/false，最终探针连续两次均为四变体通过，
实际加载 DLL 的 SHA256 与当前 `2151178B...` 候选一致；此前另一次四变体成功亦保留。
普通模式保留完成的 1 张图片；接续模式实际回滚到包括正文/表格/图片尺寸/对齐/列表/域的完整采集基线，
生产审计记录实际写入及相应回滚，生产通知捕获到取消警告。风险确认使用明确记录的测试替身，不冒充真实风险对话框。
各变体释放 Esc、恢复 ScreenUpdating，最终状态保存关闭后只读重开快照一致。
独立期望脚本检查按键状态、计数、警告、审计、基线与保存回执；证据 `os-escape-evaluation.json`、`os-escape*.json`。

初始三个失败回执均保留。前两个缺少按键/执行计数，不能确定根因；第三个诊断证实回调一次、未发送按键、4 图全部插入，
随后核对代码发现焦点保护阻止发送，进度异常被生产状态报告器捕获。只调整测试窗口激活和诊断，未声称修复产品取消问题。
Word 尚未退出时重复探针被预检拦截，`os-escape-repeat-preflight.json` 保留；等待进程自行退出后才复验，没有结束未知 Word 进程。
最终 Word 已退出、专属随机临时文档无残留；测试 Release 构建通过，新增源文件为严格 ASCII/UTF-8，NU1900 仍保留。
本证据证明 OS 按键状态进入真实生产取消执行路径，不等于人手硬件按键，也不覆盖已注册 Ribbon/真实进度窗的键盘路由。
完整请求审计、自动化错误收据、其他错误类别、完整集成/x86 矩阵和整体签收仍未完成。

本轮严格 UTF-8/BOM 核验及原始 Git blob 对比通过；仅文档写入者新增了明确记录的中文提示，
原有非 ASCII 字符序列保持。证据 `source-encoding.json`、`verify-source-encoding.py`。

## Task14 完整测试总闸门补齐

2026-10-02：完整纯测试 481 通过、0 失败、3 个外部图片目录缺失跳过；完整 `integration and not ui_integration` 40 通过、0 失败、2 跳过。
两项集成跳过分别为未注册 COM 编号与非管理员 Live 注册，Task15 的单独正式安装闭环仍独立取证，不改写 pytest 结果。
实际 SDK 构建合同 4/4；所有矩阵保持实际产品/E2E 重建，未用 SkipBuild 替代。原 VS MSBuild 路径缺失，使用离线引用覆盖，NU1900 保留。
主工作树重建 DLL SHA256 `A059378027164F2DA365FB1ADE100A4F594725A401582D2C9BD73569D5C9B5D6` 与隔离宿主候选 `2151178B...` 分列，不主张二进制相同。
两次修正后默认 xUnit 932/0/16、架构 56/0/0 的证据已复核；本轮没有修改产品源代码。
证据位于 `reports/task14-20261002/pytest-pure-sdk.xml`、`pytest-integration-sdk.xml`、`matrix-sdk-build-all.xml`、`sdk-matrix-real-numbering.json`。
Task14 总闸门执行完成；三入口请求/错误审计、真实 x86、最终报告及整体签收继续保持未完成。

## Task15 三入口基准日志与错误原文补齐

当前隔离产品 DLL 哈希仍为 `2151178B...`。新增 E2E 在专属随机目录中复制原模板，启用既有日志，采集每例恰好一条生产 CSV；没有新增产品接口或修改生产执行行为。
同四图成功案例的三入口分别通过原独立期望层，十个直接观察请求字段和十个结果字段完全相同，保存/关闭/只读重开前后一致，三入口保存快照相同。
直接观察的请求字段是运行模式、来源、总图数、描述开关、文件名/文件夹名描述、自动编号、编号对齐/位置和每行图数。
CSV 不记录高度、原生编号开关、接续标志、完整选中文件顺序；不把这些字段描述为已直接捕获，也不声称完整请求对象序列化。

列数冲突案例的三入口日志均为 Rejected、reject-mismatch、零写入，错误原文完全一致；窗体/Ribbon 的实际提示包含同一原文，单一“确定”按钮且没有继续入口。
三入口文档语义指纹保持不变，保存重开快照相同。headless 自动化无窗口，其原有窗口期望回执保持 false，独立日志/文档核验为 true，不修改原窗体期望层。
证据 `entry-benchmark-evaluation.json`、`entry-benchmark-mismatch-evaluation.json`、`batch-current-benchmark-final-*.json`、`batch-current-benchmark-mismatch-*.json`。

首次测试只启用基准日志，被既有“详细日志关闭则基准日志关闭”规则拒绝；失败回执 `batch-current-benchmark-automation.json` 保留。
随后仅改为同时启用两项，生产代码未变。四次正式 Core 安装/卸载后完整注册与偏好快照完全恢复，运行时日志开关恢复，临时目录无残留，Word 已退出。
实际 E2E Release 构建成功，初次引用编译错误也仅修正为仓库既有动态 COM 模式；严格 UTF-8/BOM/既有中文序列核验通过。NU1900 保留，不声明联网依赖验证。
三入口步骤在本机 Word x64 的同参数成功/列数冲突范围 ACCEPTED；其他错误类别、完整请求对象序列化与任意输入不在本例证据范围内。
真实 x86 注册、最终治理报告和整体签收继续未完成。
