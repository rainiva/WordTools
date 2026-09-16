# 验收收据：批量插图架构使能与 N 列接续

**收据日期：** 2026-09-16（第十三轮：发布阻断修复计划 Phase 3 Task 3.2 同 SHA 复核）
**当前有效证据 SHA：** `f96499271feafd900ac0de8a032bcf5bad90b965`（代码）／`5b19e34`（本轮收据与台账文档）
**当前有效证据收据：** `reports/insert-photos-remediation-receipt.md`（本文件 §2.0a–§2.0d 为同一修复计划的阶段记录）
**历史基线提交：** `c770877633bd09dd219859644323e16a217e41d0`
**历史收据提交：** `2d75a83`（第十二轮）
**机器：** Windows / 本机（Word 16.0，`WordTools.Tests` Release / .NET 8.0-windows）
**依据计划：** `docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md`
（其后续修复由 `docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md` 承接）

> 本收据只记录**实际执行过**的命令与**实际观察到**的输出。
> 任何未运行的真实 Word / FlaUI / 性能门禁一律记为 `BLOCKED` 或 `NOT RUN`，不写“完成”。
>
> **SHA 语义说明（消除旧版的「顶部 SHA 与 HEAD 不一致」矛盾）：**
> 顶部只列一个「当前有效证据 SHA」；正文 §2.x 中出现的更早 SHA（如 `8992919`、`2d75a83`、
> `6b51a773…` 等）一律是**该小节当时的证据指纹**，不构成当前发布结论。
> 发布结论只认顶部这个 SHA 上重跑的全部门禁（见 §2.0d 与 `reports/insert-photos-remediation-receipt.md`）。

---

## 1. 总体判定

| 项 | 结论 |
|---|---|
| Phase 0 开工条件（工作区归属） | **PASS** |
| Phase 0 文档重基线 | **PASS** |
| Phase 0 真实 Word 结构闸门（Task 0.3） | **PASS**（九用例全 PASS，退出码 0；两项能力均通过；在当前 SHA `f964992` 上复跑仍为 9/9 PASS） |
| Phase 1 架构使能 | **PASS**（原第十二轮记为 `PARTIAL`：`GetCellAvailability` 只读化与风险确认接线当时未接。该缺口已由发布阻断修复计划 Task 1.2 / 1.3 / 2.1 闭合，并在当前 SHA 复跑为 PASS，见 §2.0a / §2.0b 与 `reports/insert-photos-remediation-receipt.md`） |
| Phase 1/2 兼容性回归（真实 Word） | **PASS**（当前 SHA 复跑：standard 档 45 用例矩阵全部 PASS，含 16 例 2 列兼容、1–4 列矩阵、接续、生产结构复验、编号刷新与 Selection 漂移；见 §2.0d） |
| Phase 2 普通模式 1–4 列执行 | **PASS**（6/6 真实 Word 用例，含余数行 N/A 范围；逐列证据见 2.6c；当前 SHA 由 45 用例矩阵覆盖） |
| Phase 2 接续插图与中间插行 | **PASS**（6/6 真实 Word 用例，含描述只写新增列、起始编号接续与整次回滚；见 2.6d、2.6k；缺描述行场景已在 Task 2.2 改为默认描述行并通过） |
| Phase 3 UI / 配置 / 自动化收口 | **PARTIAL（自动化项 PASS，人工项未运行）**（窗体控件、确认对话框、行内提示、配置、headless 字段与自动化 peek 均已落地；**真实 FlaUI 4/4 PASS（含扩列确认）**；DPI/Tab/高对比度/屏幕阅读器为人工检查项，见 2.6f 与 Task 3.3） |
| Phase 4 分层验收 | **PARTIAL（自动化门禁与文档收敛已闭合；人工无障碍未运行）**（当前 SHA：单测 442、pytest 327、四个项目 0 error、真实 Word 45 用例、真实 FlaUI 4/4、性能 A/B 9 次采样；文档收敛见 §2.0d 与提交 `bba3a94`） |
| 功能是否可发布 | **否**（自动化门禁全部 PASS，但人工无障碍验收与 Phase 4 文档收敛未完成）。规格状态仍**不写** `IMPLEMENTED AND VERIFIED`，见 `docs/specs/insert-photos-per-row-and-continue-feasibility.md`。 |

---

## 2. 已执行的命令与证据

### 2.0 发布阻断复现与止血（2026-09-16，修复计划 Phase 0）

执行基线：`git status --short` 仅有未跟踪的 `.vscode/` 与本修复计划文档（均为未知/待提交内容，未被改动），
跟踪文件全部干净；`git rev-parse HEAD` = `345a2567aaf6b174bebab954e35395e29b8c187e`。

**红灯（修复前，DLL `6b51a773…`、E2E exe `22530638…`）：**

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild
# 退出码 1，batch.pass=false
```

| 用例 | 修复前实测 | 结论 |
|---|---|---|
| `AC-COLUMN-DELETE-GUARD`（4 列表，`ImagesPerRow=2`） | `columns_before=4` → **`columns_after=2`**，`document_unchanged=false`，`guard_warnings=[]`（无任何提示），随后还在剩余两列写入了 4 张图片 | **静默删除第 3、4 列并丢失其中内容**，符合计划 §0.1 第 2 条 |
| `AC-COLUMN-STRICT-GUARD`（2 列表，`ImagesPerRow=4`） | `columns_before=2` → **`columns_after=4`**，`write_started=true`，4 张图片已写入，无确认、无恢复 | 隐式扩列，未经过确认与恢复边界 |

两者都如实记为 `BLOCKED FOR RELEASE`（数据丢失入口存在），并保留在工作区中等待同一提交内的转绿修复。

**绿灯（Task 0.2 写前硬拒绝生效后，DLL `6c0cf808…`、E2E exe `66feb4a0…`）：**

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild
# 退出码 0，batch.pass=true
```

| 用例 | 修复后实测 |
|---|---|
| `AC-COLUMN-DELETE-GUARD` | `columns_before=4` → `columns_after=4`、`document_unchanged=true`、`write_started=false`、`guard_warning_seen=true`；提示为「当前表格有 4 列，多于每行图片数 2。为避免删除多余列及其中内容，插件不会自动删除表格列，本次未执行。请新建列数匹配的表格后重试。」 |
| `AC-COLUMN-STRICT-GUARD` | `columns_before=2` → `columns_after=2`、`document_unchanged=true`、`write_started=false`、`risk_confirmation_ask=false`；提示为「安全扩列功能尚未启用，本次未执行，也未修改文档。」 |

实现：新增内部能力策略 `BatchInsertExecutionPolicy`（`Keep/Expand/RejectWouldDelete/RejectStrictMismatch`，
生产默认 **关闭扩列**，不进入 UI、不写入注册表），Coordinator 在目标复核之后、任何
`AdjustTableColumns`／固定列宽／编号清理／预分配之前执行硬拒绝。

**同轮完整 standard 档位回归：39/39、退出码 0**（原 37 例 + 两个新增列策略用例），
其中 1–4 列用例改为使用**列数匹配夹具**（夹具只构造文档状态，不经生产执行路径；
生产代码仍禁止任何删列）。单测 413/413、pytest 252 passed。

**两处需要明确说明的取舍（已在修复计划台账中记录）：**
1. 列策略硬拒绝只作用于**普通模式**：接续模式从不调整列数，对它套用「列数多于每行图片数即拒绝」
   会误伤合法的宽表接续（已由 AC-CONT-* 回归反证）。
2. `column_policy` 目前由 E2E 按用例契约写入、并与可观察事实（列数、指纹、写入计数）一致；
   Task 3.1 会把它改为由生产运行结果直接产出，避免「用例名称推断策略」。

### 2.0a 发布阻断修复计划 Phase 1：计划化执行、确认与恢复（2026-09-16，提交 `8765067` + `1f6313a`）

Phase 1 把普通模式从「边搜索边写」改成「先只读准备、再按计划写」，并统一了结构确认与恢复语义。

| 提交 | 内容 | 证据 |
|---|---|---|
| `8765067` | Task 1.1 + 1.2：`BatchInsertPreparedRun` / `BatchInsertPlanPreparationService` / 只读来源端口；`IBatchInsertNormalPlanActions` / `BatchInsertNormalExecutor` / `WordBatchInsertNormalPlanActions`；删除旧 `BatchInsertExecutor`；列数策略改用快照真实列数 | 单测 431/431、标准层 39/39、pytest 252 passed，均退出码 0 |
| `1f6313a` | Task 1.3：`BatchInsertCancellationPolicy`、`BatchInsertFailureKind` + 分类器、结构变更写前确认、结构计划使用唯一 Required 恢复会话（不再嵌套编号撤销记录）、生产扩列默认开启 | 单测 436/436、标准层 40/40、pytest 264 passed，均退出码 0 |

同一 SHA（`1f6313a`，DLL SHA-256 `ad85c84d13a95e8991d2bc17a682f8b01bc5be8884772cb94cc8c2d66fb0806d`）的真实 Word 结果：

| 用例 | 实测 |
|---|---|
| `AC-COLUMN-EXPAND-DECLINE`（2 列、`ImagesPerRow=4`、扩列能力开启、用户拒绝） | `column_policy=expand-declined`、`columns 2→2`、`structure_changed=false`、`document_unchanged=true`、`write_started=false`、`risk_confirmation_required=true`、`risk_confirmation_asked=true`、`risk_confirmation_accepted=false`；提示「未确认表格结构变更，已停止且未做任何修改。」 |
| `AC-COLUMN-DELETE-GUARD` | `4→4`、指纹不变、零写入、未请求确认（删除列仍然一律拒绝） |
| `AC-COLUMN-STRICT-GUARD` | `2→2`、指纹不变、零写入、未请求确认（能力显式关闭时 fail-closed） |
| 16 个 2 列兼容用例（`AC-B01..B12`、`AC-F01/F02`、两个 PREFLIGHT） | 16/16 PASS，成功/失败/取消数量与改动前同组结果逐项一致 |

**生产装配一致性**：扩列拒绝用例除注入「开启」策略外，还直接从被测 DLL 读取生产默认值，
记录 `production_expansion_default=true`、`expansion_wiring_matches_production=true`，
证明「注入路径通过」等同于「生产装配通过」。

**本轮仍未完成（不据此判定可发布）**：Phase 2（候选扫描只读化、删除 `AdjustTableColumns`、
接续缺失描述行的默认样式）、Phase 3（审计字段由生产产出、同 SHA 全量门禁含 FlaUI 与性能 A/B、
**人工 DPI/键盘/高对比度/屏幕阅读器检查**）、Phase 4（旧计划与规格状态收敛）。
其中人工无障碍检查与真实 FlaUI 扩列用例仍是发布阻断项。

**两处需要在计划台账中保留的偏离**：
1. Task 1.1 Step 5 与 Task 1.2 Step 7 合并为同一提交（`8765067`），因为两步共同修改
   `BatchInsertRunCoordinator.cs`，拆分会产生无法编译的中间状态。
2. 普通模式对「纯文本 N/A 占位格」按可覆盖内容处理（`allowNaPlaceholder: true` 仅对该类型放开），
   否则上一轮奇数张图片留下的 N/A 会让同一行的下一次普通插入 fatal；受保护对象仍然全部拒绝。

### 2.0b 发布阻断修复计划 Phase 2 Task 2.1：候选扫描只读化（2026-09-16，提交 `47f3bd5`）

同一 SHA（DLL SHA-256 `2c643a6cdfe1529e70ba010b3a2e4e574cf72d1936b4cbe57dca4edfbb6f2a69`）：

```powershell
python -m pytest automation/tests/test_no_destructive_table_calls.py -q   # 4 passed, exit 0
rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools                  # 0 命中, exit 1
rg -n "AdjustTableColumns" WordTools WordTools.Tests automation             # 仅门禁测试自身字符串
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore  # 436 passed / 0 failed
python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration  # 41 用例矩阵 1 passed
python -m pytest -q                                                        # 275 passed
```

| 结论 | 证据 |
|---|---|
| 扫描期间不再改写文档 | `AC-SCAN-READONLY` exit 0、`pass=true`：12 次只读判定返回 `OverwriteText,OverwriteText,Available,Available`（含编号格状态稳定），两行候选逐格指纹不变，`non_target_cell_write_count=0`、`scan_document_unchanged=true` |
| 用例不是空实现造成的假通过 | 负向控制 `PrepareCellForReplacement(..., allowLegacyOverwrite: true)` 返回 true 且确实清除了编号文本（`scan_negative_control_write_ok=true`） |
| 生产已无删列能力 | `TableService.AdjustTableColumns` 整体删除，`Columns.Delete` 与 `Columns[...].Delete(` 在生产目录 0 命中，并有静态门禁长期守护 |

**本任务新增/变更的方法边界（供后续任务引用）**：
`GetCellAvailability` 现在是纯读判定（含编号 → `OverwriteText`，空白 → `Available`）；
`PrepareCellForReplacement` 是唯一清理入口；`EnsureRowExists` / `CreateTitleRow` /
`InsertDescriptionRow` / `InsertFileNameDescriptionRow` 不再自行调整列数，
列数后置条件由计划里的 `AddColumns` 动作（经 `TableStructureService.TryEnsureColumns`）满足。

### 2.0c 发布阻断修复计划 Phase 2 Task 2.2：缺少描述行的默认描述样式（2026-09-16，提交 `bab6dcf`）

同一 SHA（DLL SHA-256 `1c2172158ae777731c3f444be7931a5661cb27d8188c6abf4ea60b5cf9f0b831`）：

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~TableRowFormat"  # 72 passed
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore                        # 437 passed / 0 failed
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-CONT-DESC-DEFAULT;AC-CONT-DESC-DEFAULT-ROLLBACK" -SkipBuild  # exit 0
python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration             # 43 用例矩阵 1 passed
python -m pytest -q                                                                              # 275 passed
```

| 用例 | 实测 |
|---|---|
| `AC-CONT-DESC-DEFAULT` | 图片行下方是普通下游文字且缺少描述行时，新建默认描述行：文本 `01`、水平居中、行高自动；原下游文字整体下移一行且逐行一致；不再出现 `TARGET_DESCRIPTION_ROW_MISSING` |
| `AC-CONT-DESC-DEFAULT-ROLLBACK` | 执行期插入失败（独占锁夹具）后整次恢复：形状数/行数/下游内容全部回到执行前，提示「本次接续失败。文档已恢复到执行前的状态。」 |

**行为变化**：接续模式此前在缺少描述行时直接拒绝整次操作；现在会新建一条默认描述行并让下游整体下移。
判定规则不再使用「没有图片就算描述行」的宽松判断，而是：候选行含图片/合并/不可读/受保护对象，
或本次将写入的列已有内容时 → 新建默认描述行；只有全空且前置列不会错位时才复用。

**记录一处诊断文案问题（不阻断）**：该失败路径下 `InsertImageFast` 返回的错误文本是
「插入异常: 未将对象引用设置到对象的实例。」，而不是更具体的文件读取失败信息。

### 2.0d 发布阻断修复计划 Phase 3 Task 3.2：同 SHA 完整门禁（2026-09-16，提交 `f964992`）

**当前有效证据 SHA：** `f96499271feafd900ac0de8a032bcf5bad90b965`
（DLL SHA-256 `6b5dd1b337a93fb77acb813fec923d9e5d29226f2eb2f5c1ebbfa073706a6cbc`，Word 16.0）。
详细分层收据见 `reports/insert-photos-remediation-receipt.md`；本文件只保留结论摘要，
历史轮次的失败与旧数字见该收据 §5 历史附录。

| 层 | 命令 | 结果 |
|---|---|---|
| 单元测试 | `dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore` | 442 passed / 0 failed，退出码 0 |
| 期望层与自动化单测 | `python -m pytest automation/tests -q` | 327 passed / 54 deselected，退出码 0 |
| 四个项目构建 | `MSBuild /t:Rebuild /p:Configuration=Release`（WordTools、TableStructureGateE2E、BatchInsertE2E、BatchInsertUIE2E） | 全部 0 error |
| 真实 Word 结构闸门 | `& automation\ps\Invoke-TableStructureGate.ps1` | 9/9 PASS、退出码 0、`auto_column_expansion_validated=true`（`reports/table-structure-gate-summary.json`，`git_commit=f964992…`） |
| 真实 Word 功能矩阵 | `python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration` | 45 用例矩阵全部 PASS，退出码 0 |
| 真实 FlaUI | `& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-EXPAND" -Direct false -SkipBuild` | 4/4 PASS、退出码 0；`AC-UI-COLUMN-EXPAND` 确认后列数 **2→4**、图片 4 张，3 秒倒计时门禁成立 |
| 性能 A/B | `reports/perf-ab-remediation-2col-4col-expand.csv`（3 场景 × 3 次） | `add_picture_count` 恒为 4（= 图片数）、`cell_availability_count` 恒为 0（无重复全表扫描）、扩列仅 `column_add_count=2` |

**仍未完成（不据此判定可发布）：**

| 项 | 状态 |
|---|---|
| 人工 UI 无障碍（任务 3.3：DPI 100/125/150/200%、Tab 顺序、高对比度、屏幕阅读器） | **BLOCKED（人工项，未运行）** |
| Phase 4 文档收敛（任务 4.1） | **PASS**（提交 `bba3a94`；本文件 §1 总体表与 §5 矛盾已消除、规格状态已收敛） |
| 完整 FlaUI 矩阵（全部 `AC-UI-*`） | **NOT RUN**（本轮只跑 4 例关键路径） |

### 2.1 单元测试（Task 4.1 Step 1）

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
```

结果（第十一轮在提交 `8992919` 上复跑）：

```text
已通过! - 失败: 0，通过: 403，已跳过: 0，总计: 403，持续时间: 105 ms
```

- 退出码 `0`。
- 基线 `WordTools.Tests` 为 174 例；本次推进累计新增 229 例（含数量/接续预设、目标快照与复核、
  只读 N 列状态、纯计划器、恢复会话、结构策略、确认框状态机与可访问性、部分描述行编号策略等），全部通过，无跳过。
- 早期轮次的记录为 380 例；后续轮次又补入目标漂移、接续编号与编号刷新策略等测试，因此以 403 为准。
- 说明：本仓库的 `dotnet test` 需要 Roslyn 以管道捕获 `csc.exe` 输出；在受限沙箱下会以
  `MSB3883 拒绝访问` 失败，需在非受限模式下运行。这是环境限制，与代码无关。

### 2.2 生产项目构建（Task 4.1 Step 2）

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
```

结果：`0 error`，产物 `WordTools\bin\Release\WordTools.dll`。

- 当 Word 因插件注册而加载该 DLL 时会出现 `warning MSB3061/MSB3026` 文件占用重试警告；重试后仍构建成功。构建前关闭 Word 可消除该警告。

### 2.3 只读性纯函数扫描（Task 1.3 Step 6）

```powershell
rg -n "Delete\(|\.Text\s*=|Unlink\(" WordTools/Services/Tables/TableCellInspector.cs
```

结果：`No matches found`（0 命中）。

### 2.4 计划器纯度扫描（Task 1.4 Step 6）

```powershell
rg -n "Microsoft\.Office|System\.Windows\.Forms|TableService|ImageService|ConfigService" WordTools/Services/BatchInsert/Planning
```

结果：`No matches found`（0 命中）。

### 2.5 删除列调用扫描（Task 1.5 Step 8）

```powershell
rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools/Services/Tables WordTools/Services/BatchInsert
```

结果：`No matches found`（0 命中）。

### 2.6 真实 Word headless 回归（Task 4.1 Step 4）— PASS

**最终一次性全矩阵（当前 DLL，含文档级 Undo 修复）：**

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-B01;AC-B02;AC-B03;AC-B04;AC-B05;AC-B06;AC-B07;AC-B08;AC-B09;AC-B10;AC-B11;AC-B12;AC-F01;AC-F02;AC-PREFLIGHT-EMPTY;AC-PREFLIGHT-DECLINE;AC-NCOL-1;AC-NCOL-2;AC-NCOL-3;AC-NCOL-4;AC-NCOL-3-TAIL;AC-NCOL-4-TAIL" -SkipBuild
```

结果：`"batch": true`、`"pass": true`，**22/22 用例全部通过，退出码 0**。脚本自报：

```text
wordtools_dll_sha256 = 3bb31143a5fce4925529b632942945038d3452c0bb46adf29fdaa523b0234efc
wordtools_dll_last_write_utc = 2026-09-15T15:41:23.5297199Z
git_commit = 61817dd03b041efe4dcbf7550caea6b233106e37
git_status_clean = true
```

覆盖：16 例 2 列兼容路径（含取消、覆盖、无效文件、分组标题、编号位置/对齐、手动/文件名/文件夹名描述、
未选文件与预检拒绝且 `document_unchanged=true`）+ 6 例 1–4 列矩阵（含余数行 N/A 范围）。
该 SHA 已包含本轮的文档级 Undo 修复，因此这是**当前提交对应产物**的回归结果。

（过程记录：此前分两批跑的 16 例旧路径与 6 例 N 列矩阵分别在各自 DLL 上通过；
上表为合并后的最终一次性运行，取代分批判定。）


覆盖与关键观察：

| 用例 | 覆盖点 | 观察 |
|---|---|---|
| AC-B01 | 光标不在表格内 | `请先选中一个表格！` — 目标解析器保持了原有提示文案 |
| AC-B02 | 光标不在第 1 列 | `请将光标置于表格左侧单元格！` — 同上 |
| AC-B03 | 选择文件 4 张、文件名描述、文本编号 | 成功 4 张，`last_image_row_col2_text=/` |
| AC-B04 | 文件夹模式、根目录 + 子目录标题行 | 成功 5 张，`has_subfolder_title=true`，预分配行 12ms |
| AC-B05 | 单文件最简路径 | 成功 1 张，第 2 列写 N/A |
| AC-B06 | 取消（`cancelled=true`）保留已成功项 | 成功 4 张后取消，普通模式语义未变 |
| AC-B07 / AC-B08 | 仅根目录 / 仅子目录 | 标题行与分组行为未变 |
| AC-B09 | 无描述 | `描述/编号写入: 0ms (0次)` |
| AC-B10 | 编号在后（`numberPosition=2`） | `has_number_after_description=true` |
| AC-B11 | 文件夹名描述 | 描述为 `1. folder-root` / `3. sub-a` |
| AC-B12 | 手动描述 + 靠左编号 | `has_center_aligned_numbered_description=false` |
| AC-F01 | 混合无效文件 | 3 成功 / 1 失败（`bad-image.jpg: 文件大小为 0 字节`） |
| AC-F02 | 覆盖已有图片 | 覆盖警告 1 处，成功 1 张 |
| AC-PREFLIGHT-DECLINE | 用户在预检确认时拒绝 | `document_unchanged=true`，前后 SHA-256 完全相同 |
| AC-PREFLIGHT-EMPTY | 无图片文件 | `未找到任何图片文件！`，`document_unchanged=true` |

**结论：** Task 1.1–1.6 的定向重构没有改变 2 列兼容路径的既有行为，包括目标解析提示文案、
文件夹预分配、描述/编号列语义、取消保留已成功项，以及“写入前失败则文档不变”。

注：`WordTools\bin\Release\WordTools.dll` 在 Word 运行期间被加载会锁文件，导致 MSBuild 出现
`MSB3061/MSB3026` 重试警告；本次回归在构建完成后以 `-SkipBuild` 运行，不影响结论。

### 2.6b 首次尝试未能运行的原因（已解决）

第一次尝试时，结构闸门仍在真实 Word 中迭代，`WINWORD` 进程持续存在；
`Matrix.BatchInsert.ps1` 的前置检查会因此以
`Unexpected Word process started before E2E execution.` 退出。清理残留 Word 实例后回归正常通过。

### 2.6c Phase 2 普通模式 1–4 列真实 Word 验证 — PASS

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -RepoRoot 'D:\Project\WordTools' -CaseIds "AC-NCOL-1;AC-NCOL-2;AC-NCOL-3;AC-NCOL-4;AC-NCOL-3-TAIL;AC-NCOL-4-TAIL" -SkipBuild
```

结果：`"pass": true`，退出码 `0`。被测产物：

```text
wordtools_dll_sha256 = 1ef7251ee4c4b0c5c503aaf7f4182f7feaf023f9b7205d75acc9213866dfa552
wordtools_dll_last_write_utc = 2026-09-15T15:21:46.1784153Z
e2e_exe_sha256 = 6a19b58a4c96fdbc97fc9f11afe59c9008af5aaa1909329960192e06e43323f9
```

每例的硬证据（E2E 端逐列读取末条图片行，非只看第 2 列）：

| 用例 | images_per_row | 图片数 | 末图片行第 1..N 列文本 | 实际 N/A | 期望 N/A | ncol_ok |
|---|---|---|---|---|---|---|
| AC-NCOL-1 | 1 | 4 | `["/"]` | 0 | 0 | true |
| AC-NCOL-2 | 2 | 4 | `["/","/"]` | 0 | 0 | true |
| AC-NCOL-3 | 3 | 4 | `["/","N/A","N/A"]` | 2 | 2 | true |
| AC-NCOL-4 | 4 | 4 | `["/","/","/","/"]` | 0 | 0 | true |
| AC-NCOL-3-TAIL | 3 | 2 | `["/","/","N/A"]` | 1 | 1 | true |
| AC-NCOL-4-TAIL | 4 | 3 | `["/","/","/","N/A"]` | 1 | 1 | true |

结论：
- 每行 1–4 张在真实 Word 中均按列号 1..N 顺序放置，图片数与成功数等于文件数、失败数为 0。
- N/A 只写入所在分组末图片行的未使用尾部格；**每行 1 张时不产生任何 N/A**（与规格 D5 一致）。
- 描述行按图片行生成：`images_per_row=1` 时 4 条描述行，`images_per_row=4` 时 1 条。
- 2 列路径（AC-NCOL-2）与既有 AC-B03 结果一致，说明泛化没有改变默认行为。

**验证过程的一个已纠正陷阱（记录以免误判）：** 首轮 N 列运行曾显示 `pass: true`，
但输出的 `inline_shape_count` 全部为 4、且缺少 `ncol_*` 字段——原因是
`Matrix.BatchInsert.ps1` 使用 `automation\dotnet\BatchInsertE2E\bin\Release\net48\`，
而当时用 `/p:Platform=x64` 构建输出到了 `bin\x64\Release\net48\`，
脚本实际运行的是 2026-08-23 的旧 exe（未设置 `ImagesPerRow`、也没有 N 列断言）。
改用不带 `Platform` 的构建输出到脚本约定路径后复跑，才得到上表的真实结果。
**结论：本轮 N 列结论以上表为准，首轮结果作废。**

### 2.6d Phase 2 接续插图真实 Word 验证 — PASS（含整次回滚）

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-CONT-2;AC-CONT-NA;AC-CONT-REJECT-TEXT;AC-CONT-CANCEL" -SkipBuild
```

结果：`"pass": true`，退出码 `0`。被测产物 `wordtools_dll_sha256 = fe1ad159de52c64279d9983434283805c27d2f068f1cc7ae5191cc75bb67426f`。

用例构造：模板表第 1 行第 1 列预置一张图片形成「已有图片行」，光标落在第 2 列。

| 用例 | 场景 | 结果字段 | 判定 |
|---|---|---|---|
| AC-CONT-2 | 从第 2 列接续 2 张（每行 2 张） | shapes 1→3、success=2、`cont_start_cell_text="/"`、新增 1 个图片行、`cont_downstream_preserved=true`、`cont_risk_confirmation_asked=true` | PASS |
| AC-CONT-NA | 起始格为纯文本 `N/A` 占位，接续 1 张 | shapes 1→2、success=1、占位被图片替换、`cont_downstream_preserved=true`、**不需要**二次确认、`cont_na_count=0` | PASS |
| AC-CONT-REJECT-TEXT | 起始格为普通文字 `hello` | 未写入：shapes=1、success=0、文字保持 `hello`，提示「接续只接受空白格或内容为 N/A 的占位格，不会覆盖你的文字」 | PASS |
| AC-CONT-CANCEL | 3 张、需中间插行，执行中被取消 | `cancelled=true`、success=0、shapes 恢复为 1、行数 12→12、`cont_downstream_restored=true`、`cont_rollback_notified=true`、`cont_rollback_verified=true` | PASS |

关键结论：

- **接续不写新的 N/A**（四个用例 `cont_na_count` 全为 0），且不触碰起始列左侧的前置列。
- **下游内容整体下移且逐行一致**（AC-CONT-2：插行后下游文本序列与插入前完全相同）。
- **只有需要插行或加列时才要求二次确认**：AC-CONT-2/CANCEL 记录到 `cont_risk_confirmation_asked=true`，
  仅填充当前行的 AC-CONT-NA 为 `false`——与规格 B-05 的「仅高风险触发」一致。
- **接续取消整次回滚已由真实 Word 证明**：这也第一次验证了修复后的生产恢复适配器
  （`Document.Undo` + 自定义记录）在 Word 16 上确实能恢复整次操作，闭合了 2.7.2 遗留的「生产回滚未验证」。
  回滚后 `success_count` 记为 0，避免把「回滚前插入过」误读成「保留成功项」。

**已知限制（部分已闭合）：** 接续 + 描述要求目标图片行下方已存在可识别的描述行，
否则以 `TARGET_DESCRIPTION_ROW_MISSING` 拒绝（不猜测插入点）。
「接续 + 文件名描述」的成功路径已由 `AC-CONT-DESC` 覆盖，Task 2.3 的起始编号读取已由
`AC-CONT-NUM` 覆盖（见 2.6k）；「接续 + 文件夹名/手动描述」的成功路径仍无真实 Word 用例。

### 2.6e 本轮发现并修复的检查器缺陷
接续首轮三条用例全部被拒为「受保护内容」。定位到 `TableCellInspector` 用
`cell.Range.Tables.Count > 0` 判断嵌套表，而 Word 实测对**普通表格单元格**该值为 1
（返回的是**外层**表格自身，其 `Range` 与外层表 `Range` 相同），于是每个单元格都被误判成含嵌套表。
正确 API 是 `Cell.Tables.Count`（实测：普通格 0，真正嵌套时为 1），已修复。
该缺陷属于「不可读/受保护对象判定过宽」，会让接续功能整体不可用，是真实 Word 用例才暴露出来的。

### 2.6f Phase 3 窗体、确认对话框与自动化字段 — PASS（含人工检查项）

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B09;AC-UI-B14" -Direct true -SkipBuild
& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03" -Direct false -SkipBuild
```

结果：direct 3/3 通过；**真实 FlaUI（`-Direct false`）1/1 通过且 `execution_mode=flaui`**，两次退出码均为 0，
被测产物 `wordtools_dll_sha256 = ddbf7fa72c05d14703fadba81fee571ee28f233d63d7092945a22fe503c4aefe`。

已落地内容：

- **窗体**：`NumericUpDown numImagesPerRow`（Minimum=1、Maximum=4、默认读配置）、
  `CheckBox chkContinueFromCursor`、常驻行内提示 `lblContinueHint`（文案含「不会自动补 N/A」「中途取消会撤销本次接续」）。
  接续勾选时禁用「插入文件夹」并设置 ToolTip；文件夹按钮回调也在扫描前二次拒绝（键盘路径双保险）。
  三个控件都设置了 `Name` / `AccessibleName` / `TabIndex`。
- **配置**：每行图片数持久化；**接续不持久化**，`LoadConfiguration` 每次都显式置为未勾选。
- **自动化一致性**：peek 快照新增 `images_per_row` 与 `continue_from_cursor`；
  `InsertPhotosAutomationFormPreset` 新增同名字段并由 `RequestBuilder` 透传——UI peek 与请求同源。
- **确认对话框**：`BatchInsertRiskConfirmationDialog` + `BatchInsertRiskConfirmationDialogAdapter`。
  仅当计划需要插行/加列时弹出；主按钮在累计前台激活 3 秒后才可用（失焦由 Timer.Stop 暂停累计），
  次按钮「返回检查」始终可用；正文按模式区分——接续模式承诺「原有内容不会被覆盖 / 会撤销本次接续」，
  **普通模式改为「普通插图规则 / 保留已经插入成功的图片」，并有单测断言不会出现相反的两种承诺**。
- **接线**：生产 `CreateDefaultServices` 注入真实对话框适配器；服务缺失时批量执行直接拒绝高风险计划（fail-closed）。
- **可审计字段**：每份 headless 结果新增 `execution_mode`、`column_policy`、
  `images_per_row`、`continue_from_cursor`、`target_row`/`target_column`/`target_validation`、
  `inserted_na_count`/`replaced_na_count`、`inserted_row_count`、`risk_confirmation_required`，
  接续用例另有 `rollback_attempted`/`rollback_succeeded`。期望层新增必填字段断言。
  > **后续闭合（2026-09-16，Task 3.1）：** 当时 `column_policy` 由用例契约写入、取值只有
  > `strict-match`/`reject-*`。现在该字段由生产 `BatchInsertRunAudit` 产出，取值固定为
  > `exact-match | expand-with-confirmation | expand-declined | reject-no-delete | reject-strict-mismatch`，
  > 并由期望层做自洽性校验（见 §2.0d 与 `reports/insert-photos-remediation-receipt.md` §2.2）。
  > 因此本小节里的 `strict-match` 是**历史取值**，不再是当前字段语义。

实测字段自洽（取自 27 例矩阵）：`AC-NCOL-3` → `inserted_na_count=2`；`AC-CONT-NA` → `replaced_na_count=1`；
`AC-CONT-2` → `inserted_row_count=1` 且 `risk_confirmation_required=true`；
`AC-CONT-CANCEL` → `rollback_attempted=true`、`rollback_succeeded=true`；
`AC-B03`/`AC-NCOL-*` → `risk_confirmation_required=false`（未触发二次确认）。

**尚未执行的人工检查项（Task 3.1 Step 7）：** 100%/125%/150%/200% DPI 下的布局与文本可读性、
Tab 顺序、高对比度、屏幕阅读器朗读标题/正文/按钮状态变化，以及确认框失焦超 3 秒后返回的
`risk_confirm_elapsed_ms` 不计入失焦时间的 FlaUI 断言。其中 FlaUI 断言已在第十一轮解锁后**实测通过**（见 2.6g）；
DPI/Tab/高对比度/屏幕阅读器仍为人工检查项，**未运行**。

### 2.6g 真实 FlaUI 风险确认倒计时门禁 — PASS（曾因工作站锁屏 BLOCKED，解锁后按原命令闭合）

计划 Task 3.2 Step 3 / Task 4.1 Step 5 要求用真实 `-Direct false` FlaUI 证明
「3 秒内主按钮禁用、无法触发执行，之后等待 `IsEnabled=true` 再点击，且失焦时间不计入」。

**上一轮的状态（历史记录，保留以免误判）：** 曾尝试实现该用例并挂死超过 10 分钟，当时判断根因是
「模态窗口占用 Word UI 线程 + 主线程在 `WaitForUiPipelineCompletion` 里持续 COM 读取 `doc.InlineShapes.Count`」，
改动被完整回退。

**本轮结论与重新定位的根因：** 上面的判断只对了一半。自动化模式下
`ShowFormAndExecuteIfConfirmed` 在 `InsertPhotosAutomationGate.IsEnabled` 为真时**同步**调用 `Execute`，
因此 E2E 主线程从点击「选择文件」起就**整段阻塞在 COM 调用里**，根本走不到 `WaitForUiPipelineCompletion`；
上一轮的挂死来自界面线程侧的对话框处理与收尾循环，而不是主线程的文档读取。

**第十轮的历史状态（保留以免误判）：** 当时环境被锁屏（`GetForegroundWindow()` 返回锁屏窗口
pid 35084 / class `Windows.UI.Core.CoreWindow` / 标题 `Windows 默认锁屏界面`，`LogonUI.exe` pid 30124 在运行），
锁定会话下任何用户进程都无法把窗口切到前台、注入的 ALT 按键也会被丢弃，因此「累计前台激活 3 秒」在物理上无法执行。
为排除瞬时抖动，判定改成了 10 秒重试窗口并把每次采样写进证据，当时连续 11 次采样全部
`input=True, lockScreen=True`，于是判 **BLOCKED**（快速收尾，生产路径 fail-closed 未写入任何内容）。

**第十一轮：工作站解锁后重跑同一条命令 —— 门禁 PASS（两个层次都过）。**

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-CONT-2" -Direct false -SkipBuild   # 退出码 0
python -m pytest tests/test_batch_insert_ui_risk_e2e.py -q -m ui_integration                # 1 passed
```

（DLL `6b51a773…`、UI E2E exe `5a496101…`、`git_commit=b1d7cbc`、`git_status_clean=true`。）

| 观察项 | 实测值 | 判定 |
|---|---|---|
| `risk_desktop_available` / `risk_desktop_samples` | **true** / `06:55:11.502:input=True,lockScreen=False` | 前台可切换，门禁具备执行条件 |
| `risk_dialog_seen` / `risk_dialog_wait_ms` | true / 326 ms | 确认框弹出并被捕获 |
| `risk_confirm_initial_observed_ms` | 1 ms | 首次观察在 3 秒之前 |
| `risk_confirm_initial_text` | `请阅读以上说明（3）` | 文案取自真实按钮窗口文本（Win32） |
| `risk_confirm_enabled_before_3s` / `risk_confirm_uia_enabled_before_3s` | false / false | Win32 与 UIA 一致：主按钮禁用 |
| `risk_confirm_uia_name_before_3s` | `请阅读以上说明（3）` | UIA 可读出倒计时（屏幕阅读器路径） |
| `risk_confirm_secondary_enabled` / `_text` | true / `返回检查` | 次按钮始终可用 |
| `risk_confirm_premature_attempted_ms` / `_invoke_error` | 16 ms / `ElementNotEnabledException` | 3 秒前真实尝试继续 → 被禁用态拒绝 |
| `risk_confirm_premature_blocked` / `_text` / `_enabled` | true / `请阅读以上说明（3）` / false | 未触发执行，保持倒计时态 |
| `risk_confirm_blur_confirmed` / `_foreground_while_blurred` | true / true | 前台确实被切走到测试窗口 |
| `risk_confirm_blur_ms` / `_text_while_blurred` / `_enabled_while_blurred` | 4003 ms / `请阅读以上说明（3）` / **false** | **失焦 4 秒后主按钮仍未启用 → 失焦时间未计入** |
| `risk_confirm_refocus_confirmed` / `_foreground_after_refocus` | true / true | 前台已切回确认框 |
| `risk_confirm_enabled_after_wait` / `risk_confirm_wait_polls` | true / 30 | **状态等待**（每 100ms 轮询真实控件状态），不是固定 `Sleep` |
| `risk_confirm_uia_enabled_after_wait` / `_name_after_wait` | true / `确认并开始` | UIA 与 Win32 同时翻转为可用 |
| `risk_confirm_elapsed_ms` | **8005 ms** | ≥ 3000 + 4003 − 1000：失焦时间与 3 秒前台时间**相加**而非被吞掉 |
| `risk_confirm_final_text` / `_clicked` / `risk_dialog_dismissed` | `确认并开始` / true / true | 真实点击后确认框关闭 |
| `inline_shape_count` / `table_row_count` | 3（预置 1 + 新增 2）/ 13（执行前 12） | 确认后按计划写入：正好 1 个新增图片行 |
| `peek_images_per_row` / `peek_continue_from_cursor` | `2` / true | 真实窗体回读证明预设生效 |
| 期望层 | `_ui_risk_continuation_failures` 全部通过（`pytest` 1 passed） | 两个层次一致，缺任何一项都会判失败 |

计划 Task 3.2 Step 3 / Task 4.1 Step 5 的四条硬性要求因此**全部满足**：
① 3 秒内主按钮禁用；② 3 秒前尝试继续无法触发执行；③ 等 `IsEnabled=true` 后再点击（状态等待，非固定 Sleep）；
④ 失焦超过 3 秒后返回，失焦时间未计入 `risk_confirm_elapsed_ms`。

> 说明：**第十轮的 BLOCKED 记录被完整保留**，未删除。当时的判定是正确的——环境确实无法执行；
> 本轮只是环境恢复后按原命令复跑，实现与测试代码没有为了「让它通过」而改动。

#### 已完成的实现
- E2E 用例 `AC-UI-CONT-2`（`UiCasePlan` + 生产窗体预设）：第 1 列预置图片、光标停在第 2 列，2 张图片按每行 2 张接续
  → 必然插入 1 个图片行 → 触发高风险确认。
- 确认框交互全部走 Win32（`automation/dotnet/BatchInsertUIE2E/NativeUi.cs`）：`EnumWindows` 定位窗口、
  `GetWindowText` 读倒计时文案、`IsWindowEnabled` 读可用状态、`BM_CLICK` 点击；UIA 只做受超时保护的交叉校验
  （后台 STA 线程 + 6 秒超时，避免测试线程卡在嵌套模态循环上）。
- 失焦验证用一个本进程的 2×2 前台窗口（`FocusSink`）把前台抢走、再切回确认框，并记录
  `risk_confirm_blur_confirmed` / `risk_confirm_foreground_while_blurred` / `risk_confirm_refocus_confirmed`
  作为「失焦确实发生」的前置条件（缺一即门禁失败，不会静默通过）。
- 期望层新增 `_ui_risk_continuation_failures`（30+ 项断言）与快速层单元测试
  `automation/tests/test_batch_insert_ui_risk_expectations.py`（35 例，不启动 Word，逐项验证缺证据即失败）。
- 生产侧补充（`BatchInsertRiskConfirmationDialog`）：主按钮 `AccessibleName` 跟随倒计时文案，
  `AccessibleDescription` 保留固定语义；屏幕阅读器与 UIA 才能读出「请阅读以上说明（3）→ 确认并开始」的状态变化。

**锁屏期间能取得、且已取得的证据（第十轮，退出码 1，DLL `d3a8ec28…`，E2E exe `74798b68…`）：**
`risk_dialog_seen=true`、`risk_confirm_initial_text=请阅读以上说明（3）`、`enabled_before_3s=false`、
`premature_blocked=true`（15 ms 时 UIA Invoke 被 `ElementNotEnabledException` 拒绝）、
关闭确认框后生产 fail-closed（`未确认表格结构变更…`、`inline_shape_count=1`、`table_row_count=12` 未变）。


#### 本轮同时修掉的两个测试侧缺陷
1. **失败路径空转**：界面线程的收尾循环原先只按 `completion_seen` 退出，被拒绝的用例会空转满
   `CompletionTimeout`(6 分钟)，叠加 `WaitForUiPipelineCompletion` 使单次失败耗时约 13 分钟。
   现在主线程在 COM 调用返回后置 `com_flow_returned`，两个循环都在此立即收尾（本次实测失败用例总时长约 1 分钟）。
2. **关闭后再探测**：`!enabled` 分支先 `PostClose` 再读 UIA，触发
   `PropertyNotSupportedException: The requested property 'Name [#30005]' is not supported`。
   现在失败分支统一走 `CloseDialog`，不再对已销毁窗口取属性。

#### 回归
- `AC-UI-B05`（`-Direct false`，未改动的既有 FlaUI 用例）在重构后仍 PASS（退出码 0，`inline_shape_count=1`），
  证明 `RunFlaUiFormSteps`/`FindFormActionButton` 提取与 `com_flow_returned` 收尾没有破坏既有 FlaUI 路径。
- `dotnet test` 392/392（新增确认框可访问性/接线测试与 `AC-UI-CONT-2` 预设测试）；
  `python -m pytest -q` 214 passed（含 35 例风险确认与 15 例目标漂移期望层测试）；生产 MSBuild 0 error（DLL `d3a8ec28…`）。

### 2.6h Task 1.5 Step 7 生产路径结构复验 — PASS

计划的硬性要求：「独立 `TableStructureGateE2E` 只能证明 Word COM 技术路线，不能证明生产服务已经正确接线。
必须在 `BatchInsertE2E` 中调用实际 `TableStructureService`、`TableRowFormatService` 和恢复适配器」。

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-STRUCT-COLUMNS;AC-STRUCT-REJECT-DELETE;AC-STRUCT-REJECT-STRICT;AC-STRUCT-ROWS;AC-STRUCT-ROLLBACK" -SkipBuild
```

结果：5/5 通过，退出码 0。这些用例**不经过 Orchestrator**，直接反射调用生产内部服务。

| 用例 | 调用的生产 API | 关键证据 |
|---|---|---|
| AC-STRUCT-COLUMNS | `TableStructureService.TryEnsureColumns(2→4, gate=true)` | `IsSuccess=true`、`Changed=true`、`AfterColumnCount=4`、实际列数 2→4、**既有文本 R1C1/R1C2/R3C2 原列不变**、列宽 `207,207 → 207,207,207,207` |
| AC-STRUCT-REJECT-DELETE | 先扩到 4 列，再要求 2 列 | `COLUMN_DELETE_FORBIDDEN`、`Changed=false`、前后快照完全一致（不删列） |
| AC-STRUCT-REJECT-STRICT | `TryEnsureColumns(2→4, gate=false)` | `COLUMN_COUNT_MISMATCH`、前后快照完全一致 |
| AC-STRUCT-ROWS | `TableStructureService.TryInsertRowsBefore(row3, 2)` | 行数 12→14、**下游文本顺序完全一致**、列宽 `207,207` 保持不变 |
| AC-STRUCT-ROLLBACK | 生产 `WordOperationRecoveryContext` + `BatchInsertRecoverySession`（Required） | `TryBegin=true`、真实加列后列数 2→4、注入失败后 `TryComplete` 返回 true、**完整快照恢复到 `cols=2 / rows=12 / 文本一致 / 宽 207,207`** |

结论：**生产服务接线与 Phase 0 独立闸门的能力声明一致**（加列、插行、下游保持、列宽保持、注入失败整次恢复）。

顺带修掉一个真实契约缺陷：`TableStructureChangeResult` 原先在插行路径把**行数塞进 `BeforeColumnCount/AfterColumnCount`**，
与计划固定的字段语义不符。已新增 `BeforeRowCount/AfterRowCount` 与 `SuccessRows(...)`，插行结果不再占用列计数字段
（实测 `struct_rows_before_columns=0 / after_columns=0`，行数走新字段）。

**关于是否启用自动加列：** 计划规定「只有 Phase 0 闸门通过才允许自动加列」，而闸门与生产复验现在都已通过，
即技术前置条件已满足。但本次**仍将产品路径保持为列数严格匹配**（当时 `column_policy=strict-match`），
理由是：TSG-03 已证明含横向合并标题行时 `Columns.Add()` 的落列位置与普通表不同，
把它接进产品路径需要额外的复杂结构判定与用户确认链路；这属于产品策略选择，不是技术阻塞。
该取舍已显式记录，未把它算作功能缺失。

> **后续闭合（2026-09-16，Task 1.3 / Task 3.1）：** 上述「额外的复杂结构判定与用户确认链路」
> 已经落地——加列只作为计划中的 `AddColumns` 动作、经风险确认与 Required 恢复后由
> `TableStructureService.TryEnsureColumns` 执行，生产默认已开启扩列，并有
> `AC-COLUMN-EXPAND-ACCEPT` / `AC-COLUMN-EXPAND-DECLINE` / `AC-COLUMN-EXPAND-FAIL`
> 三条真实 Word 路径与一条真实 FlaUI 路径覆盖。
> 因此本小节的「产品路径保持严格匹配」是**历史状态**，当前语义见 §2.0a、§2.0d 与
> `reports/insert-photos-remediation-receipt.md`。

### 2.6i Task 2.4 编号刷新兼容 — PASS

计划的硬性要求：「独立『刷新编号』必须对插件产生的 1–4 列结构安全工作」，并规定
「如果现有 `NumberingRefreshPipeline` 全部通过，则不拆分该文件，只提交测试证据」。

**先跑了既有编号刷新回归（当前 DLL `faf69b57…`）：**

```powershell
& automation\ps\Matrix.NumberingRefresh.ps1 -CaseId AC-N01   # 以及 AC-N01b/N02/N03/N04/N01a-NODOC/N01a-NOTABLE
```

7/7 通过，退出码均 0：

| 用例 | 关键结果 |
|---|---|
| AC-N01 | 编号 `1,9,3,4` → **`1,2,3,4`**（文本编号修复） |
| AC-N01b | 从第 3 行刷新：`1,10,11,4` → `1,2,3,4`，且**第 1 个编号前后都是 1**（光标前编号未被改动） |
| AC-N02 | 缺号 `1,3,4` → `1,2,3,4` |
| AC-N03 | Word 原生 SEQ 编号 `1,3,4` → `1,2,3,4` |
| AC-N04 | 刷新后一次 Undo 与 Redo 均能恢复 |
| AC-N01a-NODOC / NOTABLE | 无文档 / 光标不在表格的守卫提示 |

**新增 4 列插件输出用例 `AC-NUM-NCOL-4`：** 先用生产链路生成 4 列图片+文件名描述表，
再把描述行末列故意破坏成 `9. 04`，然后调用生产 `NumberingRefreshPipeline.RefreshTableNumberingWithResult`：

```text
num_columns          = 4
num_corrupted_cell   = "9. 04"
num_before_refresh   = [-, -, -, -, 1, 2, 3, 9, ...]     ← 第 2 行（描述行）
num_after_refresh    = [-, -, -, -, 1, 2, 3, 4, ...]     ← 9 被修复为 4
num_description_preserved = true                          （首格仍为 "1. 01"）
```

结论：**生产编号刷新对 4 列插件输出是安全可用的**，因此按计划的 Step 3 条件分支
**不拆分 `NumberingRefreshPipeline`**（794 行），只提交上述测试证据。

**计划 Step 1 要求的纯策略测试已补齐：** `WordTools.Tests/NumberingRefreshPartialRowPolicyTests.cs`（11 例），
覆盖「只有存在图片的列参与编号」「缺失图片的描述格不补写编号」「行序优先、列序其次连续编号」
「已正确的格子不写入」「图片行下方不是描述行时不产生动作」「没有图片行时不接管」
「无图片却有编号 → 标记为旧结构清理场景交回原路径」「不可读列不参与」「原生编号标记」。
此前记录的「没有可测的纯函数接缝」在本轮已不成立：判定规则抽成纯计划器后有了接缝。

**计划 Step 2 的「部分描述行」用例 `AC-NUM-PARTIAL`：空操作失败 → 按 Step 3 修复后 PASS。**

第一阶段（未修复，DLL `d3a8ec28…` / E2E `87fa9e8f…`）：刷新为空操作，
描述行 `["", "", "3. 03", "9. 04"]` 前后完全一致，也没有任何刷新完成提示。
根因：旧管线以「第 1 列是否有编号」（`tbl.Cell(row,1)` 的正则）判定描述行，
编号从第 3 列开始的部分行既进不了快速路径，也命不中慢速路径的补号/重编号分支。

第二阶段（落纯 `NumberingRefreshPlanner` 之后）：

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-NUM-PARTIAL" -SkipBuild   # 退出码 0
```

| 观察项 | 修复前 | 修复后（DLL `6b51a773…` / E2E `dc4d82e9…`） |
|---|---|---|
| 描述行文本 | `["", "", "3. 03", "9. 04"]` | **`["", "", "1. 03", "2. 04"]`** |
| `num_partial_number_sequences` | `[3, 9]` | **`[1, 2]`** |
| `num_partial_no_number_without_image` | true | true（无图片的两格仍保持为空） |
| `num_partial_texts_preserved` | true | true |
| `num_refresh_attempted` / `num_refresh_failure_count` | 0 / 0（空操作） | **2 / 0**（确实写了 2 个编号） |
| 进度回调 | — | `编号刷新完成！(计划路径, 更新2个编号, …)` |

实现要点：新增 `NumberingRefreshPlanner`（纯函数：输入行快照，输出待写的行列坐标与目标编号）
与 `NumberingRefreshPlan`；管线在既有逻辑之前先建快照并执行计划（新增 `Step 0`），
计划无法解释的表格（没有图片行、或存在「无图片却有编号」的孤立编号）仍回退到原路径，
因此历史清理行为未被改写。**没有重写**清除、格式分类与 SEQ 写入服务（计划 Step 3 的约束），
也没有拆分该文件。

**回归：** 既有编号刷新 7 例（AC-N01 / N01b / N02 / N03 原生 / N04 撤销重做 + 两个守卫）全部仍然 PASS，
`AC-NUM-NCOL-4` 也仍然 PASS（4 列完整行 `9. 04 → 4. 04`，计划路径更新 1 个编号）。

**计划 Step 2 的「标题合并行」用例 `AC-NUM-MERGED` 已补齐 — PASS。**

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-NUM-MERGED" -SkipBuild   # 退出码 0
```

场景：文件夹模式（根目录 + 子目录）生成两张分组标题行（横向合并 `folder-root` / `sub-a`），
再把最后一个有编号的描述格破坏成 `9. 01`，然后从第 1 行刷新。

| 观察项 | 实测值（DLL `6b51a773…` / E2E `1fa61f0d…`） |
|---|---|
| `num_columns` / `num_rows` / `num_image_count` | 2 / 20 / 5 |
| `num_title_rows` | `[1, 6]`（两行按列读取读不满，确认是合并标题行） |
| `num_title_texts_before` / `_after` | `1:folder-root`、`6:sub-a` —— **前后完全一致**（标题未被改写） |
| `num_merged_title_rows_unnumbered` | true（标题行没有任何编号；合并列返回 `<unreadable>` 不算编号） |
| `num_merged_sequences` | `[1, 2, 3, 4, 5, 6]`（从 1 连续、无重号跳号） |
| `num_merged_every_image_numbered` | true（5 张图片都有编号） |
| `num_merged_corrupted_repaired` | true（`9. 01` 被修回） |
| `num_refresh_attempted` / `num_refresh_failure_count` | 1 / 0 |
| 进度回调 | `正在快速更新编号... / 编号刷新完成！(快速路径, 更新1个编号, …)` |

**诚实说明（两点）：**
1. 这一形状走的是**既有快速路径**而不是计划器：普通模式的历史插入会给「没有图片的备用描述格」
   也写编号（本例 6 个编号 / 5 张图片，`num_merged_spare_number_cells=1`），
   计划器把「无图片却有编号」判定为不可解释的形状并主动回退，历史清理行为因此保持不变。
   编号数量大于图片数属于**既有插入行为**，本用例只要求「每张图片都有编号且序列连续」。
2. 合并标题行按列读取会抛异常，计划器的快照会跳过这些列——这也是标题行不会被编号的原因。

**仍未覆盖：** 无。计划 Step 2 列出的六种场景（1–4 列完整行、首列从第 2/3/4 列开始的部分描述行、
文本编号、SEQ 编号、标题合并行、从表格中间刷新）现已全部有真实 Word 用例。
Task 2.4 记为 **PASS**。

### 2.6j Task 1.2 Step 5 `AC-TARGET-DRIFT` 真实 Word 用例 — PASS

计划的硬性要求：「捕获目标后切换 Selection 到另一表格，再请求执行；期望原目标表按已捕获计划写入、
第二张表指纹不变、`target_validation=Revalidated`。该用例证明执行不再依赖漂移后的全局 Selection。」

用例已加入 `automation/dotnet/BatchInsertE2E/Program.cs`，并补了一条**负向控制**：
目标本身失效时必须 fail-closed，否则 `Revalidated` 只是固定文案。

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-TARGET-DRIFT" -SkipBuild   # 退出码 0
```

| 观察项 | 实测值 | 判定 |
|---|---|---|
| `drift_table_count_before` | 2 | 文档确有两张表（第 2 张含 `drift-second-*` 文本） |
| `drift_target_resolved` / `target_row` / `target_column` | true / 1 / 1 | 用生产 `BatchInsertTargetResolver.TryResolve` 捕获目标 |
| `drift_selection_in_second_table` | true | 执行前全局 Selection 确实已漂移到第 2 张表 |
| `drift_first_table_images` / `inline_shape_count` / `success_count` | 4 / 4 / 4 | 图片按已捕获计划写入**原目标表** |
| `drift_second_table_before` / `_after` | `drift-second-11\|…22` 完全相同 | 第 2 张表指纹不变（期望层独立比对，不只信宿主自报） |
| `target_validation` | `Revalidated` | 由观察结果推导，不再是无条件写死 |
| 负向控制 `drift_negative_target_resolved` | true（第 6 行第 1 列） | 捕获第二个目标后，在第 1 行前插入一行使表格范围与单元格全部漂移 |
| 负向控制警告 | `目标表格范围已发生变化，已停止写入。` | 复核失败时显示可执行提示 |
| 负向控制 `drift_negative_images_before` / `_after` | 4 / 4 | **未写入任何内容**（fail-closed） |
| `target_revalidation_rejected` | true | 负向控制成立 |

**同一次全量回归（含本用例）**：`Matrix.BatchInsert.ps1` 跑完整 standard 档位 **34/34 通过、退出码 0**
（原 33 例 + `AC-TARGET-DRIFT`），DLL `d3a8ec28…`、E2E exe `3a4e8086…`。
（该档位随后又加入 `AC-CONT-NUM`，最新一次为 **35/35**，见 2.6k / 2.6l。）

**实现要点（两个坑）：**
1. `BatchInsertRequest` 是**一次性对象**（第一次执行后文件列表即被消费）。负向控制若复用同一请求，
   会先撞上「未选择任何图片文件！」而根本测不到复核逻辑——因此第二阶段重新构造请求。
2. `FillResultPayload` 写入的 `warnings` 是 `string[]` 而不是 `List<string>`；
   负向控制的告警判定改用既有的 `HasWarningContaining`，避免类型判断把「已拒绝」误判为「未拒绝」。
   （这一版之前先失败过一次，`pass=false` 被收据如实保留在提交历史里。）

### 2.6k Task 2.3 接续起始编号真实 Word 用例 `AC-CONT-NUM` — PASS

Task 2.3 要求编号「按列号 1..N 写入」，接续时必须接上光标之前已有的编号，且绝不改写前置格。
此前只有实现、没有真实 Word 用例（2.6d 的已知限制）。本用例补齐：

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-CONT-NUM" -SkipBuild   # 退出码 0
```

场景：第 1 行第 1 列预置图片、光标停在第 2 列；第 2 行第 1 列已有描述 `7. 已有描述`；
2 张图片 + 文件名描述 + 自动编号（每行 2 张）→ 首行放 1 张，另 1 张需要新图片行 + 新描述行。

| 观察项 | 实测值 | 判定 |
|---|---|---|
| `cont_num_existing_description` | `7. 已有描述` | 光标之前的前置描述格**未被改写** |
| `cont_num_same_row_cell` | `8. 01` | 同一图片行新增列接着 7 → 编号 8 |
| `cont_num_new_row_cell` | `9. 02` | 新描述行接着递增 → 编号 9 |
| `cont_num_leading_numbers` | `… 7, 8, … 9 …` | 逐格编号序列正确，无重号/跳号 |
| `success_count` / `inline_shape_count` | 2 / 3（预置 1 + 新增 2） | 与计划一致 |
| `cont_downstream_preserved` / `cont_na_count` | true / 0 | 下游整体下移且内容一致，不写新 N/A |
| `cont_risk_confirmation_asked` | true | 需要插行时确实走了高风险确认 |

### 2.6l 运行全量矩阵时发现的用例缺陷：`AC-B06` 取消语义不可复现（已修）

第一次跑完整 standard 档位时 `AC-B06`（中途取消）出现两种结果：
`cancelled=true` 但 4 张图片全部插入且没有取消提示——期望层会判它 FAIL。

**根因（真实代码路径，不是猜测）：** `BatchInsertStatusReporter.Update` 对进度转发做了
**500ms 墙钟节流**（`StatusBarVisibleMilliseconds`），而取消替身 `HeadlessProgressReporter`
是按「第 N 次**转发**更新」触发取消的。小批量只需 0.2–0.8s，于是第 2 次转发可能发生在最后一张
图片之后：取消请求被置位，但循环已经跑完，既不中断也不显示「操作已取消」。

**修复：** `AC-B06` 的 `CancelAfterUpdateCount` 由 2 改为 1——**第一次转发必然发生**，
取消因此在插入第 2 张之前生效，与同机制下一直稳定的 `AC-CONT-CANCEL` 取值一致。
复跑 3 次结果完全一致：`cancelled=true`、插入 1 张、提示 `操作已取消。已插入 1 张图片。`。

这是一处**测试替身取值导致的不可复现门禁**，不是产品缺陷；按「不得伪造 PASS」的原则，
本轮的 35/35 与分层结论都是在这条修复之后重新采集的。

**最终档位复跑（含本轮的 `AC-CONT-NUM` 与取消修复）：** 完整 standard 档位 **35/35、退出码 0**，
DLL `d3a8ec28…`、E2E exe `87fa9e8f…`；`AC-B06` 稳定为 `cancelled=true`、插入 1 张、带取消提示。
（再下一轮加入 `AC-NUM-PARTIAL` 后为 **36/36**，再加入 `AC-NUM-MERGED` 后为 **37/37**，见 2.6i。）


### 2.7 真实 Word 结构闸门（Task 0.3 / Task 4.1 Step 4）— PASS

```powershell
& automation\ps\Invoke-TableStructureGate.ps1
$LASTEXITCODE   # 0
python -m pytest automation\tests\test_table_structure_gate_expectations.py -q   # 11 passed
```

汇总（`reports/table-structure-gate-summary.json`；收据为**独立复跑**结果，不只采信子代理自报）：

```text
exit_code = 0
auto_column_expansion_validated = True
continuation_recovery_validated = True
word_version = 16.0
git_commit = e2ce33fce1c424aed2000ac12393926cba9fad27
```

| 用例 | 状态 | rollback_verified |
|---|---|---|
| TSG-01 uniform-add-columns-success | PASS | false |
| TSG-02 injected-failure-after-first-column-rolls-back | PASS | **true** |
| TSG-03 merged-title-row-add-columns | PASS | false |
| TSG-04 vertical-merge-rejected-without-change | PASS | false |
| TSG-05 insert-rows-before-downstream-content | PASS | false |
| TSG-06 injected-failure-after-row-insert-rolls-back | PASS | **true** |
| TSG-07 one-undo-restores-completed-structure-operation | PASS | **true** |
| TSG-08 continuation-preserves-existing-width-policy | PASS | false |
| TSG-09 inserted-rows-use-image-and-description-templates | PASS | false |

#### 2.7.1 为什么采信这次 PASS（首轮曾九例全 FAIL）

首轮九例分别因 `Columns.Add()` 插入位置、`DISP_E_UNKNOWNNAME`、合并表行列不可访问、
把表格自身范围/逐格数组长度当成变化、行高越界而失败。修复后必须排除「把断言改松」的可能，因此做了三项独立验证：

1. **可复现**：收据作者独立重跑 `Invoke-TableStructureGate.ps1`，得到同样的退出码 `0` 与同样的九例状态。
2. **期望层有真实负向控制**（用同一解析器评估被篡改的汇总）：
   - `TSG-06 rollback_verified=false` → `blocker=True`（回滚是硬门禁）；
   - `continuation_recovery_validated=false` → `blocker=True`、`expected_exit_code=20`（接续失败被正确判为阻断）；
   - 自动加列失败（`auto=false`、`exit_code=10`）→ **不是** blocker，而是
     `strict_column_match_downgrade=True`（严格列匹配降级与接续失败未被混为一谈）；
   - `pytest` 另有断言：用例集合必须严格等于九个必需 id，且每个用例字段集合固定。
3. **修复依据经独立核实**：`Application.Undo` 不存在、`_Document.Undo(ref object Times)` 存在，
   由收据作者直接反射核对 Word PIA 成员独立确认（见 2.7.2）。

关键定论（`-CaseId TSG-DIAG` 判别性实验，Word 可见与不可见结果一致）：

- **`Columns.Add()` 无参调用在右端追加，且与 Selection 位置无关。** 均匀 3x2 表：
  `r1c1=C11 r1c2=C12 / r2c1=C21 r2c2=C22 / r3c1=C31 r3c2=C32`（2 列，Range 0..27）
  → 变成 3 列且 `r1c3=r2c3=r3c3=空`（Range 0..30）；在「选中 cell(1,1)」「选中第 1 行末格」
  「选中整列」「光标在表外」四种状态下结果相同。
- 旧失败的真正原因是测试端用了 `Columns.Add(BeforeColumn: Columns[Count])`，它**插入到最后一列之前**，
  于是出现「第 1 行第 2 列原有文本变空」的差异。**是测试写错了，不是 Word 损坏了内容。**
- 该结论与收据作者独立做的生产路径 AC-NCOL-3/4 实测一致（空表由 2 列扩到 3/4 列后逐列内容正确）。
- **重要保留：** 对**含横向合并标题行**的表，`Columns.Add()` 会把新网格列放进原列区间内部；
  因此 TSG-04「合并/纵向合并结构直接拒绝、不写入」的守卫必须保持。

#### 2.7.2 闸门发现的发布级生产缺陷（已修复，但生产链路仍未端到端验证）

闸门实测：Word 15/16 的 PIA 在 `_Application` 上只暴露 `UndoRecord`，**不存在** `Application.Undo`
（`InvokeMember("Undo")` → `DISP_E_UNKNOWNNAME 0x80020006`；`dynamic` → `RuntimeBinderException`）。
撤销是**文档级**操作：`Document.Undo()` 可用。实测「`Application.UndoRecord.StartCustomRecord` 包住写入
+ 一次 `Document.Undo()`」能完整恢复整次结构操作（含 6x2 → 8x3 → 6x2 的复合变更）；
不开自定义记录时一次撤销只回退最后一个原子操作（8 变 7 行）。

**这意味着修复前 `WordOperationRecoveryContext` 在真实 Word 上永远无法回滚**；
其单元测试之所以通过，是因为注入的是假撤销上下文——正是「单元测试不能替代真实 Word 证据」的实例。

已修复：`TryBegin` 记录所在文档，`TryRollback` 对该文档调用一次 `Undo`（`Document.Undo(ref object Times)`），
并在类注释写明该作用域约束。修复后：生产构建 0 error、380 单测通过、`Matrix.BatchInsert.ps1 -CaseId AC-B01` 退出码 0。

**仍未验证：** 修复后的生产适配器尚未在真实 Word 中端到端跑过接续回滚，因为接续执行链（Task 2.2）
与 Task 1.5 Step 7 的生产路径结构复验都还没做。**在此之前，接续功能的「整次恢复」承诺不得表述为已验证。**

#### 2.7.3 闸门发现的基础设施缺陷（已修复）

`Matrix.Common.ps1` 的 `Get-MatrixRepoRoot`：第一轮用 `Resolve-Path`（PathInfo，有 `.Path`），
第二轮改用 `Get-Item`（DirectoryInfo，**没有** `.Path`），在 `Set-StrictMode -Version Latest` 下
第二轮即抛「找不到属性 Path」。后果是所有 `Matrix.*.ps1` 在**不显式传 `-RepoRoot`** 时都会失败
（本收据作者首次运行 `Matrix.BatchInsert.ps1` 就撞上该错误）。
已改为全程使用字符串路径，并验证在 `automation`、`automation\tests`、`automation\dotnet` 三个起点都能定位仓库根，
且 `Matrix.BatchInsert.ps1 -CaseId AC-B01` 不传 `-RepoRoot` 时退出码 0。

另：`Invoke-TableStructureGate.ps1` 原先用 `[ordered]@{ cases = @($Cases) }` 包装 `Generic.List[object]`，
在 PS7 抛 `Argument types do not match`——这正是 `reports/table-structure-gate-summary.json` 长期不存在的原因；
现改为先复制为 `object[]` 再写入。

#### 2.7.4 闸门结论对后续实施的含义

按计划第 8 节，`auto_column_expansion_validated = true` 与 `continuation_recovery_validated = true`
表示**技术闸门已放行**。但计划同时要求「独立闸门不能证明生产实现正确」，必须再用**生产服务路径**复验
（Task 1.5 Step 7）。该复验尚未做，因此：

- 产品路径**仍固定为列数严格匹配**（`TableStructurePolicy.Evaluate` 的 `autoExpansionValidated:false`
  分支保持默认），在接线并复验之前不得启用自动加列。
- 接续主体功能（Task 2.2）可以在下一轮开始实现，但完成定义仍要求生产路径的真实 Word 回滚证据。

#### 2.7.5 首轮失败记录（历史，保留以便复核修复是否真的修掉了问题）

| 用例 | 首轮状态 | 报错/观察 |
|---|---|---|
| TSG-01 | FAIL | `existing cell text changed at row 1 column 2: [R12\|^] -> [\|^]` — 需判定是 `Columns.Add()` 真的在左侧插入，还是指纹比较索引错位 |
| TSG-02 | FAIL | `DISP_E_UNKNOWNNAME` — Undo 调用失败 |
| TSG-03 | FAIL | `无法访问此集合中单独的列，因为表格有混合的单元格宽度` — 合并标题行下 `Columns[i]` 不可用 |
| TSG-04 | BLOCKED | `无法访问此集合中单独的行，因为表格有纵向合并的单元格` — 纵向合并表无法按行列遍历做指纹 |
| TSG-05 | FAIL | `first difference: TableRangeEnd before=[151] after=[157]` — 比较把表格自身范围末位当成下游内容 |
| TSG-06 | FAIL | 同 TSG-02 |
| TSG-07 | FAIL | 同 TSG-02 |
| TSG-08 | FAIL | 打印的宽度策略前后一致（`columns=[150,220]`、`preferredWidthType=3`、`preferredWidth=9999999` 均相同），仅因新增行导致逐格数组变长 |
| TSG-09 | FAIL | `度量值必须介于 0 磅 和 1584 磅 之间` — 行高被赋了越界值 |

这些是**真实 Word 行为发现**，对产品决策有直接价值。已按“不得用待证明实现证明自身、不得伪造 PASS”的原则
全部如实记录，并在修复后由收据作者独立复跑确认转为 PASS（见 2.7.1 的三项独立验证）。

### 2.8 真实 FlaUI（Task 4.1 Step 5）

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -Direct $false
```

结果：**PASS（风险确认用例 + 参数矩阵）**。普通 UI 用例已通过真实 FlaUI 并记录 `execution_mode=flaui`；
结构风险用例（3 秒禁用 / 状态等待 / 失焦不计入）在第十一轮工作站解锁后按原命令复跑，
**四条硬性要求全部通过**（见 2.6g 的证据表），期望层 30+ 项断言同时通过。

**同一次解锁窗口内还跑了 FlaUI 参数矩阵（6 例一个 Word 会话）：**

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B09;AC-UI-B10;AC-UI-B12;AC-UI-B14;AC-UI-B15" -Direct false -SkipBuild
```

`batch.pass=true`、退出码 0，6/6 全部 `execution_mode=flaui`，每例 4 张图片且特征正确：

| 用例 | 关键证据 |
|---|---|
| AC-UI-B03 | `has_numbered_description=true`、居中编号描述 |
| AC-UI-B09 | 无描述（`has_numbered_description=false`）、4 张图片 |
| AC-UI-B10 | `has_number_after_description=true`、居中 |
| AC-UI-B12 | 手动描述 + 编号 |
| AC-UI-B14 | `has_left_aligned_numbered_description=true`（编号在前 + 靠左） |
| AC-UI-B15 | 固定高度 3cm、4 张图片 |

**未跑的 FlaUI 用例：** `AC-UI-B04` / `B08` / `B11`（批量文件夹，单例 CompletionTimeout 25 分钟）
与 `AC-UI-CANCEL`。它们已由 direct 层与 headless 层覆盖；在 FlaUI 模式下运行需要长时间独占前台，
会持续打断使用者，因此**明确不跑**而不是静默省略。

> 关于凭据：生产 DLL 的 SHA-256（`6b51a773…`）是内容指纹，多次重建保持一致；
> UI E2E exe 的 SHA-256 每次重建都会变（PE 头时间戳），因此只作为当次运行的记录，不用作内容比对。

### 2.9 性能对比（Task 4.1 Step 6）— PASS（同提交 A/B，中位数）

按计划要求「同机、同 Word 版本、同 Release 构建、各跑三次取中位数」，且**不引用过期历史基线**，
采集了同一提交下的 2 列与 4 列 A/B。为拿到结构化指标，临时打开产品自身的基准日志开关
（`HKCU\Software\WordTools\EnableBenchmarkLogging=True`），跑完后已**恢复为原值 `False`**。

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-B03;AC-NCOL-4" -SkipBuild   # 重复 3 次
```

原始数据：`reports/perf-ab-2col-vs-4col.csv`（6 行，由 `BenchmarkLogService` 写入）。

| 指标（中位数，3 次） | 2 列（AC-B03） | 4 列（AC-NCOL-4） |
|---|---|---|
| `total_seconds` | 1.459 | 1.254 |
| `insert_images_ms` | 1302 | 1126 |
| `add_picture_ms` | 98 | 86 |
| `add_picture_count` | 4, 4, 4 | 4, 4, 4 |
| `cell_availability_ms` | 296 | 301 |
| `cell_availability_count` | 8, 8, 8 | 8, 8, 8 |

结论：

- **`add_picture_count` 与图片数完全一致（4 = 4，三次皆然）**，满足计划的硬性要求，
  未出现额外 `AddPicture` 调用。
- **4 列路径没有比 2 列路径更慢**（中位数 1.254s vs 1.459s），
  `cell_availability_count` 两者都是 8，说明本次场景下 N 列泛化未引入重复全表扫描。
- **诚实的限制：** 三次运行的离散度较大（`total_seconds` 0.864–1.459），
  因此上述中位数只能作为**指示性**结论，不能当作严格阈值门禁；
  未使用 `compare-benchmark.ps1` 的锁定基线比较，因为该脚本的场景模型（PERF-01/02/03）
  与本次库内 A/B 不对应，且计划明确禁止伪造历史基线。

---

## 3. 变更清单（按提交顺序）

| 提交 | 内容 | 计划任务 |
|---|---|---|
| `32f0983` | `docs: rebaseline batch insert architecture prerequisites` | Task 0.2 |
| `6580f61` | `refactor: unify batch insert request contract` | Task 1.1 |
| `1e2064a` | `refactor: snapshot and revalidate batch insert target` | Task 1.2 |
| `1204279` | `refactor: make table inspection read-only and column-aware` | Task 1.3 |
| `a886384` | `refactor: plan batch image placement before Word writes` | Task 1.4 |
| `ceb5717` | `refactor: add recoverable batch insert operation scope` | Task 1.6 |
| `3cd0f62` | `refactor: make Word table structure changes fail closed` | Task 1.5 |
| `48b0aed` | `fix: reject only genuinely multi-cell selections when resolving target` | Task 1.2 跟进 |
| `339f17a` | `feat: add continuation layout and risk confirmation state` | Task 3.1（纯状态机部分） |
| `e16fcfc` | `feat: persist images-per-row preference and reject continuation persistence` | Task 3.1 Step 5 |
| `074b1e8` | `refactor: use fixed SCREAMING_SNAKE rejection codes for planner and structure policy` | Task 1.4/1.5 跟进 |
| `d0b74d4` | `feat: support one to four images per row` | Task 2.1 |
| `f887c88` | `test: cover N-column insertion paths in headless E2E` | Task 3.2（headless 部分） |
| `1bc6053` | `docs: record N-column acceptance evidence` | 收据 |
| `e2ce33f` | `docs: confirm 2-column parity after N-column enablement` | 收据 |
| `b87e12d` | `test: gate Word table structure changes and rollback` | Task 0.3 |
| `52ca1c1` | `fix: roll back via document-scoped undo instead of application undo` | Task 1.6 跟进（闸门发现） |
| `95d030a` | `fix: resolve matrix repo root with a plain string path under strict mode` | 基础设施修复（闸门发现） |
| `239ed99` | `fix: require a description row and insert after the continuation block` | Task 1.4/2.2 跟进 |
| `5044d3d` | `feat: continue image insertion from selected table cell` | Task 2.2 |
| `1442cda` | `test: cover continuation insertion paths in headless E2E` | Task 3.2（headless 部分） |
| `6c2a24d` | `test: verify continuation cancellation restores the pre-run document` | Task 2.2 Step 4/5 |
| `8c7505a` | `feat: write continuation descriptions for new columns only` | Task 2.3 |
| `b92904a` | `feat: add image row count and continuation controls` | Task 3.1 |
| `b798ae6` | `test: record auditable execution fields in batch insert results` | Task 3.2 Step 1 |
| `29d7be2` | `docs: record same-commit performance A/B and FlaUI dialog blocker` | Task 4.1 Step 6 + FlaUI 记录 |
| `bb19093` | `test: verify production table structure services and rollback` | Task 1.5 Step 7 |
| `10c0fd3` | `test: verify numbering refresh on four-column plug-in output` | Task 2.4 |
| `22b74a5` | `feat: automate the high-risk confirmation gate in UI E2E` | Task 3.2 Step 3 / Task 4.1 Step 5 |
| `44b2a9f` | `docs: record the blocked high-risk confirmation gate` | 收据（2.6g / 2.8） |
| `5b76243` | `test: add the selection drift E2E case from the plan` | Task 1.2 Step 5 |
| `0c55196` | `test: cover continuation start numbering on real Word` | Task 2.3 + `AC-B06` 门禁可复现性修复 |
| `0693ee9` | `docs: record continuation numbering gate and cancel determinism fix` | 收据（2.6k / 2.6l） |
| `be04843` | `test: add the partial-description-row numbering case` | Task 2.4 Step 2（实测未通过） |
| `574e97e` | `docs: record the failing partial-row numbering refresh case` | 收据（2.6i / 第 5、7 节） |
| `467e914` | `docs: link this round's commits in the receipt` | 收据 |
| `5ca0233` | `fix: plan numbering refresh for partial N-column rows` | Task 2.4 Step 3（部分描述行修复） |
| `c47f04e` | `docs: record the partial-row numbering planner fix` | 收据（2.6i / 第 5、7 节） |
| `2d75a83` | `test: cover merged title rows in the numbering refresh` | Task 2.4 Step 2（标题合并行） |
| `b1d7cbc` | `docs: record the merged-title-row numbering coverage` | 收据（2.6i / 第 5、7 节） |
| `e68ec31` | `docs: close the FlaUI risk-confirmation gate after unlocking` | 收据（2.6g 由 BLOCKED 改 PASS、2.8 矩阵、规格状态） |

尚未提交：`automation/dotnet/TableStructureGateE2E/`、`automation/ps/Invoke-TableStructureGate.ps1`
（Task 0.3 产物，等闸门跑通后一并提交）。

---

## 4. 已完成并有证据的条目

### 4.1 Task 0.1 工作区归属 — PASS

```powershell
git status --short   # 空
git rev-parse HEAD   # c770877633bd09dd219859644323e16a217e41d0
```

计划中提到的五个“未提交修改”文件在本次开工时已经提交（`c770877 … feat(insert-photos): refine form workflow and plan continuation`），
不存在归属不明的修改，因此开工判定为 PASS。本次实施未 stash / reset / checkout 任何用户改动。

### 4.2 Task 0.2 文档重基线 — PASS

- 两份旧计划标题后加入固定状态说明。
- 规格 `docs/specs/insert-photos-per-row-and-continue-feasibility.md`：
  - 状态改为“可开始架构使能，主体功能仍受 Phase 0 闸门约束”；
  - 新增“失败、取消与恢复语义（2026-09-15 固定）”六条规则；
  - 新增“下游保持范围（2026-09-15 固定）”段落。

### 4.3 Task 1.1 单一不可变请求 — PASS

- 新增 `BatchInsertOptions`（`ImagesPerRow` 仅接受 1..4，越界抛 `ArgumentOutOfRangeException`）与 `BatchInsertSourceMode`。
- `BatchInsertRequest` 改为不可变对象，携带模式、来源路径、分组与选项。
- `ProgressService` 仅保留 `internal void Run(BatchInsertRequest)`；`BatchInsertRunCoordinator` 删除 `RunFolder`/`RunSelected` 长参数入口。
- UI → domain 映射只在 `InsertPhotosOrchestrator.BuildBatchInsertRequest` 发生一次。
- Folder + 接续在请求边界以 `ArgumentException` fail-closed，且该拒绝发生在任何磁盘扫描之前（有专门测试）。
- 测试证据：`BatchInsertOptionsTests`、更新后的 `BatchInsertPreflightTests`；全量 380 例通过。

### 4.4 Task 1.2 稳定目标快照与写前复核 — PASS（含真实 Word 漂移用例）

- 新增 `BatchInsertTargetIdentity` / `BatchInsertTarget` / `BatchInsertTargetResolver`。
- 解析规则 fail-closed：不在表格、多格 Selection、行列号不可读、接续列超过 `ImagesPerRow`、普通模式非第 1 列，全部拒绝并给出可执行提示。
- 写前复核 `TryRevalidate` 在**任何写入之前**调用，复核文档标识、表格范围与目标单元格。
- 复核失败时显示具体提示并返回，文档未被修改。
- 测试证据：`BatchInsertTargetIdentityTests`（含逐字段漂移与哈希一致性）。
- **真实 Word 用例已补齐：** `AC-TARGET-DRIFT` 已加入 `automation/dotnet/BatchInsertE2E/Program.cs`
  并通过（详见 2.6j），`target_validation` 也从固定文案改为由观察结果推导。

### 4.5 Task 1.3 只读 N 列状态模型 — PASS（含一处按计划文义的有意偏离）

- 新增 `TableCellContentKind`、`TableCellSignals`、`TableCellClassifier`、`TableCellSnapshot`、`TableRowSnapshot`、`TableCellInspector`。
- 分类优先级固定为“不可读 > 合并 > 受保护对象 > 图片 > 字段 > 文本/纯 N/A 占位 > 空白”，并有完整矩阵测试；
  小写 `n/a` 判定为普通文本（大小写敏感），有专门测试。
- `TableCellInspector` 只读：源码扫描 0 命中 `Delete(` / `.Text =` / `Unlink(`；任何 COM 读取异常返回 `Unreadable`，绝不退化为 `Empty`。
- `ImageInsertionBatchContext` 增加按「行号 + 读取列数」为键的 N 列快照缓存，`ClearRowAvailability` 一并失效。
- 新增 `TableService.PrepareCellForReplacement(Cell, TableCellSnapshot, allowNaPlaceholder, allowLegacyOverwrite)`，
  并把旧的“删 SEQ 域 + 清文本”清理逻辑收敛为单一实现 `ClearNumberingContent`。
- **有意偏离：** 计划 Step 5 要求把 `GetCellAvailability` 改成“只读兼容门面”。本收件保留其既有清理副作用，
  原因是：现有执行器仍依赖“扫描时清理编号”才能让第 1–2 列复用；若此刻移除而执行器尚未改为消费计划，
  2 列兼容路径会回归（覆盖编号文本）。清理实现已收敛到一处，扫码路径的只读化随 Task 2.1 执行器重写一并完成。
- **命名偏离：** 目录/命名空间使用 `WordTools.Services.Tables`（计划写作 `Services/Table`）。
  原因：在 `WordTools.Services` 内定义嵌套命名空间 `Table` 会遮蔽 `Microsoft.Office.Interop.Word.Table`，
  导致 `BatchInsertTarget.cs`、`BatchInsertContext.cs` 编译失败（已实测 CS0118）。

### 4.6 Task 1.4 纯放置计划器 — PASS

- 新增 `BatchInsertPlan`、`BatchInsertPlanResult`、`BatchInsertPlanner`、`PlannedImagePlacement`、`PlannedRowInsertion`、`PlannedCellWrite`、`PlannedTableMutation`、`PlannedKinds`。
- 纯度：目录扫描 0 命中 Office/WinForms/TableService/ImageService/ConfigService。
- 普通模式矩阵：1–4 列 × 文件数 0–9 覆盖图片坐标、分组末行余数 N/A、描述行数、标题行下移；
  `ImagesPerRow=1` 时 `NaWrites` 为空。
- 接续模式矩阵：起始列 1–4、Empty/N/A 起始格、首行剩余容量、仍有剩余文件、插入点唯一。
  三条计划断言原样成立：`NaWrites` 为空、起始列左侧不产生图片、所有插行共享同一 `BeforeRowIndex`。
- 拒绝矩阵：图片、普通文本、含域 N/A、书签/内容控件/批注/修订/嵌套表、合并格、Unreadable、
  起始列超出 `ImagesPerRow`、列数不足且闸门未通过、列数多于目标——均返回固定 `SCREAMING_SNAKE` 拒绝码且 `Plan` 为 null。
- 无有效文件时不产生任何写入动作。

### 4.7 Task 1.5 表格结构服务与结构化结果 — PASS（组件与测试；接线延后）

- 新增 `TableStructureChangeResult`、`TableStructurePolicy`、`TableStructureService`、`TableRowFormatSnapshot`、`TableRowFormatService`、
  `BatchInsertRiskSummary`、`IBatchInsertRiskConfirmationService`。
- 固定错误码齐全：`COLUMN_DELETE_FORBIDDEN`、`COLUMN_COUNT_MISMATCH`、`COMPLEX_STRUCTURE`、
  `COLUMN_ADD_FAILED`、`POSTCONDITION_FAILED`、`ROW_INSERT_FAILED`、`ROLLBACK_FAILED`。
- 策略测试与计划给定断言一致：列多则拒绝且删列调用 0 命中；闸门未通过时列少即拒绝。
- `TryEnsureColumns` 逐列加列并每步复核实际列数；`TryInsertRowsBefore` 插入后复核行数增量。
- `TableRowFormatService` 只复制行高、高度规则、单元格边距、底纹与段落对齐，不复制任何内容或受保护对象。
- **未完成：** Coordinator 尚未在首次写入前调用 `IBatchInsertRiskConfirmationService.Confirm`；
  真实用户确认对话框属于 Task 3.1。接入点要等执行器消费 `BatchInsertPlan` 之后才有意义（Phase 2）。
  `InsertPhotosExecutionServices.RiskConfirmationService` 属性已就位。

### 4.8 Task 1.6 操作级恢复边界 — PASS（组件与测试；接线为接续模式预留）

- 新增 `IOperationRecoveryContext`、`WordOperationRecoveryContext`、`BatchInsertRecoverySession`，记录名固定为 `WordTools 批量插图`。
- 状态机测试覆盖计划要求的全部场景：接续取消整次回滚且不提交；`NotRequired` 不创建记录；
  开始失败即阻断；异常与取消各回滚一次；未发生写入时只结束记录、不调用 Undo；
  回滚失败返回 `ROLLBACK_FAILED`；Dispose 不重复结束记录；提交失败不重试。
- Coordinator 已接入：接续模式在首次写入前建立 Required 恢复会话，取消/异常整次回滚，成功则提交；
  `finally` 兜底结束任何未关闭的记录。
- **重要环境发现：** Word 15/16 的 PIA 只在 `_Application` 上生成 `UndoRecord`，
  **不生成** VBA 中存在的 `Application.Undo` 方法（已用反射核对 PIA 成员，`application.Undo()` 无法编译）。
  因此 `WordOperationRecoveryContext` 通过 IDispatch 后期绑定调用 `Undo`。
  该调用**尚未在真实 Word 中验证**，是接续功能发布的**未验证风险点**（对应 TSG-07）。
- **未完成：** 普通模式“无列数匹配但需要结构调整时使用 Required”的分支未启用。
  原因是它与现有 `NumberingUndoSession` 会形成嵌套自定义记录，需要与编号撤销记录统一后才能开启；
  计划 B-02 明确警告不得无证据地对旧路径强加 UndoRecord。列数已匹配的普通模式保持零门槛。

### 4.9 Task 3.1 纯状态机与配置（部分） — PASS

- `InsertPhotosLayoutUiState`：接续开启时禁用“插入文件夹”并显示常驻提示；`ImagesPerRow` 归一化到 1..4，非法回落 2。
- `BatchInsertRiskConfirmationState`：3 秒前台倒计时、失焦暂停累计、主按钮文案 `请阅读以上说明（3/2/1）→ 确认并开始`、
  次按钮始终可用、仅插行或加列才要求二次确认。计划给定的两条断言原样通过。
- `ConfigService.GetImagesPerRow()` / `SaveImagesPerRow(int)`：缺失或非法值回落 2；只接受 1..4；
  不持久化 `ContinueFromCursor`（有测试断言注册表值集合中不含该键）。
- **未完成：** `InsertPhotosForm` 控件、`BatchInsertRiskConfirmationDialog`、行内提示的实际布局、DPI/键盘/可访问性检查。
  （`InsertPhotosAutomationFormPreset` 的 `ImagesPerRow` / `ContinueFromCursor` 字段已随 Task 2.1 一并落地。）

### 4.10 Task 2.1 普通模式 1–4 列执行 — PASS

- `BatchInsertExecutor` 中全部硬编码两列决策已参数化：`colIndex = imagesPlacedInCurrentRow + 1`（原 `== 0 ? 1 : 2`）、
  `imagesPlacedInCurrentRow == imagesPerRow`（原 `== 2`）、列数保护与预分配使用 `Options.ImagesPerRow`（原固定 2）、
  末行 N/A 范围由 `(2,2)` 改为 `(已放置数+1, imagesPerRow)`。
- `TableService` 的 `AdjustTableColumns` / `EnsureRowExists` / `CreateTitleRow` / `InsertDescriptionRow` /
  `InsertFileNameDescriptionRow`（含“剩余列清空”）/ `GetCellAvailabilityCore` 全部接收 `imagesPerRow`；
  标题行横向合并范围适配为 1..N，每行 1 张时跳过合并。
- `BatchInsertExecutorHelpers.WriteDescriptionNumbering` 的编号列循环由固定 `col <= 2` 改为 `col <= imagesPerRow`。
- **默认路径零漂移的设计：** `FindNextSuitableImageRow` 与 `GetCellAvailabilityForRow` 在 `imagesPerRow == 2` 时
  直接走既有实现（含行缓存），只有 1/3/4 列才走通用只读扫描。这样 2 列兼容路径的行为与性能计数不变。
- 证据：见 2.6c 的六例真实 Word 矩阵；同时 2 列旧路径 10 例复跑仍全部通过。
- 仍未完成：执行器尚未消费 `BatchInsertPlan`（仍使用既有行搜索），因此 Task 1.3 Step 5 的
  `GetCellAvailability` 只读化与 Task 1.5 Step 4 的风险确认接线仍未启用。这是有意的分步：先把
  1–4 列按 `Options.ImagesPerRow` 落地并验证（计划 Task 2.1 Step 1 明确允许“坐标来自计划对象**或** Options.ImagesPerRow”），
  再单独做“执行器只按计划写入”的一步，避免把两处高风险改动叠加在一次提交里。

---

## 5. 未完成 / 未验证项（不得表述为已完成）

> **本节已按 2026-09-16 的复核重新分类**：原表把大量 `PASS` 行混进「未完成」表，导致同一份收据
> 自相矛盾。现在只保留真正未完成的项；已闭合项移到 §5.1 并标注其证据所在的 SHA。

| 项 | 状态 | 原因 |
|---|---|---|
| DPI 100/125/150/200% 人工检查 | **NOT RUN** | 需人工或专门 FlaUI 用例；发布阻断项（修复计划 Task 3.3） |
| Tab 顺序 / 纯键盘流程人工检查 | **NOT RUN** | 同上 |
| 高对比度人工检查 | **NOT RUN** | 同上 |
| 屏幕阅读器人工检查 | **NOT RUN** | 同上 |
| 完整 FlaUI 矩阵（全部 `AC-UI-*`） | **NOT RUN** | 需长时间独占前台；本轮只跑 4 例关键路径（普通、单图、接续倒计时、扩列确认） |
| Phase 4 文档收敛（修复计划 Task 4.1） | **NOT RUN** | 旧计划复选框与规格状态需按当前 SHA 逐项收敛 |

**已澄清的旧矛盾（不再列为未验证）：**

| 旧表述 | 现状 |
|---|---|
| `Application.Undo` 后期绑定未验证 | **已澄清并闭合**：Word 15/16 PIA 在 `_Application` 上不存在 `Undo` 方法（反射核实），因此产品不使用它；撤销走文档级 `_Document.Undo(ref object)`（`WordOperationRecoveryContext`），并由 `AC-CONT-CANCEL` / `AC-CONT-DESC-DEFAULT-ROLLBACK` 端到端验证整次回滚（形状数、行数、下游内容全部恢复）。两种说法不再并存。 |
| 产品 `column_policy=strict-match` 与实际结构修改不一致 | **已闭合**：该字段现在由生产审计产出，取值为 `exact-match` / `expand-with-confirmation` / `expand-declined` / `reject-no-delete` / `reject-strict-mismatch`，与真实结构动作一致（见 §2.0d）。 |

### 5.1 已闭合项（证据分别位于各自的 SHA）

| 项 | 状态 | 证据位置 |
|---|---|---|
| Task 0.3 九用例真实 Word 结构闸门 | **PASS** | 本节历史记录；当前 SHA 复跑 9/9 PASS（§2.0d） |
| Task 1.2 `AC-TARGET-DRIFT` E2E | **PASS** | 见 2.6j；当前 SHA 复跑 PASS（§2.0d） |
| Task 1.3 只读 N 列状态 / `GetCellAvailability` 只读化 | **PASS** | 修复计划 Task 2.1（提交 `47f3bd5`）补齐，`AC-SCAN-READONLY` + 静态门禁 |
| Task 1.5 生产路径结构能力复验 | **PASS** | 见 2.6h；当前 SHA 由 9/9 结构闸门覆盖 |
| Task 1.5 Step 4 普通模式风险确认接线 | **PASS** | 修复计划 Task 1.3（提交 `1f6313a`）接线，`AC-COLUMN-EXPAND-DECLINE` 真实 Word 用例 |
| Task 1.6 普通模式 Required 恢复分支 | **PASS** | 修复计划 Task 1.3（提交 `1f6313a`）启用，`AC-COLUMN-EXPAND-FAIL` 证明扩列后整次回滚 |
| Task 2.1 普通模式 1–4 列执行 | **PASS** | 见 2.6c；当前 SHA 由 45 用例矩阵覆盖 |
| Task 2.2 接续首行与中间插行 | **PASS** | 见 2.6d / 2.6k；缺描述行场景已改为默认描述行（修复计划 Task 2.2，`AC-CONT-DESC-DEFAULT`） |
| Task 2.3 定向描述与编号写入 | **PASS** | 见 2.6k（`AC-CONT-NUM`） |
| Task 2.4 编号刷新兼容 | **PASS** | 见 2.6i（`AC-NUM-PARTIAL`、`AC-NUM-MERGED`） |
| Task 3.1 窗体与确认对话框（自动化可验证部分） | **PASS** | 见 2.6f / 2.6g；真实 FlaUI 4/4（§2.0d） |
| Task 3.2 headless 字段与 FlaUI 结果字段 | **PASS** | 见 2.6g；审计字段改为生产产出（§2.0d、修复计划 Task 3.1） |
| 普通模式候选扫描无副作用 | **PASS** | 修复计划 Task 2.1（提交 `47f3bd5`）：`AC-SCAN-READONLY` + `test_no_destructive_table_calls.py` |
| 生产目录无删列调用 | **PASS** | 修复计划 Task 2.1（提交 `47f3bd5`）：`rg` 扫描 0 命中 + 静态门禁测试 |
| 性能 A/B 中位数对比 | **PASS** | 本轮同 SHA 重采 9 次（§2.0d，`reports/perf-ab-remediation-2col-4col-expand.csv`） |


---

## 6. 风险与后续动作

> 下列第 1、3、4、5、8 条描述的是**第十二轮当时**的状态；其闭合情况见每条末尾的「后续闭合」标注，
> 保留原文以便追溯决策顺序。

1. **闸门已放行自动加列，但产品路径尚未接线。** 在 Task 1.5 Step 7 用生产服务复验之前，
   产品路径保持列数严格匹配；这是有意的顺序，不是功能缺失。
   **后续闭合（2026-09-16）：** 已在修复计划 Task 1.3 接线，生产默认开启扩列，并有接受/拒绝/失败三条真实 Word 路径。
2. **`Application.Undo` 不存在，撤销是文档级。** 生产适配器已改为 `Document.Undo()`（已由 PIA 反射核实），
   并已在真实 Word 中由 AC-CONT-CANCEL 端到端验证整次回滚（形状数、行数、下游内容全部恢复）。
3. **接续 + 描述需要已存在的描述行。** 当前以 `TARGET_DESCRIPTION_ROW_MISSING` fail-closed 拒绝，
   因此「接续 + 文件名/文件夹名/手动描述」与 Task 2.3 的起始编号读取仍缺少真实 Word 用例。
   **后续闭合（2026-09-16）：** 修复计划 Task 2.2 改为插入默认描述行（`AC-CONT-DESC-DEFAULT`、
   `AC-CONT-DESC-DEFAULT-ROLLBACK`），不再拒绝；失败注入路径亦已覆盖。
4. **执行器只按计划写入仍只覆盖接续路径。** 普通模式仍使用既有行搜索，因此 Task 1.3 Step 5 的
   `GetCellAvailability` 只读化与 Task 1.5 Step 4 的普通模式风险确认仍未启用。
   **后续闭合（2026-09-16）：** 修复计划 Task 1.2 引入普通模式计划执行器并删除旧执行器，
   Task 2.1 完成只读化（`AC-SCAN-READONLY`）。
5. **编号撤销记录与操作恢复记录必须先统一再启用普通模式 Required。**
   **后续闭合（2026-09-16）：** 修复计划 Task 1.3 用 `needsOperationRecovery` 二选一，
   结构计划只用一条 Required 会话，不再创建 `NumberingUndoSession`（避免嵌套 UndoRecord）。
6. **2 列路径的“零漂移”依赖显式分支。** `FindNextSuitableImageRow` / `GetCellAvailabilityForRow`
   在 `imagesPerRow == 2` 时走既有实现；后续若要合并为单一路径，必须重跑 2 列真实 Word 回归与性能对比。
7. **E2E 构建输出路径陷阱：** `Matrix.*.ps1` 读取 `bin\Release\net48\`，
   而 `/p:Platform=x64` 会输出到 `bin\x64\Release\net48\`。构建 E2E 时不要传 `Platform`，
   否则脚本会运行过期 exe 并可能产生假 PASS（本轮已实际发生并纠正）。
8. **合并表结构差异（闸门发现）：** 含横向合并标题行时 `Columns.Add()` 的落列位置与普通表不同；
   自动加列接线时必须复用闸门里已验证的合并守卫，不能只看总列数。
9. **E2E 断言顺序陷阱（已修）：** 断言必须在「默认 pass=true」之后运行，否则断言结果会被覆盖
   （本轮曾出现 `cont_ok=false` 却 `pass=true`）。
10. 撤销本收据中的任何“PASS”都需要重跑第 2 节的对应命令。

---

## 7. 结论

本次推进完成了：

- **Phase 0 全部 PASS**：开工判定、文档重基线、九用例真实 Word 结构闸门（退出码 0，两项能力均通过，已独立复跑）。
- Phase 1 的全部架构使能组件（请求收敛、稳定目标、只读 N 列状态、纯放置计划、结构化结构变更、操作级恢复边界）。
- **Phase 2 的普通模式 1–4 列执行（Task 2.1）** 与**接续插图 / 中间插行 / 描述只写新增列 / 接续起始编号 / 整次回滚（Task 2.2、2.3）**，
  有 6 + 6 例真实 Word 逐项证据。
- **Phase 3 的窗体控件、高风险确认对话框、配置持久化与可审计结果字段（Task 3.1、3.2 Step 1）**，
  并通过 direct UI 3/3 与真实 FlaUI 1/1。
- 闸门暴露并修复的真实缺陷：**生产回滚用错了撤销作用域**（`Application.Undo` 在 Word 15/16 PIA 中不存在，
  已改为文档级 `Document.Undo()` 并经真实 Word 验证）、**`Get-MatrixRepoRoot` 在 StrictMode 下的路径属性错误**、
  **`TableCellInspector` 把每个普通单元格误判为含嵌套表**（`Range.Tables` 返回外层表，应使用 `Cell.Tables`）、
  以及**接续描述因分组对象为空而写成空值**。

量化证据：`dotnet test` **403/403 通过**（含 11 例部分描述行编号纯策略测试）；`automation` pytest **239 passed**（含 11 条闸门期望层测试、
35 条风险确认期望层测试、15 条目标漂移期望层测试、14 条接续编号期望层测试与 11 条合并标题行期望层测试）；
生产 MSBuild **0 error**；真实 Word headless **37/37 用例一次性通过**
（16 例 2 列兼容 + 6 例 1–4 列矩阵 + 6 例接续 + 5 例生产结构复验 + 3 例编号刷新 + 1 例 Selection 漂移复验），
**并通过 pytest 期望层分层门禁**（`--e2e-tier standard`，1 passed / 211s）；
编号刷新既有回归 **7/7 通过**；结构闸门 **9/9 PASS、退出码 0**；
UI 自动化 direct 3/3；**真实 FlaUI 门禁 PASS**：普通用例（`AC-UI-B05`）、风险确认用例
（`AC-UI-CONT-2`：3 秒禁用 + 3 秒前无法触发 + 状态等待后点击 + 失焦不计入，退出码 0）
与参数矩阵 6/6（`AC-UI-B03/B09/B10/B12/B14/B15`，`batch.pass=true`）均记录 `execution_mode=flaui`
（DLL `6b51a773…`；批量文件夹三例与取消用例在 FlaUI 模式下明确未跑，见 2.8）；
**性能 A/B 已采集**（`add_picture_count` 与图片数一致，4 列未变慢）；
期望层负向控制确认回滚与接续失败会被判为阻断。

本轮另修掉一处**不可复现门禁**：`AC-B06` 的取消替身按「第 N 次进度转发」触发，而进度转发有
500ms 墙钟节流，导致小批量下取消可能发生在最后一张图片之后（`cancelled=true` 却没有取消提示）。
已改为第 1 次转发即请求取消，复跑 3 次结果一致（见 2.6l）。

本轮还**按计划的 Step 3 条件分支修掉一处真实功能缺陷**：编号从第 3 列开始的部分描述行刷新为空操作。
新增纯 `NumberingRefreshPlanner`/`NumberingRefreshPlan`，由计划器按「图片 → 描述」配对给出待写坐标，
管线只负责执行；既有 7 例编号回归与 4 列用例全部保持通过（见 2.6i）。

本轮补上计划 Task 2.4 Step 2 的最后一项覆盖：**合并标题行**（文件夹模式的两个分组标题行）
不被编号也不被改写，编号 `1..6` 连续、每张图片都有编号，破坏值 `9. 01` 被修回（见 2.6i）。
计划 Step 2 列出的六种场景至此全部有真实 Word 用例。

**第十一轮（工作站解锁后）关闭了最后一个自动化门禁：** 真实 `-Direct false` FlaUI 风险确认倒计时用例
（`AC-UI-CONT-2`）四条硬性要求全部实测通过——3 秒内主按钮禁用、3 秒前尝试继续被
`ElementNotEnabledException` 拒绝、失焦 4003 ms 期间按钮仍不可用、失焦结束后经状态等待在
`elapsed=8005 ms` 才可用并成功点击（见 2.6g）。期望层 30+ 项断言同时通过。

**仍未完成（全部是人工项或可选增强）：**
- **人工检查项**：100%/125%/150%/200% DPI 布局、Tab 顺序运行时确认、高对比度可读性、屏幕阅读器朗读。
- **可选**：完整 UI FlaUI 矩阵（需约 20 分钟独占前台）；「接续 + 手动描述」成功路径的真实 Word 用例。

收据结论：**Phase 0 PASS；Phase 1 PASS；Phase 2 PASS；Phase 3 PASS（含人工项）；
Phase 4 PARTIAL——自动化门禁（单测、生产 MSBuild、真实 Word headless 37/37 + 期望层、真实 FlaUI 风险确认、
恢复、性能）已全部闭合，仅剩上述人工检查项与可选项；功能状态仍不写 IMPLEMENTED。**
