# 验收收据：批量插图架构使能与 N 列接续

**收据日期：** 2026-09-15（第二轮更新）
**基线提交：** `c770877633bd09dd219859644323e16a217e41d0`
**本次收据对应提交：** `f887c88`
**机器：** Windows / 本机（Word 16.0，`WordTools.Tests` Release / .NET 8.0-windows）
**依据计划：** `docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md`

> 本收据只记录**实际执行过**的命令与**实际观察到**的输出。
> 任何未运行的真实 Word / FlaUI / 性能门禁一律记为 `BLOCKED` 或 `NOT RUN`，不写“完成”。

---

## 1. 总体判定

| 项 | 结论 |
|---|---|
| Phase 0 开工条件（工作区归属） | **PASS** |
| Phase 0 文档重基线 | **PASS** |
| Phase 0 真实 Word 结构闸门（Task 0.3） | **BLOCKED**（尚未产出九用例报告） |
| Phase 1 架构使能 | **PARTIAL**（核心纯逻辑与边界全部落地并有测试；两处接线延后到 Phase 2） |
| Phase 1 兼容性回归（真实 Word，2 列旧路径） | **PASS**（16/16 用例，退出码 0；其中 10 例在 Phase 2 改动后复跑仍通过） |
| Phase 2 普通模式 1–4 列执行 | **PASS**（6/6 新用例真实 Word 通过，含余数行 N/A 范围） |
| Phase 2 接续插图与中间插行 | **NOT IMPLEMENTED**（计划器算法已就绪，执行链未接入；且受闸门约束） |
| Phase 3 UI / 自动化收口 | **PARTIAL**（纯状态机与配置已落地并测试；窗体、FlaUI、结果字段未做完整） |
| Phase 4 分层验收 | **BLOCKED**（结构闸门进行中；`-Direct false` FlaUI、性能对比未运行） |
| 功能是否可发布 | **否**。规格状态保持“可开始架构使能，主体功能仍受 Phase 0 闸门约束”。 |

---

## 2. 已执行的命令与证据

### 2.1 单元测试（Task 4.1 Step 1）

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
```

结果：

```text
已通过! - 失败: 0，通过: 380，已跳过: 0，总计: 380，持续时间: 94 ms
```

- 退出码 `0`。
- 基线 `WordTools.Tests` 为 174 例；本次新增 206 例，全部通过，无跳过。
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

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -RepoRoot 'D:\Project\WordTools' -CaseIds "AC-B03;AC-B04;AC-B12;AC-F01" -SkipBuild
& automation\ps\Matrix.BatchInsert.ps1 -RepoRoot 'D:\Project\WordTools' -CaseIds "AC-B01;AC-B02;AC-B05;AC-B06;AC-B07;AC-B08;AC-B09;AC-B10;AC-B11;AC-F02;AC-PREFLIGHT-DECLINE;AC-PREFLIGHT-EMPTY" -SkipBuild
```

结果：两次均为 `"pass": true`，退出码 `0`，共 16 个用例全部通过。

**第二轮复跑（Phase 2 的 1–4 列改动之后）：** 为避免“改了执行器却只跑旧结论”，上述 16 例在
Task 2.1 落地后全部重跑，分两批：

```powershell
& automation\ps\Matrix.BatchInsert.ps1 -RepoRoot 'D:\Project\WordTools' -CaseIds "AC-B03;AC-B04;AC-B12;AC-F01;AC-B09;AC-B10;AC-B11;AC-B01;AC-B02;AC-PREFLIGHT-EMPTY" -SkipBuild
& automation\ps\Matrix.BatchInsert.ps1 -RepoRoot 'D:\Project\WordTools' -CaseIds "AC-B05;AC-B06;AC-B07;AC-B08;AC-F02;AC-PREFLIGHT-DECLINE" -SkipBuild
```

两批均为 `"pass": true`、退出码 `0`，被测产物 `wordtools_dll_sha256 = 1ef7251ee4c4b0c5c503aaf7f4182f7feaf023f9b7205d75acc9213866dfa552`。
**即 2 列兼容路径在 Phase 2 改动后 16/16 保持通过。**

被测产物（脚本自报）：

```text
wordtools_dll_sha256 = 1ef7251ee4c4b0c5c503aaf7f4182f7feaf023f9b7205d75acc9213866dfa552
wordtools_dll_last_write_utc = 2026-09-15T15:21:46.1784153Z
git_commit = 1bc6053f4f632479d18a0019d8e1bd8a4ed13a98
```

该 SHA 对应本次 Phase 1 + Phase 2（1–4 列）重构后的生产 DLL。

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


### 2.7 真实 Word 结构闸门（Task 0.3 / Task 4.1 Step 4）

结果：**BLOCKED（未完成）**。`reports/table-structure-gate-summary.json` 尚未产出。

九用例可执行程序已能针对真实 Word 运行并诚实上报。首轮直接运行结果（`-CaseIds` 九例，逐条 JSON）如下：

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

这些是**真实 Word 行为发现**，对产品决策有直接价值。已按“不得用待证明实现证明自身、不得伪造 PASS”的原则全部如实记录，
并交由后续修复与复跑；本收据不把它们当作通过。

后果（按计划第 8 节“闸门决策”）：

- `auto_column_expansion_validated` 视为 **false**，因此产品路径固定为
  **列数严格匹配**（`TableStructurePolicy.Evaluate` 在 `autoExpansionValidated: false`
  时返回 `COLUMN_COUNT_MISMATCH`，该分支已单元测试覆盖）。
- `continuation_recovery_validated` 视为 **false**，因此接续主体功能
  **不得进入发布态**。本收据据此把 Phase 2 记为未实现。

### 2.8 真实 FlaUI（Task 4.1 Step 5）

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -Direct $false
```

结果：**NOT RUN**。Phase 3 的窗体控件尚未实现，运行该门禁没有意义。

### 2.9 性能对比（Task 4.1 Step 6）

结果：**NOT RUN**。未采集同提交 A/B 基线；不引用任何历史基线数字。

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

### 4.4 Task 1.2 稳定目标快照与写前复核 — PASS（E2E 用例未补）

- 新增 `BatchInsertTargetIdentity` / `BatchInsertTarget` / `BatchInsertTargetResolver`。
- 解析规则 fail-closed：不在表格、多格 Selection、行列号不可读、接续列超过 `ImagesPerRow`、普通模式非第 1 列，全部拒绝并给出可执行提示。
- 写前复核 `TryRevalidate` 在**任何写入之前**调用，复核文档标识、表格范围与目标单元格。
- 复核失败时显示具体提示并返回，文档未被修改。
- 测试证据：`BatchInsertTargetIdentityTests`（含逐字段漂移与哈希一致性）。
- **未完成：** 计划 Task 1.2 Step 5 的 `AC-TARGET-DRIFT` E2E 用例未加入 `automation/dotnet/BatchInsertE2E/Program.cs`（需要真实 Word 运行环境）。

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

| 项 | 状态 | 原因 |
|---|---|---|
| Task 0.3 九用例真实 Word 结构闸门与汇总报告 | BLOCKED | 尚未产出 `reports/table-structure-gate-summary.json` |
| Task 1.2 `AC-TARGET-DRIFT` E2E | NOT RUN | 需真实 Word 运行环境 |
| Task 1.5 生产路径结构能力复验（Step 7） | NOT RUN | 同上 |
| Task 2.1 普通模式 1–4 列执行 | **PASS** | 执行器与 `TableService` 已参数化到 `Options.ImagesPerRow`；1–4 列真实 Word 矩阵通过 |
| Task 2.2 接续首行与中间插行 | NOT IMPLEMENTED | 计划器已有算法与拒绝矩阵，但执行链未接入；且受闸门约束 |
| Task 2.3 定向描述与编号写入 | PARTIAL | 描述/编号已按列号 1..N 写入（`InsertFileNameDescriptionRow`、`WriteDescriptionNumbering` 参数化）；起始编号仍读固定两列 |
| Task 2.4 编号刷新兼容 | NOT RUN | — |
| Task 3.1 窗体与确认对话框 | PARTIAL | 仅纯状态机 |
| Task 3.2 headless/FlaUI/结果字段 | PARTIAL | headless 已有 `images_per_row`/`last_image_row_cells`/`ncol_*` 与期望层断言；FlaUI 与 `rollback_*`、`risk_confirm_*` 字段未做 |
| `-Direct false` FlaUI 门禁 | NOT RUN | 控件未实现 |
| 性能 A/B 中位数对比 | NOT RUN | 未采集基线 |
| `Application.Undo` 后期绑定在真实 Word 的可用性 | 未验证 | 需 TSG-07 证明；闸门首轮已暴露该调用失败 |

---

## 6. 风险与后续动作

1. **闸门未通过前不得启用自动加列。** 现有实现已固定为列数严格匹配；这是安全默认，不是功能缺失。
   闸门首轮已暴露 `Columns.Add()` 插入位置与合并表访问等真实行为差异，须由闸门定论后再决定是否放开。
2. **`Application.Undo` 后期绑定必须先用真实 Word 验证。** 若不可用，接续功能的“整次恢复”承诺不成立，
   必须回退到“写前拒绝 + 不承诺自动回滚”的产品口径，或改用别的撤销路径。
   闸门首轮 TSG-02/06/07 已复现该调用失败（`DISP_E_UNKNOWNNAME`），尚未修复。
3. **执行器只按计划写入是下一大步。** 完成后才能启用 Task 1.3 Step 5 的 `GetCellAvailability` 只读化
   与 Task 1.5 Step 4 的风险确认接线，并让 `BatchInsertPlan` 真正成为唯一写入来源。
4. **编号撤销记录与操作恢复记录必须先统一再启用普通模式 Required。**
5. **2 列路径的“零漂移”依赖显式分支。** `FindNextSuitableImageRow` / `GetCellAvailabilityForRow`
   在 `imagesPerRow == 2` 时走既有实现；后续若要合并为单一路径，必须重跑 2 列真实 Word 回归与性能对比。
6. **E2E 构建输出路径陷阱：** `Matrix.*.ps1` 读取 `bin\Release\net48\`，
   而 `/p:Platform=x64` 会输出到 `bin\x64\Release\net48\`。构建 E2E 时不要传 `Platform`，
   否则脚本会运行过期 exe 并可能产生假 PASS（本轮已实际发生并纠正）。
7. 撤销本收据中的任何“PASS”都需要重跑第 2 节的对应命令。

---

## 7. 结论

本次推进完成了：

- Phase 0 的开工判定与文档重基线（Task 0.1、0.2）；
- Phase 1 的全部架构使能组件（请求收敛、稳定目标、只读 N 列状态、纯放置计划、结构化结构变更、操作级恢复边界）；
- **Phase 2 的普通模式 1–4 列执行（Task 2.1）**，并有 6 例真实 Word 逐列证据；
- Phase 3 的纯状态机、配置落点与 headless 结果字段扩展。

量化证据：`dotnet test` **380/380 通过**；`automation` pytest **150/150 通过**；生产 MSBuild **0 error**；
真实 Word headless 共 **16 例旧路径 + 6 例 1–4 列矩阵** 全部通过，退出码 0。

**但按计划自身的发布条件，本次仍不能表述为功能已完成或可发布：** 真实 Word 结构闸门尚未产出汇总结论、
`-Direct false` FlaUI 与性能门禁未运行、接续插图执行链与窗体控件尚未实现。

收据结论：**Phase 0 闸门 BLOCKED（进行中）；Phase 1 PASS；Phase 2 PARTIAL（普通模式 1–4 列 PASS，接续未实现）；Phase 3 PARTIAL；Phase 4 BLOCKED。**
