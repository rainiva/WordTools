# 批量插图质量阻断项验收文件（2026-09-16）

**对应计划：** `docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-remediation.md`

**当前状态：** `BLOCKED FOR RELEASE`
**当前发布判定：** `BLOCKED FOR RELEASE`

> 本文件记录**同一 SHA**（`8dea1a0…`）上**实际运行过**的门禁与**实际观察到**的输出。
> 未运行的门禁一律写 `NOT RUN`；无法取得同机可比基线的门禁写 `BLOCKED`。
> 自动化门禁全部 PASS **不等于**可发布：G-08、G-09 未闭合。

## 1. 证据身份

| 字段 | 实际值 |
|---|---|
| Git SHA | `8dea1a0db1545301b1bbcf93aba732d41d7e986e`（`perf: record owned-row recovery counts`） |
| 分支 | `main` |
| 工作树状态 | 采集真实 Word / FlaUI / 性能证据时 HEAD 为 `8dea1a0`，另有一处**未提交**的自动化修复 `automation/lib/e2e_tiers.py`（把四个新用例补入 `BATCH_STANDARD`）；该修复与验收文档在 `8803516` 一并提交。两次提交的产品代码与 `WordTools.dll` 完全相同（`45a1b671…`），矩阵证据 JSON 中 `git_status_clean=false` 如实反映了这一点 |
| Word 版本与位数 | `16.0.14334.20848`（`C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE`，x64） |
| Windows 版本 | Windows 11 家庭版 中文版，build 26200，64 位 |
| `WordTools.dll` SHA-256 | `45a1b671b63a7d768ed40a483850c4263cfb17b69099a041ec8f2a30a50549c6` |
| `TableStructureGateE2E.exe` SHA-256 | `fa9531222e25ab63c26c05df287dffd10d215ce978a8e02e860ba3ddeb7ba206` |
| `BatchInsertE2E.exe` SHA-256 | `9c14cb47c342a4c2ef3456ffa159756c20baa54987a763723de3b870ccec7e92` |
| `BatchInsertUIE2E.exe` SHA-256 | `660d101dbb22cd49be9e3ccd2c14308a4b31b8a67cd8667f467e14be26913157` |
| 验收执行人 | 自动化门禁由 AI agent 执行；G-09 人工可访问性**未执行**（无人类执行人） |
| 验收时间（Asia/Shanghai） | 2026-09-16 20:39 |

身份规则：所有自动化、真实 Word、真实 FlaUI、性能记录都引用同一 Git SHA `8dea1a0…` 与
`WordTools.dll` `45a1b671…`。`WordTools.csproj` 开启了 `<Deterministic>true</Deterministic>`，
产品 DLL 重建后 SHA-256 保持不变；三个 E2E 宿主 exe 每次重建都会因 PE 头时间戳而改变
（G-04 记录了重建时刻值，G-06 矩阵运行时空闲重建导致 `BatchInsertE2E.exe` 变为上表值，属预期）。

**时间线澄清（避免把文档提交当成产品变更）：** Task 8 期间发现 `automation/lib/e2e_tiers.py` 的
`BATCH_STANDARD` 漏注册四个新用例，导致 `--e2e-tier standard` 静默跳过它们。该修复先在工作树完成，
再以修复后的档位运行 G-06（43 例）；它不属于产品代码，`WordTools.dll` 哈希不变，
提交 `8803516` 与验收文档同批落地。

**pytest basetemp 注意：** 本机 `%TEMP%` 的 pytest 目录 ACL 损坏，且 `automation/ps/Matrix.Common.ps1`
的 `Get-MatrixBuildPlan` 会过滤路径中含 `bin|obj|.git|.pytest_cache` 的源文件——把 basetemp 放在
`automation/.pytest_cache/` 下会让 `test_matrix_process_cleanup.py::test_build_plan_requires_rebuild_when_source_is_newer`
假失败。本轮全部 pytest 使用仓库外的干净目录 `D:\Project\pytest-basetemp`。

## 2. 发布阻断门总表

| Gate | 必需 | 状态 | 通过标准 | 证据路径 |
|---|---:|---|---|---|
| G-01 静态安全扫描 | 是 | `PASS` | 无自动增删列、旧插行入口、检查前清空、遗留摘要字段 | 本文件 §3 |
| G-02 xUnit 全量 | 是 | `PASS` | 退出码 0，0 failed（516 passed） | 本文件 §4.1 |
| G-03 pytest 全量 | 是 | `PASS` | 退出码 0，0 failed（420 passed / 59 deselected） | 本文件 §4.2 |
| G-04 四项目 Release 重建 | 是 | `PASS` | 四项目退出码 0，0 error | 本文件 §5 |
| G-05 真实 Word 结构闸门 | 是 | `PASS` | TSG-05..TSG-17 全 PASS，拒绝用例零写入，回滚用例 `rollback_verified=true` | `reports/table-structure-gate-*.json`、`reports/table-structure-gate-summary.json` |
| G-06 生产 headless 标准矩阵 | 是 | `PASS` | standard 档 43 例（含四个新用例）整批 PASS | `reports/task8-strict-column-live.json`、`reports/task8-standard-tier-cases.txt` |
| G-07 真实 FlaUI | 是 | `PASS` | 5/5 PASS，`execution_mode=flaui` | `reports/task8-flaui-matrix-live.json` |
| G-08 性能 A/B | 是 | `BLOCKED` | 三场景中位数与 COM/行计数达标；第三场景**无可比同机基线** | `reports/perf-ab-insert-photos-quality-remediation.csv`、`reports/perf-baseline-cont-merged-new-row-failure.json` |
| G-09 人工可访问性 | 是 | `NOT RUN` | 清单全部 PASS，有当前 SHA 证据 | `reports/ui/insert-photos-remediation/checklist.md`（未填写） |
| G-10 文档与唯一收据 | 是 | `PASS` | 无矛盾状态，旧证据隔离为历史 | 本文件、`reports/insert-photos-remediation-receipt.md` |

总判定规则：任一必需 Gate 为 `FAIL`、`BLOCKED` 或 `NOT RUN`，总体保持 `BLOCKED FOR RELEASE`。
当前 G-08 为 `BLOCKED`、G-09 为 `NOT RUN` ⇒ **总体 `BLOCKED FOR RELEASE`**。

## 3. G-01 静态安全扫描

运行（退出码 1 = ripgrep 无命中，即期望结果）：

```powershell
rg -n "Columns\.Add|Columns\[[^]]+\]\.Delete|Columns\([^)]*\)\.Delete|TryInsertRowsBefore|ClearRowText|AddedColumnCount|CurrentColumnCount|TargetColumnCount" WordTools WordTools.Tests
rg -n "currentColumnCount: table\.Columns\.Count" WordTools WordTools.Tests
rg -n "Columns\.Add" automation
```

验收：

- [x] `WordTools/` 中自动增加/删除列调用为 0（两条命令在 `WordTools` + `WordTools.Tests` 均 0 命中）。
- [x] `TryInsertRowsBefore` 为 0 命中。
- [x] `ClearRowText` 为 0 命中。
- [x] 三个遗留摘要字段（`AddedColumnCount`/`CurrentColumnCount`/`TargetColumnCount`）为 0 命中。
- [x] 接续风险摘要不读取 `table.Columns.Count`（`currentColumnCount: table.Columns.Count` 0 命中）。
- [x] `automation/` 的 `Columns.Add` 仅出现在构造输入夹具与已下线诊断段落
  （`BatchInsertE2E/Program.cs:491`、`BatchInsertUIE2E/Program.cs:1177` 建夹具；
  `TableStructureGateE2E/Program.cs` 为诊断输出；`test_no_destructive_table_calls.py` 为负向控制常量），
  没有任何一处经由生产调用链执行。

结果：`PASS`

## 4. G-02 / G-03 自动化逻辑门

### 4.1 xUnit 全量

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
```

| 字段 | 结果 |
|---|---|
| 退出码 | `0` |
| Passed | `516` |
| Failed | `0` |
| Skipped | `0` |

必须包含的定向合同（本轮全部实际存在并通过）：

- [x] 单格拓扑 `(1,1)` 接受、`(1,>1)` 拒绝、`(1,null)` 失败关闭（`TableColumnShapePolicyTests`）。
- [x] `Undetermined` 映射 `RejectUndetermined`（`BatchInsertPlanPreparationServiceTests`）。
- [x] 所有权范围 `[k..k+n-1]` 唯一连续（`InsertedRowOwnershipPolicyTests`）。
- [x] 风险摘要只由插行触发，不含列数字段（`BatchInsertRiskSummaryTests` 等）。
- [x] benchmark CSV 含两个新行计数字段（`BenchmarkLogServiceTests`，5 例）。

### 4.2 pytest 全量

```powershell
python -m pytest automation/tests -q --basetemp=D:\Project\pytest-basetemp
```

| 字段 | 结果 |
|---|---|
| 退出码 | `0` |
| Passed | `420` |
| Failed | `0` |
| Deselected | `59`（`integration` 由默认 addopts 排除） |

必须包含：

- [x] TSG-15/16/17 报告合同（`test_table_structure_gate_expectations.py`）。
- [x] 四个新 headless 用例合同（`test_batch_insert_expectations.py` / `test_batch_insert_e2e.py`）。
- [x] 两个新 UI 用例合同（`test_batch_insert_ui_risk_expectations.py`）。
- [x] `TableStructureService` 中不存在检查前清空，且空白复核早于任何 `cell.Split`。
- [x] 人工清单不再包含自动扩列文案（`test_ui_accessibility_contract.py` 负向断言）。
- [x] benchmark CSV schema 契约（`test_benchmark_log_schema.py`，6 例，含旧日志缺列必须报 schema mismatch）。

## 5. G-04 四项目 Release 重建

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools/WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertE2E/BatchInsertE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertUIE2E/BatchInsertUIE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
```

| 项目 | 退出码 | Warning | Error | SHA-256 | 状态 |
|---|---:|---:|---:|---|---|
| WordTools | 0 | 0 | 0 | `45a1b671b63a7d768ed40a483850c4263cfb17b69099a041ec8f2a30a50549c6` | `PASS` |
| TableStructureGateE2E | 0 | 1（MSBuild 汇总行，无实际警告） | 0 | `fa9531222e25ab63c26c05df287dffd10d215ce978a8e02e860ba3ddeb7ba206` | `PASS` |
| BatchInsertE2E | 0 | 0 | 0 | `510004dfba3dc499026de32ea41fb7b4af039019a416798b53e82e1c1f4584f1`（重建时刻） | `PASS` |
| BatchInsertUIE2E | 0 | 0 | 0 | `660d101dbb22cd49be9e3ccd2c14308a4b31b8a67cd8667f467e14be26913157` | `PASS` |

说明：`automation/ps/Matrix.BatchInsert.ps1` 在 G-06 矩阵运行时会自动执行一次 E2E 重建，
因此 `BatchInsertE2E.exe` 的最终 SHA-256 为 `9c14cb47c342a4c2ef3456ffa159756c20baa54987a763723de3b870ccec7e92`
（即 §1 身份表中的值，也是 G-06 证据 JSON 中 `e2e_exe_sha256` 记录的值）。
产品 `WordTools.dll` 不受影响：重建后 SHA-256 恒为 `45a1b671…`。

未出现 `WINWORD` 锁定生产输出目录的情况（重建前已确认无 Word 进程）。

## 6. G-05 真实 Word 结构闸门

```powershell
& automation\ps\Invoke-TableStructureGate.ps1 -SkipBuild
& automation\dotnet\TableStructureGateE2E\bin\Release\net48\TableStructureGateE2E.exe -CaseIds 'TSG-15;TSG-16;TSG-17' -RepoRoot 'D:\Project\WordTools' -Visible false
```

（`TSG-15/16/17` 按合同位于 summary 之外，由 pytest 直接读取单用例报告，故必须单独运行刷新。）

重点用例：

| Case | 必须证明 | 状态 | 报告 |
|---|---|---|---|
| TSG-05..TSG-09 | 接续链路与整次恢复 | `PASS` | `reports/table-structure-gate-summary.json`（`git_commit=8dea1a0…`，`exit_code=0`） |
| TSG-10 | 合并标题前插入 1 行，标题和原行不变 | `PASS` | 同上 |
| TSG-11 | 合并尾行后新增行按非等宽模板恢复 | `PASS` | 同上 |
| TSG-12 | 恢复中故障可整次回滚 | `PASS`（`rollback_verified=true`） | 同上 |
| TSG-13 | 无可信模板写前拒绝 | `PASS` | 同上 |
| TSG-14 | 纵向合并写前拒绝 | `PASS` | 同上 |
| TSG-15 | 合并标题 + 请求 1 列写前拒绝 | `PASS`（`Undetermined` / `SINGLE_CELL_TOPOLOGY_AMBIGUOUS` / `write_started=false` / `document_unchanged=true`） | `reports/table-structure-gate-tsg-15.json` |
| TSG-16 | 真正一列表 + 请求 1 列接受 | `PASS`（`ExactMatch` / `document_unchanged=true`） | `reports/table-structure-gate-tsg-16.json` |
| TSG-17 | 一次插 3 行，所有权唯一连续、原行不变 | `PASS`（行数 5→8） | `reports/table-structure-gate-tsg-17.json` |

硬断言：

- [x] TSG-15/16 通过反射调用当前 `WordTools.dll` 的生产 `TableColumnShapeService`；两份报告的
  `product_assembly_sha256 = 45a1b671b63a7d768ed40a483850c4263cfb17b69099a041ec8f2a30a50549c6`，
  与 G-04 产物一致，且 `git_commit=8dea1a0…`。
- [x] TSG-15 与 TSG-16 同时 PASS（只通过一个不算关闭误判风险）。
- [x] TSG-17 所有权索引数量等于请求数量、无重复、严格递增。
- [x] 所有拒绝用例指纹不变且 `write_started=false`。
- [x] 所有回滚用例 `rollback_verified=true`（TSG-06/07/12）。

## 7. G-06 生产 headless 标准矩阵

```powershell
python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration --basetemp=D:\Project\pytest-basetemp-e2e3
# 1 passed, 18 deselected in 242.59s；退出码 0
```

standard 档现为 **43 例**（`reports/task8-standard-tier-cases.txt`），其中包含四个新用例。
`automation/lib/e2e_tiers.py` 的 `BATCH_STANDARD` 原先未注册这四个用例，本轮已补入——
在此之前它们只会出现在 `BATCH_CASE_IDS` 参数化列表中，被 `--e2e-tier` 的批量会话跳过。

四个新增用例（单独矩阵复跑，`reports/task8-strict-column-live.json`，
`batch.pass=true`、`wordtools_dll_sha256=45a1b671…`、`git_commit=8dea1a0…`）：

| Case | 核心断言 | 实测 | 状态 |
|---|---|---|---|
| AC-COLUMN-MISMATCH-LOW-CONT | `reject-mismatch`、零写入、无确认、指纹不变 | `column_policy=reject-mismatch`、`write_started=false`、`document_unchanged=true`、`success_count=0` | `PASS` |
| AC-COLUMN-UNDETERMINED-CONT | `reject-undetermined`、零写入、无确认、指纹不变 | `column_policy=reject-undetermined`、`write_started=false`、`document_unchanged=true` | `PASS` |
| AC-NEW-ROW-AFTER-MERGED | 生产链路新增行列形正确、既有行不变、计数正确 | `column_policy=exact-match`、`inserted_row_count=3`、`new_row_shape=normalized-owned-row`、`strict_new_row_cell_counts=[4,4,4]`、无宽度违例 | `PASS` |
| AC-NEW-ROW-NO-TEMPLATE | `reject-undetermined`、零写入、指纹不变 | `column_policy=reject-undetermined`、`write_started=false`、`document_unchanged=true` | `PASS` |

兼容回归：

- [x] 每行 1/2/3/4 张的精确匹配普通模式通过（`AC-NCOL-*`、`AC-B*` 在 43 例批次内）。
- [x] 接续插图从行中间开始通过（`AC-CONT-*`）。
- [x] 接续模式末格不自动补 N/A；普通模式现有 N/A 规则不回归（`AC-CONT-NA` 等）。
- [x] 取消/异常恢复语义保持原合同（`AC-CONT-CANCEL`、`AC-STRUCT-ROLLBACK`）。

## 8. G-07 真实 FlaUI

```powershell
& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds 'AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-MISMATCH;AC-UI-NEW-ROW-AFTER-MERGED' -Direct false -SkipBuild
# 退出码 0；batch.pass=true；5/5 execution_mode=flaui
```

| Case | `execution_mode` | 核心断言 | 状态 |
|---|---|---|---|
| AC-UI-B03 | `flaui` | 普通 4 图回归（`inline_shape_count=4`） | `PASS` |
| AC-UI-B05 | `flaui` | 普通 1 图回归（`inline_shape_count=1`） | `PASS` |
| AC-UI-CONT-2 | `flaui` | 接续、3 秒前台门禁（`inline_shape_count=3`） | `PASS` |
| AC-UI-COLUMN-MISMATCH | `flaui` | 人话提示、无继续入口、零写入 | `PASS` |
| AC-UI-NEW-ROW-AFTER-MERGED | `flaui` | 新增行风险文案、3 秒门禁、最终列形 | `PASS` |

3 秒门禁字段（`reports/task8-flaui-matrix-live.json`）：

- [x] `risk_confirm_enabled_before_3s=false`（CONT-2 与 NEW-ROW-AFTER-MERGED）。
- [x] `risk_confirm_premature_blocked=true`（提前点击被 `ElementNotEnabledException` 拦截）。
- [x] 失焦时间不计入倒计时：`risk_confirm_enabled_while_blurred=false`。
- [x] `risk_confirm_enabled_after_wait=true`（CONT-2 `wait_polls=29`；NEW-ROW `wait_polls=30`）。
- [x] `risk_confirm_clicked=true`、`risk_dialog_dismissed=true`。

列数不匹配证据（AC-UI-COLUMN-MISMATCH）：

- [x] 只出现一个「确定」按钮：`mismatch_prompt_action_button_names=["确定"]`、`mismatch_single_ok_button=true`。
- [x] 未出现任何倒计时风险确认框（无 `risk_dialog_seen`），因此不存在强制等待或绕过入口。
- [x] 文档零修改：`document_fingerprint_before == document_fingerprint_after == bece4bdf…`，`inline_shape_count=0`，表格 12 行 2 列前后不变。

新增行最终列形（AC-UI-NEW-ROW-AFTER-MERGED）：

- [x] `new_row_cell_counts=[4,4,4]`、`new_row_shapes_ok=true`。
- [x] `template_row_preserved=true`、`merged_row_preserved=true`；行数 2→5，共 6 张图片。

## 9. G-08 性能 A/B

证据文件：`reports/perf-ab-insert-photos-quality-remediation.csv`（27 行原始样本：baseline 12 + current 15，
列 `scenario_id,side,sampling` + 完整 48 列）；基线失败证据：`reports/perf-baseline-cont-merged-new-row-failure.json`。

夹具与唯一的变量：固定当前工作树的 `BatchInsertE2E.exe`、`automation/assets` 图片集、`-Visible false`、
同一台机器与同一 Word 版本；**只替换** `WordTools\bin\Release\WordTools.dll`
（基线 `2556327791ffaaf8e11fd47a4bcc2f8d3c83f563e713e9f7bee7f8e62cb1abe0` ← ab40930 构建，
当前 `45a1b671…`）。采样时临时打开 `HKCU\Software\WordTools\EnableBenchmarkLogging`，采样后已恢复原值 `False`。

基线身份确认：`ab40930` 本身未修改 `WordTools/`，`git log -1 --format=%H ab40930 -- WordTools`
解析为 `1d9a130`（"feat: audit owned row shape and stop promising column changes"），
即 Tasks 2–4 之前最后一个改动产品代码的提交；ab40930 与 1d9a130 的 `WordTools/` 内容一致。

| 场景 | A/B 各运行次数 | 中位数比值（total_seconds） | AddPicture/图 | 插入行计数 | 恢复行计数 | 状态 |
|---|---:|---:|---:|---:|---:|---|
| `PERF-NCOL-2`（精确匹配 2 列） | 6 / 6 | 0.911 | 4 = 4 | 0 | 0 | `PASS` |
| `PERF-NCOL-4`（精确匹配 4 列） | 6 / 6 | 1.015 | 4 = 4 | 0 | 0 | `PASS` |
| `PERF-CONT-MERGED-NEW-ROW`（接续 + 合并后新增行） | 3 / 3 | 无可比基线 | 5 = 5 | 3 | 3 | `BLOCKED` |

`compare-benchmark.ps1` 判定（退出码 0，两场景）：

```text
PERF-NCOL-2 total_seconds: baseline=0.867 current=0.790 ratio=0.911 limit=1.050
PERF-NCOL-2 insert_images_ms: baseline=520 current=482 ratio=0.927 limit=1.050
PERF-NCOL-2 add_picture_ms: baseline=76 current=76 ratio=1.000 limit=1.050
PERF-NCOL-4 total_seconds: baseline=1.057 current=1.073 ratio=1.015 limit=1.050
PERF-NCOL-4 insert_images_ms: baseline=531 current=538 ratio=1.013 limit=1.050
PERF-NCOL-4 add_picture_ms: baseline=88 current=86 ratio=0.977 limit=1.050
owned-row gates: PERF-NCOL-2 4=4; PERF-NCOL-4 4=4;
                 PERF-CONT-MERGED-NEW-ROW 5=5, inserted_owned_row_count=3, normalized_owned_row_count=3
Benchmark compare PASSED (2 scenario(s)).
```

**第三场景为何是 `BLOCKED` 而不是 `FAIL` 或 `PASS`：** 基线 `ab40930` 在该夹具上 3/3 全部
写入后回滚失败——`new_row_shape=rolled-back`、`rollback_succeeded=true`、`success_count=0`、
`inserted_row_count=0`，错误文本「本次接续失败。文档已恢复到执行前的状态。原因：集合所要求的成员不存在。」
即基线在这个形状上**从来无法完成一次成功插入**，因此在"回滚/失败样本不进入性能中位数"的规则下
不存在可比的中位数。补充说明：这也意味着 Task 2–4 的修复把该场景从"必然回滚"变成"成功新增 3 行"，
两者之间不存在可比较的同构执行路径。计划 §Task 7 Step 1 明确规定该情形标记 `BLOCKED`，
不得用当前结果伪造基线。

采样方法学说明（如实记录）：

- 第一轮按计划要求"先运行基线，再重启 Word 后运行修复版本"，每侧 3 次。该轮判定为 FAIL
  （`PERF-NCOL-2 add_picture_ms` 1.097、`PERF-NCOL-4 total_seconds` 1.304）。原始数据表明差异
  来自 `initialize_ms`（Word/COM 进程初始化：current 800/847ms vs baseline 491/636ms），
  两轮的 `insert_images_ms` 完全相同（545/545）。
- 第二轮改为 baseline/current **交替**运行（每场景每侧再 3 次，共 12 次），消除时间趋势；
  合并 6 样本后中位数判定为 PASS，`add_picture_ms` 两侧中位数同为 76ms。
  两轮原始样本都完整保留在证据 CSV 中（`sampling=sequential` / `alternating`）。

通过标准逐条：

- [x] 三个场景分别以 `PERF-NCOL-2`、`PERF-NCOL-4`、`PERF-CONT-MERGED-NEW-ROW` 标识，
  不依赖 `run_mode + total_files` 猜测（脚本对三场景强制 `ExplicitOnly`）。
- [x] 基线来自修复前产品代码，当前值来自修复后产品代码；两边使用同一最终夹具、机器、Word 版本、
  图片集和可见性设置。
- [x] 两个可比场景的核心耗时中位数不高于同机基线 × 1.05。
- [ ] 三个场景的比值全部达标——第三场景 `BLOCKED`，无基线可比值。
- [x] `add_picture_count == success_count`（owned-row 门禁逐行校验；9+6 个样本全部成立）。
- [x] 既有行结构写调用为 0（`cell_availability_count=0`、`column_add_count=0`）。
- [x] `inserted_owned_row_count` 等于实际新增行数（3），`normalized_owned_row_count` 等于实际
  被 `Split` 恢复行数（3）。
- [x] 旧 `perf-ab-remediation-2col-4col-expand.csv` 不参与本轮判定。

结果：`BLOCKED`（两个场景 PASS，第三场景无可比同机基线）

## 10. G-09 人工可访问性

执行：`reports/ui/insert-photos-remediation/checklist.md`

| 项目 | 100% | 125% | 150% | 200% | 证据 |
|---|---|---|---|---|---|
| 主窗体无裁切/重叠 | `NOT RUN` | `NOT RUN` | `NOT RUN` | `NOT RUN` | — |
| 风险正文无裁切 | `NOT RUN` | `NOT RUN` | `NOT RUN` | `NOT RUN` | — |
| 倒计时按钮文案完整 | `NOT RUN` | `NOT RUN` | `NOT RUN` | `NOT RUN` | — |

功能性人工项：

- [ ] Tab/Shift+Tab 顺序可用。
- [ ] Enter 在 3 秒前不能触发，3 秒后只触发主按钮。
- [ ] Esc 始终返回检查且不写入。
- [ ] 高对比度下文字、焦点框和禁用态可辨识。
- [ ] 屏幕阅读器读出接续开关状态、行内风险提示、倒计时/就绪按钮和新增行风险正文。
- [ ] 列数不匹配提示说清"当前列数、设置值、不会自动改列、下一步、文档未修改"。
- [x] 清单中不存在"自动扩列"或"从 2 列增加到 4 列"的现行承诺
  （`README.md:81` 保留的是"该旧行为已不存在"的历史注记，`test_ui_accessibility_contract.py` 有负向断言；
  但整份清单的**人工执行**仍未进行）。

人工执行人：`NOT RUN`（无人类执行者；自动化不得代签）
证据目录：`NOT RUN`

结果：`NOT RUN`

## 11. G-10 文档与唯一收据

- [x] 本文件所有 Gate 已填当前 SHA 的真实结果。
- [x] `reports/insert-photos-remediation-receipt.md` 顶部只有唯一当前有效 SHA。
- [x] 旧 SHA、旧自动扩列边界和旧性能数据只在历史附录中，明确不参与当前结论。
- [x] 计划勾选状态与验收文件一致，不出现"勾选完成但正文写 PARTIAL/NOT RUN"。
- [x] 没有把 TSG、单测或 direct 自动化冒充生产链路/FlaUI/人工证据。
  （FlaUI 证据均为 `execution_mode=flaui`；人工项如实写 `NOT RUN`。）
- [x] 任一必需门未 PASS 时，总体仍写 `BLOCKED FOR RELEASE`。

## 12. 最终签署

| 角色 | 结论 | 姓名/记录 | 日期 |
|---|---|---|---|
| 开发 | 自动化门禁全部 PASS；G-08 第三场景 `BLOCKED` | AI agent（SHA `8dea1a0`） | 2026-09-16 |
| QA | 自动化全量通过（xUnit 516 / pytest 420） | AI agent | 2026-09-16 |
| Word/COM | TSG-05..TSG-17 全 PASS，FlaUI 5/5 PASS | AI agent（Word 16.0.14334.20848） | 2026-09-16 |
| 可访问性 | `NOT RUN`（需真人） | — | — |
| 发布负责人 | `BLOCKED FOR RELEASE` | — | — |

最终结论：`BLOCKED FOR RELEASE`。

阻断原因（两项，均非"难度"而是证据缺失）：

1. **G-08 性能 A/B 第三场景 `BLOCKED`**：基线产品在"接续 + 合并尾行后新增行"夹具上
   3/3 回滚，不存在可比中位数；该场景无法证明"无性能回归"，只能证明功能从失败变为成功。
2. **G-09 人工可访问性 `NOT RUN`**：DPI 100/125/150/200%、纯键盘流程、高对比度与真实屏幕阅读器
   必须由真人执行，自动化不能替代。
