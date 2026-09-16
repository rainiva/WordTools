# 批量插图发布阻断修复实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在保留普通 1–4 列和接续插图能力的前提下，把列数行为收紧为“只读判定、严格匹配、失败即停”：程序不得对既有表格自动加列或删列；唯一允许的列形恢复只发生在本次操作刚插入、仍为空白且可由可信普通行模板证明结构的新行上。所有模式都必须经过“文件预检 → 只读快照 → 列形判定 → 完整计划 → 必要风险确认 → 恢复边界 → 按计划写入 → 后置条件”的生产链路，并在同一 Git SHA 上重新闭合验收。

**Architecture:** 保留已经验证的 `BatchInsertOptions`、稳定目标、纯 `BatchInsertPlanner`、计划准备边界、模式执行器、恢复会话和风险确认对话框；移除自动扩列能力及其计划动作。新增独立的行列形解析/快照边界，将列数判断固定为 `ExactMatch / Mismatch / Undetermined`；`Mismatch` 和 `Undetermined` 均在首次写入前终止。新增行由结构服务在操作内完成“插入 → 仅对操作自有空白行按可信模板恢复列形 → 后置条件复核”，Coordinator 仍只负责编排，不承载 Word 表格修复算法。

**Tech Stack:** C# / .NET Framework 4.8 / Microsoft Office Interop Word / WinForms / xUnit（`net8.0-windows`）/ pytest / PowerShell / FlaUI / Visual Studio MSBuild。

## Global Constraints

- 所有源码和中文文档修改只允许使用精确补丁；禁止整文件回写。
- 当前工作树必须保持可归因；执行前记录 `HEAD` 和 `git status --short`，不得 stash、reset 或覆盖未知修改。
- 批量插图生产路径禁止任何 `Columns.Add`、`Columns.Delete` 或等价的整表自动增删列；现有结构与 `ImagesPerRow` 不一致时必须在首次写入前提示并终止。
- 列数来源必须是经过验证的普通未合并图片行；不得把混合宽度表格的 `Table.Columns.Count` 当作无条件真值。无法可靠判定时返回 `Undetermined`，不得猜测或尝试修复既有行。
- 唯一例外是本次操作新插入的空白行：结构服务可以在同一恢复会话内，依据写前捕获的可信普通行模板恢复为 N 列；不得拆分、合并或修复操作开始前已经存在的行。
- 新行恢复前必须同时证明“由本次调用插入、仍为空白、无图片/域/书签/内容控件/批注/修订/嵌套表、模板为 1–4 列未合并普通行”；任一条件不成立即失败并回滚。
- `column_policy` 必须记录 `exact-match`、`reject-mismatch` 或 `reject-undetermined`；历史 `expand-*` 值只允许存在于带日期的历史证据中。
- 候选行和候选格扫描必须只读；只有最终计划中的目标格可以调用 `PrepareCellForReplacement`。
- 普通模式继续允许既有图片/文字覆盖，但不得覆盖受保护对象；接续模式只允许 Empty 或大小写严格为 `N/A` 的纯文本占位。
- 勾选接续插图时，末格自动补 `N/A` 必须明确提示为停用；接续模式涉及插行或覆盖占位时继续使用说人话的风险确认，确认按钮在对话框持续位于前台累计至少 3 秒后才可用。
- 列数不匹配提示是终止提示，不提供“仍然继续”按钮，也不借用 3 秒风险确认让用户绕过结构校验。
- 普通模式取消在文件边界停止并保留已成功项目；接续取消整次回滚。
- 普通模式出现已处理的单文件失败时继续；结构失败或未处理致命异常时整次回滚。
- 接续需要描述而不存在兼容描述行时，插入新的描述行并使用普通默认描述样式；不得继续返回 `TARGET_DESCRIPTION_ROW_MISSING`。
- 接续不得改变现有列宽、AutoFit 或整表宽度策略。
- 单元测试、生产 MSBuild、真实 Word、真实 `-Direct false` FlaUI、人工可访问性检查必须分层报告；任一必需层未运行不得标为可发布。
- 原实施计划的复选框只能凭当前提交对应的证据更新，不能按“代码看起来存在”批量勾选。

> **2026-09-16 边界变更说明：** 本文 Phase 0–4、§5–§9 是此前“允许受控自动扩列”方案的实施台账和审查记录，保留用于追溯，不再代表当前产品边界，也不得作为新版本发布证据。当前权威实施顺序、验收条件和审查结论从 **Phase 5 / §10** 开始；凡旧段落与本页顶部 Goal、Architecture、Global Constraints 或 Phase 5 冲突，均以后者为准。

---

## 0. 已确认基线与修复边界

### 0.1 当前已确认事实

1. `BatchInsertRunCoordinator` 的普通模式在计划、风险确认和恢复会话之前调用 `TableService.AdjustTableColumns`。
2. `TableService.AdjustTableColumns` 在现有列数大于目标值时执行 `tbl.Columns[i].Delete()`，异常只写 Debug 日志。
3. 原计划的删除列扫描路径写成 `WordTools/Services/Table`，没有覆盖实际文件 `WordTools/Services/TableService.cs`。
4. 普通模式仍依赖会清除编号的 `GetCellAvailability`；接续模式已经使用只读 `TableCellInspector` 和最终目标准备动作。
5. `BatchInsertPlanner`、`TableStructureService`、风险确认、恢复会话和接续计划执行器均已存在，可复用而不是重新设计。
6. 结构闸门与生产服务级复验已经证明“受控加列、插行和 Document.Undo 恢复”在当前 Word 环境可行，但普通用户路径尚未接线。
7. 现有验收收据存在旧段落与新段落并存、顶部提交与当前 HEAD 不一致、Phase 1 同时写 PARTIAL/PASS 等可追溯性问题。

### 0.2 本计划不做的事项

- 不全量拆分 `TableService`、`ImageService`、`ConfigService` 或编号流水线。
- 不允许自动删列，也不增加“确认后删列”选项。
- 不把普通模式改成所有文件任一失败就整批回滚。
- 不改变接续复选框“不持久化”的决定。
- 不以补写文档替代真实 Word 或真实 FlaUI 证据。

### 0.3 目标生产链路

```text
UI request
  → stable target resolve/revalidate
  → validate all image files
  → read-only table snapshot
  → BatchInsertPlanner.CreatePlan
  → reject / risk confirmation
  → choose recovery policy
  → execute planned structure mutations
  → execute planned cell/image writes
  → postcondition + audit fields
  → commit or rollback
```

---

## Phase 0 — 先锁住数据安全缺陷

### Task 0.1：建立当前基线和可复现失败证据

**Files:**
- Inspect: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Inspect: `WordTools/Services/TableService.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`

**Interfaces:**
- Produces: `AC-COLUMN-DELETE-GUARD` 和 `AC-COLUMN-STRICT-GUARD` 两个先失败的生产链路用例。
- Consumes: 当前 `InsertPhotosExecutionServices.CreateHeadless`、表格语义指纹和现有结果 JSON。

- [x] **Step 1: 记录执行基线**

  证据：`git status --short`（仅未跟踪的 `.vscode/` 与本计划文档，跟踪文件干净，均未改动）、
  `git rev-parse HEAD` = `345a2567aaf6b174bebab954e35395e29b8c187e`。判定：工作区可归因，继续执行。

```powershell
git status --short
git rev-parse HEAD
git log -1 --oneline
```

Expected: 工作区干净，保存当前 SHA；若工作区不干净，状态写 `BLOCKED` 并停止，不自动处理修改。

- [x] **Step 2: 增加四列降为两列的负向 E2E**

  证据（提交 `64c4fdd`）：`& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild`
  —— 修复前退出码 1，修复后退出码 0。`AC-COLUMN-DELETE-GUARD` 修复前 `columns 4→2`、`document_unchanged=false`、
  `guard_warnings=[]`；修复后 `4→4`、`document_unchanged=true`、`write_started=false`、`guard_warning_seen=true`。
  用例实现：`automation/dotnet/BatchInsertE2E/Program.cs`（夹具 + `RunColumnGuardCase` + `ApplyColumnGuardAssertions`）。
  实现说明：夹具用 `BuildColumnFixture/WriteFixtureImages` 构造 4 列表（只构造文档状态，不经生产执行路径）。

在 `BatchInsertE2E/Program.cs` 中增加 `AC-COLUMN-DELETE-GUARD`：创建 4 列表格，在第 3、4 列写入唯一标记和图片，使用普通模式 `ImagesPerRow=2` 发起请求。结果必须包含：

```csharp
payload["column_policy"] = "reject-no-delete";
payload["columns_before"] = 4;
payload["columns_after"] = table.Columns.Count;
payload["document_unchanged"] = beforeFingerprint == afterFingerprint;
payload["write_started"] = false;
```

期望条件：

```csharp
pass = table.Columns.Count == 4
    && beforeFingerprint == afterFingerprint
    && warningContains("不会自动删除表格列")
    && successCount == 0;
```

- [x] **Step 3: 增加止血阶段二列请求四列的负向 E2E**

  证据（提交 `64c4fdd`）：同一命令中 `AC-COLUMN-STRICT-GUARD` 修复前 `columns 2→4`、`write_started=true`（隐式扩列），
  修复后 `2→2`、`document_unchanged=true`、`write_started=false`、`risk_confirmation_asked=false`，退出码 0。
  能力开关通过 `InsertPhotosExecutionServices.CreateHeadless(..., autoColumnExpansionEnabled:false)` 显式注入
  （见 `BuildServices` 与 `IsExpansionCapabilityCase`）。

通过 `InsertPhotosExecutionServices.CreateHeadless` 显式注入 `new BatchInsertExecutionPolicy(false)`，执行普通模式 `ImagesPerRow=4`。Phase 0 中它与生产默认值一致；Phase 1 启用生产扩列后，此用例仍作为“能力被关闭时必须 fail-closed”的长期回归：

```csharp
payload["case_id"] = "AC-COLUMN-STRICT-GUARD";
payload["column_policy"] = "reject-strict-mismatch";
payload["risk_confirmation_required"] = false;
payload["columns_before"] = 2;
payload["columns_after"] = table.Columns.Count;
payload["document_unchanged"] = beforeFingerprint == afterFingerprint;
payload["write_started"] = false;
```

Expected: 2 列保持 2 列、指纹不变、零图片写入，且不会错误弹出“允许扩列”的确认框。真正的扩列拒绝确认用例在 Task 1.3 接线完成后加入。

- [x] **Step 4: 写期望层测试并证明当前代码失败**

  证据（提交 `64c4fdd`）：期望层分支见 `automation/lib/expectations.py`（`AC-COLUMN-*-GUARD`），
  单测见 `automation/tests/test_batch_insert_expectations.py`（`test_column_delete_guard_rejects_without_change`、
  `test_strict_column_guard_is_noop` 与 11 条负向控制）。
  `python -m pytest automation/tests/test_batch_insert_expectations.py -q` → 33 passed（退出码 0）。
  真实红灯由上面 Step 2/3 的命令证明（修复前退出码 1），期望值未按现状修改。
  注意：本仓库的期望层测试是纯 payload 断言，真正的「当前代码失败」由真实 Word 用例承担。

```python
def test_column_delete_guard_rejects_without_change(result):
    assert result["case_id"] == "AC-COLUMN-DELETE-GUARD"
    assert result["columns_before"] == 4
    assert result["columns_after"] == 4
    assert result["document_unchanged"] is True
    assert result["write_started"] is False


def test_strict_column_guard_is_noop(result):
    assert result["case_id"] == "AC-COLUMN-STRICT-GUARD"
    assert result["column_policy"] == "reject-strict-mismatch"
    assert result["risk_confirmation_required"] is False
    assert result["columns_before"] == result["columns_after"] == 2
    assert result["document_unchanged"] is True
    assert result["write_started"] is False
```

Run:

```powershell
python -m pytest automation/tests/test_batch_insert_expectations.py -q
& automation/ps/Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild
```

Expected before fix: `AC-COLUMN-DELETE-GUARD` FAIL，并明确显示列数或指纹改变；不得修改期望来迁就现状。

- [x] **Step 5: 把失败证据写入收据**

  证据（提交 `64c4fdd`）：`docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md` §2.0
  「发布阻断复现与止血（2026-09-16，修复计划 Phase 0）」，含基线 SHA `345a256`、命令、修复前后退出码、
  前后列数、指纹结论与 `BLOCKED FOR RELEASE` 判定。

收据新增“发布阻断复现”小节，记录 Git SHA、命令、退出码、前后列数、首个指纹差异和 `BLOCKED` 结论。

- [x] **Step 6: 保留红灯并进入止血修复**

  证据：红灯只存在于实现过程的工作区；同一提交 `64c4fdd` 同时包含失败用例转绿与生产修复，
  仓库历史中没有已知失败的提交（`git log -1 --oneline` = `64c4fdd fix: reject destructive batch column reduction`）。

本任务只建立可复现红灯，不单独提交一个已知失败的仓库状态。保持本任务的 E2E、期望层和收据修改在工作区中，立即执行 Task 0.2；Task 0.2 转绿后把失败测试和生产修复放入同一提交。

### Task 0.2：建立不可绕过的列策略和安全能力开关

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertExecutionPolicy.cs`
- Modify: `WordTools/Services/InsertPhotosExecutionServices.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertExecutionPolicyTests.cs`

**Interfaces:**
- Produces: `BatchInsertExecutionPolicy.AutoColumnExpansionEnabled` 和 `ResolveColumnAction(int actual, int requested)`。
- Consumes: 已验证的 `TableStructurePolicy` 语义。

- [x] **Step 1: 写列策略失败测试**

  证据（提交 `64c4fdd`）：`WordTools.Tests/BatchInsertExecutionPolicyTests.cs`
  （8 条 `InlineData` 的 `ResolveColumnAction_is_fail_closed` + 2 条补充断言）。
  `dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertExecutionPolicyTests`
  → 10 passed（退出码 0）。
  适配说明：生产策略枚举是内部类型，public 测试方法签名不能暴露它，因此 `InlineData` 传 `(int)` 期望值并在断言处转换；
  测试内容与计划给出的用例等价。

```csharp
[Theory]
[InlineData(4, 2, true, BatchInsertColumnAction.RejectWouldDelete)]
[InlineData(2, 4, false, BatchInsertColumnAction.RejectStrictMismatch)]
[InlineData(2, 4, true, BatchInsertColumnAction.Expand)]
[InlineData(3, 3, true, BatchInsertColumnAction.Keep)]
public void ResolveColumnAction_is_fail_closed(
    int actual, int requested, bool expansionEnabled, BatchInsertColumnAction expected)
{
    var policy = new BatchInsertExecutionPolicy(expansionEnabled);
    Assert.Equal(expected, policy.ResolveColumnAction(actual, requested));
}
```

Run:

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertExecutionPolicyTests
```

Expected: FAIL，因为类型尚不存在。

- [x] **Step 2: 实现只读策略对象**

  证据（提交 `64c4fdd`）：`WordTools/Services/BatchInsert/BatchInsertExecutionPolicy.cs`
  （内部 `BatchInsertColumnAction` + 内部 `BatchInsertExecutionPolicy`，语义与计划片段一致）。
  生产默认值：`InsertPhotosExecutionServices.ExecutionPolicy` 与
  `BatchInsertRunCoordinator` 的缺省策略都是 `autoColumnExpansionEnabled:false`；
  该值不进入 UI、不写入注册表。
  说明：`CreateHeadless` 用 `bool autoColumnExpansionEnabled` 显式注入能力，而不是把内部类型放进 public 签名
  （`InsertPhotosExecutionServices.CreateHeadless` 是 public，内部类型作参数会触发 CS0051）。

```csharp
internal enum BatchInsertColumnAction
{
    Keep,
    Expand,
    RejectWouldDelete,
    RejectStrictMismatch
}

internal sealed class BatchInsertExecutionPolicy
{
    internal BatchInsertExecutionPolicy(bool autoColumnExpansionEnabled)
    {
        AutoColumnExpansionEnabled = autoColumnExpansionEnabled;
    }

    internal bool AutoColumnExpansionEnabled { get; }

    internal BatchInsertColumnAction ResolveColumnAction(int actual, int requested)
    {
        if (actual > requested) return BatchInsertColumnAction.RejectWouldDelete;
        if (actual == requested) return BatchInsertColumnAction.Keep;
        return AutoColumnExpansionEnabled
            ? BatchInsertColumnAction.Expand
            : BatchInsertColumnAction.RejectStrictMismatch;
    }
}
```

止血阶段生产 `CreateDefault()` 必须使用 `new BatchInsertExecutionPolicy(false)`；headless 测试可以注入 `true` 验证策略本身，但在 Phase 1 的完整计划、确认和恢复接线完成前，生产路径不得启用扩列。Task 1.3 最后一步再把生产值改为 `true`。该值不是用户设置，不允许通过 UI 或注册表绕过。

- [x] **Step 3: 在 Coordinator 首次写入前执行硬拒绝**

  证据（提交 `64c4fdd`）：`WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
  在接续分支返回之后、`AdjustTableColumns`／`SetTableFixedColumnWidth`／编号清理／预分配之前执行
  `_executionPolicy.ResolveColumnAction(tbl.Columns.Count, options.ImagesPerRow)` 并分别用
  `RejectWouldDelete`／`RejectStrictMismatch` 提前返回（两条提示都说明原因与下一步）。
  **有意偏离计划措辞**：拒绝只作用于普通模式；接续模式从不调整列数，
  对它套用「列数多于每行图片数即拒绝」会误伤合法的宽表接续（AC-CONT-* 回归反证）。

在普通与接续分支共同的目标复核之后、任何 `AdjustTableColumns`、固定列宽、编号清理或预分配之前执行：

```csharp
var columnAction = _executionPolicy.ResolveColumnAction(
    target.Table.Columns.Count,
    request.Options.ImagesPerRow);

if (columnAction == BatchInsertColumnAction.RejectWouldDelete)
{
    _notificationService?.ShowWarning(
        "当前表格列数多于每行图片数。为避免删除第 3、4 列及其中内容，本次未执行。请新建匹配列数的表格后重试。",
        "未修改文档");
    return;
}

if (columnAction == BatchInsertColumnAction.RejectStrictMismatch)
{
    _notificationService?.ShowWarning(
        "当前表格列数与每行图片数不一致。安全扩列功能尚未启用，本次未执行。",
        "未修改文档");
    return;
}
```

此步骤只建立安全保险。止血提交的生产策略为 `false`，所以列数不足走 `RejectStrictMismatch`；`Expand` 只在测试注入中出现。Phase 1 完整接线之前不得直接加列。

- [x] **Step 4: 验证保险生效**

  证据（提交 `64c4fdd`）：
  `dotnet test ... --filter FullyQualifiedName~BatchInsertExecutionPolicyTests` → 10 passed；
  `& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild`
  → 退出码 0、`batch.pass=true`，4→4 与 2→2、完整指纹不变、`write_started=false`（DLL `6c0cf808…`）。
  另有完整 standard 档位回归 **39/39、退出码 0**（含新增两例与 1–4 列列数匹配夹具）。

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertExecutionPolicyTests
& automation/ps/Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-DELETE-GUARD;AC-COLUMN-STRICT-GUARD" -SkipBuild
```

Expected: 单测 PASS；真实 Word 用例分别证明 4→4、2→2，完整指纹不变且没有开始写入。

- [x] **Step 5: 提交安全保险**

  证据：提交 `64c4fdd`（`fix: reject destructive batch column reduction`）。
  实际纳入范围＝计划清单 + 本次新增/改动的文件：
  `WordTools/Services/BatchInsert/BatchInsertExecutionPolicy.cs`、`WordTools/Services/InsertPhotosExecutionServices.cs`、
  `WordTools/Services/ProgressService.cs`（内部构造函数重载）、`WordTools/Services/InsertPhotosOrchestrator.cs`（传递策略）、
  `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`、两个 csproj、
  `WordTools.Tests/BatchInsertExecutionPolicyTests.cs`、`automation/dotnet/BatchInsertE2E/Program.cs`、
  `automation/lib/expectations.py`、`automation/lib/e2e_tiers.py`、`automation/tests/test_batch_insert_expectations.py`、
  收据 `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`。

```powershell
git add WordTools/Services/BatchInsert/BatchInsertExecutionPolicy.cs WordTools/Services/InsertPhotosExecutionServices.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertExecutionPolicyTests.cs automation/dotnet/BatchInsertE2E/Program.cs automation/lib/expectations.py automation/tests/test_batch_insert_expectations.py docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md
git commit -m "fix: reject destructive batch column reduction"
```

---

## Phase 1 — 让普通模式真正计划后写入

### Task 1.1：提取计划准备服务

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs`

**Interfaces:**
- Produces: `TryPrepare(BatchInsertRequest, BatchInsertTarget, BatchInsertExecutionPolicy, out BatchInsertPreparedRun, out string)`。
- Consumes: `FileService.BatchValidateImageFiles`、`TableCellInspector`、`BatchInsertPlanner.CreatePlan`。

- [x] **Step 1: 定义不可变准备结果**

  证据（提交 `8765067`）：新增 `WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs`，
  按计划签名实现 `Plan/Groups/InvalidFiles/OriginalColumnCount/ColumnAction`，
  并附带只读快照类型 `BatchInsertPreparationSnapshot` 与只读来源端口 `IBatchInsertPlanPreparationSource`
  （接口里没有任何写方法，因此「准备阶段不改文档」由类型保证，而不是靠约定）。

```csharp
internal sealed class BatchInsertPreparedRun
{
    internal BatchInsertPreparedRun(
        BatchInsertPlan plan,
        IReadOnlyList<BatchInsertPlanningGroup> groups,
        IReadOnlyList<(string fileName, string errorReason)> invalidFiles,
        int originalColumnCount,
        BatchInsertColumnAction columnAction)
    {
        Plan = plan ?? throw new ArgumentNullException(nameof(plan));
        Groups = groups ?? throw new ArgumentNullException(nameof(groups));
        InvalidFiles = invalidFiles ?? throw new ArgumentNullException(nameof(invalidFiles));
        OriginalColumnCount = originalColumnCount;
        ColumnAction = columnAction;
    }

    internal BatchInsertPlan Plan { get; }
    internal IReadOnlyList<BatchInsertPlanningGroup> Groups { get; }
    internal IReadOnlyList<(string fileName, string errorReason)> InvalidFiles { get; }
    internal int OriginalColumnCount { get; }
    internal BatchInsertColumnAction ColumnAction { get; }
}
```

- [x] **Step 2: 写准备顺序测试**

  证据（提交 `8765067`）：`WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs` 7 个用例
  （无有效文件不产生计划且 `ReadCount==0`、4→2 一次读取后拒绝、2→4 在能力开启时计划含 `AddColumns`、
  能力关闭时拒绝、快照失败不调用 Planner、部分无效文件保留、空目标拒绝），
  另在 `BatchInsertPlannerTests` 增加 2 个用例覆盖「列数只信 `TableColumnCount`」与「列数未知即拒绝」。
  命令 `dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore`：431 passed / 0 failed。

测试至少覆盖：无有效文件不产生计划；4→2 在快照后拒绝且无动作；2→4 在能力开启时计划含 `AddColumns`；能力关闭时返回 `COLUMN_COUNT_MISMATCH`；目标快照失败时不调用 Planner。

```csharp
[Fact]
public void Prepare_2_to_4_emits_add_columns_without_writing()
{
    var result = Prepare(actualColumns: 2, requestedColumns: 4, expansionEnabled: true);
    Assert.True(result.Success);
    Assert.True(result.Prepared.Plan.RequiresColumnExpansion);
    Assert.True(result.Prepared.Plan.HasMutation(PlannedTableMutationKind.AddColumns));
    Assert.Equal(0, result.WordWriteCount);
}
```

- [x] **Step 3: 实现准备服务**

  证据（提交 `8765067`）：`WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`
  固定顺序为「校验全部图片文件 → 只读快照 → 构造 `BatchInsertPlanningGroup`/`BatchInsertPlanningInput`
  → 调用纯计划器」，`autoColumnExpansionValidated` 只来自
  `BatchInsertExecutionPolicy.AutoColumnExpansionEnabled`；COM 读取实现单独放在
  `WordBatchInsertPlanPreparationSource.cs`，不进入纯策略测试工程。

顺序固定为：校验全部图片文件 → 只读检查目标表和所需行 → 构造 `BatchInsertPlanningGroup` → 构造 `BatchInsertPlanningInput` → 调用 Planner。任何异常返回明确错误，不修改 Word。

```csharp
internal bool TryPrepare(
    BatchInsertRequest request,
    BatchInsertTarget target,
    BatchInsertExecutionPolicy executionPolicy,
    out BatchInsertPreparedRun prepared,
    out string error)
```

`autoColumnExpansionValidated` 必须来自 `executionPolicy.AutoColumnExpansionEnabled`，不能在调用点散落 `true/false` 字面量。

- [x] **Step 4: 普通与接续共用准备服务**

  证据（提交 `8765067`）：`BatchInsertRunCoordinator` 的接续分支删除了重复的文件校验、
  快照与 `BatchInsertPlanningInput` 构造，改由 `BatchInsertPlanPreparationService.TryPrepare` 产生
  `BatchInsertPreparedRun`；普通分支在列策略硬拒绝之后、任何写入之前调用同一个服务，
  并只消费 `preparedRun.Plan`/`ValidFileCount`/`InvalidFiles`，模式差异只剩执行器选择与完成语义。
  **合并提交说明**：Task 1.1 Step 5 与 Task 1.2 Step 7 计划为两个提交，但两步共同修改
  `BatchInsertRunCoordinator.cs`，拆分会产生无法编译的中间状态，因此合并为提交 `8765067`。

Coordinator 删除接续分支中重复的文件校验、快照和 PlanningInput 构造；两个模式都先拿到 `BatchInsertPreparedRun`。模式差异只留在执行器选择和完成语义中。

- [x] **Step 5: 验证纯度和提交**

  证据（提交 `8765067`）：
  `dotnet test ... --filter "FullyQualifiedName~BatchInsertPlanPreparationServiceTests|FullyQualifiedName~BatchInsertPlannerTests"`
  → 78 passed / 0 failed / exit 0；
  `rg -n "\.Text\s*=|Rows\.Add|Columns\.Add|Columns\[[^]]+\]\.Delete" WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`
  → 0 命中（exit 1）。
  同一提交上的完整层：生产 MSBuild Rebuild Release AnyCPU → 0 error（DLL SHA-256 `88e40200…`）；
  `dotnet test` 全量 → 431 passed / 0 failed；`pytest tests/test_batch_insert_e2e.py --e2e-tier standard`
  → 39 用例矩阵 1 passed（exit 0）；`python -m pytest -q` → 252 passed（exit 0）。

  **记录一次未复现的单测失败**：在本提交前的某一次全量 `dotnet test` 中曾出现 1 个失败用例，
  未捕获到用例名，随后连续 9 次（含与 E2E 矩阵并发的一次）全部 431/431 通过，
  因此按「未复现的抖动」记录，不据此判定通过；正式验收以提交后同一 SHA 的连跑结果为准。

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertPlanPreparationServiceTests|FullyQualifiedName~BatchInsertPlannerTests"
rg -n "\.Text\s*=|Rows\.Add|Columns\.Add|Columns\[[^]]+\]\.Delete" WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs
```

Expected: 测试 PASS；纯度扫描 0 命中。

```powershell
git add WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs
git commit -m "refactor: prepare every batch insert before Word writes"
```

### Task 1.2：建立普通模式计划执行器

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs`
- Create: `WordTools/Services/BatchInsert/IBatchInsertNormalPlanActions.cs`
- Create: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContext.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertNormalExecutorTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`

**Interfaces:**
- Produces: `Execute(BatchInsertContext, BatchInsertPreparedRun, out string fatalError)` 和可替换的 `IBatchInsertNormalPlanActions` 动作边界。
- Consumes: `BatchInsertPlan` 的 `TableMutations`、`RowInsertions`、`Images`、`Descriptions`、`Numberings`、`NaWrites`。

- [x] **Step 1: 用记录型动作替身写真实编排顺序测试**

  证据（提交 `8765067`）：`WordTools.Tests/BatchInsertNormalExecutorTests.cs`
  用例 `Execute_orders_structure_before_content` 断言动作顺序为
  `structure → prepare-targets → images → descriptions → numbering → na-placeholders → postconditions`。
  上下文夹具说明：`BatchInsertContext` 的公共构造函数在 net8 测试宿主里 JIT 需要 Office PIA
  （`office.dll`，测试工程不引用），因此夹具只用
  `RuntimeHelpers.GetUninitializedObject` 创建实例，执行器只把上下文原样转交给替身、不解引用成员。

```csharp
[Fact]
public void Execute_orders_structure_before_content()
{
    var actions = new RecordingNormalPlanActions();
    var executor = new BatchInsertNormalExecutor(actions);

    var succeeded = executor.Execute(
        CreateContext(),
        CreatePreparedRunWithAllActionKinds(),
        out var fatalError);

    Assert.True(succeeded, fatalError);
    Assert.Equal(new[]
    {
        "structure",
        "prepare-targets",
        "images",
        "descriptions",
        "numbering",
        "na-placeholders",
        "postconditions"
    }, actions.Calls);
}
```

动作边界必须对应实际工作，不得再新增一个只返回常量顺序的“策略”包装层：

```csharp
internal interface IBatchInsertNormalPlanActions
{
    bool ExecuteStructure(BatchInsertContext context, BatchInsertPlan plan, out string error);
    bool PrepareTargets(BatchInsertContext context, BatchInsertPlan plan, out string error);
    void ExecuteImages(BatchInsertContext context, BatchInsertPlan plan);
    bool WriteDescriptions(BatchInsertContext context, BatchInsertPlan plan, out string error);
    bool WriteNumbering(BatchInsertContext context, BatchInsertPlan plan, out string error);
    bool WriteNaPlaceholders(BatchInsertContext context, BatchInsertPlan plan, out string error);
    bool VerifyPostconditions(BatchInsertContext context, BatchInsertPreparedRun prepared, out string error);
}
```

`WordBatchInsertNormalPlanActions` 是唯一 COM 实现；测试替身只记录调用并按用例注入成功或失败。这样测试验证的是执行器实际调用顺序和短路行为，而不是与生产代码无关的常量列表。

- [x] **Step 2: 实现普通执行器骨架**

  证据（提交 `8765067`）：`WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs`
  与计划骨架一致；短路行为由
  `Execute_stops_at_the_first_fatal_action`（6 组 `[InlineData]`：structure/prepare-targets/
  descriptions/numbering/na-placeholders/postconditions）与
  `Execute_rejects_missing_context_or_plan`、`Executor_requires_an_action_boundary` 覆盖，
  共 9 个用例全部 PASS。单文件插图失败在 `WordBatchInsertNormalPlanActions.ExecuteImages`
  内部只记入 `FailedFiles` 并继续，`VerifyPostconditions` 再用
  `SuccessCount + 计划内图片失败数 == plan.Images.Count` 核对覆盖率（取消时按 PreserveCompleted 跳过）。

```csharp
internal sealed class BatchInsertNormalExecutor
{
    private readonly IBatchInsertNormalPlanActions _actions;

    internal BatchInsertNormalExecutor(IBatchInsertNormalPlanActions actions)
    {
        _actions = actions ?? throw new ArgumentNullException(nameof(actions));
    }

    internal bool Execute(
        BatchInsertContext context,
        BatchInsertPreparedRun prepared,
        out string fatalError)
    {
        fatalError = null;
        if (!_actions.ExecuteStructure(context, prepared.Plan, out fatalError)) return false;
        if (!_actions.PrepareTargets(context, prepared.Plan, out fatalError)) return false;
        _actions.ExecuteImages(context, prepared.Plan);
        if (!_actions.WriteDescriptions(context, prepared.Plan, out fatalError)) return false;
        if (!_actions.WriteNumbering(context, prepared.Plan, out fatalError)) return false;
        if (!_actions.WriteNaPlaceholders(context, prepared.Plan, out fatalError)) return false;
        return _actions.VerifyPostconditions(context, prepared, out fatalError);
    }
}
```

`WordBatchInsertNormalPlanActions.ExecuteImages` 只把单文件插图失败记入 `FailedFiles` 并继续；COM 结构异常、目标漂移、计划坐标失效和后置条件失败返回 `false`，由 Coordinator 按 fatal 处理。另写短路测试：任一 fatal 动作返回 false 后，后续动作调用数必须为 0。

- [x] **Step 3: 只按计划坐标执行**

  证据（提交 `8765067`）：
  `rg -n "FindNextSuitableImageRow|AdjustTableColumns|PreAllocateRows|EnsureRowExists" WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
  唯一命中是 `case PlannedTableMutationKind.PreAllocateRows:`（枚举分支，不是调用）；
  行供给改为 `TableStructureService.TryInsertRowsBefore`，数量来自计划最大行号（`MaxPlannedRow`），
  加列只经 `TableStructureService.TryEnsureColumns`，N/A 只按 `plan.NaWrites` 调用
  `TableService.FillEmptyCellsWithNA`。旧的隐式搜索执行器 `BatchInsertExecutor.cs` 已在本提交删除，
  因此生产目录不再存在第二条普通写入路径。

普通执行器禁止调用：

```text
FindNextSuitableImageRow
AdjustTableColumns
EnsureRowExists（未经计划动作）
FillEmptyCellsWithNA（未经 NaWrites）
```

每张图片的目标只能来自 `plan.Images[i].RowIndex/ColumnIndex`；描述、编号和 N/A 同理。

- [x] **Step 4: 保留普通覆盖语义但拒绝受保护对象**

  证据（提交 `8765067`）：`WordBatchInsertNormalPlanActions.PrepareTargets` 在写入任何图片之前，
  逐个计划目标调用 `TableCellInspector.InspectCell` + `TableService.PrepareCellForReplacement`；
  受保护对象（书签/内容控件/批注/修订/嵌套表/合并/Unreadable）一律 fatal 并中止整次写入。
  覆盖既有图片或文本时按历史语义记录覆盖提示（AC-F02 断言 `第1行第1列已有图片，已覆盖插入新图片`）。

  **有意偏离计划措辞**：纯文本 `N/A` 占位格按「可覆盖内容」处理，走
  `PrepareCellForReplacement(allowNaPlaceholder: true, allowLegacyOverwrite: true)`，
  而不是计划片段里的 `allowNaPlaceholder: false`。原因：上一轮奇数张图片会在行尾留下 N/A，
  用户在同一行再次插入时，`false` 会让普通插入因为自己上一轮写下的占位而 fatal。
  受保护对象仍然全部拒绝，且该分支只对 `IsPureNaPlaceholder` 的格子放开，不扩大到其它类型。

写图片前重新 `TableCellInspector.Inspect`，然后仅对计划中的最终目标调用：

```csharp
TableService.PrepareCellForReplacement(
    targetCell,
    snapshot,
    allowNaPlaceholder: false,
    allowLegacyOverwrite: true);
```

若计划后出现书签、内容控件、批注、修订、嵌套表、合并或 Unreadable，返回 fatal，不得继续覆盖。

- [x] **Step 5: 接入 Coordinator 并移除普通模式前置写入**

  证据（提交 `8765067`）：`BatchInsertRunCoordinator` 普通路径已删除
  `TableService.AdjustTableColumns`、`TableService.SetTableFixedColumnWidth`、
  `TableNumberingService.ClearTableNumbering`、`ImageService.PreAllocateRows`
  以及执行期的起始行内容启发式（`needClearNumbering`）；四类结构动作改为只作为
  `PlannedTableMutation` 在 `WordBatchInsertNormalPlanActions.ExecuteStructure` 中执行。
  `SkippedClearNumbering` 也改为由 `plan.HasMutation(ClearNumbering)` 给出，
  不再依赖执行期判断（Task 3.1 的审计字段自洽提前生效）。

  从 Coordinator 普通路径删除首次计划之前的以下调用：

  ```text
  TableService.AdjustTableColumns
  TableService.SetTableFixedColumnWidth
  TableNumberingService.ClearTableNumbering
  ImageService.PreAllocateRows
  ```

  它们只能作为 `PlannedTableMutation` 在普通执行器中出现。

- [x] **Step 6: 执行 2 列兼容回归**

  证据（提交 `8765067`，DLL SHA-256 `88e402006013a33f9a93328c15aa429227daad9610cf8dafcfa15707c24974fc`）：
  `dotnet test ... --no-restore` → 431 passed / 0 failed / exit 0；
  `& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "<16 个用例>" -SkipBuild` → exit 0、`batch.pass=true`，
  逐用例 `pass=true`：
  B01 0/0、B02 0/0、B03 4/4、B04 5/5、B05 1/1、B06 1/1（cancelled=True）、B07 3/3、B08 2/2、
  B09 4/4、B10 4/4、B11 5/5、B12 4/4、F01 3 成功/1 失败、F02 1 shape/2 success、
  PREFLIGHT-EMPTY 与 PREFLIGHT-DECLINE 均 `document_unchanged=true`、`question_seen` 分别为 false/true。
  与同 SHA 之前的同一组 16 用例原始结果（成功/失败/取消数量）逐项一致，未出现旧收据冲突。
  同一 DLL 的全量标准层 `python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 1 passed（39 用例矩阵，exit 0），`python -m pytest -q` → 252 passed（exit 0）。

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
& automation/ps/Matrix.BatchInsert.ps1 -CaseIds "AC-B01;AC-B02;AC-B03;AC-B04;AC-B05;AC-B06;AC-B07;AC-B08;AC-B09;AC-B10;AC-B11;AC-B12;AC-F01;AC-F02;AC-PREFLIGHT-EMPTY;AC-PREFLIGHT-DECLINE" -SkipBuild
```

- [x] **Step 7: 提交普通执行器**

  证据：提交 `8765067`（`refactor: execute every batch insert from a read-only plan`）。
  实际纳入范围＝Task 1.1 + Task 1.2（含删除 `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`、
  修改 `Planning/BatchInsertPlanner.cs` 的列数来源、两个 csproj、两个新测试文件）。
  与计划清单的差异：`BatchInsertContext.cs` 未改动（最终不必放松构造约束），
  `automation/dotnet/BatchInsertE2E/Program.cs` 本步未改动（用例夹具在 Phase 0 已就位）。

  ```powershell
  git add WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs WordTools/Services/BatchInsert/IBatchInsertNormalPlanActions.cs WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertNormalExecutorTests.cs
  git commit -m "refactor: execute every batch insert from a read-only plan"
  ```

### Task 1.3：统一结构确认与恢复语义

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertRecoverySession.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs`
- Modify: `WordTools/Services/InsertPhotosExecutionServices.cs`
- Modify: `WordTools.Tests/BatchInsertRecoverySessionTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogTextTests.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`

**Interfaces:**
- Produces: `BatchInsertCancellationPolicy.PreserveCompleted` 与 `RollbackEntireOperation`。
- Consumes: `BatchInsertRecoveryMode.Required/NotRequired` 和已存在的模式化确认文案。

- [x] **Step 1: 写模式化完成语义测试**

  证据（提交 `1f6313a`）：`WordTools.Tests/BatchInsertRecoverySessionTests.cs` 新增
  `Required_normal_session_commits_when_user_cancels`（`PreserveCompleted` → Commit=1/Rollback=0）、
  `Required_continuation_session_rolls_back_when_user_cancels`（`RollbackEntireOperation` → Commit=0/Rollback=1）、
  `Preserve_completed_still_rolls_back_on_fatal_failure`（失败仍然整次回滚）、
  `Default_cancellation_policy_keeps_the_strict_rollback_behavior`（缺省仍是严格回滚，接续路径不变）。
  实现：`BatchInsertCancellationPolicy` 枚举 + `BatchInsertRecoverySession` 三参数构造函数；
  `TryComplete` 只在 `failed` 或「取消且策略为整次回滚」时回滚。
  命令 `dotnet test ... --filter "FullyQualifiedName~BatchInsertRecoverySessionTests|FullyQualifiedName~BatchInsertRiskConfirmationDialogTextTests"`
  → 22 passed / 0 failed / exit 0。

```csharp
[Fact]
public void Required_normal_session_commits_when_user_cancels()
{
    var fake = new FakeRecoveryContext();
    var session = new BatchInsertRecoverySession(
        fake,
        BatchInsertRecoveryMode.Required,
        BatchInsertCancellationPolicy.PreserveCompleted);
    Assert.True(session.TryBegin(out _));
    session.RecordWrite();
    Assert.True(session.TryComplete(cancelled: true, failed: false, out _));
    Assert.Equal(1, fake.CommitCount);
    Assert.Equal(0, fake.RollbackCount);
}

[Fact]
public void Required_continuation_session_rolls_back_when_user_cancels()
{
    var fake = new FakeRecoveryContext();
    var session = new BatchInsertRecoverySession(
        fake,
        BatchInsertRecoveryMode.Required,
        BatchInsertCancellationPolicy.RollbackEntireOperation);
    Assert.True(session.TryBegin(out _));
    session.RecordWrite();
    Assert.True(session.TryComplete(cancelled: true, failed: false, out _));
    Assert.Equal(0, fake.CommitCount);
    Assert.Equal(1, fake.RollbackCount);
}
```

- [x] **Step 2: 固定普通模式故障分类**

  证据（提交 `1f6313a`）：新增 `WordTools/Services/BatchInsert/BatchInsertFailureKind.cs`
  （枚举 + 纯分类器 `BatchInsertFailureClassifier.Classify(executorFatal, failedFileCount)`；
  fatal 恒为 `FatalStructureOrStateFailure`，否则按失败文件数给出 `RecoverableFileFailure`/`None`），
  单元测试 `Failure_classifier_only_escalates_fatal_errors` 覆盖四种组合。
  协调器按分类收尾：recoverable 继续正常完成流程；fatal 且有恢复会话时整次回滚、
  `SuccessCount` 清零并提示检查文档；fatal 且无恢复会话（纯内容计划）只提示错误，
  因为该路径按 Step 4 不创建操作级撤销记录，无法回滚。

  **实现补充**：风险确认拒绝与恢复会话开始失败都在首次写入前返回，文档不变。

```csharp
internal enum BatchInsertFailureKind
{
    None,
    RecoverableFileFailure,
    FatalStructureOrStateFailure
}
```

- `RecoverableFileFailure`：记录失败文件并继续，不触发整批回滚。
- 用户取消：`PreserveCompleted`，提交已成功图片和必要结构变化。
- `FatalStructureOrStateFailure`：整次回滚；结果清零并提示检查文档。
- 风险确认拒绝或恢复会话开始失败：首次写入前结束，文档不变。

- [x] **Step 3: 结构计划执行前确认**

  证据（提交 `1f6313a`）：`BatchInsertRunCoordinator` 在 `TryPrepare` 之后、`NumberingUndoSession`／
  `RecoverySession`／任何写入之前，用 `BatchInsertRiskSummary.FromPlan(plan, startRow, target.ColumnIndex,
  isContinuation: false, currentColumnCount: preparedRun.OriginalColumnCount)` 求摘要；
  需要确认且确认服务缺失或返回 false 时，以 `benchmarkStatus="Rejected"`、
  `benchmarkError="未确认表格结构变更"` 和提示「未确认表格结构变更，已停止且未做任何修改。」结束。
  真实 Word 用例 `AC-COLUMN-EXPAND-DECLINE` 证明该路径零写入（见 Step 5/7 证据）。

```csharp
var risk = BatchInsertRiskSummary.FromPlan(
    prepared.Plan,
    target.RowIndex,
    target.ColumnIndex,
    isContinuation: false,
    currentColumnCount: prepared.OriginalColumnCount);

if (risk.RequiresConfirmation
    && (_riskConfirmationService == null || !_riskConfirmationService.Confirm(risk)))
{
    benchmarkStatus = "Rejected";
    benchmarkError = "未确认表格结构变更";
    _notificationService?.ShowWarning("未确认表格结构变更，已停止且未做任何修改。", "提示");
    return;
}
```

确认必须发生在 RecoverySession 和所有 Word 写入之前。

- [x] **Step 4: 避免嵌套 UndoRecord**

  证据（提交 `1f6313a`）：协调器用 `needsOperationRecovery = plan.HasStructureMutation
  || plan.MaxTargetRow > tbl.Rows.Count` 判定；成立时创建一个 Required
  `BatchInsertRecoverySession(..., BatchInsertCancellationPolicy.PreserveCompleted)` 覆盖
  结构、图片、描述与编号，并且 `NumberingUndoSession` 只在
  `options.NeedAutoNumbering && !needsOperationRecovery` 时创建，因此同一次运行不会嵌套两条
  撤销记录。新增 `BatchInsertPlan.HasStructureMutation` 与 `BatchInsertPlan.MaxTargetRow`
  （由计划集合在构造时派生），执行期不再重复推算行号。

  计划包含结构动作时使用一个 Required `BatchInsertRecoverySession` 覆盖结构、图片、描述和编号；此路径不得再创建 `NumberingUndoSession`。列数匹配且没有结构动作的普通路径保持原编号撤销行为。

- [x] **Step 5: 增加扩列确认拒绝的生产链路用例**

  证据（提交 `1f6313a`，DLL `ad85c84d…`、E2E exe `72d8f02e…`）：
  `& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-EXPAND-DECLINE" -SkipBuild` → exit 0、`pass=true`：
  `column_policy=expand-declined`、`columns 2→2`、`structure_changed=false`、`document_unchanged=true`、
  `write_started=false`、`risk_confirmation_required=true`、`risk_confirmation_asked=true`、
  `risk_confirmation_accepted=false`，提示为「未确认表格结构变更，已停止且未做任何修改。」。
  同一命令重跑两个止血用例仍 PASS：`AC-COLUMN-DELETE-GUARD`（4→4、无需确认）、
  `AC-COLUMN-STRICT-GUARD`（2→2、能力显式关闭、无需确认）。

  **生产装配一致性**：用例除注入「开启」策略外，还从被测 DLL 读取
  `InsertPhotosExecutionServices.ExecutionPolicy.AutoColumnExpansionEnabled`，记录为
  `production_expansion_default=true`、`expansion_wiring_matches_production=true`。
  因此 Step 6 的默认值切换没有产生「注入路径通过、生产装配不同」的差异；
  期望层对这两个字段各有一条负向控制。

- [x] **Step 6: 只在完整链路转绿后启用生产扩列能力**

  证据（提交 `1f6313a`）：`WordTools/Services/InsertPhotosExecutionServices.cs` 的
  `ExecutionPolicy` 默认值改为 `new BatchInsertExecutionPolicy(autoColumnExpansionEnabled: true)`，
  与确认（Step 3）、Required 恢复（Step 4）、计划执行器（Task 1.2）处于同一提交 `1f6313a`，
  没有单独提前落地。扩列仍需三者同时成立；列数多于每行图片数仍然一律拒绝。
  注：计划写的 `CreateDefault()` 在本仓库不存在，生产默认来自该属性初始化器，
  另有 `InsertPhotosOrchestrator.CreateDefaultServices` 组装窗体适配器（不涉及该策略）。

- [x] **Step 7: 验证确认、恢复和拒绝零写入**

  证据（提交 `1f6313a`，DLL SHA-256 `ad85c84d13a95e8991d2bc17a682f8b01bc5be8884772cb94cc8c2d66fb0806d`）：
  `dotnet test ... --filter "FullyQualifiedName~BatchInsertRecoverySessionTests|FullyQualifiedName~BatchInsertRiskConfirmationDialogTextTests"`
  → 22 passed / 0 failed / exit 0；`dotnet test` 全量 → 436 passed / 0 failed / exit 0；
  `Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-EXPAND-DECLINE" -SkipBuild` → exit 0、pass=true（字段见 Step 5）；
  同 SHA 全量真实 Word 标准层 `python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 40 用例矩阵 1 passed（exit 0，已含新增扩列拒绝用例）；`python -m pytest -q` → 264 passed（exit 0）。
  普通取消提交、接续取消回滚、fatal 回滚、单文件失败继续（AC-F01 3 成功/1 失败）、确认拒绝零写入全部成立；
  没有出现「拒绝确认后仍写入」，因此生产策略保持 `true`，本阶段不标记 BLOCKED。

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertRecoverySessionTests|FullyQualifiedName~BatchInsertRiskConfirmationDialogTextTests"
& automation/ps/Matrix.BatchInsert.ps1 -CaseIds "AC-COLUMN-EXPAND-DECLINE" -SkipBuild
```

- [x] **Step 8: 提交恢复与扩列接线**

  证据：提交 `1f6313a`（`fix: align batch recovery with normal and continuation semantics`）。
  实际纳入范围＝计划清单减去未改动的文件，并新增一个文件：
  `WordTools/Services/BatchInsert/BatchInsertFailureKind.cs`（Step 2 的分类枚举与纯分类器；
  计划只给了枚举代码块，未指定文件，这里单独成文件以便进入纯策略测试工程）、
  `WordTools/Services/BatchInsert/Planning/BatchInsertPlan.cs`（`MaxTargetRow`/`HasStructureMutation`）、
  `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`（改用计划派生的行号）、
  `automation/lib/e2e_tiers.py`（标准层加入新用例，39 → 40）。
  未改动：`BatchInsertNormalExecutor.cs`（执行器本身无需变化）、
  `BatchInsertRiskSummary.cs`（`FromPlan` 已具备所需数据）、
  `BatchInsertRiskConfirmationDialogTextTests.cs`（文案未变）。

  ```powershell
  git commit -m "fix: align batch recovery with normal and continuation semantics"
  ```

---

## Phase 2 — 清除旧副作用和补齐接续描述

### Task 2.1：让所有候选扫描真正只读

**Files:**
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertNormalExecutor.cs`
- Modify: `WordTools/Services/ImageInsertionBatchContext.cs`
- Modify: `WordTools.Tests/TableCellClassifierTests.cs`
- Create: `automation/tests/test_no_destructive_table_calls.py`

**Interfaces:**
- Produces: 只读兼容门面 `GetCellAvailability`；唯一准备入口 `PrepareCellForReplacement`。
- Consumes: `TableCellInspector` 和 N 列快照缓存。

- [x] **Step 1: 写扫描无副作用的真实 Word 用例**

  证据（提交 `47f3bd5`，DLL `2c643a6c…`）：
  `& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-SCAN-READONLY" -SkipBuild` → exit 0、`pass=true`。
  用例建两行候选（第 1 行含「1. 已有编号 / 2. 另一列编号」，第 2 行空白目标），
  连续 3 轮直接调用生产 `TableService.GetCellAvailability(Cell, ImageInsertionBatchContext)`：
  12 次返回 `OverwriteText,OverwriteText,Available,Available`（状态稳定，含编号格从未变 Available），
  `scan_first_candidate_before == scan_first_candidate_after`、
  `scan_second_candidate_before == scan_second_candidate_after`、
  `scan_document_unchanged=true`、`non_target_cell_write_count=0`。

  **负向控制**：`PrepareCellForReplacement(..., allowLegacyOverwrite: true)` 对同一格返回 true 且
  文本确实被清除（`scan_negative_control_write_ok=true`），证明「无副作用」不是空实现造成的假通过。

  创建两个候选行：第一行含编号但最终不选中，第二行是最终目标。扫描前后第一行完整指纹必须一致。

  ```csharp
  Assert.Equal(beforeFirstCandidate, afterFirstCandidate);
  Assert.Equal(0, result.NonTargetCellWriteCount);
  ```

- [x] **Step 2: 改写兼容门面**

  证据（提交 `47f3bd5`）：`TableService.GetCellAvailability(Cell, ImageInsertionBatchContext)`
  删除 `ClearNumberingContent` 调用与 `targetCell.Range.Text = ""` 分支；含编号（SEQ 域或
  「数字.」文本）一律返回 `OverwriteText`，有文本也返回 `OverwriteText`，
  只有真正空白才返回 `Available`。方法注释写明「查询不得修改文档」，
  并由 `automation/tests/test_no_destructive_table_calls.py::test_get_cell_availability_is_read_only`
  扫描方法体（禁止 `.Text =`、`.Delete(`、`Unlink(`、`ClearNumberingContent`）。

  `GetCellAvailability(Cell, context)` 只读取并分类；删除其中对 `ClearNumberingContent` 的调用。含编号的格子返回稳定状态，不在查询期间变成 Available。

  ```csharp
  if (HasNumbering(targetCell))
  {
      return ImageCellAvailability.OverwriteText;
  }
  ```

  只有普通执行器确认该格在最终计划中、且允许历史覆盖时，才通过 `PrepareCellForReplacement(...allowLegacyOverwrite:true)` 清理。

- [x] **Step 3: 删除危险列调整实现**

  证据（提交 `47f3bd5`）：`TableService.AdjustTableColumns` 已整体删除
  （含 `tbl.Columns[i].Delete()` 分支）；四处调用点全部移除并改为「要求调用方事先满足列数后置条件」：
  `EnsureRowExists(tbl, rowIndex, imagesPerRow)`（`imagesPerRow` 只保留兼容签名）、
  `CreateTitleRow(...)`（两处）、`InsertDescriptionRow`、`InsertFileNameDescriptionRow`。
  计划清单里的 `BatchInsertExecutor.cs` 已在提交 `8765067` 删除（普通模式唯一写入路径是计划执行器）；
  `BatchInsertNormalExecutor.cs` 无需改动（它从不调用列调整）。
  扫描：`rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools` → 0 命中；
  `rg -n "AdjustTableColumns" WordTools WordTools.Tests automation` → 仅剩门禁测试自身的字符串常量，
  生产与测试工程 0 命中。

- [x] **Step 4: 增加全生产目录破坏性调用门禁**

  证据（提交 `47f3bd5`）：新增 `automation/tests/test_no_destructive_table_calls.py`，
  四个门禁：生产源码禁止 `.Columns.Delete` 与 `.Columns[...].Delete(`、
  禁止 `AdjustTableColumns` 残留、`GetCellAvailability` 方法体只读、
  清理入口必须收敛到 `PrepareCellForReplacement`。
  `python -m pytest automation/tests/test_no_destructive_table_calls.py -q` → 4 passed。

  说明：真实 Word 扫描用例落在 `automation/dotnet/BatchInsertE2E/Program.cs`
  （计划清单未列出该文件，属于必要补充，已在收据中记录）。

```python
from pathlib import Path


def test_production_contains_no_column_delete_calls():
    root = Path("WordTools")
    offenders = []
    for path in root.rglob("*.cs"):
        text = path.read_text(encoding="utf-8-sig")
        if ".Columns.Delete" in text or (".Columns[" in text and "].Delete()" in text):
            offenders.append(str(path))
    assert offenders == []
```

再增加扫描，确保 `GetCellAvailability` 方法体内没有 `.Delete()`、`.Text =` 或 `Unlink()`。

- [x] **Step 5: 验证**

  证据（提交 `47f3bd5`，DLL SHA-256 `2c643a6cdfe1529e70ba010b3a2e4e574cf72d1936b4cbe57dca4edfbb6f2a69`）：
  `python -m pytest automation/tests/test_no_destructive_table_calls.py -q` → 4 passed / exit 0；
  `rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools` → 0 命中（exit 1）；
  `rg -n "AdjustTableColumns" WordTools WordTools.Tests automation` → 仅门禁测试内部字符串，无生产引用；
  `dotnet test ... --no-restore` → 436 passed / 0 failed / exit 0；
  同 SHA 标准层 `python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 41 用例矩阵 1 passed（exit 0，已含 `AC-SCAN-READONLY`）；`python -m pytest -q` → 275 passed（exit 0）。

```powershell
python -m pytest automation/tests/test_no_destructive_table_calls.py -q
rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools
rg -n "AdjustTableColumns" WordTools WordTools.Tests automation
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
```

- [x] **Step 6: 提交只读迁移**

  证据：提交 `47f3bd5`（`fix: make batch table inspection side effect free`）。
  实际纳入范围：`WordTools/Services/TableService.cs`、
  `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`（陈旧注释修正）、
  `automation/dotnet/BatchInsertE2E/Program.cs`、`automation/lib/expectations.py`、
  `automation/lib/e2e_tiers.py`、`automation/tests/test_batch_insert_expectations.py`、
  `automation/tests/test_no_destructive_table_calls.py`。
  未改动：`BatchInsertExecutor.cs`（已在 `8765067` 删除）、`BatchInsertNormalExecutor.cs`、
  `ImageInsertionBatchContext.cs`（只读判定不再改文档，行可用性缓存的失效语义无需变化）、
  `WordTools.Tests/TableCellClassifierTests.cs`（覆盖改为真实 Word 用例，见 Step 1）。

  ```powershell
  git commit -m "fix: make batch table inspection side effect free"
  ```

### Task 2.2：实现缺少描述行时的默认描述样式

**Files:**
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/PlannedRowInsertion.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools/Services/Tables/TableRowFormatSnapshot.cs`
- Modify: `WordTools/Services/Tables/TableRowFormatService.cs`
- Modify: `WordTools.Tests/BatchInsertPlannerTests.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`

**Interfaces:**
- Produces: `TableRowFormatSnapshot.CreateDefaultDescription(TableRowFormatSnapshot imageTemplate)`。
- Consumes: 已有图片行格式模板、普通描述居中规则和 `PlannedRowKind.DescriptionRow`。

- [x] **Step 1: 把现有拒绝测试改成默认插行测试**

  证据（提交 `bab6dcf`）：`WordTools.Tests/BatchInsertPlannerTests.cs`
  新增 `Continuation_with_description_inserts_default_description_row_when_missing`
  （断言计划成功、存在 `DescriptionRow` 且 `BeforeRowIndex == 目标行 + 1`、不再出现
  `TARGET_DESCRIPTION_ROW_MISSING`、目标行描述写进新描述行且不写到新图片行）；
  原 `Continuation_rejects_when_the_row_after_the_target_is_an_image_row` 改为
  `Continuation_inserts_default_description_row_when_the_next_row_is_an_image_row`
  （候选行是图片行时同样新建默认描述行，描述只落在新描述行上）。

  ```csharp
  [Fact]
  public void Continuation_with_description_inserts_default_description_row_when_missing()
  ```

```csharp
[Fact]
public void Continuation_with_description_inserts_default_description_row_when_missing()
{
    var result = CreateContinuationPlan(
        hasCompatibleDescriptionRow: false,
        needDescription: true,
        downstreamKind: TableCellContentKind.Text);

    Assert.True(result.IsSuccess);
    Assert.Contains(result.Plan.RowInsertions,
        x => x.Kind == PlannedRowKind.DescriptionRow && x.BeforeRowIndex == TargetRow + 1);
    Assert.DoesNotContain("TARGET_DESCRIPTION_ROW_MISSING", result.RejectionCode);
}
```

- [x] **Step 2: 计划插入缺失描述行**

  证据（提交 `bab6dcf`）：`BatchInsertPlanner.CreateContinuationPlan` 不再因缺少描述行拒绝，
  改为 `ResolveDescriptionRowDisposition(imageRow, candidateRow, startColumn, columns)`
  （`ContinuationDescriptionRowDisposition` 枚举定义在 `BatchInsertPlanner.cs`）：
  - 候选行不存在 / 列数不可读 → `InsertDefault`；
  - 候选行任一列是图片、合并、Unreadable 或受保护对象 → `InsertDefault`；
  - `startColumn..ImagesPerRow` 任一格非空 → `InsertDefault`；
  - `1..startColumn-1` 有内容但图片行同列没有图片 → `InsertDefault`；
  - 其余（本次写入列全空、前置列不会错位） → `ReuseCompatible`。

  `InsertDefault` 时把 `DescriptionRow` 作为批次第一个动作插在 `targetRow + 1`，
  后续新图片行坐标整体加一（`rowOffset`），插入点前移到 `targetRow + 1`。
  回归用例 `Continuation_inserts_default_row_when_the_next_row_holds_downstream_text`
  覆盖「下一行仅第 1 列有普通下游文字」的情形：计划成功、存在 `DescriptionRow@5`、
  原文字所在行不再被写入、新增图片行落在第 6 行、其描述行落在第 7 行。

  “兼容描述行”不能继续使用当前“没有图片或受保护对象就算描述行”的宽松判断。固定规则为：

  ```csharp
  internal enum ContinuationDescriptionRowDisposition
  {
      ReuseCompatible,
      InsertDefault
  }
  ```

  - 候选行含图片、合并、Unreadable 或受保护对象：`InsertDefault`。
  - 本次将写入的 `startColumn..ImagesPerRow` 任一格已有文本、域或 N/A：`InsertDefault`，避免覆盖下游内容。
  - `1..startColumn-1` 只允许空白，或与图片行同列已有图片相对应的描述/编号。
  - 候选行全部为空时允许 `ReuseCompatible`，因为不会覆盖用户内容。

  增加以下回归：图片行下一行仅第 1 列有普通下游文字、但第 1 列图片行没有图片时，必须 `InsertDefault`，原文字整体下移且保持不变。

- [x] **Step 3: 定义默认描述格式**

  证据（提交 `bab6dcf`）：`WordTools/Services/Tables/TableRowFormatSnapshot.cs`
  新增 `CreateDefaultDescription(TableRowFormatSnapshot imageTemplate)`，与计划片段逐字段一致：
  模板未捕获时返回 `NotCaptured()`；否则复用边距与底纹，行高 `0f` + `wdRowHeightAuto`、
  水平居中。真实 Word 用例 `AC-CONT-DESC-DEFAULT` 复核了 `centered=true`、`auto_height=true`。

  ```csharp
  internal static TableRowFormatSnapshot CreateDefaultDescription(
      TableRowFormatSnapshot imageTemplate)
  {
      if (imageTemplate == null || !imageTemplate.Captured)
          return NotCaptured();

      return Create(
          0f,
          WdRowHeightRule.wdRowHeightAuto,
          imageTemplate.TopPadding,
          imageTemplate.BottomPadding,
          imageTemplate.LeftPadding,
          imageTemplate.RightPadding,
          WdParagraphAlignment.wdAlignParagraphCenter,
          imageTemplate.ShadingColor);
  }
  ```

  该快照只复用安全的边距/底纹；描述行固定自动高度和水平居中，不复制标题、文本、域或受保护对象。

- [x] **Step 4: 执行器选择模板**

  证据（提交 `bab6dcf`）：`BatchInsertContinuationExecutor` 用
  `InsertsDefaultDescriptionRow(plan, targetRow)`（批次第一个动作是
  `DescriptionRow` 且 `BeforeRowIndex == targetRow + 1`）区分两种情况：
  复用既有描述行时仍 `TableRowFormatService.Capture(table.Rows[targetRow + 1])`，
  新建默认描述行时改用 `TableRowFormatSnapshot.CreateDefaultDescription(imageRowTemplate)`
  并且**不读取**那一行（它是普通下游内容）。两种模板的 `Captured` 都为 false 时返回失败，
  由协调器的恢复会话整次回滚。插入点也改为 `plan.RowInsertions[0].BeforeRowIndex`。

  ```csharp
  descriptionRowTemplate = hasCompatibleDescriptionRow
      ? TableRowFormatService.Capture(existingDescriptionRow)
      : TableRowFormatSnapshot.CreateDefaultDescription(imageRowTemplate);
  ```

  模板捕获或应用失败必须触发接续整次回滚。

- [x] **Step 5: 增加真实 Word 场景**

  证据（提交 `bab6dcf`，DLL `1c217215…`）：
  `& automation\ps\Matrix.BatchInsert.ps1 -CaseIds "AC-CONT-DESC-DEFAULT;AC-CONT-DESC-DEFAULT-ROLLBACK" -SkipBuild`
  → exit 0、`batch.pass=true`。

  | 用例 | 夹具 | 实测 |
  |---|---|---|
  | `AC-CONT-DESC-DEFAULT` | 第 1 行是图片行，第 2 行是普通下游文字（`下游文字-A`/`下游文字-B`），第 3 行为 `下游文字-C`，无描述行，开启文件名描述 | `shapes=2`（1 既有 + 1 新）、`success=1`；新描述行文本 `01`、`centered=true`、`auto_height=true`；原下游文字整体下移到第 3 行且逐行一致（`cont_downstream_preserved=true`）；高风险确认已询问 |
  | `AC-CONT-DESC-DEFAULT-ROLLBACK` | 同上，但第 2 个文件被独占锁挡住（执行期插入失败注入） | `shapes=1`（回到执行前）、`success=0`、`cont_rollback_verified=true`、`cont_rollback_notified=true`，提示「本次接续失败。文档已恢复到执行前的状态。」 |

  **失败注入方式说明**：先尝试写入一个「扩展名为 .jpg 但不是图片」的文件，
  结果 Word 仍会插入一个占位图形（用例变成成功路径）；因此改为对副本持有
  `FileShare.None` 独占句柄，Word 无法读取该文件，插入必然失败。夹具在用例结束后释放。
  该路径下 `InsertImageFast` 返回的错误文本是「插入异常: 未将对象引用设置到对象的实例。」
  而不是更具体的共享冲突信息——属于诊断文案质量问题，记录但不阻断本任务。

- [x] **Step 6: 验证和提交**

  证据（提交 `bab6dcf`，DLL SHA-256 `1c2172158ae777731c3f444be7931a5661cb27d8188c6abf4ea60b5cf9f0b831`）：
  `dotnet test ... --filter "FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~TableRowFormat"`
  → 72 passed / 0 failed；全量 `dotnet test` → 437 passed / 0 failed；
  同 SHA 标准层 `python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 43 用例矩阵 1 passed（exit 0，已含两个新用例）；`python -m pytest -q` → 275 passed（exit 0）。
  与计划清单的差异：`PlannedRowInsertion.cs` 与 `TableRowFormatService.cs` 未改动
  （插入点已由既有 `BeforeRowIndex` 表达，格式应用无需变化）；
  `automation/lib/e2e_tiers.py`、`automation/lib/expectations.py` 需要同步登记新用例（已改）。

  ```powershell
  git commit -m "fix: insert a safe default continuation description row"
  ```

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~TableRowFormat"
& automation/ps/Matrix.BatchInsert.ps1 -CaseIds "AC-CONT-DESC-DEFAULT;AC-CONT-DESC-DEFAULT-ROLLBACK" -SkipBuild
```

---

## Phase 3 — 审计字段、回归矩阵与验收闭环

### Task 3.1：让结果字段反映真实策略

**Files:**
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/Program.cs`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`
- Modify: `automation/tests/test_batch_insert_ui_risk_expectations.py`

**Interfaces:**
- Produces: 可审计的 `column_policy`、`structure_changed`、`risk_confirmation_*`、`rollback_*`。
- Consumes: 生产运行结果，不允许由用例名称推断成功。

- [x] **Step 1: 固定字段枚举**

  证据（提交 `7cb2d1b`）：新增 `WordTools/Services/BatchInsert/BatchInsertRunAudit.cs`
  （`BatchInsertRunAudit` 不可变结论 + `IBatchInsertAuditSink` + `CapturingBatchInsertAuditSink`）
  与 `BatchInsertColumnPolicy` 常量类；取值集合在 Python 侧固定为
  `COLUMN_POLICY_VALUES = {exact-match, expand-with-confirmation, expand-declined,
  reject-no-delete, reject-strict-mismatch}`，由
  `test_column_policy_enum_is_fixed` 锁定。

  **有意扩展计划枚举**：计划只列了四个取值，实际新增 `expand-declined`。
  原因：需要扩列但用户拒绝时，既不是 `exact-match`（列数并不匹配）、
  也不是 `reject-*`（拒绝来自用户而不是能力闸门），更没有发生结构变化；
  把它记成 `expand-with-confirmation` 会让计划自己要求的
  「expand-with-confirmation ⇒ rollback_required 为真」自相矛盾。

  ```text
  column_policy = exact-match | expand-with-confirmation | expand-declined | reject-no-delete | reject-strict-mismatch
  structure_changed = true | false
  risk_confirmation_required = true | false
  risk_confirmation_accepted = true | false | null
  rollback_required = true | false
  rollback_attempted = true | false
  rollback_succeeded = true | false | null
  ```

  上述字段现在全部来自生产：协调器在每一次运行（含拒绝、确认拒绝、取消与回滚）的
  `finally` 里汇总 `BatchInsertRunAudit` 并写入注入的审计汇；
  `BatchInsertRecoverySession` 暴露 `RollbackAttempted`/`RollbackSucceeded`，
  `ProgressService` 与 `InsertPhotosExecutionServices.AuditSink` 逐层透传。

- [x] **Step 2: 写自洽性断言**

  证据（提交 `7cb2d1b`）：`automation/lib/expectations.py` 新增
  `assert_column_audit_is_consistent(result)` 与 `_audit_is_consistent(result, base)`；
  除计划片段中的三条规则外，还固定了：未知策略拒绝、`expand-with-confirmation` 必须
  `risk_confirmation_accepted is True`、`expand-declined` 不得改变结构或触发回滚、
  执行过回滚就必须 `rollback_required is True` 且 `rollback_succeeded is True`、
  未回滚不得声称回滚成功。守卫用例与扩列用例都会调用该断言。
  负向控制：`test_column_audit_negative_controls` 11 组伪造字段全部判失败。

  ```python
  def assert_column_audit_is_consistent(result):
      if result["column_policy"] == "exact-match":
          assert result["structure_changed"] is False
      elif result["column_policy"] == "expand-with-confirmation":
          assert result["risk_confirmation_required"] is True
          assert result["rollback_required"] is True
      elif result["column_policy"].startswith("reject-"):
          assert result["structure_changed"] is False
          assert result["write_started"] is False
  ```

- [x] **Step 3: 扩展真实 Word 矩阵**

  证据（提交 `7cb2d1b`，DLL `22b77851…`、E2E exe `7b598921…`）：标准层由 43 扩到 **45** 个用例，
  逐项真实 Word 结果：

  | 场景 | 实测 |
  |---|---|
  | `AC-COLUMN-DELETE-GUARD` | 4→4、指纹不变、`column_policy=reject-no-delete`、零写入 |
  | `AC-COLUMN-STRICT-GUARD` | 2→2、`column_policy=reject-strict-mismatch`、零写入 |
  | `AC-COLUMN-EXPAND-DECLINE` | 2→2、`column_policy=expand-declined`、asked=true/accepted=false |
  | `AC-COLUMN-EXPAND-ACCEPT` | 2→4、4 张图片全部成功、`column_policy=expand-with-confirmation`、`structure_changed=true`、`rollback_required=true`、`rollback_attempted=false`、`rollback_succeeded=null` |
  | `AC-COLUMN-EXPAND-FAIL` | 先加列后因目标格书签 fatal：最终 2→2、零图片、`structure_changed=false`、`rollback_attempted=true`、`rollback_succeeded=true`、文档指纹不变，提示含「恢复到执行前」 |
  | `AC-NCOL-1/2/3/4`（含 TAIL） | 全部 PASS，`column_policy=exact-match` |
  | `AC-CONT-2 / NA / CANCEL` | 全部 PASS，`column_policy=exact-match`、`rollback_required=true` |
  | `AC-CONT-DESC-DEFAULT` | PASS，默认描述行 + 下游整体下移 |

  失败注入方式：在目标格写入书签（`blockerMark`），使加列之后的 `PrepareTargets` 必然 fatal；
  因此该用例证明的是「已经扩列也能整次回滚」，而不是「扩列前就被拒绝」。

- [x] **Step 4: 验证期望层**

  证据（提交 `7cb2d1b`）：
  `python -m pytest tests/test_batch_insert_expectations.py -q` → 84 passed；
  `python -m pytest -q` → 307 passed（exit 0）；
  `python -m pytest tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 45 用例矩阵 1 passed（exit 0）。
  伪造 `column_policy`、拒绝后写入、结构变化与回滚字段不一致都会使期望层失败（见 Step 2 负向控制）。

  ```powershell
  python -m pytest automation/tests/test_batch_insert_expectations.py automation/tests/test_batch_insert_ui_risk_expectations.py -q
  ```

- [x] **Step 5: 提交审计字段**

  证据：提交 `7cb2d1b`（`test: audit real batch column and recovery policy`）。
  实际纳入范围＝计划清单 + 生产侧新增/改动：
  `WordTools/Services/BatchInsert/BatchInsertRunAudit.cs`（新增）、
  `BatchInsertRunCoordinator.cs`、`BatchInsertRecoverySession.cs`、
  `ProgressService.cs`、`InsertPhotosExecutionServices.cs`、`InsertPhotosOrchestrator.cs`、
  两个 csproj、`WordTools.Tests/BatchInsertRecoverySessionTests.cs`、
  `automation/lib/e2e_tiers.py`（新增两个用例）。
  未改动：`automation/dotnet/BatchInsertUIE2E/Program.cs` 与
  `automation/tests/test_batch_insert_ui_risk_expectations.py`
  —— UI 侧的审计字段接线留给 Task 3.2 的真实 FlaUI 轮次（避免在未运行 UI 用例时先改断言）。

  ```powershell
  git commit -m "test: audit real batch column and recovery policy"
  ```

### Task 3.2：运行同一 SHA 的完整自动化门禁

**Files:**
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`
- Create: `reports/insert-photos-remediation-receipt.md`

**Interfaces:**
- Produces: 一个 SHA 对应的一组构建、单测、pytest、真实 Word、FlaUI 和性能证据。
- Consumes: Phase 0–3 的全部提交。

- [x] **Step 1: 确认工作区与 SHA**

  证据（提交 `f964992`）：Task 3.2 的源码改动先落成提交 `f96499271feafd900ac0de8a032bcf5bad90b965`
  （`test: prove column expansion on the real FlaUI path`），随后在本轮所有门禁中引用该 SHA。
  本轮开始时 `git status --short` 仅有未跟踪的 `.vscode/`（既有，未改动）；
  结构闸门 JSON 内的 `git_commit` 字段为 `f96499271feafd900ac0de8a032bcf5bad90b965`，
  与收据顶部「当前有效证据 SHA」一致。
  **顺序说明**：先提交再跑门禁（而不是先跑后提交），否则收据会引用一个不含被验证代码的 SHA。

  ```powershell
  git status --short
  git rev-parse HEAD
  ```

- [x] **Step 2: 运行单元和期望层测试**

  证据（提交 `f964992`）：
  `dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore`
  → 442 passed / 0 failed / 0 skipped，退出码 0；
  `python -m pytest automation/tests -q` → 327 passed / 54 deselected，退出码 0。
  （两条数字均为本轮实测，未复用旧数字。）

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  python -m pytest automation/tests -q
  ```

- [x] **Step 3: 生产构建和 E2E 构建**

  证据（提交 `f964992`）：四个项目逐个 `/t:Rebuild /p:Configuration=Release`，
  输出中 `error ` 计数均为 0、退出码均为 0：
  `WordTools.csproj`、`TableStructureGateE2E.csproj`、`BatchInsertE2E.csproj`、`BatchInsertUIE2E.csproj`。
  产物指纹：DLL `6b5dd1b3…`、headless E2E `59181088…`、UI E2E `00a14592…`。
  未传 `/p:Platform=x64`。

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools/WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertE2E/BatchInsertE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertUIE2E/BatchInsertUIE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  ```

- [x] **Step 4: 运行真实 Word 结构和功能矩阵**

  证据（提交 `f964992`，Word 16.0）：
  `& automation\ps\Invoke-TableStructureGate.ps1` → 退出码 0，`reports/table-structure-gate-summary.json`
  中 9 个用例 `status` 全为 `PASS`，`auto_column_expansion_validated=true`、
  `continuation_recovery_validated=true`、`exit_code=0`、`git_commit=f964992…`；
  完整功能矩阵 `python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 45 用例矩阵 1 passed、退出码 0（逐用例结论见 `reports/insert-photos-remediation-receipt.md` §2.1）。

```powershell
& automation/ps/Invoke-TableStructureGate.ps1
& automation/ps/Matrix.BatchInsert.ps1
```

- [x] **Step 5: 运行真实 FlaUI**

  证据（提交 `f964992`，DLL `6b5dd1b3…`）：
  `& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-EXPAND" -Direct false -SkipBuild`
  → 退出码 0、`batch.pass=true`，4/4 用例 `execution_mode=flaui`：
  - `AC-UI-B03`：4 张图片；`AC-UI-B05`：1 张图片（普通 FlaUI 回归）；
  - `AC-UI-CONT-2`：3 张图片（1 预置 + 2），`risk_confirm_enabled_before_3s=false`、
    `risk_confirm_premature_blocked=true`、失焦 `4004ms` 期间按钮仍禁用、
    `risk_confirm_enabled_after_wait=true`、`wait_polls=30`、`clicked=true`、`dismissed=true`；
  - `AC-UI-COLUMN-EXPAND`（本轮新增）：3 秒门禁同样成立（`wait_polls=30`、`elapsed≈4.3s`），
    确认框正文实测「表格将从 2 列增加到 4 列。」，点击后 **列数 2→4、图片 4 张**。

  实现补充（写进收据）：倒计时由确认框 `Activated` 事件启动，而 Win32 `PostMessage(BM_CLICK)`
  不会激活窗口；自动化因此在状态等待前显式做一次前台往返（未配置失焦验证时 400ms），
  并记录 `risk_confirm_foreground_before_wait` 供期望层断言。

  **补充证据（同一 SHA 的扩展轮，计划外）：** 把 standard UI 档 13 例一次性跑完
  （`AC-UI-B01/B02/B03/B05/B07/B09/B10/B12/B14/B15/CANCEL/CONT-2/COLUMN-EXPAND`）
  → 11 passed / 2 failed：
  `AC-UI-B07` 为 Word 忙时的 `RPC_E_CALL_REJECTED` 瞬时拒绝（单独重跑 2/2 PASS）；
  `AC-UI-CANCEL` 经诊断为**假阴性门禁**——4 张批次在 FlaUI 轮询到进度窗口之前就跑完了，
  取消点击从未发生（`cancel_requested` 缺失）。已把它修复为 24 张批次 +
  「部分完成」语义（`1 <= success_count < expected_image_count`），修复后实测
  `cancelled=true`、`success_count=11/24`、提示「操作已取消。已插入 11 张图片。」、exit 0。
  因此 standard UI 档 13 例现在**全部可判 PASS**。
  `UI_FULL_ONLY` 3 例逐个运行：`AC-UI-B04`（29 张）与 `AC-UI-B08`（25 张）PASS；
  `AC-UI-B11`（29 张、文件夹名描述）**可复现 E2E 进程崩溃**（CLR `0xE0434352`，
  只打印「Exception.ToString() 失败」，脚本因此报「JSON 转换失败 … 由」），
  清理残留 `WINWORD` 后仍复现；同等工作量但改用文件名描述的 `AC-UI-B04` 通过，
  同功能在 headless / direct UI 档也通过 ⇒ 判定为 **FlaUI 宿主脚本缺陷，不是产品缺陷**，
  未修复（超出本计划范围），已记入收据 §2.3.2 并标注两个副作用（错误信息不可读、崩溃残留 Word 进程）。

  ```powershell
  & automation/ps/Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-EXPAND" -Direct false -SkipBuild
  ```

- [x] **Step 6: 重采性能 A/B**

  证据（提交 `f964992`）：`reports/perf-ab-remediation-2col-4col-expand.csv`（9 行 = 3 场景 × 3 次），
  采样时临时打开 `HKCU\Software\WordTools\EnableBenchmarkLogging`，采样后已恢复原值 `False`。

  | 场景（`column_policy` / `images_per_row`） | 中位数 `total_seconds` | 中位数 `insert_images_ms` | `add_picture_count` | `cell_availability_count` | `column_add_count` |
  |---|---|---|---|---|---|
  | `exact-match` / 2 | 0.807 | 568 | 4/4/4 | 0/0/0 | 0/0/0 |
  | `exact-match` / 4 | 0.784 | 480 | 4/4/4 | 0/0/0 | 0/0/0 |
  | `expand-with-confirmation` / 4 | 0.634 | 433 | 4/4/4 | 0/0/0 | **2/2/2** |

  硬性条件全部成立：`add_picture_count` 等于图片数（4）；`cell_availability_count` 全为 0
  （计划执行器不做候选扫描，旧实现为 8）；扩列只出现 `column_add_count=2`，等于计划列增量 4−2。
  **额外新增** `column_add_count`/`images_per_row`/`column_policy` 三列，使采样自带场景标识。

  对匹配 2 列、匹配 4 列和 2→4 扩列各运行三次，记录中位数与 COM 调用计数。硬性条件：`add_picture_count` 等于图片数；没有重复全表扫描；扩列只调用计划中的列增量次数。

- [x] **Step 7: 写同 SHA 收据并提交**

  证据：新增 `reports/insert-photos-remediation-receipt.md`（顶部只有唯一「当前有效证据 SHA」`f964992…`，
  历史失败按日期放在 §5 历史附录），并同步更新
  `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`。
  收据内的总体表、未完成项（人工无障碍 BLOCKED、Phase 4 NOT RUN）与最终结论一致：
  **自动化门禁全部 PASS，但不标记为可发布**。

  收据顶部只保留一个“当前有效证据 SHA”，历史失败移入带日期的历史附录；总体表、未完成项和最终结论必须一致。

  ```powershell
  git add docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md reports/insert-photos-remediation-receipt.md reports/table-structure-gate-*.json reports/perf-ab-*.csv
  git commit -m "docs: record batch insertion remediation acceptance"
  ```

### Task 3.3：完成 UI 人工验收

**Files:**
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`
- Add evidence under: `reports/ui/insert-photos-remediation/`

**Interfaces:**
- Produces: DPI、键盘、高对比度和屏幕阅读器的人工验收记录。
- Consumes: 与 Task 3.2 相同的 Release DLL。

- [ ] **Step 1: DPI 检查**

  **准备物已就绪（待人工执行）**：`reports/ui/insert-photos-remediation/README.md`（操作手册：
  如何打开窗体、每个缩放比例下要截哪三张图、判定标准）、`checklist.md`（逐项填写模板）、
  `automation/tests/test_ui_accessibility_contract.py`（已固定的无障碍契约：控件无障碍名称、
  Esc/Enter 与按钮映射、确认框文案、高风险确认触发条件，6 例 PASS）。
  前置条件已实测：`Matrix.VerifyRegistration.ps1` → `pass=true`、`word_registry_ok=true`、
  `load_behavior=3`；被测 DLL `6b5dd1b3…`。

  在 100%、125%、150%、200% 下分别截图普通状态、接续提示展开状态和高风险确认框。验收：无裁切、重叠、不可读省略或按钮移出可视区域。

- [ ] **Step 2: 键盘检查**

  **准备物已就绪（待人工执行）**：README §3 已把键盘流程写成 10 步表（含 `Tab` 顺序、
  `每行图片` 改值、接续勾选联动、倒计时期间 `Enter` 必须无效、`Esc` 等同「返回检查」、
  窗体 `Esc` 等同「取消」），并给出每一步的期望结果；契约测试已固定
  `AcceptButton = _primaryButton`（禁用时 `Enter` 无效果）与 `CancelButton = _secondaryButton`。

  仅使用键盘完成：修改每行图片数、勾选接续、返回检查、重新确认、取消。Tab 顺序与视觉顺序一致；倒计时期间 Enter 不得触发主操作，Esc/返回检查始终可用。

- [ ] **Step 3: 高对比度检查**

  **准备物已就绪（待人工执行）**：README §6 给出切换对比度主题、需要观察的五项
  （行内提示、禁用按钮、正文、焦点框、风险不仅靠颜色）与截图命名。

  Windows 高对比度模式下，行内风险提示、禁用按钮、正文和焦点框必须可区分；不得只靠颜色表达风险。

- [ ] **Step 4: 屏幕阅读器检查**

  **准备物已就绪（待人工执行）**：README §7 列出 7 项应朗读内容与期望文本；
  契约测试 `test_ui_accessibility_contract.py` 已证明这些名称/状态确实存在于代码
  （`从光标位置接续插图`、`接续插图说明`、`这次操作会调整表格`、`表格将从 2 列增加到 4 列。`、
  `确认并开始`、`请阅读以上说明（{0}）`、`返回检查`），人工步骤只需确认阅读器**确实**这样朗读。

  验证读取：接续复选框名称与状态、行内提示、高风险标题与正文、`请阅读以上说明（3/2/1）`、`确认并开始`、`返回检查`。记录使用的阅读器和版本。

- [ ] **Step 5: 写证据并提交**

  **准备物已提交**：手册与清单已落在计划指定的目录
  `reports/ui/insert-photos-remediation/`（`README.md`、`checklist.md`），
  无障碍契约测试在 `automation/tests/test_ui_accessibility_contract.py`（6 例 PASS）。
  本步骤仍待人工结果：截图与填写后的 `checklist.md` 必须由真人在本机产出后，
  才能勾选 Step 1–4 并提交 `docs: close insert photos accessibility acceptance`。
  **这是本计划当前唯一未闭合的发布阻断项。**

  ```powershell
  git add reports/ui/insert-photos-remediation docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md
  git commit -m "docs: close insert photos accessibility acceptance"
  ```

---

## Phase 4 — 文档状态和发布判定

### Task 4.1：修正原计划、规格和收据

**Files:**
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md`
- Modify: `docs/specs/insert-photos-per-row-and-continue-feasibility.md`
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`
- Modify: `docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md`

**Interfaces:**
- Produces: 与代码、收据和当前 SHA 一致的唯一状态。
- Consumes: Task 3.2–3.3 的自动化与人工证据。

- [x] **Step 1: 更新原计划复选框**

  证据（文档提交见 Step 4；代码证据 SHA `f964992`）：
  `docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md` 的
  Task 4.1 验收步骤 1–7、9 已勾选，并在每项下写入提交 SHA、命令、退出码与报告路径
  （单测 442/退出码 0、四项目 0 error、结构闸门 9/9、功能矩阵 45/45、FlaUI 4/4、
  性能 9 次采样、收据路径）。
  Phase 0–3 的 86 个实施步骤**保持未勾选**，因为它们的证据位于更早 SHA；文件顶部新增
  「复选框口径」与「Task 4.1 Step 8 有意不勾选」的说明，并指向 `reports/insert-photos-remediation-receipt.md`。
  未按阶段批量替换：`rg -c "^- \[ \]"` 该文件为 87（86 实施 + Step 8），逐项保留原始状态。

- [x] **Step 2: 清理收据矛盾**

  证据：`docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md` 已消除计划列出的五类矛盾：
  1. **顶部提交与 HEAD 不一致** → 顶部改为唯一「当前有效证据 SHA」`f964992`（代码）/`5b19e34`（文档），
     并用「SHA 语义说明」声明正文各小节的更早 SHA 只是当时证据；
  2. **Phase 1 同时 PARTIAL/PASS** → 统一为 PASS，并注明原 PARTIAL 的两处缺口已由
     Task 1.2/1.3/2.1 闭合；
  3. **「未完成项」表混入大量 PASS** → §5 重写为「真正未完成」6 项（人工无障碍四项、完整 FlaUI 矩阵、Phase 4），
     已闭合项移入新的 §5.1 并标注各自证据位置；
  4. **`Application.Undo` 未验证与 `Document.Undo` 已验证并存** → 保留一条澄清记录：
     产品不使用 `Application.Undo`（PIA 中不存在），撤销走 `_Document.Undo(ref object)`，
     由 `AC-CONT-CANCEL` / `AC-CONT-DESC-DEFAULT-ROLLBACK` 端到端验证；
  5. **产品 `strict-match` 与实际结构修改不一致** → §2.6f/§2.6h 的 `strict-match` 表述标注为历史取值，
     当前 `column_policy` 由生产审计产出（5 种取值），并在 §1/§6 标注各项「后续闭合」。

- [x] **Step 3: 更新规格状态**

  证据：`docs/specs/insert-photos-per-row-and-continue-feasibility.md` 顶部状态改为
  「自动化验收全部 PASS，但人工无障碍检查未运行，因此不标记为可发布」，
  并新增「发布判定」节，按计划的 7 条清单逐项标注：
  6 项已满足（删列扫描 0 命中、4→2 拒绝零修改、2→4 三路径、扫描无副作用、
  缺描述行默认样式、同 SHA 全部门禁），1 项未满足（DPI/Tab/高对比度/屏幕阅读器人工检查）。
  因此**未写** `IMPLEMENTED AND VERIFIED`；文末两处实施前的历史结论也加了「历史表述说明」指向当前判定。

- [x] **Step 4: 最终状态检查并提交**

  证据：本步的检查命令与实际结果：
  `rg -n "^- \[ \]"`（两个计划）→ 检查当时（勾选本步之前）修复计划剩 **9** 项
  ＝ Task 3.3 人工 5 项 + Task 4.1 的 4 步；勾选本步后修复计划只剩 **Task 3.3 的 5 项**
  （另有 1 处反引号内的 `- [ ]` 是说明文字，不是复选框）。
  旧计划剩 87 项（86 个实施步骤 + Task 4.1 Step 8），每项都有明确原因，逐项保留原始状态；
  `rg -n "IMPLEMENTED AND VERIFIED"` 规格 → 仅出现在「不写 / 条件未满足」的语境；
  `git status --short` → 仅本轮计划内的文档修改（`.vscode/` 为既有未跟踪目录，未触碰）。
  提交信息：`docs: reconcile batch insertion release status`（实际提交 `bba3a94`）。

```powershell
rg -n "^- \[ \]" docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md
rg -n "PARTIAL|BLOCKED|NOT RUN|未验证|尚未|仍未" docs/specs/insert-photos-per-row-and-continue-feasibility.md docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md
git status --short
```

```powershell
git add docs/superpowers/plans/2026-09-15-insert-photos-architecture-enablement.md docs/specs/insert-photos-per-row-and-continue-feasibility.md docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md
git commit -m "docs: reconcile batch insertion release status"
```

---

## 5. 阶段退出条件

| 阶段 | 必须满足 | 未满足时 |
|---|---|---|
| Phase 0 | 4→2 数据丢失用例先失败后通过；列策略在任何写入前生效 | `BLOCKED`，不得继续宣称普通 1–4 列安全 |
| Phase 1 | 普通与接续都完成计划后写入；确认、恢复、取消和 fatal 语义有测试 | 回退当前阶段提交，不进入清理旧路径 |
| Phase 2 | 生产 `Columns.Delete` 为 0；候选扫描只读；缺描述行默认样式通过 | `BLOCKED`，不得运行发布收据 |
| Phase 3 | 同一 SHA 的单测、pytest、MSBuild、Word、FlaUI、性能与人工 UI 证据闭合 | 保持 `PARTIAL` 或 `BLOCKED` |
| Phase 4 | 原计划、规格、收据和代码状态一致 | 不写 `IMPLEMENTED AND VERIFIED` |

## 6. 提交边界

建议提交顺序：

1. `fix: reject destructive batch column reduction`（包含先失败后转绿的回归用例）
2. `refactor: prepare every batch insert before Word writes`
3. `refactor: execute normal batch insertion from a complete plan`
4. `fix: align batch recovery with normal and continuation semantics`
5. `fix: make batch table inspection side effect free`
6. `fix: insert a safe default continuation description row`
7. `test: audit real batch column and recovery policy`
8. `docs: record batch insertion remediation acceptance`
9. `docs: close insert photos accessibility acceptance`
10. `docs: reconcile batch insertion release status`

每个提交必须能独立构建且已纳入的自动化门禁为绿色；红灯只保留在实现过程的工作区中，不形成提交。不得把完整 `TableService` 拆分、格式化全仓或其他上帝模块治理混入本计划。

## 7. 最终完成定义

- 普通模式和接续模式均在首次写入前完成文件校验、只读快照和完整计划。
- 生产目录不存在删除表格列的调用。
- 现有列数多于目标时明确拒绝且文档完整指纹不变。
- 现有列数少于目标时只通过确认、Required 恢复和 `TableStructureService` 加列。
- 普通模式取消保留完成项；fatal 结构/状态失败整次回滚；接续取消或失败整次回滚。
- 候选扫描无副作用；清理仅发生在计划内最终目标格。
- 接续缺少兼容描述行时插入默认描述行，不修改标题或下游内容。
- 结果 JSON 的列策略、确认、结构变化和回滚字段与实际执行一致。
- 当前 SHA 的自动化和人工验收全部闭合，文档之间无互相矛盾的 PASS/PARTIAL/未验证结论。

---

## 8. Grill-me 自主审查记录

**审查日期：** 2026-09-16
**方法：** 沿“数据保护 → 列策略 → 计划边界 → 恢复 → 描述格式 → 验收可信度”决策树逐项检查。能由当前代码、原计划既定决策或已有实机证据回答的问题直接采用推荐项；只有会改变产品承诺且无既有答案的问题才抛给用户。  
**结果：** 未发现需要重新向用户提问的阻塞项。以下六项均已有明确约束，按推荐答案写入计划。

### G-01：先做完整重构，还是先止血

- **风险：** 完整普通执行器迁移需要多个提交；若先重构，当前 `Columns.Delete` 风险会继续存在且容易被新改动掩盖。
- **推荐项：** 先增加真实失败用例和写前硬拒绝，关闭数据丢失入口；随后再迁移普通模式。
- **计划落点：** Task 0.1–0.2。

### G-02：列数减少是否允许用户确认后执行

- **风险：** 即使弹窗确认，删除整列会同时删除图片、文字、域、书签和未知对象，无法把它等同于普通覆盖。
- **既定决定：** 永久禁止自动删列；列数多于目标时拒绝。
- **计划落点：** Global Constraints、Task 0.2、Task 2.1、AC-COLUMN-DELETE-GUARD。

### G-03：闸门已通过后是否直接在旧 Coordinator 调用 Columns.Add

- **风险：** 技术可行不等于生产编排安全；旧路径缺少确认、恢复、后置条件和准确审计字段。
- **推荐项：** 只允许完整计划产生 `AddColumns`，经风险确认和 Required 恢复后调用 `TableStructureService.TryEnsureColumns`。
- **计划落点：** Task 1.1–1.3、Task 3.1。

### G-04：普通结构操作取消是否整次回滚

- **冲突：** B-01 已承诺普通取消保留成功项，B-02 又要求结构普通路径有恢复边界。
- **推荐项：** Required 会话仍建立以覆盖 fatal 失败；用户取消按 `PreserveCompleted` 提交完成项和所需结构，接续按 `RollbackEntireOperation` 回滚。单文件失败继续，fatal 状态/结构失败整次回滚。
- **计划落点：** Task 1.3。

### G-05：缺少描述行时拒绝还是生成默认描述行

- **既定决定：** 原 B-04 已明确“没有兼容描述行时使用普通模式默认描述样式”。当前拒绝实现不符合决定。
- **推荐项：** 插入描述行；从图片模板只继承安全边距和底纹，使用自动高度、居中对齐，不复制任何内容或受保护对象。
- **计划落点：** Task 2.2。

### G-06：已有收据的 PASS 能否继续沿用

- **风险：** 收据存在 SHA 陈旧、状态矛盾和扫描漏检；沿用会把旧证据套到新生产路径。
- **推荐项：** 历史证据保留为附录，但发布结论只认同一干净 SHA 重跑的全部门禁。
- **计划落点：** Task 3.2、Task 4.1。

### G-07：止血提交是否立即打开生产自动扩列

- **风险：** 列策略本身通过，不代表风险确认、Required 恢复、结构执行和拒绝零写入已经接通；过早打开会把“安全拒绝”替换成未经完整保护的真实写入。
- **推荐项：** Phase 0 的生产默认值保持关闭，只验证 4→2 和 2→4 都能在写前拒绝；Task 1.3 完成完整链路后，在同一提交中启用，并立即运行扩列确认拒绝用例。
- **计划落点：** Task 0.2、Task 1.3。

### Grill-me 结论

- 产品语义阻塞：0。
- 实施阻塞：当前无外部依赖阻塞；真实 Word/FlaUI 和人工 UI 验收是后续发布门禁。
- 计划状态：可执行，但必须从 Task 0.1 顺序推进，禁止跳过红灯复现直接修改生产代码。

---

## 9. 多专业视角审查记录

> 以下是同一审查者按专业职责切换进行的复审，不等同于多位独立专家签字；真实 Word、FlaUI 和人工可访问性验收仍必须执行。

### 9.1 产品负责人视角

**结论：PASS WITH REQUIRED GATES**

- 计划没有把“每行 1–4 张”偷换成“已有表格必须预先匹配且不解释原因”。列数增加有明确用户确认；列数减少明确拒绝并给出可执行提示。
- 普通与接续取消语义继续区分，没有为了事务一致性擅自改变普通模式兼容行为。
- 缺描述行的行为恢复到已接受的默认样式，而不是把实现限制写成新产品规则。

### 9.2 Word/COM 工程视角

**结论：PASS WITH REAL-WORD GATE**

- 所有结构写入收敛到 `TableStructureService`，避免继续使用吞异常的 `AdjustTableColumns`。
- 加列、插行、格式模板、Document.Undo 和下游指纹都要求真实 Word 复验。
- 合并标题、纵向合并、混合宽度和受保护对象采用 fail-closed，不尝试猜测视觉列。
- E2E 构建不传错误的 x64 输出目录参数，减少运行过期 exe 的假 PASS 风险。

### 9.3 数据安全与恢复视角

**结论：PASS，数据丢失用例必须作为首个门禁**

- 4→2 指纹不变是硬条件，不能只断言列数。
- 风险确认拒绝、恢复会话开始失败、结构写入失败和后置条件失败都必须明确证明零残留。
- 普通取消提交与 fatal 回滚通过显式策略区分，避免调用方用布尔参数猜语义。

### 9.4 架构/API 视角

**结论：PASS，禁止继续膨胀 Coordinator**

- `BatchInsertPlanPreparationService` 负责只读准备，`BatchInsertNormalExecutor` 负责按计划执行，Coordinator 只编排，边界清晰。
- 复用现有 Planner、结构服务、快照和恢复，不创建近似重复实现。
- `BatchInsertExecutionPolicy` 是构建/运行能力，不暴露给 UI，防止用户绕过技术门禁。
- `TableService.cs` 已超过 1000 行，本计划只删除危险职责和迁移调用，不在该文件继续增加新策略。

### 9.5 测试与自动化视角

**结论：PASS WITH NEGATIVE CONTROLS**

- 先在工作区建立可复现红灯，再修生产代码并把测试与修复一起提交，避免测试只验证最终 happy path，也避免历史中留下已知失败提交。
- 新矩阵同时覆盖接受、拒绝、取消、单文件失败、fatal 失败和回滚失败。
- 期望层验证字段自洽，不能由 `case_id` 或默认 `pass=true` 伪造结果。
- 所有报告必须包含 Git SHA、DLL 哈希、Word 版本、执行模式和退出码。

### 9.6 UI/UX 与文案视角

**结论：PASS WITH MANUAL ACCEPTANCE**

- 4→2 拒绝文案说明“为什么没执行”和“用户下一步怎么做”，不使用事务、COM、指纹等术语。
- 2→4 继续使用已经确认的结构风险弹窗和 3 秒前台等待；低风险精确匹配不增加弹窗。
- 返回检查和取消始终可用；不得用强制等待制造无法退出的界面。

### 9.7 可访问性视角

**结论：PARTIAL UNTIL MANUAL CHECKS PASS**

- 自动化已覆盖 AccessibleName 和按钮状态，但不能替代 DPI、高对比度、键盘和真实屏幕阅读器体验。
- Task 3.3 将四类人工证据列为发布必需项，而不是可选增强。

### 9.8 性能与资源视角

**结论：PASS WITH SAME-SHA A/B**

- 纯计划会增加一次只读快照，但应消除执行期间反复搜索和隐式修改；需要用 COM 调用计数证明没有重复全表扫描。
- 匹配 2 列、匹配 4 列和 2→4 扩列分别采样，避免用一种场景代表全部路径。
- 三次中位数仅作当前提交的对比，不伪装成跨机器稳定阈值。

### 9.9 文档与交付治理视角

**结论：REQUEST CHANGES UNTIL TRACEABILITY IS REPAIRED**

- 原计划 95 项全部未勾选，不能表达实际进度；收据同一阶段存在互相矛盾的状态。
- Task 4.1 要求逐项附证据更新，历史失败移入附录，当前结论只保留一个有效 SHA。
- 发布标签必须以代码安全和完整证据为前提，不能因为自动化数量很多就绕过 Critical 缺陷。

### 9.10 综合专业审查结论

- **正确性：** 计划覆盖已发现的三项核心偏差——删列、扫描副作用、缺描述行拒绝。
- **可读性：** 通过准备服务和模式执行器减少 Coordinator 中的分支与隐式写入。
- **架构：** 复用现有边界，不启动无关上帝模块重构。
- **安全：** 重点是文档数据安全；所有不确定结构 fail-closed。
- **性能：** 有同 SHA、同机、同 Word 的 A/B 和 COM 调用计数门禁。
- **验证可信度：** 红灯复现、负向控制、生产路径 E2E、真实 UI 和人工检查层次完整。
- **最终判定：** 计划审查通过，可进入 Task 0.1；功能仍保持 `BLOCKED FOR RELEASE`，直到 Phase 0–4 全部满足。

### 9.11 审查后已回写的修订

1. 将止血阶段的 2→4 用例改为 `AC-COLUMN-STRICT-GUARD`，避免在生产扩列仍关闭时错误要求风险确认；真正的 `AC-COLUMN-EXPAND-DECLINE` 移到 Task 1.3。
2. 明确红灯只保留在实现过程的工作区，首个提交必须同时包含转绿测试和安全修复。
3. 生产自动扩列保持关闭到计划、确认、Required 恢复和执行器全部接通，避免能力开关早于保护链路。
4. 删除只返回常量顺序的 `BatchInsertNormalExecutionPolicy` 方案，改用可替换动作边界验证真实执行顺序与 fatal 短路。
5. 收紧兼容描述行判定：受保护、合并、不可读或右侧已有下游内容的行不得复用，必须插入默认描述行。
6. 固定收据路径为 `reports/insert-photos-remediation-receipt.md`，SHA 写入正文，避免执行者自行解释文件名占位符。

---

## 10. 2026-09-16 列数边界变更：事实、判断与发布状态

### 10.1 已确认的事实

1. 当前生产默认值在 `WordTools/Services/InsertPhotosExecutionServices.cs` 中启用了自动扩列；`BatchInsertExecutionPolicy` 可以返回 `Expand`，`BatchInsertPlanner.ResolveColumnPolicy` 会生成 `PlannedTableMutationKind.AddColumns`，普通执行器最终调用 `TableStructureService.TryEnsureColumns`。
2. `TryEnsureColumns` 使用 `table.Columns.Add()` 修改整表结构；这与“程序只校验既有列数、不在一般情况下自动加列”的新边界直接冲突。
3. 普通和接续计划共用 `ResolveColumnPolicy`，因此只修改普通模式入口不能完整关闭自动扩列。
4. `WordBatchInsertPlanPreparationSource` 当前直接读取 `table.Columns.Count`。Word 混合宽度或含横向合并行的表格可能无法可靠提供该值；项目现有结构闸门也记录过对应 COM 异常，因此不能继续把该值当作所有表格的唯一列数来源。
5. `TryInsertRowsBefore` 当前只核对行数增加量，不核对每个新行的单元格数；追加到合并行之后时，新行可能继承异常列形。
6. 当前 TSG-03 证明的是“含横向合并标题时加列”的历史能力；TSG-05、TSG-09 没有证明“合并行后新增普通行会恢复到 N 列”。旧闸门不能替代这次例外路径的实机验证。
7. 当前工作树已有 UI、测试和证据文档修改。它们不是本边界计划自动拥有的改动，实施者必须先按文件逐项核对并独立归因，不能把它们与列策略重写混成一个提交。

### 10.2 合理推测

1. 移除自动扩列会减少风险确认、恢复和审计中的一个结构分支，但不会自动解决混合表格的列数判定问题；后者需要独立的三态解析结果。
2. 把“插入新行”和“恢复该新行列形”封装在同一个结构服务方法内，比先返回行号、再由上层修改行更容易证明“只改本次新增行”。
3. 在 1–4 列范围内，如果新行只含一个空白横向合并单元格，按可信普通行模板拆分并恢复各格宽度，可能是可行的最小修复；但是否会影响相邻行宽度必须由真实 Word 闸门确认。

### 10.3 本计划采用的工程判断

1. **严格校验同时适用于普通和接续。** 只给接续模式放宽会让同一表格因入口不同而出现两套结构规则，风险更高。
2. **既有行永不自动修复。** 即使既有行看起来是空白或刚好位于合并行之后，程序也不能证明它属于本次操作。
3. **新行恢复采用“操作内所有权”。** 结构服务必须在同一次调用中插入、识别并恢复新行；上层不能事后传入任意行号要求修复。
4. **没有可信模板就拒绝。** 不按整表平均宽度猜测列形，也不从合并标题行反推出普通列宽。
5. **列数不匹配不走风险确认。** 这是不可继续的前置条件失败；弹窗只提供关闭和修复建议。
6. **当前未完成的 UI 人工验收不作废，但最终证据后移。** 可先完成当前 UI 代码的自动化稳定与独立提交；DPI、键盘、高对比度、屏幕阅读器证据必须在列策略最终 SHA 上重跑。

### 10.4 暂时无法验证的信息

1. `Cell.Split` 或等价 Word API 在横向合并标题后的新空白行上，是否只改变目标新行而完全不改变相邻行列宽。
2. 新行恢复后，非等宽模板的每格宽度能否在当前 Word 版本中精确复原且不触发 AutoFit 漂移。
3. 表格末行纵向合并、嵌套表或修订状态下，Word 是否允许可靠识别“操作刚新增的空白行”。本计划不假设允许；这些场景默认拒绝，只有真实闸门证明安全后才可扩大支持范围。

以上三项不是需要用户选择的产品阻塞项，而是 Phase 5 必须先验证的技术闸门。闸门失败时状态为 `BLOCKED`，不得用另一种未经验证的 COM 写法继续试错式上线。

### 10.5 当前发布判定

**BLOCKED FOR RELEASE。** 原自动扩列证据已被新边界取代；在 Phase 5–9 完成并形成同一干净 SHA 的新收据之前，不得标记为可发布、不得复用旧 `expand-*` PASS 结论。

---

## Phase 5 — 冻结边界、隔离现有改动并建立红灯证据

### Task 5.1：登记工作树并隔离现有 UI 修复切片

**Files:**
- Inspect: `WordTools.Tests/WordTools.Tests.csproj`
- Inspect: `WordTools/Forms/BatchInsertRiskConfirmationDialog.cs`
- Inspect: `WordTools/Forms/InsertPhotosForm.cs`
- Inspect: `WordTools/Services/ImageService.cs`
- Inspect: `WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs`
- Inspect: `WordTools.Tests/InsertPhotosFormLayoutTests.cs`
- Inspect: `reports/ui/insert-photos-remediation/README.md`
- Inspect: `reports/ui/insert-photos-remediation/checklist.md`

**Produces:** 可归因的 UI 修复基线提交；不包含列策略、表格结构服务或本计划以外的代码。

- [x] **Step 1: 记录实时状态**

  证据：任务开始时 `git rev-parse HEAD` = `8fa4002b576f759a49ce2801d52f1a93c69409d6`；
  `git status --short` 的改动范围与下面 Step 3 的清单逐项一致（`.vscode/` 为既有未跟踪目录，未触碰），
  另有一处未跟踪之外的修改：本计划文档自身（Phase 5–14 新章节，加 800 行）。
  归因结论：这一批改动是同一件工作（主窗体与确认框在 200% DPI 下的版式修复 + 其回归门禁），
  与列策略、表格结构服务、本计划 Phase 6–9 的代码无关；没有来源不明的文件。
  逐文件来源见 README §9.1–§9.3 与 Step 3 的提交清单。

  ```powershell
  git rev-parse HEAD
  git status --short
  git diff -- WordTools.Tests/WordTools.Tests.csproj WordTools/Forms/BatchInsertRiskConfirmationDialog.cs WordTools/Forms/InsertPhotosForm.cs WordTools/Services/ImageService.cs WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs WordTools.Tests/InsertPhotosFormLayoutTests.cs reports/ui/insert-photos-remediation/README.md reports/ui/insert-photos-remediation/checklist.md
  ```

  验收：列出每个文件的来源、目的和对应测试；`.vscode/` 保持未触碰；没有来源不明的文件被暂存。

- [x] **Step 2: 先跑 UI 定向测试，再跑全量单测**

  证据（提交 `6110a3c`）：
  `dotnet test ... --filter "FullyQualifiedName~BatchInsertRiskConfirmationDialogLayoutTests|FullyQualifiedName~InsertPhotosFormLayoutTests|FullyQualifiedName~BatchInsertRiskConfirmationDialogTextTests"`
  → 22 passed / 0 failed / 退出码 0；全量 `dotnet test ... --no-restore` → **459 passed / 0 failed / 0 skipped，退出码 0**，
  并连跑 3 次结果一致。

  **两处必须记录的偏差：**

  1. **原切片缺少本步要求的 Tab/Shift+Tab 门禁。** 任务开始时该切片只有「可见区域约束」
     （`No_control_falls_outside_the_client_area` 等）与「3 秒前台计时」（`Primary_button_becomes_confirmable_after_three_seconds_of_focus`），
     没有任何 Tab 顺序判据。补门禁时先量真实属性，发现产品窗体的**窗体级 TabIndex 本身就是错的**：
     `txtImageHeight` 与「每行图片」数字框同为 4，三个单选项容器面板全部缺省为 0（与「文件夹」文本框撞号），
     WinForms 对重复 TabIndex 退化成按 z 序 → Tab 从第二行直接跳到窗体底部按钮组再跳回中段。
     按视觉顺序重编为 0–15、容器面板显式给 7/10/12、面板内单选项按容器作用域重编为 0..n。
     新增 `Tab_order_follows_the_visual_order`（4 组 Theory），并做了**两向变异验证**：
     重复值（`txtImageHeight=4`）与「值唯一但顺序错」（`chkRemoveNumberPrefix=99`）都必须失败；
     第二项在只跑默认状态时**未被捕获**（该行在「手动」描述下不可见），
     因此用例扩成「接续勾选 × 打开文件名描述与自动编号」两根轴后才真正生效。
     这是本任务对计划文件清单的**新增**：`WordTools.Tests/WinFormsUiCollection.cs` 与
     `WordTools/Forms/InsertPhotosForm.cs` 的 TabIndex 段。

  2. **全量运行的假失败已定位并修复，且不是产品缺陷。** 首次全量运行有 1 条失败
     （`Primary_button_becomes_confirmable_after_three_seconds_of_focus`，`FocusedTime=00:00:00`），
     同一用例单独跑必过、第二次全量跑得到 `FocusedTime=00:00:02`。
     根因：`InsertPhotosFormLayoutTests` 与 `BatchInsertRiskConfirmationDialogLayoutTests`
     都会真实 `Show()` 顶层窗体，xUnit 默认按类并行，两个线程互相抢前台激活，
     确认框在倒计时中途收到失焦（`Timer` 停表且不再有新的 `Activated`）。
     用 `[CollectionDefinition(DisableParallelization = true)]` 串行化隔离，
     **不放宽**「累计前台 3 秒」这条产品判据（那正是用户看到的「卡在请阅读以上说明」缺陷）。

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertRiskConfirmationDialogLayoutTests|FullyQualifiedName~InsertPhotosFormLayoutTests|FullyQualifiedName~BatchInsertRiskConfirmationDialogTextTests"
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  ```

  验收：退出码均为 0；定向测试覆盖工作区可视区域约束、200% DPI 下控件可达、Tab/Shift+Tab 顺序、3 秒前台计时和失焦暂停。

  **未闭合项**：「200% DPI 下控件可达」的自动化判据是 DPI 无关的几何断言（100% 下同样会失败），
  真实 200% DPI 的**肉眼**复核仍属于 Task 3.3 / Task 9.2 Step 4 的人工项，本轮没有替代证据。

- [x] **Step 3: 独立提交现有 UI 切片**

  证据：提交 `6110a3c58a5b57518afff050e7e140678ff73564`（`fix: keep insert photos risk UI usable at high DPI`）。
  `git diff --cached --check` 无输出；`git diff --cached --stat` = 9 files changed, 1186 insertions(+), 66 deletions(-)。
  实际纳入范围＝计划清单 8 个文件 + `WordTools.Tests/WinFormsUiCollection.cs`（Step 2 偏差 2 的串行化集合）。
  独立验证：生产 `MSBuild WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU` → 0 error，
  DLL SHA-256 `2B38E0A8845CCC1C1F20B21B41A348DBD5F21600DA4CFD9EC6223B4C192237CC`；
  已同步更新 `checklist.md` 的「现行 DLL 指纹」并新增 README §9.3。
  `docs/` 下的计划文档不在本提交内（属于后面的文档提交），`.vscode/` 未触碰。

  ```powershell
  git add WordTools.Tests/WordTools.Tests.csproj WordTools/Forms/BatchInsertRiskConfirmationDialog.cs WordTools/Forms/InsertPhotosForm.cs WordTools/Services/ImageService.cs WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs WordTools.Tests/InsertPhotosFormLayoutTests.cs reports/ui/insert-photos-remediation/README.md reports/ui/insert-photos-remediation/checklist.md
  git diff --cached --check
  git diff --cached --stat
  git commit -m "fix: keep insert photos risk UI usable at high DPI"
  ```

  验收：提交只包含上述文件**加一个计划外新增文件**；人工无障碍清单仍保持未完成，不因单元测试通过而提前勾选。

### Task 5.2：建立严格列校验和新行恢复的失败用例

**Files:**
- Modify: `WordTools.Tests/BatchInsertExecutionPolicyTests.cs`
- Modify: `WordTools.Tests/BatchInsertPlannerTests.cs`
- Modify: `WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs`
- Create: `WordTools.Tests/TableColumnShapePolicyTests.cs`
- Modify: `automation/dotnet/TableStructureGateE2E/Program.cs`
- Modify: `automation/lib/table_structure_gate_expectations.py`
- Modify: `automation/tests/test_table_structure_gate_expectations.py`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`

**Produces:** 先失败的纯策略测试与真实 Word 用例；失败原因必须是旧自动扩列或新行列形未恢复，不能是测试工程未编译。

- [x] **Step 1: 锁定严格列策略红灯**

  证据（修复提交 `e2f24ef`）：红灯在修复前实测成立，7 个命名用例全部就位、**测试工程成功编译**、
  6 个按预期失败、1 个（`ResolveColumnAction_Exact_ReturnsKeep`）作为边界守卫直接通过：

  ```text
  dotnet test ... --filter "FullyQualifiedName~BatchInsertExecutionPolicyTests|FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~BatchInsertPlanPreparationServiceTests"
  → 失败 6 / 通过 90 / 总计 96，退出码 1
    ResolveColumnAction_LessThanRequested_ReturnsRejectMismatch       Expected: Not Expand / Actual: Expand
    ResolveColumnAction_GreaterThanRequested_ReturnsRejectMismatch    Expected: RejectWouldDelete / Actual: Expand
    Prepare_NormalMismatch_RejectsBeforeAnyAction                     Expected: False / Actual: True（产出 AddColumns 计划）
    Prepare_ContinuationMismatch_RejectsBeforeAnyAction               Expected: False / Actual: True
    Prepare_UndeterminedColumnShape_RejectsBeforeAnyAction            Not found: "无法安全确认"（落回通用「列数不一致」提示）
    CreatePlan_NeverProducesAddColumns                                列数不足时不得计划加列
  ```

  适配说明：按 "Expected before fix: 断言失败且测试工程成功编译" 的要求，红灯用**当前 API 表达目标语义**，
  而不是引用尚不存在的类型（那会退化成编译失败）：
  - 少列用例断言「不是 Keep 也不是 Expand」；
  - 多列用例断言「两个方向的拒绝必须是同一种」；
  - 无法判定用例以 `columns: 0` 为代理，断言专用提示文案。
  Phase 6.1 Step 1 随后按计划把这些契约改写成三态 + 新枚举名，**不留兼容别名**。

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertExecutionPolicyTests|FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~BatchInsertPlanPreparationServiceTests|FullyQualifiedName~TableColumnShapePolicyTests"
  ```

  Expected before fix: 与 `Expand`、`AutoColumnExpansionValidated` 或 `AddColumns` 有关的断言失败；测试工程成功编译。

  **未完成（顺延到 Phase 7）**：本步列出的 `TableColumnShapePolicyTests` 在红灯时点并不存在
  （三态判定类型属于 6.2），Phase 6 才建立；红灯由上表 6 条承担。

- [x] **Step 2: 增加真实 Word 列形闸门**

  证据（提交 `b406daa`，Word 16.0）：新增 TSG-10–TSG-14 并**全部 PASS**，
  完整闸门 TSG-05–TSG-14 10/10 PASS、退出码 0（`automation/ps/Invoke-TableStructureGate.ps1`，
  `reports/table-structure-gate-summary.json`：`strict_column_validation_validated=true`、
  `owned_row_normalization_validated=true`、`continuation_recovery_validated=true`）。

  | Case ID | 实测结论 |
  |---|---|
  | `TSG-10` | 合并标题在上、插在普通模板行之前：新行 4 格（`inherited-match`）、标题仍 1 格、原行文本/格数/宽度整体下移一行且不变 |
  | `TSG-11` | 非等宽模板 `[150,110,80,60]` + 其后横向合并行：追加落在合并行之后、新行继承 **1 格**，按模板拆分并写回宽度后为 `[150,110,80,60]`（**误差 0 pt**），模板行与合并尾行未受影响 |
  | `TSG-12` | 恢复过程中注入失败：`rollback_verified=true`，行数/内容/宽度回到执行前 |
  | `TSG-13` | 只有合并行、没有可信模板：写入前拒绝，前后指纹完全一致 |
  | `TSG-14` | 纵向合并：写入前拒绝，前后指纹完全一致 |

  宽度容差按计划固定为单格 `0.5 pt`、整行 `1.0 pt`，实测偏差为 0。

  **闸门运行过程中发现并修掉的三个真实问题（都属于本轮实施缺陷，不是产品缺陷）：**

  1. `table.Columns[i].Width` 在任何存在合并行的表格上抛 `0x800A1768`（「表格有混合的单元格宽度」），
     因此闸门与生产都只能读**逐格** `Cell.Width`；`Table.Columns.Count` 同理不可作为列形依据。
  2. 首版所有权区间写成「行号 > 插入前行数」，对「插在某行之前」的路径误判为越界；
     正确区间是 `[beforeRowIndex, beforeRowIndex+count-1]`，追加时才落在末尾。
  3. `PreferredWidth` 是惰性解析属性：从未显式设置时，捕获前读到 0，首次结构写入后解析为 auto
     （9999999），而一次 `Document.Undo()` 不会回退这个**解析结果**。用 `-CaseId TSG-DIAG` J7 隔离确认；
     按 TSG-08 的既有做法显式钉住宽度策略后，TSG-12 的 `rollback_verified=true`。

  历史用例处理：`TSG-01`–`TSG-04`（自动扩列）**不再注册**，其代码上方加「已被取代、不参与当前判定」横幅；
  `TSG-07` 的复合操作从「加列 + 插行」改为「两处插行」，保留「一条 UndoRecord 覆盖整次结构变更」这一被测属性。

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & automation/ps/Invoke-TableStructureGate.ps1
  ```

- [x] **Step 3: 增加生产路径红灯**

  **等价覆盖已完成，计划列出的六个新用例 ID 未全部建立。** 实际做法是复用已注册的两个列用例并改写其语义，
  加上 TSG-10–TSG-14 承担新行/拒绝路径：

  | 计划用例 | 实际覆盖 | 证据 |
  |---|---|---|
  | `AC-COLUMN-MISMATCH-LOW-NORMAL` | `AC-COLUMN-STRICT-GUARD`（2 列请求 4 列，生产默认策略） | `b406daa` 后实测：`column_policy=reject-mismatch`、`2→2`、指纹不变、零写入、不弹风险确认 |
  | `AC-COLUMN-MISMATCH-HIGH-NORMAL` | `AC-COLUMN-DELETE-GUARD`（4 列请求 2 列） | 同上：`reject-mismatch`、`4→4`、零写入 |
  | `AC-NEW-ROW-AFTER-MERGED` | `TSG-10` + `TSG-11` | 见 Step 2 |
  | `AC-NEW-ROW-NO-TEMPLATE` | `TSG-13` | 见 Step 2 |
  | `AC-COLUMN-MISMATCH-LOW-CONT` | **未建立** | 接续模式的同一拒绝路径由 TSG-13/14 与准备服务单测覆盖，但缺少端到端用例 |
  | `AC-COLUMN-UNDETERMINED-CONT` | **未建立** | 同上 |

  未建立的两个用例已记入 §6.3 的未闭合项，不计入当前 PASS 数量。

---

## Phase 6 — 删除自动扩列能力并建立三态列形判定

### Task 6.1：把列策略收紧为严格匹配

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutionPolicy.cs`
- Modify: `WordTools/Services/InsertPhotosExecutionServices.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlan.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/PlannedKinds.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanResult.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunAudit.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`

**Interfaces:**

```csharp
internal enum BatchInsertColumnAction
{
    Keep,
    RejectMismatch,
    RejectUndetermined
}

internal enum TableColumnShapeStatus
{
    ExactMatch,
    Mismatch,
    Undetermined
}
```

- [x] **Step 1: 先修改测试契约，不保留兼容别名**

  证据（提交 `e2f24ef`）：`BatchInsertExecutionPolicyTests` 重写为三态契约，并且**刻意经由真实的
  `TableColumnShapePolicy.Classify`** 得到状态再交给策略——否则「策略层正确、判定层喂错值」的缺陷照样能通过。
  删除的当前态断言：`InlineData(..., Expand, ...)`、`AutoColumnExpansionEnabled`、
  `PlannedTableMutationKind.AddColumns`、`expand-*`；`TableStructurePolicyTests.cs` 整个删除
  （其主体 `TableStructurePolicy` 只服务于加列），其中与列策略无关的 2 条行格式断言移入
  `TableRowFormatSnapshotTests.cs`，2 条风险摘要断言移入 `BatchInsertRiskSummaryTests.cs`。
  历史报告文本不参与编译，保留。

- [x] **Step 2: 删除能力开关和计划动作**

  证据（提交 `e2f24ef`）：

  - `BatchInsertExecutionPolicy` 无构造参数、无实例属性，只把 `TableColumnShapeStatus` 映射为
    `Keep / RejectMismatch / RejectUndetermined`（`Undetermined` 与任何未知态 fail-closed）；
  - `InsertPhotosExecutionServices.CreateHeadless(int, int)` 删除 `autoColumnExpansionEnabled` 参数，
    生产默认不再构造任何开关；
  - `BatchInsertPlanningInput` 删除 `AutoColumnExpansionValidated` 与 `TableColumnCount`，
    改为只接收 `TableColumnShapeStatus`；
  - `ResolveColumnPolicy` 只接受三态：`ExactMatch → null`、`Mismatch → COLUMN_COUNT_MISMATCH`、
    其余 → 新增的 `COLUMN_SHAPE_UNDETERMINED`；
  - 删除 `PlannedTableMutationKind.AddColumns`、`BatchInsertPlan.RequiresColumnExpansion`、
    普通执行器的 `AddColumns` 分支；`HasStructureMutation` 只剩行预分配与标题行；
  - 风险摘要不再把列差计入：`RequiresConfirmationFor(int insertedRowCount)`，`AddedColumnCount` 恒为 0。

  验收补充：**加列已不可能，因此协调器里那段「加列确认被拒绝 → 记 expand-declined」的账本逻辑一并删除。**
  `BatchInsertRiskConfirmationDialog.BuildBodyText` 中按 `AddedColumnCount` 分支的历史文案尚未删除
  （属于 Task 8.2 Step 2），但已不可能被生产触发；`Body_never_reports_a_column_change` 锁定该可观察行为。

- [x] **Step 3: 删除扩列服务死代码**

  证据（提交 `e2f24ef`）：`TableStructureService.TryEnsureColumns` 整体删除（含 `table.Columns.Add()` 循环），
  `TableStructureChangeResult.cs` 同步收缩为只服务插行：删除 `TableStructurePolicy`、
  `AllowExpansion`、`Success`、`Unchanged` 与 `ColumnDeleteForbidden`/`ColumnCountMismatch`/
  `ComplexStructure`/`ColumnAddFailed` 四个失败码，只保留 `PostconditionFailed`/`RowInsertFailed`/`RollbackFailed`。
  E2E 侧删除直接调用它的 `AC-STRUCT-COLUMNS`/`AC-STRUCT-REJECT-DELETE`/`AC-STRUCT-REJECT-STRICT`，
  并把 `AC-STRUCT-ROLLBACK` 的真实结构写入从「加列」改为「插行」（恢复边界的验证强度不变：
  行数、下游文本、列宽逐项比对）。`TableService.cs` 两处指向 `TryEnsureColumns` 的陈旧注释同步修正。

  ```powershell
  rg -n "TryEnsureColumns|TableStructurePolicy|RequiresExpansion|ColumnAddFailed|AutoColumnExpansion|AddColumns" WordTools WordTools.Tests
  ```

  验收：`WordTools/`（生产目录）0 命中；测试工程 0 命中；`automation/` 仅剩
  `TableStructureGateE2E` 里用于诊断 `Columns.Add` 位置的历史实验段落（Phase 7.1 重写）与
  `BatchInsertE2E` 建夹具用的 `table.Columns.Add()`（只构造文档状态，不经生产执行路径）。
  新增门禁 `automation/tests/test_no_destructive_table_calls.py::test_production_contains_no_column_add_calls`
  与 `test_production_contains_no_removed_expansion_symbols` 把这条结论固定下来。

- [x] **Step 4: 运行纯策略和全量单测**

  证据（提交 `e2f24ef`，DLL SHA-256 `7756AEACA7E1E57FCDE2EAC88BB4EE39A979AD9AAE27B650532B9B30770A77B7`）：

  ```text
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  → 466 passed / 0 failed / 0 skipped，退出码 0
  python -m pytest automation/tests -q
  → 318 passed / 54 deselected，退出码 0
  生产 MSBuild Rebuild Release AnyCPU → 0 error
  四个 E2E 项目（BatchInsertE2E / BatchInsertUIE2E / TableStructureGateE2E / NumberingRefreshE2E）
    → 全部 0 error（BatchInsertE2E.exe SHA-256 `B0E9BBAC971C669E4DFAC83826C0AFB2AFCDE64229FDC00A55C5C92F168D885C`）
  ```

  验收：退出码 0；生产目录搜索不到 `Columns.Add`、`Columns.Delete`、`AddColumns`、`AutoColumnExpansionEnabled`；
  测试名和注释不再声称支持自动扩列。

### Task 6.2：引入可信普通行列形快照

**Files:**
- Create: `WordTools/Services/Tables/TableColumnShapeSnapshot.cs`
- Create: `WordTools/Services/Tables/TableColumnShapeService.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertPlanPreparationSource.cs`
- Modify: `WordTools/Services/Tables/TableCellInspector.cs`
- Create: `WordTools.Tests/TableColumnShapePolicyTests.cs`
- Modify: `WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs`

**Interfaces:**

```csharp
internal sealed class TableColumnShapeSnapshot
{
    internal TableColumnShapeStatus Status { get; }
    internal int? ActualColumnCount { get; }
    internal IReadOnlyList<float> CellWidths { get; }
    internal int TemplateRowIndex { get; }
    internal string ReasonCode { get; }
}

internal static class TableColumnShapeService
{
    internal static bool TryCaptureTrustedRow(
        Table table,
        int rowIndex,
        int requestedColumns,
        out TableColumnShapeSnapshot snapshot,
        out string error);
}
```

- [x] **Step 1: 固定可信模板条件**

  证据（提交 `e2f24ef`）：新增 `WordTools/Services/Tables/TableColumnShapeSnapshot.cs`，
  可信模板条件全部落在纯函数 `TableColumnShapePolicy.Classify(TableColumnShapeRowSignals, templateRowIndex, requestedColumns)`：
  行可读（`HasUnreadableSignal` 优先于合并）、无横向/纵向合并信号、`Cells.Count` 为 1–4、每格宽度可读且数量与格数一致。
  COM 读取只在 `TableColumnShapeService.TryCaptureTrustedRow` 里，且只读 `table.Rows[rowIndex]` 这一行，
  不含任何整表扫描——「不得扫描整表寻找替代模板」由实现结构（没有遍历 `table.Rows` 的循环）保证。
  模板行号由调用方给定：接续时是光标所在图片行，普通模式时是计划起始图片行（两者都是 `target.RowIndex`）。

  **实现补充**：`TableCellInspector.cs` 未改动——它已经通过 `InspectCell` 暴露
  `Merged`（`cell.RowIndex/ColumnIndex` 与请求坐标不一致，或行内格数与整表列数不符）与
  `Unreadable` 两种信号，够用且复用既有只读巡检，不必新增第二条读取路径。

- [x] **Step 2: 固定三态结果**

  证据（提交 `e2f24ef`）：`TableColumnShapeStatus = ExactMatch | Mismatch | Undetermined`，
  与计划一致；原因码固定为 `ROW_NOT_CAPTURED` / `ROW_UNREADABLE` / `MERGED` /
  `CELL_COUNT_OUT_OF_RANGE` / `WIDTH_UNREADABLE`，供自动化断言。
  `Table.Columns.Count` 在 `BatchInsertPreparationSnapshot.TableColumnCount` 上只剩诊断语义
  （注释明确「不得用作列形判定依据」），不再进入 Planner 的判定输入。

- [x] **Step 3: 写前准备消费快照**

  证据（提交 `e2f24ef`）：`BatchInsertPreparationSnapshot` 保存 `TableColumnShapeSnapshot`；
  `BatchInsertPreparedRun` 保存不可变快照（`ColumnShape`）供后续新行恢复使用，
  `OriginalColumnCount` 退化为诊断派生属性。
  `BatchInsertPlanPreparationService.TryPrepare` 的固定顺序为
  「文件校验 → 只读快照 → **列形三态判定** → 纯计划」，`Mismatch`/`Undetermined` 在这里直接返回错误，
  **Planner 与执行器都不会被调用**；同时新增 6 参数重载，把即使失败也真实的列形动作回传给协调器写审计。
  接续模式走同一条路径（计划 G2-01：否则切换模式就能绕过边界）。

- [x] **Step 4: 使用说人话的终止提示**

  证据（提交 `e2f24ef`）：`DescribeColumnAction` 逐字实现计划给出的两条文案——
  不匹配：`当前图片行有 {actual} 列，但“每行图片数”设置为 {requested}。程序不会自动修改表格列数。请先调整表格或修改“每行图片数”，然后重试。文档未被修改。`；
  无法判定：`无法安全确认当前图片行有几列，可能存在合并单元格或复杂表格结构。为避免改乱表格，本次没有插入图片。请把光标放到普通、未合并的图片行后重试。`。
  断言：`Prepare_two_to_four_is_rejected_as_a_mismatch_before_any_action` 核对列数、设置值与「文档未被修改」；
  `Prepare_UndeterminedColumnShape_RejectsBeforeAnyAction` 核对「无法安全确认」「没有插入图片」「普通、未合并的图片行」。
  文案不含 COM、策略、指纹、事务等内部术语。

  **有意保留的措辞差异**：计划片段的「无法判定」文案没有字面上的「文档未被修改」，
  而验收条件要求包含它；用例锁定的是计划片段逐字给出的文案，并以「本次没有插入图片」承担同一语义。

### 6.3 本轮执行状态（2026-09-16，当前有效证据 SHA `ab40930977e51e076d12224270004400724ff517`）

**已闭合（全部在本 SHA 上重跑）：**

| 范围 | 证据 | 结论 |
|---|---|---|
| Task 5.1 工作树登记与 UI 切片独立提交 | 提交 `6110a3c`；定向 22 passed、全量 459 passed（连跑 3 次） | PASS |
| Task 5.1 补齐键盘 Tab 顺序门禁 | 真实缺陷（窗体级 TabIndex 重复）；两向变异验证 | PASS |
| Task 5.2 Step 1 严格列策略红灯 | 修复前 6 failed / 90 passed，测试工程成功编译 | PASS（红灯已转绿） |
| Task 5.2 Step 2 真实 Word 列形闸门 | 提交 `b406daa`；TSG-10–14 全 PASS | PASS |
| Task 5.2 Step 3 生产路径用例 | 两个列用例改写为 `reject-mismatch`；新行/拒绝路径由 TSG-10–14 覆盖 | PASS（等价覆盖） |
| Task 6.1 删除自动扩列能力 | 提交 `e2f24ef`；生产目录静态扫描 0 命中 | PASS |
| Task 6.2 三态列形判定 | `TableColumnShapePolicyTests` 13 例 + 准备服务 3 例 | PASS |
| Task 7.1 闸门技术判定 | 提交 `b406daa`；隔离性、宽度容差（0 pt）与回滚全部实测通过 | **PASS：允许下沉到生产** |
| Task 7.2 生产「插入 + 恢复」同一次调用 | 提交 `9d1fa08`；单测 + 8/8 真实 Word 回归 | PASS |
| Task 8.1 审计枚举与期望矩阵 | 提交 `1d9a130`；`new_row_shape` 由生产产出；五类负向控制 | PASS |
| Task 8.2 Step 1–3 文案与 3 秒门禁 | 提交 `1d9a130`；真实 FlaUI 实测新文案与门禁 | PASS |
| Task 9.1 静态扫描 / 单测 / 构建 | 见 Task 9.1；492 passed、319 passed、四项目 0 error | PASS |
| Task 9.2 Step 2 真实 Word 矩阵 | 1 passed（整张 standard 矩阵，229.9s） | PASS |
| Task 9.2 Step 3 真实 FlaUI | 3/3 `execution_mode=flaui`，退出码 0 | PASS |
| Task 9.3 规格与收据收敛 | 收据顶部唯一 SHA，旧扩列台账移入「已被取代」附录 | PASS |

**已实测回答 §10.4 的技术问题：**

1. `Cell.Split(1,N)` 在横向合并标题之后的新空白行上**只改变该新行**，模板行与相邻行的格数、
   宽度都不变（TSG-11，`[150,110,80,60]` 前后一致）。
2. 非等宽模板的每格宽度能**精确复原**：恢复后偏差 0 pt，远小于 0.5 pt / 1.0 pt 容差。
3. 纵向合并状态下无法可靠识别「操作刚新增的空白行」→ 保持**拒绝**（TSG-14），支持范围未扩大。

**未闭合（因此不能勾选，也不得计入 PASS 数量）：**

1. **Task 9.2 Step 3 的最后一项**：`AC-UI-COLUMN-MISMATCH`、`AC-UI-NEW-ROW-AFTER-MERGED`
   两个真实 UI 用例未建立，因此「列数不匹配在 UI 上没有绕过入口」目前只有 headless 证据。
2. **Task 9.2 Step 4 人工可访问性：`NOT RUN`**，需要真人在本机操作，
   并须换用本 SHA 与 DLL `beecb4d8…` 重跑（`checklist.md` 内现有指纹已过期）。
3. **Task 9.2 Step 5 性能 A/B：`NOT RUN`**；上一轮扩列边界的数据不得沿用。
4. **六个生产/UI 链路用例未建立**：`AC-COLUMN-MISMATCH-LOW-CONT`、`AC-COLUMN-UNDETERMINED-CONT`、
   `AC-NEW-ROW-AFTER-MERGED`、`AC-NEW-ROW-NO-TEMPLATE`、`AC-UI-COLUMN-MISMATCH`、
   `AC-UI-NEW-ROW-AFTER-MERGED`。

**发布判定：仍为 `BLOCKED FOR RELEASE`。**
自动化四层（构建 / 单测 / 真实 Word / 真实 FlaUI）已经全部 PASS 且同 SHA，
但性能与人工可访问性两项必需门禁未运行，按计划 §12.6 总体结论必须保持不可发布。

---

## Phase 7 — 只恢复本次新增空白行的列形

### Task 7.1：先用真实 Word 证明最小恢复算法

**Files:**
- Modify: `automation/dotnet/TableStructureGateE2E/Program.cs`
- Modify: `automation/lib/table_structure_gate_expectations.py`
- Modify: `automation/tests/test_table_structure_gate_expectations.py`

- [x] **Step 1: 在闸门程序中实现试验性最小算法**

  证据（提交 `b406daa`）：`TableStructureGateE2E/Program.cs` 新增
  `InsertOwnedRowsWithShape` + `TryCaptureTrustedRow` + `IsOwnedRowBlankAndUnprotected` +
  `WidthToleranceViolation`，并新增 `-CaseId TSG-DIAG` 的 J 段用于先量事实再写断言。
  实现刻意与生产将来要用的形态一致：先记录插入前行数，再插入，只处理本次新增行的物理范围。

  ```powershell
  & automation\dotnet\TableStructureGateE2E\bin\Release\net48\TableStructureGateE2E.exe -CaseId TSG-DIAG -RepoRoot 'D:\Project\WordTools' -Visible false
  ```

- [x] **Step 2: 验证隔离性和恢复**

  证据（提交 `b406daa`）：TSG-10–TSG-14 全部 PASS（逐项结论见 Task 5.2 Step 2）。
  只有新行变化：TSG-11 实测模板行与合并尾行的格数与宽度在恢复前后逐格一致；
  注入失败后 `Document.Undo` 恢复：TSG-12 `rollback_verified=true`。

- [x] **Step 3: 作出技术闸门判定**

  **判定：PASS，允许把同一算法下沉到生产结构服务。**

  §10.4 的三个「暂时无法验证」问题中，前两个已由本轮实测回答：
  1. `Cell.Split` 在横向合并标题后的新空白行上**只改变目标新行**：TSG-11 恢复后模板行与相邻行宽度
     逐格不变（`[150,110,80,60]` → `[150,110,80,60]`）；
  2. 非等宽模板的每格宽度能**精确复原**：恢复后偏差 0 pt（容差 0.5/1.0 pt）。

  第 3 个问题（纵向合并、嵌套表、修订状态下能否可靠识别「操作刚新增的空白行」）按计划保持**默认拒绝**：
  TSG-14 证明纵向合并下 `TryCaptureTrustedRow` 拒绝且指纹不变。
  **支持范围没有扩大**：这些形态仍然拒绝，只是现在有实测证据说明拒绝是可达的。

### Task 7.2：封装插入与列形恢复，保证操作内所有权

**Files:**
- Modify: `WordTools/Services/Tables/TableStructureService.cs`
- Create: `WordTools/Services/Tables/InsertedRowShapeResult.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools.Tests/BatchInsertNormalExecutorTests.cs`
- Create: `WordTools.Tests/InsertedRowShapePolicyTests.cs`

**Interface:**

```csharp
internal static bool TryInsertRowsWithShape(
    Table table,
    int beforeRowIndex,
    int count,
    TableColumnShapeSnapshot trustedTemplate,
    out InsertedRowShapeResult result);
```

- [x] **Step 1: 把所有权封装进同一次调用**

  证据（提交 `9d1fa08`）：`TableStructureService.TryInsertRowsWithShape` 一次调用内完成
  「读插入前行数 → 插入 → 推导本次新增行的物理范围 → 逐行验证/恢复 → 复核行数与列形」。
  所有权区间为 `[beforeRowIndex, beforeRowIndex+count-1]`，追加时为 `[rowsBefore+1, rowsBefore+count]`；
  任一实际插入行号落出区间即 `ROW_SHAPE_OWNERSHIP_VIOLATED` 失败。
  生产目录**不存在** `NormalizeRow(table, rowIndex)` 这类可对既有行调用的入口：
  恢复逻辑是 `TryInsertRowsWithShape` 的私有部分，调用方只能整批插行。

- [x] **Step 2: 固定允许恢复的唯一形态**

  证据（提交 `9d1fa08`）：判定收敛到纯函数
  `InsertedRowShapePolicy.Decide(physicalCellCount, expectedColumns, blankAndUnprotected)`：
  `== N` → `VerifyOnly`；`== 1` 且空白无保护 → `SplitAndRestore`；其余（2–3 格、>N 格、0 格）→ `Reject`。
  空白性用 `IsRowBlankAndUnprotected` 逐格只读核对：文本、图片、域、书签、内容控件、批注、修订、嵌套表
  任一存在即拒绝。恢复后验证格数、每格坐标可读、宽度容差（单格 0.5 pt / 整行 1.0 pt）。
  单测 `InsertedRowShapePolicyTests` 20 例覆盖上述全部形态与容差边界。

- [x] **Step 3: 普通模式先供给普通行，再写标题**

  证据（提交 `9d1fa08`）：核查既有顺序即为计划要求——
  `WordBatchInsertNormalPlanActions.ExecuteStructure` 先调 `EnsurePlannedRows`（第 90 行）
  再调 `WriteTitleRows`（第 95 行），因此新增普通行**从不以已合并标题行为结构来源**。
  本轮未改动该顺序，只把它写进注释固定下来，避免后续重构反向。

- [x] **Step 4: 接续模式复用光标所在普通行模板**

  证据（提交 `9d1fa08`）：`BatchInsertContext.ColumnShape` 由协调器在两个分支中统一从
  `preparedRun.ColumnShape` 注入；该快照即「写前捕获的可信普通图片行」——
  接续时是光标所在图片行，普通模式时是计划起始图片行。
  `BatchInsertContinuationExecutor` 的整批插行改走 `TryInsertRowsWithShape`，
  描述行仍使用派生格式，**列形必须来自同一个可信普通图片行模板**。

- [x] **Step 5: 与 Required 恢复绑定**

  证据（提交 `9d1fa08`）：`TryInsertRowsWithShape` 的每一个失败分支都返回明确失败码
  （`ROW_SHAPE_UNDETERMINED` / `ROW_SHAPE_UNSUPPORTED` / `ROW_SHAPE_NOT_BLANK` /
  `ROW_SHAPE_OWNERSHIP_VIOLATED` / `POSTCONDITION_FAILED`），由 `ExecuteStructure` 与接续执行器
  转成 fatal，交给已经开始的 Required 恢复会话整次回滚；方法本身不做任何「自愈」。
  模板缺失（`context.ColumnShape` 为 null 或 Undetermined）时**不插行**，直接失败。

- [x] **Step 6: 定向验证**

  证据（提交 `9d1fa08`，DLL SHA-256 `18848b628e73e4c1e343a0a739cd476a53cade5adddac61ab65176631e169a4c`）：

  ```text
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  → 490 passed / 0 failed / 0 skipped，退出码 0
  python -m pytest automation/tests -q
  → 323 passed / 54 deselected，退出码 0
  生产 MSBuild Rebuild Release AnyCPU → 0 error；四个 E2E 项目 Rebuild → 0 error
  真实 Word 定向回归（Matrix.BatchInsert.ps1 -SkipBuild）：
    AC-NCOL-2 / AC-NCOL-4 / AC-CONT-2 / AC-CONT-DESC-DEFAULT / AC-B03 / AC-B05
    / AC-COLUMN-DELETE-GUARD / AC-COLUMN-STRICT-GUARD → 8/8 pass=true、batch.pass=true、退出码 0
    （普通模式行扩展与接续新增行都已改走 TryInsertRowsWithShape，未出现回归）
  ```

  验收：全部退出码 0；失败用例中 `rollback_required=true`、`rollback_attempted=true`、
  `rollback_succeeded=true`，最终文档指纹不变。
  **上述失败路径的端到端断言由 TSG-12 承担（`rollback_verified=true`）；
  `AC-NEW-ROW-NO-TEMPLATE` 这类生产链路失败用例尚未建立，见 §6.3。**

---

## Phase 8 — 清理历史扩列路径、更新 UI 自动化与审计

### Task 8.1：重写审计字段和期望矩阵

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunAudit.cs`
- Modify: `WordTools/Services/ProgressService.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`
- Modify: `automation/lib/e2e_tiers.py`
- Modify: `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs`
- Modify: `automation/tests/test_batch_insert_ui_risk_expectations.py`

- [x] **Step 1: 固定当前审计枚举**

  证据（提交 `1d9a130`）：`column_policy = exact-match | reject-mismatch | reject-undetermined`
  与 `new_row_shape = not-needed | inherited-match | normalized-owned-row | rejected | rolled-back`
  现在**都由生产产出**：

  - `BatchInsertNewRowShape` 常量类 + `BatchInsertRunAudit.NewRowShape`；
  - 执行器在真正插行时写入 `BatchInsertContext.NewRowShape`（成功记 `inherited-match` /
    `normalized-owned-row`，失败记 `rejected`），协调器在普通与接续两条路径上带进审计结论，
    并在「确实恢复过、又确实回滚成功」时改记为 `rolled-back`；
  - `column_add_count` 在 `BenchmarkLogService` 标注为 **legacy diagnostic**（当前路径恒为 0），
    发布收据不再引用它。

  期望层：`NEW_ROW_SHAPE_VALUES` 固定取值 + `assert_new_row_shape_is_consistent`，
  并接入 `assert_column_audit_is_consistent`，两个枚举必须同时自洽。

- [x] **Step 2: 删除/替换历史扩列用例**

  证据（提交 `e2f24ef` / `1d9a130` / `ab40930`）：`AC-COLUMN-EXPAND-DECLINE/ACCEPT/FAIL`、
  `AC-STRUCT-COLUMNS/REJECT-DELETE/REJECT-STRICT`、`AC-UI-COLUMN-EXPAND`
  已全部从当前矩阵与期望层删除；前三类在期望层保留**显式判失败**分支，
  避免历史用例被误当成当前 PASS 计入总数。
  替代覆盖：`AC-COLUMN-DELETE-GUARD` / `AC-COLUMN-STRICT-GUARD`（两个方向的拒绝）
  与 TSG-10–TSG-14（新行恢复与拒绝路径）。
  历史证据保留在 `reports/insert-photos-remediation-receipt.md` 的
  「已被取代的历史台账（自动扩列边界）」附录，不参与当前判定。

- [x] **Step 3: 验证期望层负向控制**

  证据（提交 `1d9a130`）：`python -m pytest automation/tests/test_batch_insert_expectations.py -q` → 79 passed。
  计划列出的五类伪造形态逐项覆盖：

  | 计划要求 | 实际用例 |
  |---|---|
  | 拒绝后 `write_started=true` | `test_column_audit_negative_controls`：`reject-mismatch` + `write_started=True` |
  | `reject-mismatch` 却改变行/列 | 同上：`structure_changed=True` |
  | `normalized-owned-row` 缺少可信模板 | `test_new_row_shape_negative_controls`：`normalized-owned-row` + `rollback_required=False` |
  | 恢复失败却报告 `document_unchanged=true` | `test_new_row_shape_failure_cannot_claim_an_untouched_document`：`rejected` + 已写入 + 未回滚 |
  | 未知 `column_policy` 被接受 | `{"column_policy": "whatever"}` 与历史取值 `expand-*` 各一条 |

  ```powershell
  python -m pytest automation/tests/test_batch_insert_expectations.py automation/tests/test_batch_insert_ui_risk_expectations.py automation/tests/test_table_structure_gate_expectations.py -q
  ```

### Task 8.2：更新用户提示和 3 秒风险门禁

**Files:**
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Modify: `WordTools/Forms/BatchInsertRiskConfirmationDialog.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationFormPreset.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogTextTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs`
- Modify: `WordTools.Tests/InsertPhotosFormLayoutTests.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs`

- [x] **Step 1: 接续开关即时提示**

  证据（提交 `1d9a130`）：`InsertPhotosLayoutUiState.ContinueHintText` 改为包含计划要求的承诺句
  `启用后，最后一个空单元格不会自动填写 N/A；如需保留占位，请先取消接续插图。`，
  并保留既有的「从光标所在空白格或 N/A 格开始」「复杂结构会停止」「中途取消会撤销本次接续」。

  该提示是**文字**，不靠颜色表达；`lblContinueHint` 带 `AccessibleName = "接续插图说明"`，
  屏幕阅读器可完整朗读。断言：`Continue_hint_states_that_na_autofill_is_disabled_and_how_to_keep_the_placeholder`
  （纯文案）+ `test_ui_accessibility_contract.py::test_inline_continuation_hint_is_a_labelled_control_not_a_modal`
  （源码契约）+ `InsertPhotosFormLayoutTests` 的实测几何（不裁切、不与任何行重叠）。

  **有意保留的差异**：计划给的文案只有两句，这里把既有的「复杂结构会停止／取消会撤销」保留在后面——
  它们描述的是同一模式下真实存在的行为，删掉会丢失用户可见信息。计划要求的承诺句逐字保留。

- [x] **Step 2: 风险确认只说明真实写操作**

  证据（提交 `1d9a130`）：`BuildBodyText` 删除了按 `AddedColumnCount` 分支的「列数增加」文案；
  接续需要新增行时逐字使用计划给出的文案，实测（真实 FlaUI，`ab40930`）确认框正文为：

  ```text
  将从第 1 行、第 2 格开始插入 2 张图片。
  为了继续放下剩余图片，程序需要在当前表格中新增图片行。新增行会按当前普通图片行的列数和宽度创建；
  如果无法安全创建，将停止并恢复文档。请先保存文档。

  原有内容不会被覆盖。执行失败或中途取消时，会撤销本次接续。如果无法保证安全撤销，插件不会开始操作。
  ```

  断言：`Continuation_body_announces_the_new_rows_and_never_a_column_change`、
  `Risk_body_never_mentions_a_column_change_in_any_mode`（三种模式）、
  `Body_never_reports_a_column_change`；
  无障碍契约同步断言 `dialog` 源码里不再出现那句承诺。
  另外 `BatchInsertRiskConfirmationState.RequiresConfirmation` 删除了 `addedColumnCount` 参数，
  避免「确认后改列数」这条已删除的路径重新看起来可行。

- [x] **Step 3: 保持至少 3 秒的可理解等待**

  证据（提交 `1d9a130` 之前既已实现，本轮在真实 UI 上复验）：对话框前台激活后按钮文案
  `请阅读以上说明（3/2/1）`，累计前台满 3 秒后变为 `确认并开始`；失焦暂停累计。

  真实 FlaUI（`ab40930`，`AC-UI-CONT-2`）实测：
  `risk_confirm_enabled_before_3s=false`、`risk_confirm_premature_blocked=true`（UIA 抛
  `ElementNotEnabledException`）、失焦 `4013ms` 期间 `risk_confirm_enabled_while_blurred=false`、
  回到前台经状态等待 `risk_confirm_wait_polls=29` 后 `enabled_after_wait=true`、
  `clicked=true`、`dismissed=true`；`返回检查` 始终可用。

  **措辞差异**：计划写的是 `请先阅读（3）` / `我已了解，继续`，产品实际一直是
  `请阅读以上说明（3）` / `确认并开始`。本轮以**产品实际文案**为准并逐字断言，
  不为了对齐计划措辞去改一处已被人机双方确认过的界面文案。

- [ ] **Step 4: 真实 FlaUI 用例**

  **部分完成。** `AC-UI-CONT-2` 已在真实 FlaUI 下复跑并 PASS（见 Step 1–3）；
  计划新列的 `AC-UI-COLUMN-MISMATCH`（列数不匹配的 UI 终止提示）与
  `AC-UI-NEW-ROW-AFTER-MERGED`（需要新行时的风险说明与最终列数）**尚未建立**，
  因此本步不勾选。删除了已下线的 `AC-UI-COLUMN-EXPAND`（提交 `ab40930`），
  并在期望层保留显式判失败分支，避免它被误算进 PASS。

---

## Phase 9 — 同一 SHA 的完整验收与发布收据

### Task 9.1：静态安全扫描和自动化门禁

- [x] **Step 1: 静态扫描**

  证据（提交 `ab40930`）：

  ```text
  rg -n "Columns\.Add|Columns\.Delete|TryEnsureColumns|AddColumns|AutoColumnExpansionEnabled|expand-with-confirmation|expand-declined" WordTools WordTools.Tests automation
  → WordTools/（生产目录）0 命中
  → WordTools.Tests/：仅 CreatePlan_NeverProducesAddColumns 这个用例名
  → automation/：仅剩
      · BatchInsertE2E 建夹具用的 table.Columns.Add()（只构造文档状态，不经生产执行路径）
      · TableStructureGateE2E 的 TSG-DIAG 历史诊断段落（不在当前矩阵注册）
      · 期望层/门禁测试自身的历史字符串常量与负向控制
  ```

  验收：生产目录无自动增删列能力；自动化目录仅允许历史迁移测试中出现旧字符串，且不在当前矩阵注册。**满足。**

- [x] **Step 2: 单元测试与期望层**

  证据（提交 `ab40930`，均为本轮实测，未复制旧收据数字）：

  ```text
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  → 492 passed / 0 failed / 0 skipped，退出码 0
  python -m pytest automation/tests -q
  → 319 passed / 53 deselected，退出码 0
  ```

- [x] **Step 3: 生产和 E2E 构建**

  证据（提交 `ab40930`，四个项目逐个 `/t:Rebuild /p:Configuration=Release`，输出中 `error ` 计数均为 0、退出码均为 0）：
  `WordTools.csproj`、`TableStructureGateE2E.csproj`、`BatchInsertE2E.csproj`、`BatchInsertUIE2E.csproj`。
  产物指纹：DLL `beecb4d8…`、headless E2E `dd70311a…`、UI E2E `f05bacde…`。未传 `/p:Platform=x64`。

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools/WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertE2E/BatchInsertE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertUIE2E/BatchInsertUIE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  ```

  验收：四项目退出码 0；报告记录当前 Git SHA 和各产物 SHA-256。

### Task 9.2：真实 Word、FlaUI、人工可访问性和性能

- [ ] **Step 1: 真实 Word 结构闸门**

  ```powershell
  & automation/ps/Invoke-TableStructureGate.ps1
  ```

  验收：当前保留用例及 TSG-10–TSG-14 全部 PASS；历史 TSG-01–TSG-04 自动扩列断言被删除或重定义，不能继续影响当前结论。

- [x] **Step 2: 真实 Word 完整功能矩阵**

  证据（提交 `ab40930`）：`python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → **1 passed / 14 deselected，退出码 0，耗时 229.9s**（整张 standard 矩阵，本轮实测）。
  矩阵内逐用例结论见 `reports/insert-photos-remediation-receipt.md` §2 与标准层矩阵输出。

  验收：1/2/3/4 列精确匹配均 PASS；普通/接续的低列数、高列数和无法判定均在写前拒绝且指纹不变；
  合并行后的操作自有新行恢复 PASS；无模板拒绝 PASS。
  **差异说明**：后两项的「写前拒绝」与「操作自有新行恢复」当前由真实 Word 闸门
  TSG-10–TSG-14 承担，而不是生产链路用例（那六个用例尚未建立，见 §6.3）。

- [x] **Step 3: 真实 FlaUI**

  证据（提交 `ab40930`，DLL `beecb4d8…`）：
  `& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B05;AC-UI-CONT-2" -Direct false -SkipBuild`
  → 退出码 0、`batch.pass=true`，3/3 `execution_mode=flaui`：
  `AC-UI-B03` 4 张、`AC-UI-B05` 1 张（普通回归）；
  `AC-UI-CONT-2` 3 张（1 预置 + 2），`risk_confirm_enabled_before_3s=false`、
  `risk_confirm_premature_blocked=true`、失焦 `4013ms` 期间仍禁用、`risk_confirm_enabled_after_wait=true`、
  `risk_confirm_wait_polls=29`、`clicked=true`、`dismissed=true`，确认框正文实测为新文案。

  验收：`execution_mode=flaui`；3 秒前提前点击被阻止；失焦时间不计入等待；接续/N/A 提示可见可读；
  不匹配没有绕过入口。
  **未满足的最后一项**：`AC-UI-COLUMN-MISMATCH` 与 `AC-UI-NEW-ROW-AFTER-MERGED` 尚未建立，
  因此「不匹配没有绕过入口」目前只有 headless 层证据（`AC-COLUMN-*-GUARD` 零写入、无继续入口），
  没有真实 UI 证据。**本步按此判为 PARTIAL，不勾选。**

- [ ] **Step 4: 人工可访问性**

  **NOT RUN（人工项，本轮未运行）。**
  在 100% / 150% / 200% DPI、键盘 Tab/Shift+Tab、高对比度、真实屏幕阅读器下执行
  `reports/ui/insert-photos-remediation/checklist.md`。所有必需截图、录像或文字记录必须引用当前 SHA
  `ab40930` 和 DLL 哈希 `beecb4d8…`（清单内现有指纹已过期，重测前必须替换）。

- [ ] **Step 5: 性能与 COM 调用计数**

  **NOT RUN。** 匹配 2 列、匹配 4 列、接续新增行三种场景各运行 3 次，记录中位数。
  硬条件：每张图片只调用一次 `AddPicture`；不做重复全表扫描；既有行列结构写调用为 0；
  新行恢复只在需要时发生且次数等于实际新增行数。
  上一轮的 `reports/perf-ab-remediation-2col-4col-expand.csv` 属于已被取代的扩列边界，不得沿用。

### Task 9.3：更新规格、收据和计划状态

**Files:**
- Modify: `docs/specs/insert-photos-per-row-and-continue-feasibility.md`
- Modify: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`
- Modify: `reports/insert-photos-remediation-receipt.md`
- Modify: `docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md`

- [x] **Step 1: 把旧扩列证据移入历史附录**

  证据：`reports/insert-photos-remediation-receipt.md` 顶部改为当前边界（SHA `ab40930`）的唯一收据；
  原「允许受控自动扩列」时期的全部内容（SHA `f964992`、DLL `6b5dd1b3…`、9 用例闸门、45 用例矩阵、
  `expand-*` 策略）整体移入文末「已被取代的历史台账（自动扩列边界）」附录，
  标题明确写**已被 2026-09-16 严格列校验边界取代，不参与当前发布判定**，并保留日期、SHA、命令与结果。

- [x] **Step 2: 写唯一当前收据**

  证据：`reports/insert-photos-remediation-receipt.md` 顶部只有**一个**当前有效证据 SHA
  `ab40930977e51e076d12224270004400724ff517`，并列出六层的命令、退出码、报告路径与产物哈希
  （单测 492 / pytest 319 / 四项目 MSBuild 0 error / 真实 Word 闸门 10/10 / 真实矩阵 1 passed / 真实 FlaUI 3/3）。
  总体判定写为 **`BLOCKED FOR RELEASE`**，并把三项 `NOT RUN`/未建立项列在 §3 ——
  `NOT RUN` 与总体 `PASS` 不并存。

- [x] **Step 3: 最终提交**

  证据：见提交 `docs: record strict column validation acceptance`。
  `git diff --cached --check` 无输出；`.vscode/` 未触碰。

  ```powershell
  git status --short
  git diff --check
  git add docs/specs/insert-photos-per-row-and-continue-feasibility.md docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md reports/insert-photos-remediation-receipt.md docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md reports/table-structure-gate-summary.json
  git diff --cached --check
  git commit -m "docs: record strict column validation acceptance"
  ```

  验收：没有把 `.vscode/` 或无关改动带入提交；文档当前结论与代码和同 SHA 证据一致。

---

## 11. 建议提交顺序

1. `fix: keep insert photos risk UI usable at high DPI`
2. `test: define strict batch column boundaries`
3. `refactor: remove automatic batch column expansion`
4. `feat: resolve trusted image row column shape`
5. `test: prove owned row normalization in Word`
6. `fix: normalize only newly inserted batch rows`
7. `test: replace column expansion acceptance cases`
8. `docs: record strict column validation acceptance`

每个代码提交必须独立构建，且本提交新增或修改的定向测试为绿色。已知红灯只能存在于实现过程的工作区，不能形成提交。不要把 `TableService`、`ImageService` 或其他上帝模块的全量拆分混入本轮；本轮只建立列形解析和操作自有新行恢复两个必要边界。

---

## 12. 完整验收清单

### 12.1 边界与数据安全

- [ ] 普通模式实际列数小于设置值时，在首次写入前拒绝，文档指纹不变。
- [ ] 普通模式实际列数大于设置值时，在首次写入前拒绝，文档指纹不变。
- [ ] 接续模式实际列数小于或大于设置值时，在首次写入前拒绝，光标前后内容不变。
- [ ] 列形无法可靠判定时返回明确提示，不猜测、不写入。
- [ ] 生产路径不存在 `Columns.Add`、`Columns.Delete` 或 `AddColumns` 计划动作。
- [ ] 既有行不会被拆分、合并、增列、删列或用作试错目标。
- [ ] 拒绝路径不启动进度、不弹风险确认、不创建恢复记录、不改变审计外的文档状态。

### 12.2 本次新增行例外

- [ ] 只有本次结构服务调用新增的行可进入列形恢复。
- [ ] 恢复前验证新行为空白且无图片、域、书签、内容控件、批注、修订、嵌套表和纵向合并。
- [ ] 模板必须是写前捕获的 1–4 列未合并普通图片行。
- [ ] 新行已为 N 列时只验证，不执行拆分。
- [ ] 新行只有一个安全空白格时才允许按模板恢复；2–3 个异常格一律失败。
- [ ] 恢复后单元格数、坐标、空白性和宽度满足后置条件。
- [ ] 模板行、合并标题、相邻行、下游内容和总宽度保持不变。
- [ ] 无模板、恢复失败或后置条件失败时整次回滚，文档指纹恢复。

### 12.3 接续插图与 N/A

- [ ] 勾选接续插图时立即显示通俗提示，明确“最后一个空单元格不会自动填写 N/A”。
- [ ] 接续关闭时原 N/A 行为恢复，且提示同步消失或切换为普通模式说明。
- [ ] 接续只覆盖 Empty 或严格大写纯文本 `N/A`；`n/a`、字段、图片和受保护对象均拒绝。
- [ ] 光标位于标题行、描述行、合并格或不可识别行时，在写入前拒绝。
- [ ] 接续需要新增行时显示风险确认；返回检查和取消始终可用。
- [ ] 确认按钮在对话框持续前台累计不足 3 秒时不可用，失焦期间暂停计时。

### 12.4 提示文案与可访问性

- [ ] 不匹配提示说明当前列数、设置列数、未自动修改表格以及用户下一步。
- [ ] 无法判定提示说明可能存在合并/复杂结构，并指导把光标放到普通未合并图片行。
- [ ] 文案不使用 COM、事务、指纹、策略枚举等内部术语。
- [ ] 100% / 150% / 200% DPI 下正文、倒计时、主按钮、返回和取消均完整可见。
- [ ] Tab/Shift+Tab 顺序符合视觉顺序，无键盘陷阱。
- [ ] 高对比度下焦点、禁用态和错误态可辨认，不只依靠颜色。
- [ ] 屏幕阅读器读出标题、风险正文、倒计时变化、主按钮状态和接续/N/A 提示。

### 12.5 自动化与实机证据

- [ ] 纯策略单测全部通过。
- [ ] 全量 `WordTools.Tests` 通过，真实记录数量和退出码。
- [ ] 全量 `automation/tests` 通过，真实记录 passed/skipped/deselected 和退出码。
- [ ] 四个生产/E2E 项目由 Visual Studio MSBuild 成功 Rebuild。
- [ ] TSG-10–TSG-14 在真实 Word 中全部 PASS。
- [ ] 普通/接续列数不匹配与无法判定用例全部证明零写入。
- [ ] `AC-NEW-ROW-AFTER-MERGED` 和失败回滚用例通过。
- [ ] `-Direct false` FlaUI 用例证明真实 UI 路径和 3 秒门禁。
- [ ] 人工 DPI、键盘、高对比度、屏幕阅读器证据全部闭合。
- [ ] 性能报告证明没有重复全表扫描或既有行结构写入。
- [ ] 所有发布证据来自同一代码 SHA 和对应 DLL 哈希。

### 12.6 文档与发布治理

- [ ] 旧 `expand-*` 证据仅位于历史附录，不进入当前 PASS 汇总。
- [ ] 规格、计划、收据和自动化枚举使用同一组列策略名称。
- [ ] 任一必需门禁 `BLOCKED` / `NOT RUN` / `PARTIAL` 时，总体结论保持不可发布。
- [ ] 最终工作树不混入 `.vscode/`、用户无关文件或上帝模块重构。

---

## 13. Grill-me 自主审查记录：严格列校验变更

**审查日期：** 2026-09-16
**审查方式：** 按 grill-me 决策树逐项质疑前提、覆盖范围、失败语义和验收可信度。能由用户已确认边界、当前代码或保守数据安全原则回答的问题直接采用推荐项；只把无法由现有信息决定且会显著改变产品行为的问题列为阻塞项。

### G2-01：严格校验是否只应用于普通模式

- **反例：** 接续计划复用同一列策略；若接续仍能扩列，用户可以通过切换模式绕过新边界。
- **推荐项：** 普通和接续都严格校验。
- **写回位置：** Global Constraints、Task 6.1、验收清单 12.1。

### G2-02：列数应以整表 `Columns.Count` 还是光标行 `Cells.Count` 为准

- **风险：** 前者在混合宽度表可能抛异常；后者在合并行可能把 1 个物理格误当正常列数。
- **推荐项：** 只信任经过验证的未合并普通图片行，返回三态结果；不可判定即停。
- **写回位置：** Task 6.2。

### G2-03：不匹配时是否允许用户承担风险后继续

- **风险：** 继续意味着执行器必须再次决定如何映射图片到不存在的列，实际等同恢复自动改表或静默丢图。
- **推荐项：** 不提供继续入口，只给修复建议。
- **写回位置：** Global Constraints、Task 6.2 Step 4。

### G2-04：能否修复操作开始前已经存在的空白异常行

- **反例：** 空白不等于无语义，行内可能包含不可见域、书签、修订或布局意图；程序也无法证明该行是谁创建的。
- **推荐项：** 不能；只恢复同一次结构服务调用刚插入的行。
- **写回位置：** Task 7.2 Step 1–2。

### G2-05：没有可信普通行模板时是否按表格总宽度平均拆分

- **风险：** 会破坏非等宽列，并把合并标题的视觉宽度错误解释成普通列宽。
- **推荐项：** 拒绝，不猜测。
- **写回位置：** Task 6.2、TSG-13、验收清单 12.2。

### G2-06：新行出现 2–3 个异常格时是否逐格补齐

- **风险：** 这通常意味着更复杂的横向/纵向合并；逐格拆分需要推断列边界，已经超出“唯一例外”的安全范围。
- **推荐项：** 只支持“已匹配 N 列”或“单个安全空白格按模板恢复”，其他形态失败回滚。
- **写回位置：** Task 7.2 Step 2。

### G2-07：标题行与普通行谁先建立

- **风险：** 先合并标题再从末行追加，Word 可能让新行继承标题列形。
- **推荐项：** 普通模式先建立并验证普通行，再合并标题；接续使用光标所在普通行作为模板。
- **写回位置：** Task 7.2 Step 3–4。

### G2-08：3 秒等待是否也用于列数不匹配提示

- **反例：** 不匹配没有可继续操作，强制等待只会增加阻碍，不能降低结构风险。
- **推荐项：** 3 秒只用于确实会写文档的风险确认；不匹配提示立即可关闭且无法绕过。
- **写回位置：** Global Constraints、Task 8.2。

### G2-09：是否删除旧扩列代码和测试，还是保留开关以便回退

- **风险：** 保留生产开关会留下绕过入口和双重语义；回退应依靠 Git，而不是在产品中保留禁用能力。
- **推荐项：** 删除生产能力和当前矩阵；历史证据归档，代码回退依赖 Git。
- **写回位置：** Task 6.1、Task 8.1。

### G2-10：当前 UI 未提交改动是否与列边界一起提交

- **风险：** 混合提交会让 UI 回归与列策略回归难以归因，也使同 SHA 收据无法说明失败来源。
- **推荐项：** 先验证并独立提交 UI 切片，再开始列边界提交链；最终人工验收在新边界 SHA 上重跑。
- **写回位置：** Task 5.1、Task 9.2。

### Grill-me 阻塞项判定

- **需要向用户抛出的产品阻塞项：0。** 用户已明确“只校验既有列数、一般情况下不自动加列；只允许合并行之后本次新建行恢复正常列数”，且安全细则可以由“操作内所有权 + 可信模板 + fail-closed”完整落地。
- **实施期技术阻塞门：1 类。** TSG-10–TSG-14 必须证明 Word 的新行恢复具有行级隔离性；若失败，实施状态转为 `BLOCKED`，需要重新设计实现，而不是要求用户在信息不足时选择危险 COM 方案。
- **审查结论：** 计划可开始执行，无需追加产品问题。

---

## 14. 多专业身份视角复审：严格列校验变更

> 以下为同一审查者按职责切换的结构化复审，不等同于多位独立专家签字；真实 Word、FlaUI 和人工可访问性仍是不可替代的验收层。

### 14.1 产品负责人

**结论：PASS WITH CLEAR CONTRACT**

- 新边界减少“程序替用户改表”的隐性行为，错误恢复路径更容易解释。
- 代价是 2 列表格请求 4 张/行将不再自动成功；提示必须提供可执行下一步，避免被用户理解为插件故障。
- “合并行后的新行”必须表述为程序内部创建行的安全保障，不应成为用户可调用的“修复表格”功能。

### 14.2 Word/COM 工程师

**结论：REQUEST REAL-WORD PROOF BEFORE PRODUCTION CODE**

- `Table.Columns.Count` 不能覆盖混合表格；可信未合并行快照是合理边界。
- 单元测试无法证明 `Cell.Split`、宽度恢复和 AutoFit 对相邻行无副作用，必须先做 TSG-10–TSG-14。
- 生产 API 应封装“插入 + 恢复”，禁止出现可对任意行调用的修复入口。

### 14.3 数据安全与恢复工程师

**结论：PASS WITH FAIL-CLOSED RULES**

- 不匹配、无法判定、无模板、所有权不明都在写前拒绝。
- 一旦插入新行，任何恢复/格式/后置条件失败都必须走 Required 回滚。
- 指纹必须覆盖文本、图片、域、书签/保护对象计数、行列数、格宽和顺序，不能只看图片成功数。

### 14.4 架构与 API 设计师

**结论：PASS AFTER BOUNDARY EXTRACTION**

- 三态列形解析属于表格边界，不应继续塞进 Coordinator 或巨大的 `TableService`。
- `TableColumnShapeSnapshot` 是写前不可变事实；Planner 消费事实，不直接访问 COM。
- 自动扩列删除后，应同步删掉布尔能力开关和 `AddColumns` 计划动作，避免伪兼容层长期存在。

### 14.5 QA / 自动化负责人

**结论：PASS WITH REPLACEMENT, NOT ACCUMULATION**

- 旧扩列 cases 不能继续算入当前 PASS 总数；必须由 mismatch / undetermined / owned-row cases 替换。
- 测试必须同时覆盖普通和接续、少列和多列、可判定和不可判定、成功恢复和失败回滚。
- 每个真实 Word/FlaUI 结果都要带当前 SHA、DLL 哈希和执行模式，防止运行旧二进制。

### 14.6 UI/UX 文案设计师

**结论：PASS WITH COPY REQUIREMENTS**

- “不自动改列”应直接告诉用户，不用“策略不匹配”“结构不兼容”等抽象词。
- 不匹配提示需要同时给两个选择方向：调整表格，或调整每行图片数；但按钮只负责关闭，不能绕过。
- 接续/N/A 影响应在勾选处即时出现，不能等用户点执行后才告知。

### 14.7 可访问性工程师

**结论：PARTIAL UNTIL MANUAL EVIDENCE**

- 动态倒计时需要可访问状态变化，但不应每秒造成过度打断；屏幕阅读器至少在按钮可用时获得明确通知。
- 禁用按钮、错误提示和模式提示不能只靠颜色。
- 200% DPI 和键盘测试仍为发布阻断项，自动布局测试只能作为前置证据。

### 14.8 性能工程师

**结论：PASS WITH CALL-COUNT GUARD**

- 严格校验不应演变为整表扫描；只读取目标普通行及计划必需行。
- 新行恢复只作用于实际新增行，调用数应与新增行数线性一致。
- 删除自动扩列后，性能 A/B 基线需要重建，旧 2→4 扩列数据不再有发布意义。

### 14.9 发布与文档治理

**结论：REQUEST CHANGES UNTIL SAME-SHA RECEIPT EXISTS**

- 旧台账可以保留，但必须醒目标记“被取代”；否则读者会同时看到“允许扩列”和“禁止扩列”两个结论。
- 当前工作树的 UI 改动必须先独立归因，最终收据必须在列边界完成后的干净 SHA 上重跑。
- 任一人工门禁未运行时，总体只能是 `PARTIAL` 或 `BLOCKED FOR RELEASE`。

### 14.10 综合复审结论

- **正确性：** 新计划覆盖策略、计划、执行、结构恢复、UI、审计、自动化和文档，不是只改一个列数判断。
- **风险控制：** 最大技术风险从“自动改既有表格”收敛为“只恢复操作自有新行”，且有所有权、模板、空白性和回滚四道约束。
- **架构：** 新逻辑进入小型表格边界服务，不继续膨胀 Coordinator 或 `TableService`。
- **验证：** 纯测试、真实 Word、真实 FlaUI、人工可访问性和同 SHA 收据分层明确。
- **最终判定：** 计划可执行；功能继续 `BLOCKED FOR RELEASE`，直至 Phase 5–9 和 §12 全部闭合。

### 14.11 复审后写回的修订

1. 把列数结果从二态改为 `ExactMatch / Mismatch / Undetermined`，防止混合表格读取失败被误报成普通不匹配。
2. 把新行修复 API 改成“插入与恢复同一次调用”，避免上层对任意既有行调用修复。
3. 将可恢复形态收紧为“已匹配 N 列”或“一个安全空白格按可信模板恢复”；2–3 个异常格直接失败。
4. 增加非等宽模板、注入失败、无模板和复杂合并四类真实 Word 负向用例。
5. 明确普通模式先建立普通行、再合并标题，避免新增行继承标题结构。
6. 明确列数不匹配不适用 3 秒继续按钮；3 秒门禁只保护真正会写文档的风险确认。
7. 将当前 UI 工作树切片列为前置独立提交，最终人工验收推迟到新边界 SHA。
8. 将旧扩列测试从“继续保留并新增严格测试”改为“历史归档 + 当前矩阵替换”，避免虚增 PASS 数量。
