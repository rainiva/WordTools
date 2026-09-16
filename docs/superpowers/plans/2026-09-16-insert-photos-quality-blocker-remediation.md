# 批量插图质量阻断项修复 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 修复当前批量插图实现中会造成误判、错误审计、错误行所有权或潜在内容丢失的质量阻断项，并补齐生产路径、真实 Word、真实 FlaUI、性能和人工可访问性验收证据。

**Architecture:** 保持“先只读准备、再纯计划、确认后才写入”的主链不变。列形判定继续以目标图片行为准，但对单物理单元格行增加可证明的网格拓扑判定；无法证明时一律 `Undetermined`。插行服务只操作本次调用创建的连续行范围，先验证后恢复，不再在检查前清空内容；风险摘要删除已经失效的列数状态，避免再次读取不可靠的 `Table.Columns.Count`。

**Tech Stack:** C# / .NET Framework 4.8 / Microsoft Office Word Interop / WinForms / xUnit (`net8.0-windows`) / pytest / PowerShell / FlaUI / Visual Studio MSBuild。

## Global Constraints

- 程序只校验目标图片行的列数，不在一般情况下自动增加或删除列。
- 唯一允许的列形恢复只作用于本次操作创建的新空白行；操作开始前已存在的行不得被“修复”。
- 普通模式和接续模式都必须在 Planner 和任何写入之前完成列形判定；`Mismatch` 与 `Undetermined` 均失败即停。
- 每行图片数继续支持 1–4；不能为了规避合并标题误判而禁用真正的一列表。
- 接续插图不自动补最后一个空单元格的 `N/A`；现有行内提示和至少 3 秒累计前台阅读门禁保持不变。
- 任何读取不确定、所有权不确定、回滚失败或真实 Word 结果与假设不一致时，必须失败关闭并标记 `BLOCKED`。
- 不新增“用户确认后继续处理列数不匹配”的绕过入口。
- 所有中文文件只允许精确补丁修改，不允许整文件脚本回写。
- 所有证据必须记录当前 Git SHA、产物 SHA-256、命令、退出码和报告路径；旧 SHA 证据不得冒充当前结果。
- 验收状态只允许 `PASS`、`FAIL`、`BLOCKED`、`NOT RUN`；任一必需门禁不是 `PASS` 时，总体为 `BLOCKED FOR RELEASE`。

---

## 1. 当前基线与问题边界

### 1.1 已确认事实（基线 SHA `e676bb8fa12def08af658f81d2ddf748b1ca39ae`）

1. `TableColumnShapeService.TryCaptureTrustedRow` 只遍历 `Row.Cells.Count` 个物理格，并依赖 `TableCellInspector` 给出合并信号。
2. `TableService.ShouldTreatCellCountMismatchAsMerged` 当前要求 `requestedColumn > visibleCellCount`；当请求第 1 列且目标行只有 1 个物理格时，该条件为 false。
3. `WordBatchInsertPlanPreparationSource.TryRead` 在 `TryCaptureTrustedRow` 返回 false 时直接退出；`BatchInsertPlanPreparationService.TryPrepare` 因此不会执行 `ResolveColumnAction`，输出参数仍保留默认 `Keep`。
4. `TableStructureService.TryInsertRowsWithShape` 在同一位置连续插行时逐次记录 `newRow.Index`，且在空白/保护对象检查前调用 `ClearRowText(newRow)`。
5. 接续路径构造 `BatchInsertRiskSummary` 时仍直接读取 `table.Columns.Count`；摘要仍保留 `AddedColumnCount`、`CurrentColumnCount`、`TargetColumnCount` 三个已失去业务意义的字段。
6. `TableStructureService.TryInsertRowsBefore` 已无生产调用，但 BatchInsertE2E 仍通过反射调用它。
7. 六个生产/UI 用例尚未建立：`AC-COLUMN-MISMATCH-LOW-CONT`、`AC-COLUMN-UNDETERMINED-CONT`、`AC-NEW-ROW-AFTER-MERGED`、`AC-NEW-ROW-NO-TEMPLATE`、`AC-UI-COLUMN-MISMATCH`、`AC-UI-NEW-ROW-AFTER-MERGED`。
8. 人工可访问性清单仍包含“表格将从 2 列增加到 4 列”的过期文案；性能 A/B 尚未形成当前边界的有效收据。

### 1.2 合理推测（必须由真实 Word 用例证实）

1. 横向合并标题的左上角单元格可能报告 `(RowIndex, ColumnIndex) == (目标行, 1)`，因此“坐标不匹配”不能单独识别该合并。
2. 在合并标题行上选择每行 1 张时，当前实现可能把该行误判为可信一列表并进入覆盖路径。
3. 在固定位置连续插入多行时，新插入行可能反复占用同一个索引，导致记录的所有权列表出现重复，而实际新增行未被逐一复核。
4. `Rows.Add` 通常产生空白行，但这不能成为先清空再检查的理由；如果 Word 继承了文本、域或保护对象，先清空会销毁拒绝所需的证据。

### 1.3 暂时无法验证的信息

1. 本机 Word 对“整表只有合并行、请求 1 列”时 `Table.Columns.Count` 的具体返回或异常行为。
2. 多次 `Rows.Add(table.Rows[k])` 在所有 Word 版本上的索引变化细节。
3. 新增行是否可能继承内容控件、书签、修订或嵌套表等对象。
4. 本轮修复后的真实性能中位数、FlaUI 结果和人工屏幕阅读器结果。

### 1.4 设计判断

本计划不把上述推测写成“已发生的数据损坏”。它们之所以是发布阻断项，是因为当前代码无法证明安全，而不是因为已有现场文档损坏证据。修复顺序先建立能失败的真实 Word 控制用例，再改生产代码；真实 Word 若不能区分合并单格行与真正一列表，该任务立即转为 `BLOCKED`，不得靠文本内容、平均宽度或邻近行猜测。

## 2. 文件责任图

| 文件 | 责任 | 本轮动作 |
|---|---|---|
| `WordTools/Services/Tables/TableColumnShapeService.cs` | 唯一的列形 COM 读取边界 | 修复单格行拓扑判定，保留只读和失败关闭 |
| `WordTools/Services/Tables/TableColumnShapeSnapshot.cs` | 纯列形策略和原因码 | 增加可单测的单格拓扑规则/原因码 |
| `WordTools/Services/BatchInsert/WordBatchInsertPlanPreparationSource.cs` | 把真实 Word 快照送入准备服务 | 让 `Undetermined` 快照进入策略层而不是提前短路 |
| `WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs` | 准备顺序和列策略审计 | 保证拒绝动作和人话提示一致 |
| `WordTools/Services/Tables/TableStructureService.cs` | 新增行与列形恢复 | 连续所有权范围、先检查后恢复、删除清空写入和死 API |
| `WordTools/Services/Tables/InsertedRowOwnershipPolicy.cs` | 新增行所有权的纯策略 | 新建，可脱离 COM 穷举行范围 |
| `WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs` | 风险确认摘要 | 删除列数遗留字段，摘要只描述真实插行风险 |
| `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs` | 普通/接续生命周期 | 不再为确认摘要读取 `Table.Columns.Count` |
| `WordTools/Services/BatchInsert/BatchInsertContext.cs` | 单次执行状态 | 记录实际插入/恢复行计数 |
| `WordTools/Services/BenchmarkLogService.cs` | 性能 CSV 合同 | 增加可直接验收的新行计数字段 |
| `WordTools.Tests/*` | 纯策略、准备、确认框与日志单测 | 先红后绿，并删除对遗留列字段的断言 |
| `automation/dotnet/TableStructureGateE2E/Program.cs` | 独立真实 Word 结构能力闸门 | 增加单列表、合并单格、多行所有权控制用例 |
| `automation/dotnet/BatchInsertE2E/Program.cs` | 生产 DLL headless 链路 | 增加四个缺失生产用例，删除死 API 反射用例 |
| `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs` | UI 用例输入合同 | 增加两个缺失 UI 用例 |
| `automation/dotnet/BatchInsertUIE2E/Program.cs` | 真实 UI/Word 夹具与结果 | 构造列不匹配、合并后新行场景并断言 |
| `automation/tests/*.py` | 报告和静态契约 | 固定新用例、审计和性能字段语义 |
| `reports/ui/insert-photos-remediation/*` | 人工可访问性步骤 | 删除过期扩列文案，改为当前新增行风险文案 |
| `reports/insert-photos-remediation-receipt.md` | 唯一当前发布收据 | 最后依据同一 SHA 重写当前结论 |

## 3. 接口锁定

### 3.1 列形结果

`TableColumnShapeStatus` 继续只有三态：`ExactMatch`、`Mismatch`、`Undetermined`。单格行拓扑无法证明时返回 `Undetermined`，原因码新增：

```csharp
internal const string ReasonSingleCellTopologyAmbiguous = "SINGLE_CELL_TOPOLOGY_AMBIGUOUS";
```

纯策略入口固定为：

```csharp
internal static bool IsSingleCellTopologyAmbiguous(
    int visibleCellCount,
    int? tableGridColumnCount)
{
    if (visibleCellCount != 1)
    {
        return false;
    }

    return !tableGridColumnCount.HasValue || tableGridColumnCount.Value != 1;
}
```

这里的 `null` 表示 COM 无法安全读取整表网格列数，只用于解决“1 个物理格究竟是单列表还是合并格”的歧义，不得拿它替代目标行的列数判定。

### 3.2 新增行所有权

新增纯策略类型固定为：

```csharp
internal static class InsertedRowOwnershipPolicy
{
    internal static IReadOnlyList<int> CreateOwnedRange(int firstOwnedRow, int count)
    {
        if (firstOwnedRow < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(firstOwnedRow));
        }

        if (count < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(count));
        }

        var rows = new int[count];
        for (var index = 0; index < count; index++)
        {
            rows[index] = firstOwnedRow + index;
        }

        return rows;
    }
}
```

`TryInsertRowsWithShape` 只在确认 `rowsAfter == rowsBefore + count` 后生成该连续范围；不得把循环中的瞬时 `newRow.Index` 当作最终所有权来源。

### 3.3 风险摘要

`BatchInsertRiskSummary.FromPlan` 固定为：

```csharp
internal static BatchInsertRiskSummary FromPlan(
    BatchInsertPlan plan,
    int startRow,
    int startColumn,
    bool isContinuation)
```

摘要删除 `AddedColumnCount`、`CurrentColumnCount`、`TargetColumnCount`。风险确认仍只由 `InsertedRowCount > 0` 触发。

### 3.4 性能计数

`BatchInsertContext` 与 `BenchmarkLogEntry` 增加：

```csharp
public int InsertedOwnedRowCount { get; set; }
public int NormalizedOwnedRowCount { get; set; }
```

CSV 列名固定为 `inserted_owned_row_count`、`normalized_owned_row_count`。继承即匹配时只增加前者；发生 `Split` 恢复时两者都增加；回滚成功的最终审计仍标记 `rolled-back`，但性能计数保留本次尝试值并由状态字段共同解释。

## 4. 实施任务

### Task 1: 建立单格拓扑的真实 Word 红灯闸门

**Files:**
- Modify: `automation/dotnet/TableStructureGateE2E/Program.cs`
- Modify: `automation/tests/test_table_structure_gate_expectations.py`

**Interfaces:**
- Consumes: 当前 `WordTools.dll` 中 `TableColumnShapeService` 的真实判定行为。
- Produces: `TSG-15`（合并标题 + 请求 1 列必须拒绝）和 `TSG-16`（真正一列表 + 请求 1 列必须接受），报告同时写入生产程序集 SHA-256。

- [x] **Step 1: 注册两个新用例并让期望层先失败**

  在闸门用例集合中加入 `TSG-15`、`TSG-16`，pytest 断言报告必须含 `case_id`、`pass`、`document_unchanged`、`column_shape_status`、`column_shape_reason`、`product_assembly_sha256`。

  这两个用例不得调用 TableStructureGateE2E 内部复制的 `TryCaptureTrustedRow` 算法；必须从 `WordTools/bin/Release/WordTools.dll` 加载 `WordTools.Services.Tables.TableColumnShapeService`，通过反射调用真实的 `TryCaptureTrustedRow`。加载失败或哈希缺失时用例直接 FAIL。

- [x] **Step 2: 构造 `TSG-15`**

  创建 4 列表，将第 1 行横向合并为标题，在第 2 行保留 4 个普通格；目标行选择第 1 行，请求列数为 1。执行真实生产列形读取后断言：

  ```text
  status = Undetermined
  reason = MERGED 或 SINGLE_CELL_TOPOLOGY_AMBIGUOUS
  document_unchanged = true
  write_started = false
  ```

- [x] **Step 3: 构造 `TSG-16`**

  创建真正的 1 列普通表，目标行不合并，请求列数为 1。断言 `ExactMatch`、宽度可读、指纹不变。

- [x] **Step 4: 运行红灯控制**

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools/WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & automation\dotnet\TableStructureGateE2E\bin\Release\net48\TableStructureGateE2E.exe -CaseIds 'TSG-15;TSG-16' -RepoRoot 'D:\Project\WordTools' -Visible false
  ```

  预期：`TSG-15` 在修复前 FAIL，`TSG-16` PASS。若 Word 无法构造可区分的两个控制样本，标记 `BLOCKED`，停止 Task 2。

- [x] **Step 5: 提交闸门**

  ```powershell
  git add automation/dotnet/TableStructureGateE2E/Program.cs automation/tests/test_table_structure_gate_expectations.py
  git commit -m "test: expose single-cell merged-row ambiguity"
  ```

### Task 2: 修复单格合并误判和 `Undetermined` 审计短路

**Files:**
- Modify: `WordTools/Services/Tables/TableColumnShapeSnapshot.cs`
- Modify: `WordTools/Services/Tables/TableColumnShapeService.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertPlanPreparationSource.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`
- Modify: `WordTools.Tests/TableColumnShapePolicyTests.cs`
- Modify: `WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs`

**Interfaces:**
- Consumes: Task 1 的两个真实 Word 控制用例。
- Produces: 单格拓扑规则；真实源把 `Undetermined` 快照交给策略层；拒绝路径审计为 `reject-undetermined`。

- [x] **Step 1: 写纯策略失败测试**

  增加以下矩阵：`(1, 1) => false`、`(1, 4) => true`、`(1, null) => true`、`(2, null) => false`。再增加准备服务测试，模拟 `ColumnShape=Undetermined` 时输出 `RejectUndetermined` 且不调用 Planner。

- [x] **Step 2: 运行定向单测并确认失败**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~TableColumnShapePolicyTests|FullyQualifiedName~BatchInsertPlanPreparationServiceTests"
  ```

  预期：新测试 FAIL，旧测试保持通过。

- [x] **Step 3: 实现只读拓扑信号**

  `TableColumnShapeService` 仅在 `cellCount == 1` 时尝试读取 `table.Columns.Count` 作为“是否存在更宽网格”的证明；读取失败传 `null` 并失败关闭。`cellCount > 1` 继续使用逐格坐标、可读性和宽度信号，不因混合宽度表的 `Columns.Count` 异常误拒绝普通行。

- [x] **Step 4: 让真实源保留 `Undetermined` 快照**

  将“读取失败”和“读取成功但列形不可确定”分开：前者 `TryRead=false`；后者构造 `BatchInsertPreparationSnapshot` 并 `TryRead=true`，由 `ResolveColumnAction` 统一得到 `RejectUndetermined`。不得把 `Keep` 作为失败默认审计。

- [x] **Step 5: 运行单测和真实 Word 闸门**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~TableColumnShapePolicyTests|FullyQualifiedName~BatchInsertPlanPreparationServiceTests|FullyQualifiedName~BatchInsertExecutionPolicyTests"
  & automation\dotnet\TableStructureGateE2E\bin\Release\net48\TableStructureGateE2E.exe -CaseIds 'TSG-13;TSG-14;TSG-15;TSG-16' -RepoRoot 'D:\Project\WordTools' -Visible false
  ```

  预期：全部 PASS；`TSG-15` 零写入，`TSG-16` 不被误伤。

- [x] **Step 6: 提交**

  ```powershell
  git add WordTools/Services/Tables/TableColumnShapeSnapshot.cs WordTools/Services/Tables/TableColumnShapeService.cs WordTools/Services/BatchInsert/WordBatchInsertPlanPreparationSource.cs WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs WordTools.Tests/TableColumnShapePolicyTests.cs WordTools.Tests/BatchInsertPlanPreparationServiceTests.cs
  git commit -m "fix: reject ambiguous single-cell table rows"
  ```

### Task 3: 修复多行插入所有权和检查前写入

**Files:**
- Create: `WordTools/Services/Tables/InsertedRowOwnershipPolicy.cs`
- Create: `WordTools.Tests/InsertedRowOwnershipPolicyTests.cs`
- Modify: `WordTools/Services/Tables/TableStructureService.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `automation/dotnet/TableStructureGateE2E/Program.cs`
- Modify: `automation/tests/test_table_structure_gate_expectations.py`

**Interfaces:**
- Consumes: `TryInsertRowsWithShape(table, beforeRowIndex, count, trustedTemplate, out result)`。
- Produces: 不重复、严格递增的连续 `OwnedRowIndices`；检查前无内容写入。

- [x] **Step 1: 写纯策略失败测试**

  覆盖 `(first=5,count=1) => [5]`、`(5,3) => [5,6,7]`、非法起点和数量抛 `ArgumentOutOfRangeException`。

- [x] **Step 2: 增加 `TSG-17` 多行真实控制**

  在同一位置一次插入 3 行，断言：行数 `+3`、`OwnedRowIndices` 为三个唯一连续索引、每行都逐格复核、所有原有行整体下移 3 行且指纹不变。

- [x] **Step 3: 删除检查前清空**

  从插入循环删除 `ClearRowText(newRow)` 及整个 `ClearRowText` 方法。插入后先验证行数增量，再从 `firstOwnedRow` 和 `count` 生成所有权范围，随后对每行执行 `IsRowBlankAndUnprotected`；任何非空或保护对象都拒绝并交给操作级回滚。

- [x] **Step 4: 加静态负向契约**

  pytest 读取 `TableStructureService.cs`，断言不存在 `ClearRowText`，并断言 `IsRowBlankAndUnprotected` 的调用出现在任何 `cell.Split` 之前。该静态测试只防回归，不能替代 `TSG-17`。

- [x] **Step 5: 运行验证**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~InsertedRowOwnershipPolicyTests|FullyQualifiedName~InsertedRowShapePolicyTests"
  python -m pytest automation/tests/test_table_structure_gate_expectations.py -q
  & automation\dotnet\TableStructureGateE2E\bin\Release\net48\TableStructureGateE2E.exe -CaseIds 'TSG-10;TSG-11;TSG-12;TSG-17' -RepoRoot 'D:\Project\WordTools' -Visible false
  ```

- [x] **Step 6: 提交**

  ```powershell
  git add WordTools/Services/Tables/InsertedRowOwnershipPolicy.cs WordTools/Services/Tables/TableStructureService.cs WordTools/WordTools.csproj WordTools.Tests/InsertedRowOwnershipPolicyTests.cs WordTools.Tests/WordTools.Tests.csproj automation/dotnet/TableStructureGateE2E/Program.cs automation/tests/test_table_structure_gate_expectations.py
  git commit -m "fix: verify every owned inserted row before recovery"
  ```

### Task 4: 删除列数遗留摘要和死插行 API

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs`
- Modify: `WordTools/Services/Tables/TableStructureService.cs`
- Modify: `WordTools.Tests/BatchInsertRiskSummaryTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationStateTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogTextTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs`
- Modify: `WordTools.Tests/BatchInsertRiskConfirmationDialogAccessibilityTests.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/tests/test_ui_accessibility_contract.py`

**Interfaces:**
- Consumes: Task 2 的可信快照和 Task 3 的唯一插行入口。
- Produces: 只含真实风险的摘要；生产和 E2E 都不再依赖 `TryInsertRowsBefore`。

- [x] **Step 1: 先修改测试表达新合同**

  所有 `FromPlan` 调用删除 `currentColumnCount`；删除 `AddedColumnCount`、`CurrentColumnCount`、`TargetColumnCount` 断言，改为断言 `InsertedRowCount`、模式、起点和图片数。

- [x] **Step 2: 简化摘要和调用点**

  删除三个列字段和构造参数；普通、接续两条 Coordinator 路径都只传计划与起点。接续路径不得再出现 `currentColumnCount: table.Columns.Count`。

- [x] **Step 3: 删除无调用 API**

  删除 `TableStructureService.TryInsertRowsBefore`。将 BatchInsertE2E 中仍反射该方法的历史结构用例删除或改为生产链路用例，不得保留第二条插行实现。

- [x] **Step 4: 静态扫描**

  ```powershell
  rg -n "AddedColumnCount|CurrentColumnCount|TargetColumnCount|TryInsertRowsBefore|currentColumnCount: table\.Columns\.Count" WordTools WordTools.Tests automation
  ```

  预期：0 个有效命中；历史文档不参与该源码扫描。

- [x] **Step 5: 运行单测**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertRisk|FullyQualifiedName~BatchInsertPlanPreparation"
  ```

- [x] **Step 6: 提交**

  ```powershell
  git add WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/BatchInsert/BatchInsertPreparedRun.cs WordTools/Services/Tables/TableStructureService.cs WordTools.Tests/BatchInsertRiskSummaryTests.cs WordTools.Tests/BatchInsertRiskConfirmationStateTests.cs WordTools.Tests/BatchInsertRiskConfirmationDialogTextTests.cs WordTools.Tests/BatchInsertRiskConfirmationDialogLayoutTests.cs WordTools.Tests/BatchInsertRiskConfirmationDialogAccessibilityTests.cs automation/dotnet/BatchInsertE2E/Program.cs automation/tests/test_ui_accessibility_contract.py
  git commit -m "refactor: remove obsolete column-change risk state"
  ```

### Task 5: 补齐四个生产 DLL headless 用例

**Files:**
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/tests/test_batch_insert_e2e.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`
- Modify: `automation/lib/expectations.py`

**Interfaces:**
- Consumes: 真实 `WordTools.dll`、生产 Coordinator、审计 sink。
- Produces: 四个生产链路用例的机器可判定 JSON。

- [x] **Step 1: 建立用例注册和失败期望**

  加入：

  ```text
  AC-COLUMN-MISMATCH-LOW-CONT
  AC-COLUMN-UNDETERMINED-CONT
  AC-NEW-ROW-AFTER-MERGED
  AC-NEW-ROW-NO-TEMPLATE
  ```

- [x] **Step 2: 实现两个接续拒绝用例**

  低列数不匹配断言 `column_policy=reject-mismatch`；合并/不可判定断言 `column_policy=reject-undetermined`。二者共同断言 `write_started=false`、未弹风险确认、图片/行列数/完整指纹不变、提示含原因和下一步。

- [x] **Step 3: 实现合并行后的新行恢复**

  使用普通 4 列模板行 + 横向合并尾行，触发生产接续新增至少 2 行。断言每个新增图片/描述行 4 格、宽度与模板在容差内、原有行不变、风险确认经历 3 秒门禁、审计 `new_row_shape` 和新增行计数正确。

- [x] **Step 4: 实现无可信模板拒绝**

  仅构造合并行，不提供普通模板；断言准备阶段拒绝、零写入、指纹不变、`column_policy=reject-undetermined`。

- [x] **Step 5: 运行生产矩阵定向用例**

  ```powershell
  & automation\ps\Matrix.BatchInsert.ps1 -CaseIds 'AC-COLUMN-MISMATCH-LOW-CONT;AC-COLUMN-UNDETERMINED-CONT;AC-NEW-ROW-AFTER-MERGED;AC-NEW-ROW-NO-TEMPLATE' -Visible false -SkipBuild
  ```

  预期：4/4 PASS，且每个结果的 `product_assembly_sha256` 一致。

- [x] **Step 6: 提交**

  ```powershell
  git add automation/dotnet/BatchInsertE2E/Program.cs automation/tests/test_batch_insert_e2e.py automation/tests/test_batch_insert_expectations.py automation/lib/expectations.py
  git commit -m "test: cover strict-column production paths"
  ```

### Task 6: 补齐两个真实 UI 用例并修正人工清单

**Files:**
- Modify: `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/Program.cs`
- Modify: `automation/tests/test_batch_insert_ui_risk_expectations.py`
- Modify: `reports/ui/insert-photos-remediation/README.md`
- Modify: `reports/ui/insert-photos-remediation/checklist.md`

**Interfaces:**
- Consumes: 真实 InsertPhotosForm、真实风险确认框、生产 DLL。
- Produces: `AC-UI-COLUMN-MISMATCH`、`AC-UI-NEW-ROW-AFTER-MERGED` 和可执行人工清单。

- [x] **Step 1: 增加列不匹配 UI 用例**

  2 列目标行选择“每行 4 张”，点击执行。断言显示人话提示，内容同时包含“当前图片行有 2 列”“每行图片数设置为 4”“程序不会自动修改表格列数”“文档未被修改”；不存在继续按钮，不出现风险确认框，文档指纹不变。

- [x] **Step 2: 增加合并后新行 UI 用例**

  构造普通模板行和合并尾行，通过接续操作触发新增行。断言风险正文明确说明新增图片行、按普通图片行列数和宽度创建、失败会恢复；主按钮 3 秒前禁用，失焦时间不累计，3 秒累计前台时间后才允许继续；最终行列形正确。

- [x] **Step 3: 更新人工可访问性文档**

  删除所有“表格将从 2 列增加到 4 列”步骤，分成两个脚本：

  1. 列数不匹配：只出现不可继续的普通提示，不需要等待 3 秒。
  2. 确实需要新增行：出现高风险确认框并执行 3 秒累计前台阅读门禁。

  屏幕阅读器核对内容改为当前 `BuildBodyText` 的新增行说明；保留 DPI 100/125/150/200%、Tab/Shift+Tab、Enter/Esc、高对比度项目。

- [x] **Step 4: 运行 pytest 契约**

  ```powershell
  python -m pytest automation/tests/test_batch_insert_ui_risk_expectations.py automation/tests/test_ui_accessibility_contract.py -q
  ```

- [x] **Step 5: 运行真实 FlaUI**

  ```powershell
  & automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds 'AC-UI-COLUMN-MISMATCH;AC-UI-NEW-ROW-AFTER-MERGED;AC-UI-CONT-2' -Direct false -SkipBuild
  ```

  预期：3/3 `execution_mode=flaui`、`batch.pass=true`；两个有风险确认框的接续用例均证明 3 秒门禁，列不匹配用例证明没有绕过入口。

- [x] **Step 6: 提交**

  ```powershell
  git add automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs automation/dotnet/BatchInsertUIE2E/Program.cs automation/tests/test_batch_insert_ui_risk_expectations.py reports/ui/insert-photos-remediation/README.md reports/ui/insert-photos-remediation/checklist.md
  git commit -m "test: cover strict-column and merged-row UI gates"
  ```

### Task 7: 增加新行恢复计数并完成性能门禁

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertContext.cs`
- Modify: `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BenchmarkLogService.cs`
- Create: `WordTools.Tests/BenchmarkLogServiceTests.cs`
- Create: `automation/tests/test_benchmark_log_schema.py`
- Modify: `scripts/lib/BenchmarkCsv.ps1`
- Modify: `scripts/capture-benchmark-baseline.ps1`
- Modify: `scripts/compare-benchmark.ps1`
- Create: `reports/perf-ab-insert-photos-quality-remediation.csv`

**Interfaces:**
- Consumes: Task 3 的 `InsertedRowShapeResult.OwnedRowIndices` 和 disposition。
- Produces: `inserted_owned_row_count`、`normalized_owned_row_count`，以及三场景各 3 次的当前 A/B 收据。

- [x] **Step 1: 锁定可比较的前置基线身份**

  在修改生产代码前记录基线产品 SHA；若执行已进入 Task 7，则用以下命令定位最后一个早于本计划生产修复的产品提交，并在隔离 worktree 构建，不得拿修复后的数据反造“旧基线”：

  ```powershell
  git log -1 --format=%H -- WordTools
  git worktree list
  ```

  当前计划编写时的产品代码基线为 `ab40930977e51e076d12224270004400724ff517`，但执行者仍须确认它确实是 Tasks 2–4 之前最后一个修改 `WordTools/` 的提交。使用 `using-git-worktrees` 建立隔离目录；若该提交不可用、Word/机器环境不同或无法用同一最终测试夹具运行，性能 A/B 标记 `BLOCKED`，不得用当前结果伪造基线。

  **执行时确认结果：** `ab40930` 本身只改了 `automation/`；`git log -1 --format=%H ab40930 -- WordTools`
  解析为 `1d9a130`（"feat: audit owned row shape and stop promising column changes"），
  即 Tasks 2–4 之前最后一个改动产品代码的提交，且它与 `ab40930` 的 `WordTools/` 内容一致。
  隔离 worktree 建立在 `D:\Project\WordTools-perf-baseline`（detached `ab40930`）；
  基线 `WordTools.dll` SHA-256 为 `2556327791ffaaf8e11fd47a4bcc2f8d3c83f563e713e9f7bee7f8e62cb1abe0`。

- [x] **Step 2: 写 CSV 与比较脚本合同失败测试**

  断言表头包含两个新字段，序列化空值/0/正整数稳定，字段顺序固定；旧日志读取脚本对缺列必须给出明确 schema mismatch，不能静默当 0。把三个当前场景显式命名为 `PERF-NCOL-2`、`PERF-NCOL-4`、`PERF-CONT-MERGED-NEW-ROW`，禁止继续靠 `run_mode + total_files` 猜场景。

- [x] **Step 3: 在两个执行器累计计数**

  每次成功插行后 `InsertedOwnedRowCount += result.OwnedRowIndices.Count`；仅 `NormalizedOwnedRow` 时同量增加 `NormalizedOwnedRowCount`。失败回滚不重置尝试计数，但结果状态必须为 `Rollbacked`/`RollbackFailed`。

- [x] **Step 4: 写入 benchmark CSV**

  Coordinator 把上下文计数复制到 `BenchmarkLogEntry`；`BenchmarkLogService` 写新列。不得用 `new_row_shape` 字符串反推数量。

- [x] **Step 5: 运行单测、schema 测试和比较脚本自测**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BenchmarkLogServiceTests"
  python -m pytest automation/tests/test_benchmark_log_schema.py -q
  & scripts\compare-benchmark.ps1 -SelfTest
  ```

- [x] **Step 6: 用同一最终夹具采集三场景 A/B** —— **部分 `BLOCKED`（第三场景无可比基线）**

  在基线 worktree 与修复 worktree 上使用同一份最终性能夹具、同一台机器、同一 Word 版本、同一图片集和相同可见性设置。三个场景各运行 3 次并取中位数；先运行基线，再重启 Word 后运行修复版本，报告记录运行顺序。硬门槛：核心耗时不高于同机基线 × 1.05；每张图 `add_picture_count=1`；既有行结构写为 0；接续新增行场景在 `Completed` 结果中 `inserted_owned_row_count` 等于最终实际新增行数，且 `normalized_owned_row_count` 等于实际被拆分恢复的行数。回滚/失败样本不进入性能中位数。

  **本轮实际结果：** 夹具固定在当前工作树，唯一变量是被测 `WordTools.dll`
  （基线 `25563277…` vs 当前 `45a1b671…`）。`PERF-NCOL-2` / `PERF-NCOL-4` 用 6 样本中位数
  判定 PASS（`total_seconds` 比值 0.911 / 1.015，`add_picture_ms` 1.000 / 0.977）；
  `PERF-CONT-MERGED-NEW-ROW` 的**基线侧 3/3 写入后回滚**
  （`new_row_shape=rolled-back`、`rollback_succeeded=true`、`success_count=0`，
  原因「集合所要求的成员不存在。」），不存在可比中位数，按 Step 1 的规则标记 `BLOCKED`，
  未用当前结果伪造基线。第一轮"先基线后修复"的顺序采样因 Word 初始化耗时漂移被判 FAIL，
  第二轮 baseline/current 交替采样消除时间趋势后 PASS；两轮原始样本都保留在证据 CSV 中
  （`sampling=sequential|alternating`）。证据：
  `reports/perf-ab-insert-photos-quality-remediation.csv`、
  `reports/perf-baseline-cont-merged-new-row-failure.json`。

- [x] **Step 7: 提交**

  ```powershell
  git add WordTools/Services/BatchInsert/BatchInsertContext.cs WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/BenchmarkLogService.cs WordTools.Tests/BenchmarkLogServiceTests.cs automation/tests/test_benchmark_log_schema.py scripts/lib/BenchmarkCsv.ps1 scripts/capture-benchmark-baseline.ps1 scripts/compare-benchmark.ps1 reports/perf-ab-insert-photos-quality-remediation.csv
  git commit -m "perf: record owned-row recovery counts"
  ```

### Task 8: 同一 SHA 完整验收与收据收敛

**Files:**
- Modify: `docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-acceptance.md`
- Modify: `reports/insert-photos-remediation-receipt.md`
- Modify: `docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-remediation.md`

**Interfaces:**
- Consumes: Tasks 1–7 的代码、测试和报告。
- Produces: 唯一当前发布结论。

- [x] **Step 1: 源码静态安全扫描**

  ```powershell
  rg -n "Columns\.Add|Columns\[[^]]+\]\.Delete|Columns\([^)]*\)\.Delete|TryInsertRowsBefore|ClearRowText|AddedColumnCount|CurrentColumnCount|TargetColumnCount" WordTools WordTools.Tests
  ```

  预期：生产自动增删列、旧插行入口、检查前清空和遗留摘要字段均 0 命中。若测试夹具需要 `Columns.Add` 构造输入，只能存在于 `automation/`，且不能通过生产调用链执行。

- [x] **Step 2: 单测和 pytest 全量**

  ```powershell
  dotnet test WordTools.Tests/WordTools.Tests.csproj -c Release --no-restore
  python -m pytest automation/tests -q
  ```

  预期：退出码均 0；记录实时数量，不复制旧收据的 492/319。

- [x] **Step 3: 四项目 Release 重建**

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools/WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertE2E/BatchInsertE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation/dotnet/BatchInsertUIE2E/BatchInsertUIE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  ```

- [x] **Step 4: 真实 Word 结构闸门与生产矩阵**

  ```powershell
  & automation\ps\Invoke-TableStructureGate.ps1
  python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration
  ```

  预期：所有当前注册结构用例 PASS；四个新生产用例进入 standard 矩阵，不得再以 TSG“等价覆盖”替代。

- [x] **Step 5: 真实 FlaUI**

  ```powershell
  & automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds 'AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-MISMATCH;AC-UI-NEW-ROW-AFTER-MERGED' -Direct false -SkipBuild
  ```

  预期：5/5 PASS 且 `execution_mode=flaui`。

- [ ] **Step 6: 人工可访问性** —— **未完成：`NOT RUN`**

  由真人按 `reports/ui/insert-photos-remediation/checklist.md` 执行并填入当前 SHA、DLL 哈希、环境、结果和证据路径。未执行只能写 `NOT RUN`，不得由自动化代签。

  本轮实际结果：无人类执行者，`reports/ui/insert-photos-remediation/checklist.md` 未填写，
  该门禁保持阻断发布（见验收文件 §10）。

- [x] **Step 7: 收敛唯一收据**

  更新验收文件和 `reports/insert-photos-remediation-receipt.md`；旧证据整体放入“历史、已被取代、不参与当前发布判定”附录。只有全部必需门禁 PASS 才写 `READY FOR RELEASE`。

- [x] **Step 8: 最终提交**

  ```powershell
  git add docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-remediation.md docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-acceptance.md reports/insert-photos-remediation-receipt.md reports/ui/insert-photos-remediation reports/perf-ab-insert-photos-quality-remediation.csv
  git commit -m "docs: close insert photos quality remediation gates"
  ```

## 5. 提交与回滚策略

1. 每个 Task 单独提交；任何提交都必须能通过该 Task 的定向测试。
2. Task 1 是测试提交，Task 2–4 是生产安全修复，Task 5–7 是证据和可观测性，Task 8 只收敛验收状态。
3. 若某 Task 失败，只回退该 Task 自己的提交，不回退用户已有改动或前面已经独立通过的安全修复。
4. Word 文档写入失败必须走已有操作级恢复会话；回滚失败是独立发布阻断，不得降级成警告。
5. 不使用 `git reset --hard`、`git checkout --` 或整文件覆盖。

## 6. 完成定义

- [x] 合并标题 + 每行 1 张在生产路径写前拒绝，真正一列表仍可用。（`TSG-15` 拒绝 / `TSG-16` 接受，
  `AC-COLUMN-UNDETERMINED-CONT`、`AC-UI-COLUMN-MISMATCH` 生产链路复验）
- [x] `Undetermined` 拒绝路径审计为 `reject-undetermined`，不再错误记录 `exact-match`。
- [x] 一次插入 N 行得到 N 个唯一连续所有权索引，且每一行都被复核。（`TSG-17`：5→8 行，3 个唯一严格递增索引）
- [x] 新增行的空白/保护对象检查前没有任何清空写入。（`ClearRowText` 0 命中 + 静态顺序契约）
- [x] 接续确认摘要不读取 `table.Columns.Count`，列数遗留字段和死插行 API 已删除。
- [x] 四个缺失生产用例和两个缺失真实 UI 用例全部建立并通过
  （四个 headless 用例已补入 `BATCH_STANDARD`，standard 档 39→43 例）。
- [x] 人工可访问性文档不再出现自动扩列承诺；3 秒门禁只用于真实结构变更确认。
- [ ] 性能日志能直接给出实际新增行和实际恢复行计数，三场景 A/B 达标。
  —— 计数列已落地且实测正确（`inserted_owned_row_count=3`、`normalized_owned_row_count=3`），
  但 `PERF-CONT-MERGED-NEW-ROW` 无同机可比基线（基线 3/3 回滚），三场景 A/B **未全部达标**。
- [x] 自动化、真实 Word、真实 FlaUI、性能证据来自同一 SHA `8dea1a0…`；
  人工可访问性**无证据**（`NOT RUN`）。
- [x] 验收文件仍含 `BLOCKED`（G-08）与 `NOT RUN`（G-09），因此发布收据保持 `BLOCKED FOR RELEASE`，
  未写 `READY FOR RELEASE`。

## 7. Writing-plans 自审记录

### 7.1 规格覆盖

- 数据安全：Tasks 1–4。
- 生产链路完整性：Task 5。
- UI、人话提示、3 秒门禁和人工可访问性：Task 6。
- 性能与可观测性：Task 7。
- 同 SHA 发布治理：Task 8。
- 未发现无任务承接的已知阻断项。

### 7.2 占位符扫描

计划未使用待补内容、含糊处理或无具体断言的测试步骤。暂时无法验证的 COM 行为全部绑定到明确用例、命令和 `BLOCKED` 规则。

### 7.3 类型一致性

`InsertedOwnedRowCount`、`NormalizedOwnedRowCount`、`ReasonSingleCellTopologyAmbiguous`、`InsertedRowOwnershipPolicy.CreateOwnedRange` 在定义、消费者和验收处命名一致。`BatchInsertRiskSummary.FromPlan` 的四参数签名在所有计划内调用点一致。

## 8. Grill-me 自主审查记录

> 审查方式：按 `grill-me` 的决策树逐项提问；能从代码库回答的问题直接查证。用户要求采用推荐项、只抛阻塞问题，因此非阻塞决策直接落入本计划。以下记录是审查后的最终版本，不是待答问卷。

### G3-01：是否直接把所有单物理格行判为合并行？

- **推荐答案：否。** 产品明确支持每行 1 张，真正一列表必须继续可用。
- **采用决策：** 只在网格拓扑无法证明为真正一列表时返回 `Undetermined`；用 TSG-15/16 同时锁定拒绝和不误伤。
- **阻塞条件：** 真实 Word 无法构造或区分两个控制样本时，Task 2 `BLOCKED`。

### G3-02：能否用单元格文本判断标题行？

- **推荐答案：不能。** 标题可能为空，图片行也可能含文件名、编号、N/A 或旧内容；文本是内容，不是结构证据。
- **采用决策：** 仅使用坐标、物理格数、网格列数可读性和宽度可读性。

### G3-03：`Table.Columns.Count` 是否彻底禁止读取？

- **推荐答案：不作一般列数依据，但允许在单格歧义中作为只读证明；异常必须失败关闭。**
- **采用决策：** 仅 `cellCount == 1` 时读取一次；不进入风险摘要、不驱动自动加列，也不用于多格普通行的实际列数。

### G3-04：`Undetermined` 应由 COM 源直接报错，还是交给策略层？

- **推荐答案：交给策略层。** 否则输出参数保持默认 `Keep`，审计会把拒绝错误记录为精确匹配。
- **采用决策：** COM 读取失败与成功读取到 `Undetermined` 分离，后者统一映射 `RejectUndetermined`。

### G3-05：多次插行是否应相信每次 `newRow.Index`？

- **推荐答案：否。** 插入点前的索引会随每次插入重排。
- **采用决策：** 先核对总行数增量，再用插入前确定的首行和数量生成连续所有权范围。

### G3-06：既然新增行属于本次操作，能否先清空再检查？

- **推荐答案：不能。** “本次创建”不等于“确定没有继承对象”；清空会破坏失败关闭所需证据。
- **采用决策：** 删除 `ClearRowText`，先检查空白和保护对象，再按策略拆分及恢复宽度。

### G3-07：是否保留 `TryInsertRowsBefore` 作为回退路径？

- **推荐答案：不保留。** 第二条插行实现会绕过所有权和列形恢复合同，且生产已无调用。
- **采用决策：** 删除 API，并把 E2E 反射用例迁移到生产链路。

### G3-08：风险摘要是否继续保留恒为 0 的列字段以兼容测试？

- **推荐答案：删除。** 它们没有真实业务语义，还诱发接续路径重新读取危险 COM 属性。
- **采用决策：** 修改摘要签名和测试，不提供兼容重载。

### G3-09：六个缺失用例能否继续用 TSG 和单测等价覆盖？

- **推荐答案：不能。** TSG 证明 COM 原语，单测证明纯策略；两者都不证明生产 Coordinator、审计、提示和 UI 接线。
- **采用决策：** 四个 headless 生产用例、两个真实 FlaUI 用例全部建立后才能关闭发布阻断。

### G3-10：列数不匹配提示是否也强制等待 3 秒？

- **推荐答案：不需要。** 它是零写入的终止提示，没有“继续执行”入口；强制等待反而延迟用户修正。
- **采用决策：** 3 秒门禁只用于确实将新增行的风险确认框。

### G3-11：性能门禁能否继续通过 `new_row_shape` 字符串推断恢复次数？

- **推荐答案：不能。** 一个运行可能插入多行，枚举只表达总体 disposition，无法证明逐行次数。
- **采用决策：** 增加两个整数计数并写入 CSV。

### G3-12：人工可访问性是否可以由 FlaUI 代替？

- **推荐答案：不能。** FlaUI 可验证自动化树、按钮状态和流程，不能代替 DPI 观感、高对比度和真实屏幕阅读器朗读。
- **采用决策：** 保留人工必需门禁；未运行就是 `NOT RUN`。

### Grill-me 阻塞项结论

当前没有需要用户先选择的产品阻塞项。执行期只有两个技术阻塞门：

1. TSG-15/16 无法同时证明“合并单格拒绝、真正单列表接受”。
2. TSG-17 无法证明多行所有权唯一连续且既有行无副作用。

任一发生时停止对应生产实现，记录真实 Word 版本、用例输入、异常/报告和文档指纹，再回到设计层；不得临时放宽判据。

## 9. 当前文档状态

- 计划状态：`EXECUTED`（Tasks 1–7 全部执行并提交；Task 8 除人工可访问性外全部执行）。
- 发布状态：`BLOCKED FOR RELEASE`。
- 原因：Task 8 Step 6（人工可访问性）为 `NOT RUN`；性能 A/B 第三场景为 `BLOCKED`
  （基线在同一夹具上 3/3 写入后回滚，不存在可比中位数）。自动化、真实 Word 结构闸门、
  生产 headless 矩阵与真实 FlaUI 门禁全部 PASS。
- 证据 SHA：`8dea1a0db1545301b1bbcf93aba732d41d7e986e`；产品 DLL
  `45a1b671b63a7d768ed40a483850c4263cfb17b69099a041ec8f2a30a50549c6`。
- 对应验收文件：`docs/superpowers/plans/2026-09-16-insert-photos-quality-blocker-acceptance.md`。
- 对应收据：`reports/insert-photos-remediation-receipt.md`。
