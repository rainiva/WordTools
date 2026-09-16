# 批量插图架构使能与 N 列接续功能实施计划

> **状态（2026-09-16 更新）：** 本计划是**历史实施计划**；其后续的发布阻断修复与分层验收由
> `docs/superpowers/plans/2026-09-16-insert-photos-release-blocker-remediation.md` 承接，
> 两份计划的同 SHA 门禁证据见 `reports/insert-photos-remediation-receipt.md`。
>
> **复选框口径：** 只有 Task 4.1 的验收步骤（1–7、9）在本轮以**当前 SHA `f964992`** 复跑并勾选，
> 每项都附提交 SHA、命令、退出码与报告路径。Phase 0–3 的 86 个实施步骤**保持未勾选**——
> 它们的证据位于更早的 SHA（见 `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`），
> 按「没有当前提交证据不得勾选」的规则不批量替换；其交付物已由当前 SHA 的门禁重新覆盖
> （交付物清单见该收据 §5.1）。
>
> **Task 4.1 Step 8 有意保持未勾选**：其条件是「所有必需门禁 PASS 后写 IMPLEMENTED AND VERIFIED」，
> 而人工无障碍四项未运行，条件不成立。

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在不执行无关全仓重构的前提下，先修复与批量插图新功能直接耦合的结构风险，再实现每行 1–4 张图片和从当前单元格接续插图，并通过真实 Word、FlaUI、回滚与性能门禁。

**Architecture:** 先冻结当前工作区并重基线旧审查，再用独立真实 Word 技术闸门验证加列、中间插行和回滚。生产代码采用“不可变请求 → 稳定目标快照 → 只读 N 列状态 → 纯放置计划 → 受控 COM 执行”的单向链路；普通模式保留既有兼容语义，接续模式使用 fail-closed 策略。完整拆分 `ImageService`、`ConfigService`、`InsertPhotosForm` 和整个编号流水线不作为前置，只提取本功能必须使用的边界。

**Tech Stack:** C# / .NET Framework 4.8 / Microsoft Office Interop Word / WinForms / xUnit（`net8.0-windows` 链接生产纯逻辑）/ pytest / PowerShell / FlaUI / Visual Studio MSBuild。

## Global Constraints

- 所有源码和中文文档修改只允许使用精确补丁；禁止任何 shell 或脚本整文件回写。
- 当前用户未提交修改不得自动提交、覆盖、移动、还原或混入新功能提交。
- `ImagesPerRow` 只接受 `1..4`，默认 `2`；非法值在请求边界 fail-closed，执行器不得静默修正。
- `ContinueFromCursor` 仅支持 Selected Files，不持久化，每次打开窗体默认关闭。
- 普通模式保留既有覆盖兼容策略；接续模式只允许空白格或去除首尾空白后按大小写严格等于 `N/A`、且无图片、无域及其他受保护对象的占位格；小写 `n/a` 不视为占位。
- 接续模式整次任务不写入新的 `N/A`；普通模式对每个分组末行的全部未使用尾部格写入 `N/A`，写前再次确认目标格为空。
- 禁止自动删除表格列；自动加列只有在 Phase 0 真实 Word 闸门通过时才能启用，否则产品路径固定为列数严格匹配。
- 结构预检、文件校验和完整放置计划必须在首次 Word 写入前完成。
- 普通模式取消沿用当前兼容语义：在文件边界停止并保留已经成功完成的项目。接续模式取消视为整次接续未完成，必须自动恢复到执行前状态。
- 接续模式发生非取消异常时必须自动恢复到本次执行前；若真实 Word 闸门不能证明该恢复能力，接续功能不得发布。
- 普通模式原有“单文件失败后继续”语义不在本次改为整批原子事务。
- 操作级恢复只在接续模式和发生结构调整的普通模式中强制；列数已匹配的普通模式不新增 UndoRecord 兼容性门槛。
- 接续模式不得修改现有列宽、AutoFit 或整表宽度策略；无法在原布局中安全执行时，写入前拒绝。
- 需要中间插行或自动加列时，必须显示通俗的风险确认并在窗口保持前台焦点至少 3 秒后才允许开始；仅填充当前行剩余格时不增加第二次确认。
- 单元测试不能替代生产 MSBuild、真实 Word COM、真实 `-Direct false` FlaUI 或性能证据。
- 不以文件行数作为完成标准；完成标准是接口边界、无副作用查询、数据保护、可恢复性和分层证据。

---

## 0. 当前事实、决策与范围

### 0.1 已确认事实

- `ProgressService` 已经是薄入口；批量执行已拆为 `BatchInsertRunCoordinator`、`BatchInsertExecutor`、`BatchInsertContext`、预检、内存和状态报告组件。
- `TableService.GetCellAvailability` 仍会在查询过程中删除 SEQ 域或清空编号文本。
- `ImageRowAvailability` 和缓存仍是 `LeftCell/RightCell` 二元模型，第 3、4 列无法被正确表达。
- `BatchInsertRunCoordinator` 和 `BatchInsertExecutor` 仍多处硬编码 `2` 列。
- Orchestrator → ProgressService → Coordinator → Preflight 仍存在长位置参数转发。
- `NumberingRefreshPipeline.RefreshTableNumberingWithResult` 仍是约 760 行的高风险方法。
- `InsertPhotosForm.cs`、`BatchInsertPreflight.cs` 及相关测试当前存在用户未提交修改。

### 0.2 本计划的强制前置范围

1. E3：收敛为单一不可变请求对象。
2. E2 扩展版：建立无副作用的 N 列状态模型、缓存和显式准备动作。
3. 稳定目标快照：保存目标文档、表格、起始行列并在写入前复核。
4. 纯放置计划：在 COM 写入前计算目标格、加列、插行、描述、编号和 N/A 动作。
5. 表格结构边界：结构化返回、后置条件、禁止删列和恢复能力。
6. 真实 Word Phase 0：加列、中间插行、下游保持与恢复技术闸门。

### 0.3 明确延期的旧上帝模块事项

- `ImageService` 全量拆分。
- `ConfigService` 注册表/文档存储全量拆分。
- `InsertPhotosForm` 全量 Controller 化。
- `TableService` 与本功能无关的方法迁移。
- `NumberingRefreshPipeline` 全量拆分；本计划只在特征测试失败时提取受影响阶段。
- Ribbon、安装器、发布身份、日志系统等与本功能无直接耦合的审计事项。

---

## Phase 0 — 开工门禁、规格补强与真实 Word 可行性

### Task 0.1：冻结工作区并建立可回滚基线

**Files:**
- Inspect only: `WordTools/Forms/InsertPhotosForm.cs`
- Inspect only: `WordTools/Services/BatchInsert/BatchInsertPreflight.cs`
- Inspect only: `WordTools/Services/InsertPhotosNumberingUiState.cs`
- Inspect only: `WordTools.Tests/BatchInsertPreflightTests.cs`
- Inspect only: `WordTools.Tests/InsertPhotosNumberingUiStateTests.cs`

**Interfaces:**
- Consumes: 当前 live working tree。
- Produces: 一个由用户确认的基线提交或隔离分支；本任务不自动改变任何用户文件。

- [ ] **Step 1: 记录实时状态**

Run:

```powershell
git status --short
git diff --stat
git diff -- WordTools/Forms/InsertPhotosForm.cs WordTools/Services/BatchInsert/BatchInsertPreflight.cs WordTools/Services/InsertPhotosNumberingUiState.cs WordTools.Tests/BatchInsertPreflightTests.cs WordTools.Tests/InsertPhotosNumberingUiStateTests.cs
```

Expected: 输出当前五个已修改文件；不得根据旧记录判断文件状态。

- [ ] **Step 2: 执行开工判定**

Pass condition: 用户已经把上述修改提交到明确基线，或明确指定这些修改与本计划共同演进。

Blocked condition: 任一目标文件仍有来源或归属不明的修改。此时标记 `BLOCKED` 并停止；禁止 stash、reset、checkout、自动 commit 或复制覆盖。

- [ ] **Step 3: 记录基线提交**

Run:

```powershell
git rev-parse HEAD
git status --short
```

Expected: 保存基线 SHA；若仍有无关未跟踪文件，可保留，但所有与本计划重叠的修改必须已有明确归属。

### Task 0.2：重基线旧审查并修正规格状态

**Files:**
- Modify: `docs/superpowers/plans/2026-06-21-god-module-split-phase2.md`
- Modify: `docs/superpowers/plans/2026-09-06-audit-remediation.md`
- Modify: `docs/specs/insert-photos-per-row-and-continue-feasibility.md`

**Interfaces:**
- Consumes: Task 0.1 的基线 SHA、当前模块行数和提交历史。
- Produces: 旧计划状态说明，以及明确的失败/取消/下游保持语义。

- [ ] **Step 1: 收集当前结构证据**

Run:

```powershell
codegraph explore "Show the current batch insert request, target selection, table inspection, planning, execution, numbering and UI boundaries. Identify which 2026-06 god-module tasks are already implemented."
git log --oneline --all --grep="split\|refactor\|batch insert\|numbering"
```

Expected: 能确认已完成的批量生命周期和编号服务拆分；不得继续使用 2026-06 行数作为当前事实。

- [ ] **Step 2: 给两份旧计划增加历史状态说明**

在两份旧计划标题后精确加入：

```markdown
> **状态说明（2026-09-15）：** 本文是历史计划，不可直接从头执行。已完成项、仍适用项和被后续架构替代项，以 `2026-09-15-insert-photos-architecture-enablement.md` 的实时重基线为准。
```

- [ ] **Step 3: 在功能规格中固定恢复语义**

在失败/取消边界中写入以下规则：

```markdown
- 普通模式取消：在文件边界停止并保留已成功项目。
- 接续模式取消：撤销整次接续并恢复到执行前。
- 接续模式非取消异常：自动恢复到执行前；恢复失败视为发布阻断。
- 普通模式单文件失败：保留既有继续执行语义，不扩大为整批回滚。
- 普通模式只有发生自动加列时才强制启用操作级恢复；列数已匹配时不新增兼容性门槛。
- 写入前失败：文档必须保持字节与结构语义不变。
```

- [ ] **Step 4: 固定下游保持范围**

在规格中加入：

```markdown
接续插行必须保持原下游文本、图片、描述、编号、行格式和相对顺序。含书签、内容控件、批注、修订、嵌套表、浮动对象锚点或无法稳定比较的结构，首版拒绝自动插行，不承诺自动迁移。
```

- [ ] **Step 5: 提交文档基线**

```powershell
git add docs/superpowers/plans/2026-06-21-god-module-split-phase2.md docs/superpowers/plans/2026-09-06-audit-remediation.md docs/specs/insert-photos-per-row-and-continue-feasibility.md
git commit -m "docs: rebaseline batch insert architecture prerequisites"
```

Expected: 只包含三份文档；规格状态改为“可开始架构使能，主体功能仍受 Phase 0 闸门约束”。

### Task 0.3：建立独立真实 Word 表格结构技术闸门

**Files:**
- Create: `automation/dotnet/TableStructureGateE2E/TableStructureGateE2E.csproj`
- Create: `automation/dotnet/TableStructureGateE2E/Program.cs`
- Create: `automation/dotnet/TableStructureGateE2E/TableFingerprint.cs`
- Create: `automation/ps/Invoke-TableStructureGate.ps1`
- Create: `automation/tests/test_table_structure_gate_expectations.py`

**Interfaces:**
- Consumes: Microsoft Word COM，不调用尚未实现的生产新功能。
- Produces: `reports/table-structure-gate-*.json`，字段固定为 `case_id`、`status`、`before`、`after`、`rollback_verified`、`word_version`、`git_commit`、`error`。

- [ ] **Step 1: 创建 E2E 工程**

`TableStructureGateE2E.csproj` 使用 `net48`、`PlatformTarget=x64`，引用现有 E2E 工程相同的 `Microsoft.Office.Interop.Word` 和 `Office` PIA HintPath；不得引用生产 DLL，避免用待证明实现证明自身。

- [ ] **Step 2: 实现语义指纹**

`TableFingerprint.Capture(Table table)` 返回 JSON 可序列化对象，至少包含：

```csharp
internal sealed class TableFingerprint
{
    public int RowCount { get; set; }
    public int ColumnCount { get; set; }
    public string[] CellTexts { get; set; }
    public int[] InlineShapeCounts { get; set; }
    public int[] FieldCounts { get; set; }
    public int[] BookmarkCounts { get; set; }
    public int[] ContentControlCounts { get; set; }
    public int[] CommentCounts { get; set; }
    public int[] RevisionCounts { get; set; }
    public int[] NestedTableCounts { get; set; }
    public int[] FloatingShapeAnchorStarts { get; set; }
    public float[] RowHeights { get; set; }
}
```

遍历失败必须把用例标为 `BLOCKED`，不得把异常单元格当成空值。

- [ ] **Step 3: 实现九个门禁用例**

`Program.cs` 只接受下列 `case_id`：

```text
TSG-01 uniform-add-columns-success
TSG-02 injected-failure-after-first-column-rolls-back
TSG-03 merged-title-row-add-columns
TSG-04 vertical-merge-rejected-without-change
TSG-05 insert-rows-before-downstream-content
TSG-06 injected-failure-after-row-insert-rolls-back
TSG-07 one-undo-restores-completed-structure-operation
TSG-08 continuation-preserves-existing-width-policy
TSG-09 inserted-rows-use-image-and-description-templates
```

TSG-02/06 在第一次受控结构写入后主动抛出 `InvalidOperationException("INJECTED_GATE_FAILURE")`，结束自定义 UndoRecord 后调用一次 Word Undo，再比较完整指纹。TSG-04 不执行写入，只证明拒绝前后指纹一致。TSG-08 比较接续前后的列宽、AutoFit 和表格宽度策略。TSG-09 在下游紧邻标题行时插入图片行/描述行，证明新增行使用显式模板且原标题格式不被继承或修改。

- [ ] **Step 4: 实现 PowerShell 入口**

`Invoke-TableStructureGate.ps1` 依次运行九个用例，并在汇总中计算两个独立能力：

```text
auto_column_expansion_validated = TSG-01/02/03/04 全部 PASS
continuation_recovery_validated = TSG-05/06/07/08/09 全部 PASS
```

退出码固定为：`0` 表示两个能力都通过；`10` 表示自动加列未通过但接续恢复通过，可按严格列匹配继续；`20` 表示接续恢复未通过，主体接续功能 `BLOCKED`。脚本必须把报告目录、Word 版本和 Git SHA 写入汇总 JSON。

- [ ] **Step 5: 写期望层测试并先验证失败**

```python
def test_gate_requires_all_cases_and_continuation_recovery():
    required = {"TSG-01", "TSG-02", "TSG-03", "TSG-04", "TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09"}
    summary = load_fixture("table-structure-gate-summary.json")
    assert {case["case_id"] for case in summary["cases"]} == required
    assert summary["continuation_recovery_validated"] is True
    assert summary["exit_code"] in {0, 10}
    assert all(case["rollback_verified"] for case in summary["cases"] if case["case_id"] in {"TSG-06", "TSG-07"})
    if summary["auto_column_expansion_validated"]:
        assert summary["exit_code"] == 0
        assert next(case for case in summary["cases"] if case["case_id"] == "TSG-02")["rollback_verified"] is True
    else:
        assert summary["exit_code"] == 10
```

另加 `continuation_recovery_validated=false` fixture，断言解析器把退出码 `20` 判为阻断；不得把严格列匹配降级与接续恢复失败混为同一种结果。

Run:

```powershell
python -m pytest automation/tests/test_table_structure_gate_expectations.py -q
```

Expected before fixtures/parser exist: FAIL。实现解析后：PASS。

- [ ] **Step 6: 构建并运行真实 Word 闸门**

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation\dotnet\TableStructureGateE2E\TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /p:Platform=x64 /v:minimal
& automation\ps\Invoke-TableStructureGate.ps1
$LASTEXITCODE
```

Expected: 构建 0 error。退出 `0` 时允许实现受控自动加列；退出 `10` 时锁定严格列匹配并继续；退出 `20` 时记录 `BLOCKED`，不得进入接续主体实现。

- [ ] **Step 7: 固定闸门决策并提交**

```powershell
git add automation/dotnet/TableStructureGateE2E automation/ps/Invoke-TableStructureGate.ps1 automation/tests/test_table_structure_gate_expectations.py
git commit -m "test: gate Word table structure changes and rollback"
```

---

## Phase 1 — 定向架构使能重构

### Task 1.1：用不可变选项和单一请求对象收敛参数链（E3）

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertOptions.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRequest.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertPreflight.cs`
- Modify: `WordTools/Forms/InsertPhotosRequest.cs`
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs`
- Modify: `WordTools/Services/ProgressService.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertOptionsTests.cs`
- Test: `WordTools.Tests/BatchInsertPreflightTests.cs`

**Interfaces:**
- Produces: `BatchInsertOptions`、`BatchInsertRequest`、`internal ProgressService.Run(BatchInsertRequest request)`。
- Consumes: Task 0.2 固定的模式、恢复和 N/A 语义。

- [ ] **Step 1: 写选项范围和模式失败测试**

```csharp
[Theory]
[InlineData(1)]
[InlineData(2)]
[InlineData(3)]
[InlineData(4)]
public void Create_accepts_supported_images_per_row(int value)
{
    Assert.Equal(value, BatchInsertOptions.Create(value, false, -1f).ImagesPerRow);
}

[Theory]
[InlineData(0)]
[InlineData(5)]
public void Create_rejects_unsupported_images_per_row(int value)
{
    Assert.Throws<ArgumentOutOfRangeException>(() => BatchInsertOptions.Create(value, false, -1f));
}

[Fact]
public void Folder_request_rejects_continue_mode()
{
    var options = BatchInsertOptions.Create(2, true, -1f);
    Assert.Throws<ArgumentException>(() => BatchInsertPreflight.CreateFolderRequest("x", true, false, options));
}
```

Run:

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertOptionsTests|FullyQualifiedName~BatchInsertPreflightTests"
```

Expected: FAIL，因为 `BatchInsertOptions` 和新签名不存在。

- [ ] **Step 2: 实现不可变选项**

```csharp
internal enum BatchDescriptionMode
{
    None,
    Manual,
    FileName,
    FolderName
}

internal sealed class BatchInsertOptions
{
    private BatchInsertOptions(
        int imagesPerRow,
        bool continueFromCursor,
        float minHeight,
        BatchDescriptionMode descriptionMode,
        bool removeFilenameNumberPrefix,
        bool needAutoNumbering,
        bool useNativeNumbering,
        int numberAlignment,
        int numberPosition)
    {
        ImagesPerRow = imagesPerRow;
        ContinueFromCursor = continueFromCursor;
        MinHeight = minHeight;
        DescriptionMode = descriptionMode;
        RemoveFilenameNumberPrefix = removeFilenameNumberPrefix;
        NeedAutoNumbering = needAutoNumbering;
        UseNativeNumbering = useNativeNumbering;
        NumberAlignment = numberAlignment;
        NumberPosition = numberPosition;
    }

    public int ImagesPerRow { get; }
    public bool ContinueFromCursor { get; }
    public float MinHeight { get; }
    public BatchDescriptionMode DescriptionMode { get; }
    public bool RemoveFilenameNumberPrefix { get; }
    public bool NeedAutoNumbering { get; }
    public bool UseNativeNumbering { get; }
    public int NumberAlignment { get; }
    public int NumberPosition { get; }

    public static BatchInsertOptions Create(
        int imagesPerRow,
        bool continueFromCursor,
        float minHeight,
        BatchDescriptionMode descriptionMode = BatchDescriptionMode.None,
        bool removeFilenameNumberPrefix = false,
        bool needAutoNumbering = false,
        bool useNativeNumbering = false,
        int numberAlignment = 2,
        int numberPosition = 1)
    {
        if (imagesPerRow < 1 || imagesPerRow > 4)
            throw new ArgumentOutOfRangeException(nameof(imagesPerRow));
        if (numberAlignment < 1 || numberAlignment > 3)
            throw new ArgumentOutOfRangeException(nameof(numberAlignment));
        if (numberPosition < 1 || numberPosition > 2)
            throw new ArgumentOutOfRangeException(nameof(numberPosition));

        return new BatchInsertOptions(
            imagesPerRow,
            continueFromCursor,
            minHeight,
            descriptionMode,
            removeFilenameNumberPrefix,
            needAutoNumbering,
            useNativeNumbering,
            numberAlignment,
            numberPosition);
    }
}
```

- [ ] **Step 3: 收敛请求对象**

`BatchInsertRequest` 必须包含：

```csharp
internal sealed class BatchInsertRequest
{
    public BatchInsertRequest(BatchInsertSourceMode mode, string sourcePath,
        IReadOnlyList<BatchInsertGroup> groups, BatchInsertOptions options)
    {
        Mode = mode;
        SourcePath = sourcePath ?? string.Empty;
        Groups = groups ?? throw new ArgumentNullException(nameof(groups));
        Options = options ?? throw new ArgumentNullException(nameof(options));
    }

    public BatchInsertSourceMode Mode { get; }
    public string SourcePath { get; }
    public IReadOnlyList<BatchInsertGroup> Groups { get; }
    public BatchInsertOptions Options { get; }
}
```

`BatchInsertSourceMode` 定义在 `BatchInsertRequest.cs` 中，只包含 `Folder` 和 `SelectedFiles`；服务层不得依赖 `WordTools.Forms.InsertPhotosRequestMode`。

`ProgressService` 只保留 `internal void Run(BatchInsertRequest request)`；Coordinator 删除 `RunFolder`/`RunSelected` 的长参数入口，只接收完整请求。`BatchInsertRequest` 保持 internal，避免把批量执行细节暴露为公共 API。

- [ ] **Step 4: 保证只有一次 UI → domain 映射**

`InsertPhotosRequest` 增加 `int ImagesPerRow`（默认 2）和 `bool ContinueFromCursor`（默认 false）。`InsertPhotosOrchestrator.Execute` 根据该请求创建一次 `BatchInsertOptions`，然后调用对应 Preflight 工厂；其下游不得重新解释默认值。自动化 Builder 必须设置 `ImagesPerRow=2`、`ContinueFromCursor=false` 以保持旧用例兼容。

- [ ] **Step 5: 运行定向及全量单测**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertOptionsTests|FullyQualifiedName~BatchInsertPreflightTests|FullyQualifiedName~InsertPhotosAutomation"
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
```

Expected: 定向和全量均 PASS；旧自动化默认仍为 2 列、非接续。

- [ ] **Step 6: 提交**

```powershell
git add WordTools/Services/BatchInsert/BatchInsertOptions.cs WordTools/Services/BatchInsert/BatchInsertRequest.cs WordTools/Services/BatchInsert/BatchInsertPreflight.cs WordTools/Forms/InsertPhotosRequest.cs WordTools/Services/InsertPhotosOrchestrator.cs WordTools/Services/ProgressService.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/InsertPhotosAutomationRequestBuilder.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertOptionsTests.cs WordTools.Tests/BatchInsertPreflightTests.cs
git commit -m "refactor: unify batch insert request contract"
```

### Task 1.2：建立稳定目标快照和写前复核

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertTarget.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertTargetResolver.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContext.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertTargetIdentityTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`

**Interfaces:**
- Produces: `BatchInsertTarget` 和 `TryResolve`/`TryRevalidate`。
- Consumes: `BatchInsertOptions.ContinueFromCursor`。

- [ ] **Step 1: 写纯身份比较测试**

```csharp
[Fact]
public void Identity_matches_only_same_document_table_and_cell()
{
    var value = new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220);
    Assert.True(value.Matches(new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 3, 220)));
    Assert.False(value.Matches(new BatchInsertTargetIdentity("doc-2", 100, 500, 4, 3, 220)));
    Assert.False(value.Matches(new BatchInsertTargetIdentity("doc-1", 100, 500, 4, 2, 220)));
}
```

- [ ] **Step 2: 实现目标类型**

`BatchInsertTarget` 保存本次运行实际使用的 `Document`、`Table`、`RowIndex`、`ColumnIndex` 和标量身份；不得在 Executor 内再次读取 `Application.Selection`。

```csharp
internal sealed class BatchInsertTarget
{
    public Document Document { get; }
    public Table Table { get; }
    public BatchInsertTargetIdentity Identity { get; }
    public int RowIndex => Identity.RowIndex;
    public int ColumnIndex => Identity.ColumnIndex;
}
```

- [ ] **Step 3: 实现 fail-closed 解析规则**

`TryResolve` 必须拒绝：不在表格、多格 Selection、行列索引不可读、接续列大于 `ImagesPerRow`、Folder + continuation。普通模式仍要求第 1 列；接续模式允许第 `1..ImagesPerRow` 列。

- [ ] **Step 4: 写前复核**

在所有列调整、编号清理和图片写入之前调用 `TryRevalidate`，复核 Document identity、Table 范围和目标单元格。失败时显示具体提示并返回，文档不得修改。

- [ ] **Step 5: 增加 Selection 漂移 E2E**

新增 `AC-TARGET-DRIFT`：捕获目标后切换 Selection 到另一表格，再请求执行；期望原目标表按已捕获计划写入、第二张表指纹不变、`target_validation=Revalidated`。该用例证明执行不再依赖漂移后的全局 Selection。

- [ ] **Step 6: 验证与提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertTargetIdentityTests
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
git add WordTools/Services/BatchInsert/BatchInsertTarget.cs WordTools/Services/BatchInsert/BatchInsertTargetResolver.cs WordTools/Services/BatchInsert/BatchInsertContext.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertTargetIdentityTests.cs automation/dotnet/BatchInsertE2E/Program.cs
git commit -m "refactor: snapshot and revalidate batch insert target"
```

### Task 1.3：建立无副作用的 N 列单元格状态模型（E2 扩展）

**Files:**
- Create: `WordTools/Services/Table/TableCellContentKind.cs`
- Create: `WordTools/Services/Table/TableCellSnapshot.cs`
- Create: `WordTools/Services/Table/TableRowSnapshot.cs`
- Create: `WordTools/Services/Table/TableCellClassifier.cs`
- Create: `WordTools/Services/Table/TableCellInspector.cs`
- Modify: `WordTools/Services/ImageInsertionBatchContext.cs`
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/Services/ImageRowPlanner.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/TableCellClassifierTests.cs`
- Test: `WordTools.Tests/TableRowSnapshotTests.cs`

**Interfaces:**
- Produces: `TableCellInspector.Inspect`、`TableRowSnapshot.Cells`、显式 `PrepareCellForReplacement`。
- Consumes: Task 1.2 的稳定目标。

- [ ] **Step 1: 写分类矩阵测试**

覆盖：Empty、PureNaPlaceholder、InlineImage、FloatingImage、Text、SeqField、OtherField、ContentControl、Bookmark、Comment、Revision、NestedTable、Merged、Unreadable。优先级固定为“不可读/合并/受保护对象 > 图片 > 字段 > 文本/N/A > 空白”。

```csharp
internal enum TableCellContentKind
{
    Empty,
    PureNaPlaceholder,
    InlineImage,
    FloatingImage,
    Text,
    Field,
    ContentControl,
    Bookmark,
    Comment,
    Revision,
    NestedTable,
    Merged,
    Unreadable
}

internal sealed class TableCellSignals
{
    public TableCellSignals(
        string normalizedText,
        bool hasInlineImage,
        bool hasFloatingImage,
        bool hasSeqField,
        bool hasOtherField,
        bool hasContentControl,
        bool hasBookmark,
        bool hasComment,
        bool hasRevision,
        bool hasNestedTable,
        bool isMerged,
        bool isUnreadable)
    {
        NormalizedText = normalizedText ?? string.Empty;
        HasInlineImage = hasInlineImage;
        HasFloatingImage = hasFloatingImage;
        HasSeqField = hasSeqField;
        HasOtherField = hasOtherField;
        HasContentControl = hasContentControl;
        HasBookmark = hasBookmark;
        HasComment = hasComment;
        HasRevision = hasRevision;
        HasNestedTable = hasNestedTable;
        IsMerged = isMerged;
        IsUnreadable = isUnreadable;
    }

    public string NormalizedText { get; }
    public bool HasInlineImage { get; }
    public bool HasFloatingImage { get; }
    public bool HasSeqField { get; }
    public bool HasOtherField { get; }
    public bool HasContentControl { get; }
    public bool HasBookmark { get; }
    public bool HasComment { get; }
    public bool HasRevision { get; }
    public bool HasNestedTable { get; }
    public bool IsMerged { get; }
    public bool IsUnreadable { get; }
}

internal sealed class TableCellSnapshot
{
    public TableCellSnapshot(int rowIndex, int columnIndex,
        TableCellContentKind kind, string normalizedText)
    {
        RowIndex = rowIndex;
        ColumnIndex = columnIndex;
        Kind = kind;
        NormalizedText = normalizedText ?? string.Empty;
    }

    public int RowIndex { get; }
    public int ColumnIndex { get; }
    public TableCellContentKind Kind { get; }
    public string NormalizedText { get; }
}

[Theory]
[InlineData("", false, false, false, TableCellContentKind.Empty)]
[InlineData("N/A", false, false, false, TableCellContentKind.PureNaPlaceholder)]
[InlineData(" N/A ", false, false, false, TableCellContentKind.PureNaPlaceholder)]
[InlineData(" n/a ", false, false, false, TableCellContentKind.Text)]
[InlineData("N/A", true, false, false, TableCellContentKind.Field)]
[InlineData("hello", false, false, false, TableCellContentKind.Text)]
public void Classify_basic_text_field_and_image_cases(string text, bool hasField,
    bool hasImage, bool unreadable, TableCellContentKind expected)
{
    var signals = TableCellSignalsFixture.Create(
        text: text,
        hasOtherField: hasField,
        hasInlineImage: hasImage,
        isUnreadable: unreadable);
    Assert.Equal(expected, TableCellClassifier.Classify(signals));
}

[Fact]
public void Classify_protected_object_before_visible_empty_text()
{
    var signals = TableCellSignalsFixture.Create(text: "", hasBookmark: true);
    Assert.Equal(TableCellContentKind.Bookmark, TableCellClassifier.Classify(signals));
}
```

`TableCellSignalsFixture.Create` 位于测试文件内，参数对应上述所有布尔信号且默认 `false`；它必须调用生产 `TableCellSignals` 的完整构造函数，避免测试绕过任何信号。

- [ ] **Step 2: 实现 N 列快照**

```csharp
internal sealed class TableRowSnapshot
{
    public TableRowSnapshot(int rowIndex, IReadOnlyList<TableCellSnapshot> cells)
    {
        RowIndex = rowIndex;
        Cells = cells ?? throw new ArgumentNullException(nameof(cells));
    }

    public int RowIndex { get; }
    public IReadOnlyList<TableCellSnapshot> Cells { get; }

    public TableCellSnapshot CellAt(int oneBasedColumn)
    {
        if (oneBasedColumn < 1 || oneBasedColumn > Cells.Count)
            throw new ArgumentOutOfRangeException(nameof(oneBasedColumn));
        return Cells[oneBasedColumn - 1];
    }
}
```

- [ ] **Step 3: 把 Inspector 约束为只读**

`TableCellInspector.Inspect` 只能读取 COM 属性并返回快照；源码中不得出现 `.Delete()`、`.Text =`、`Fields.Unlink()` 或编号清理调用。任何 COM 读取异常返回 `Unreadable`，不得返回 Empty。

- [ ] **Step 4: 改造缓存**

`ImageInsertionBatchContext` 将 `Dictionary<int, ImageRowAvailability>` 改为 `Dictionary<int, TableRowSnapshot>`。缓存键包含行号和读取列数，结构写入、图片写入、描述写入、编号写入后必须显式清空或按行失效。

- [ ] **Step 5: 分离准备动作**

`TableService.GetCellAvailability` 改为只读兼容门面。新增 `PrepareCellForReplacement(Cell cell, TableCellSnapshot snapshot, bool allowNaPlaceholder, bool allowLegacyOverwrite)`；只有已经进入最终 `BatchInsertPlan` 的格子才能调用。

- [ ] **Step 6: 运行测试并扫描副作用**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~TableCellClassifierTests|FullyQualifiedName~TableRowSnapshotTests"
rg -n "Delete\(|\.Text\s*=|Unlink\(" WordTools/Services/Table/TableCellInspector.cs
```

Expected: 测试 PASS；第二条命令 0 命中。

- [ ] **Step 7: 全量测试与提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
git add WordTools/Services/Table WordTools/Services/ImageInsertionBatchContext.cs WordTools/Services/TableService.cs WordTools/Services/ImageRowPlanner.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/TableCellClassifierTests.cs WordTools.Tests/TableRowSnapshotTests.cs
git commit -m "refactor: make table inspection read-only and column-aware"
```

### Task 1.4：建立纯放置计划器

**Files:**
- Create: `WordTools/Services/BatchInsert/Planning/BatchInsertPlan.cs`
- Create: `WordTools/Services/BatchInsert/Planning/PlannedImagePlacement.cs`
- Create: `WordTools/Services/BatchInsert/Planning/PlannedRowInsertion.cs`
- Create: `WordTools/Services/BatchInsert/Planning/PlannedCellWrite.cs`
- Create: `WordTools/Services/BatchInsert/Planning/PlannedTableMutation.cs`
- Create: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanResult.cs`
- Create: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertPlannerTests.cs`

**Interfaces:**
- Produces: `BatchInsertPlanner.CreatePlan(...)`，成功时包含所有结构和内容动作，失败时只包含拒绝原因。
- Consumes: `BatchInsertRequest`、`BatchInsertTargetIdentity`、`IReadOnlyList<TableRowSnapshot>`。

- [ ] **Step 1: 定义计划数据**

```csharp
internal sealed class BatchInsertPlan
{
    public IReadOnlyList<PlannedRowInsertion> RowInsertions { get; }
    public IReadOnlyList<PlannedImagePlacement> Images { get; }
    public IReadOnlyList<PlannedCellWrite> Descriptions { get; }
    public IReadOnlyList<PlannedCellWrite> Numberings { get; }
    public IReadOnlyList<PlannedCellWrite> NaWrites { get; }
    public IReadOnlyList<PlannedTableMutation> TableMutations { get; }
    public int RequiredColumnCount { get; }
    public bool RequiresColumnExpansion { get; }
}

internal sealed class BatchInsertPlanResult
{
    public bool IsSuccess { get; }
    public string RejectionCode { get; }
    public string Message { get; }
    public BatchInsertPlan Plan { get; }
}
```

所有集合在构造时复制并只读暴露。

- [ ] **Step 2: 写普通模式矩阵测试**

对 `ImagesPerRow=1..4` 和文件数 `0..9` 验证：图片坐标、分组末行余数、N/A 坐标、描述行数量和标题行合并宽度。每行 1 张时 `NaWrites` 必须为空。

- [ ] **Step 3: 写接续模式矩阵测试**

覆盖起始列 `1..4`、Empty/N/A、首行剩余容量、仍有剩余文件、已有下游行。断言：

```csharp
Assert.Empty(result.Plan.NaWrites);
Assert.DoesNotContain(result.Plan.Images, x => x.RowIndex == startRow && x.ColumnIndex < startColumn);
Assert.All(result.Plan.RowInsertions, x => Assert.Equal(originalDownstreamRow, x.BeforeRowIndex));
```

- [ ] **Step 4: 写拒绝矩阵测试**

拒绝图片、普通文本、字段、书签、内容控件、批注、修订、嵌套表、合并格、Unreadable、Folder + continuation、起始列超出 `ImagesPerRow`。失败结果的所有动作集合必须为空。

- [ ] **Step 5: 实现纯算法**

计划器不得引用 `Microsoft.Office.Interop.Word`、WinForms、`TableService`、`ImageService` 或全局配置。普通模式和接续模式使用独立私有策略，不在同一循环中散布模式判断。

计划必须显式包含当前生命周期中的全部隐式写操作：调整列数、固定列宽、清除编号、预分配行、创建标题行、插入图片/描述/编号和写入 N/A。文件有效性检查必须在创建计划前完成；无有效文件时不得产生任何写动作。接续目标行必须被识别为已有图片行，或从第 1 列开始的完整空白图片行；描述行、标题行和无法识别行直接拒绝。

- [ ] **Step 6: 验证纯度和提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertPlannerTests
rg -n "Microsoft\.Office|System\.Windows\.Forms|TableService|ImageService|ConfigService" WordTools/Services/BatchInsert/Planning
```

Expected: 测试 PASS；纯度扫描 0 命中。

```powershell
git add WordTools/Services/BatchInsert/Planning WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertPlannerTests.cs
git commit -m "refactor: plan batch image placement before Word writes"
```

### Task 1.5：建立表格结构服务和结构化结果

**Files:**
- Create: `WordTools/Services/Table/TableStructureChangeResult.cs`
- Create: `WordTools/Services/Table/TableStructureService.cs`
- Create: `WordTools/Services/Table/TableRowFormatSnapshot.cs`
- Create: `WordTools/Services/Table/TableRowFormatService.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs`
- Create: `WordTools/Services/Abstractions/IBatchInsertRiskConfirmationService.cs`
- Modify: `WordTools/Services/InsertPhotosExecutionServices.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/TableStructurePolicyTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`

**Interfaces:**
- Produces: `TryEnsureColumns`、`TryInsertRowsBefore`、`TableStructureChangeResult`。
- Consumes: Task 0.3 闸门结论和 Task 1.4 的结构动作。

- [ ] **Step 1: 定义结果契约**

```csharp
internal sealed class TableStructureChangeResult
{
    public bool IsSuccess { get; }
    public bool Changed { get; }
    public string Code { get; }
    public string Message { get; }
    public int BeforeColumnCount { get; }
    public int AfterColumnCount { get; }
}
```

固定错误码：`COLUMN_DELETE_FORBIDDEN`、`COLUMN_COUNT_MISMATCH`、`COMPLEX_STRUCTURE`、`COLUMN_ADD_FAILED`、`POSTCONDITION_FAILED`、`ROW_INSERT_FAILED`、`ROLLBACK_FAILED`。

- [ ] **Step 2: 写策略测试**

```csharp
[Fact]
public void More_columns_than_requested_is_rejected_not_deleted()
{
    var result = TableStructurePolicy.Evaluate(4, 2, autoExpansionValidated: true, complex: false);
    Assert.False(result.IsSuccess);
    Assert.Equal("COLUMN_DELETE_FORBIDDEN", result.Code);
}

[Fact]
public void Fewer_columns_are_rejected_when_gate_not_validated()
{
    var result = TableStructurePolicy.Evaluate(2, 4, autoExpansionValidated: false, complex: false);
    Assert.Equal("COLUMN_COUNT_MISMATCH", result.Code);
}
```

- [ ] **Step 3: 实现严格分支**

若 Task 0.3 不是全 PASS，`TryEnsureColumns` 只允许实际列数等于目标列数；小于或大于均拒绝，绝不调用 `Columns.Add` 或 `Columns.Delete`。

- [ ] **Step 4: 实现闸门通过分支**

仅当 Task 0.3 全 PASS 时实现逐步加列。每次加列后读取实际列数；最终必须严格等于目标数。任一步异常或后置条件失败交给 Task 1.6 恢复，并返回失败结果。代码中不得存在列删除调用。

`BatchInsertPlan` 根据加列和插行数量生成 `BatchInsertRiskSummary`。Coordinator 在首次写入前调用 `IBatchInsertRiskConfirmationService.Confirm(BatchInsertRiskSummary summary)`；服务缺失或返回 false 时一律拒绝并保持文档不变。Phase 1 的 headless 测试显式注入接受/拒绝替身；真实用户确认对话框由 Task 3.1 实现。

- [ ] **Step 5: 实现中间插行**

`TryInsertRowsBefore` 只接受计划器给出的 `beforeRowIndex` 和数量；插入前拒绝含书签、内容控件、批注、修订、嵌套表、浮动对象锚点或复杂合并的受影响边界。插入后复核行数增量和原下游指纹的相对顺序。

- [ ] **Step 6: 实现显式行格式模板**

新图片行使用接续起始图片行的 `TableRowFormatSnapshot`；兼容描述行存在时，新描述行使用该描述行快照；不存在兼容描述行但本次需要描述时，使用普通模式默认描述样式。只复制行高、单元格边距、边框、底纹和段落对齐等允许属性；不得复制文本、图片、域、书签、内容控件、批注、修订或嵌套表。接续路径不得调用 `SetTableFixedColumnWidth`，并在执行后复核列宽、AutoFit 和整表宽度策略与执行前相同。

- [ ] **Step 7: 用生产服务路径复验结构能力**

独立 `TableStructureGateE2E` 只能证明 Word COM 技术路线，不能证明生产服务已经正确接线。必须在 `BatchInsertE2E` 中调用实际 `TableStructureService`、`TableRowFormatService` 和恢复适配器，复跑自动加列、中间插行、格式模板、宽度不变及注入失败恢复；生产路径任一结果与 Phase 0 能力声明不一致时，相关能力按失败处理。

- [ ] **Step 8: 扫描破坏性调用并提交**

```powershell
rg -n "Columns\[[^]]+\]\.Delete|Columns\.Delete" WordTools/Services/Table WordTools/Services/BatchInsert
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~TableStructurePolicyTests
```

Expected: 删除列调用 0 命中；测试 PASS。

```powershell
git add WordTools/Services/Table/TableStructureChangeResult.cs WordTools/Services/Table/TableStructureService.cs WordTools/Services/Table/TableRowFormatSnapshot.cs WordTools/Services/Table/TableRowFormatService.cs WordTools/Services/BatchInsert/BatchInsertRiskSummary.cs WordTools/Services/Abstractions/IBatchInsertRiskConfirmationService.cs WordTools/Services/InsertPhotosExecutionServices.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/TableService.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/TableStructurePolicyTests.cs automation/dotnet/BatchInsertE2E/Program.cs
git commit -m "refactor: make Word table structure changes fail closed"
```

### Task 1.6：建立批量操作恢复边界

**Files:**
- Create: `WordTools/Services/Abstractions/IOperationRecoveryContext.cs`
- Create: `WordTools/Services/Adapters/WordOperationRecoveryContext.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertRecoverySession.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContext.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/BatchInsertRecoverySessionTests.cs`

**Interfaces:**
- Produces: `BatchInsertRecoveryMode`、`TryBegin`、`TryCommit`、`TryRollback`，记录名固定为 `WordTools 批量插图`。
- Consumes: `WordUndoScope` 的现有启动/结束能力和 Word `Application.Undo()`。

- [ ] **Step 1: 写状态机测试**

覆盖：接续开始失败时不执行写入；接续异常和取消各触发一次回滚；普通结构调整开始失败时不写结构；普通列数匹配路径不强制创建恢复会话；回滚失败返回 `ROLLBACK_FAILED`；Dispose 不重复结束记录。

```csharp
[Fact]
public void Continuation_cancellation_rolls_back_entire_operation()
{
    var fake = new FakeRecoveryContext();
    var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.Required);
    Assert.True(session.TryBegin(out _));
    Assert.True(session.TryComplete(cancelled: true, failed: false, out _));
    Assert.Equal(0, fake.CommitCount);
    Assert.Equal(1, fake.RollbackCount);
}

[Fact]
public void Matching_column_normal_mode_does_not_require_operation_scope()
{
    var fake = new FakeRecoveryContext { StartSucceeds = false };
    var session = new BatchInsertRecoverySession(fake, BatchInsertRecoveryMode.NotRequired);
    Assert.True(session.TryBegin(out _));
    Assert.Equal(0, fake.StartCount);
}
```

- [ ] **Step 2: 实现恢复适配器**

`WordOperationRecoveryContext.TryRollback` 必须：仅在自定义记录已成功开始且本次至少发生一次写入时结束当前记录并调用一次 `Application.Undo()`；否则不得触碰用户原有 Undo 栈。所有异常返回明确错误，不得吞掉。Required 模式开始失败时 Coordinator 在首次写入前终止。

- [ ] **Step 3: 接入 Coordinator**

顺序固定为：目标复核 → 文件校验 → 请求/结构预检 → 完整计划 → 风险确认 → 按策略开始 RecoverySession → 执行计划内结构动作 → 执行计划内内容动作 → Commit。接续模式异常、图片插入返回 false 或用户取消均调用 Rollback。普通模式只有计划包含结构调整时使用 Required；列数已匹配时使用 NotRequired，单文件失败仍由 Executor 记录后继续。当前提前发生的列调整、固定列宽、编号清理和行预分配必须移入上述顺序，禁止在计划或恢复会话之前修改文档。

- [ ] **Step 4: 测试与提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertRecoverySessionTests
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
git add WordTools/Services/Abstractions/IOperationRecoveryContext.cs WordTools/Services/Adapters/WordOperationRecoveryContext.cs WordTools/Services/BatchInsert/BatchInsertRecoverySession.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/BatchInsert/BatchInsertContext.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/BatchInsertRecoverySessionTests.cs
git commit -m "refactor: add recoverable batch insert operation scope"
```

---

## Phase 2 — 增量实现功能

### Task 2.1：普通模式 N 列执行

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertContext.cs`
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/Services/ImageService.cs`
- Test: `WordTools.Tests/BatchInsertPlannerTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`
- E2E: `automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs`

**Interfaces:**
- Consumes: `BatchInsertPlan`，Executor 不再自行搜索下一可覆盖行。
- Produces: 普通 Folder/Selected Files 的 1–4 列执行。

- [ ] **Step 1: 删除执行器固定两列决策**

替换 `AdjustTableColumns(tbl, 2)`、`imagesPlacedInCurrentRow == 2`、`colIndex = ... ? 1 : 2`、固定第 2 列 N/A 和固定 2 列预分配。所有坐标来自计划对象或 `Options.ImagesPerRow`。

- [ ] **Step 2: 保留普通模式兼容策略**

普通模式的历史覆盖行为必须显式标为 `LegacyReplaceExisting`，并继续生成覆盖警告；不得让接续模式复用该策略。

- [ ] **Step 3: 实现 N/A 动作**

只执行 `plan.NaWrites`。写入前用 Inspector 重新确认 Empty；状态变化则整次写入失败并由 RecoverySession 按模式处理。每行 1 张时不得调用 N/A 写入。

- [ ] **Step 4: 增加普通模式 E2E 矩阵**

新增 `AC-NCOL-1` 至 `AC-NCOL-4`，每个列数覆盖整行和一个非零余数；Folder 模式另覆盖两个分组标题及每组末行 N/A。

- [ ] **Step 5: 验证**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
```

Expected: 单测全绿；生产构建 0 error。

- [ ] **Step 6: 提交**

```powershell
git add WordTools/Services/BatchInsert/BatchInsertExecutor.cs WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs WordTools/Services/BatchInsert/BatchInsertContext.cs WordTools/Services/TableService.cs WordTools/Services/ImageService.cs WordTools.Tests/BatchInsertPlannerTests.cs automation/dotnet/BatchInsertE2E/Program.cs automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs
git commit -m "feat: support one to four images per row"
```

### Task 2.2：实现接续首行与中间插行

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`
- Modify: `WordTools/Services/Table/TableStructureService.cs`
- Test: `WordTools.Tests/BatchInsertPlannerTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`
- E2E: `automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs`

**Interfaces:**
- Consumes: `ContinueFromCursor=true`、起始行列、纯计划和 RecoverySession。
- Produces: 从当前 Empty/N/A 单元格接续，不覆盖前置或下游内容。

- [ ] **Step 1: 写接续失败测试**

起始格为图片、普通文本、含域 N/A、含图片 N/A、书签、内容控件、批注、修订、嵌套表、合并格和 Unreadable 时均返回具体拒绝码，且计划动作为空。

- [ ] **Step 2: 实现首行目标准备**

只允许清理本次计划中的 PureNaPlaceholder；Empty 不清理；其他类型即使在计划后发生状态漂移也拒绝。不得自动跳格。

- [ ] **Step 3: 实现下游前插行**

首行容量耗尽后，先一次性执行全部计划行插入，再按 Task 1.5 的图片行/描述行格式模板应用允许属性，重新解析新行坐标并复核下游指纹，最后插图。禁止在逐图片循环中临时 `Rows.Add()` 到表尾；下游紧邻标题行时也不得继承标题格式。

- [ ] **Step 4: 实现错误与取消语义**

结构异常、图片插入返回 false、内容异常或用户取消：接续模式全部 Rollback 到执行前。普通模式取消仍在文件边界停止并保留成功项。结果摘要记录 `cancelled`、`rollback_attempted`、`rollback_succeeded`。

- [ ] **Step 5: 增加 E2E**

覆盖起始列 1/2/3/4、纯 N/A、首行后仍需 1/2 个新图片行、下游图片/描述/标题、标题紧邻插入点、原 AutoFit/列宽保持、注入结构失败、注入 AddPicture 失败和用户取消。失败与取消后必须恢复原 N/A、原下游内容和原格式指纹。

- [ ] **Step 6: 验证和提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~BatchInsertPlannerTests
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
git add WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/BatchInsert/BatchInsertExecutor.cs WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs WordTools/Services/Table/TableStructureService.cs WordTools.Tests/BatchInsertPlannerTests.cs automation/dotnet/BatchInsertE2E/Program.cs automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs
git commit -m "feat: continue image insertion from selected table cell"
```

### Task 2.3：定向描述和编号写入

**Files:**
- Modify: `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs`
- Modify: `WordTools/Services/TableService.cs`
- Modify: `WordTools/Services/Numbering/NumberingScanService.cs`
- Test: `WordTools.Tests/BatchInsertPlannerTests.cs`
- Test: `WordTools.Tests/NumberingSequenceCursorTests.cs`
- E2E: `automation/dotnet/BatchInsertE2E/Program.cs`

**Interfaces:**
- Produces: 基于“列号 → 内容”的描述和编号动作。
- Consumes: 计划器产生的新增图片坐标。

- [ ] **Step 1: 把紧凑数组改成列映射**

```csharp
internal sealed class PlannedCellWrite
{
    public int RowIndex { get; }
    public int ColumnIndex { get; }
    public string Value { get; }
    public PlannedCellWriteKind Kind { get; }
}
```

接续首行只产生起始列及其右侧实际新增图片对应的描述/编号动作。

- [ ] **Step 2: 起始编号优先读取同一行前置列**

先扫描同一图片行对应描述行的第 1 至 `startColumn-1` 列最后有效编号，再向前扫描历史描述行；找不到时使用 1。扫描列数必须使用 `ImagesPerRow`，不得默认为 2。

- [ ] **Step 3: 覆盖文本编号与原生 SEQ**

单元测试覆盖 2/3/4 列接续、编号在前/后和 Native SEQ；E2E 验证前置描述和编号指纹完全不变。

- [ ] **Step 4: 验证和提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~NumberingSequenceCursorTests"
git add WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs WordTools/Services/BatchInsert/BatchInsertExecutorHelpers.cs WordTools/Services/TableService.cs WordTools/Services/Numbering/NumberingScanService.cs WordTools.Tests/BatchInsertPlannerTests.cs WordTools.Tests/NumberingSequenceCursorTests.cs automation/dotnet/BatchInsertE2E/Program.cs
git commit -m "feat: target descriptions and numbering by image column"
```

### Task 2.4：验证编号刷新兼容并条件化拆分 E1

**Files:**
- Test: `WordTools.Tests/NumberingRefreshPartialRowPolicyTests.cs`
- E2E: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- E2E: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Conditional modify: `WordTools/Services/Numbering/NumberingRefreshPipeline.cs`
- Conditional create: `WordTools/Services/Numbering/NumberingRefreshPlan.cs`
- Conditional create: `WordTools/Services/Numbering/NumberingRefreshPlanner.cs`
- Conditional modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

**Interfaces:**
- Produces: 独立刷新编号对 1–4 列和部分描述行的明确策略。
- Consumes: N 列表格和接续产生的部分描述行。

- [ ] **Step 1: 写部分行策略测试**

规则固定为：只有实际存在新增图片/描述的格子参与编号；缺失图片对应的描述格不补写编号；光标前的编号不修改。

- [ ] **Step 2: 增加真实 Word 用例**

覆盖 1–4 列完整行、首行从第 2/3/4 列开始的部分描述行、文本编号、SEQ 编号、标题合并行和从表格中间刷新。

- [ ] **Step 3: 执行条件分支**

如果现有 `NumberingRefreshPipeline` 全部通过，则不拆分该文件，只提交测试证据。

如果任一部分行用例失败，则先创建纯 `NumberingRefreshPlanner`，让它根据图片/描述快照返回待更新的行列坐标，再让现有 Pipeline 只执行该计划；不得在本任务重写清除、格式分类或 SEQ 写入服务。

- [ ] **Step 4: 验证**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter FullyQualifiedName~NumberingRefreshPartialRowPolicyTests
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation\dotnet\NumberingRefreshE2E\NumberingRefreshE2E.csproj /t:Rebuild /p:Configuration=Release /p:Platform=x64 /v:minimal
```

Expected: 单测和真实 Word编号用例均 PASS；失败时不得把“完整拆分巨型方法”作为无证据修复。

- [ ] **Step 5: 提交**

若现有 Pipeline 直接通过：

```powershell
git add WordTools.Tests/NumberingRefreshPartialRowPolicyTests.cs WordTools.Tests/WordTools.Tests.csproj automation/dotnet/NumberingRefreshE2E
git commit -m "test: lock numbering refresh behavior for partial N-column rows"
```

若 Planner 分支触发：

```powershell
git add WordTools.Tests/NumberingRefreshPartialRowPolicyTests.cs WordTools.Tests/WordTools.Tests.csproj automation/dotnet/NumberingRefreshE2E WordTools/Services/Numbering/NumberingRefreshPipeline.cs WordTools/Services/Numbering/NumberingRefreshPlan.cs WordTools/Services/Numbering/NumberingRefreshPlanner.cs WordTools/WordTools.csproj
git commit -m "refactor: plan numbering refresh for partial N-column rows"
```

---

## Phase 3 — UI、配置与自动化收口

### Task 3.1：增加每行数量与接续 UI

**Files:**
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
- Modify: `WordTools/Forms/InsertPhotosRequest.cs`
- Create: `WordTools/Forms/BatchInsertRiskConfirmationDialog.cs`
- Create: `WordTools/Services/InsertPhotosLayoutUiState.cs`
- Create: `WordTools/Services/BatchInsertRiskConfirmationState.cs`
- Create: `WordTools/Services/Adapters/BatchInsertRiskConfirmationDialogAdapter.cs`
- Modify: `WordTools/Services/ConfigService.cs`
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs`
- Modify: `WordTools/Services/InsertPhotosExecutionServices.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationFormPreset.cs`
- Modify: `WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Test: `WordTools.Tests/InsertPhotosLayoutUiStateTests.cs`
- Test: `WordTools.Tests/BatchInsertRiskConfirmationStateTests.cs`
- Test: `WordTools.Tests/ConfigServiceImagesPerRowTests.cs`

**Interfaces:**
- Produces: `ImagesPerRow` UI 值和 `ContinueFromCursor` 本次值。
- Consumes: `BatchInsertOptions`。

- [ ] **Step 1: 写 UI 状态测试**

```csharp
[Theory]
[InlineData(false, true, false)]
[InlineData(true, false, true)]
public void Continue_mode_disables_folder_action_and_shows_hint(
    bool enabled, bool folderEnabled, bool hintVisible)
{
    var state = InsertPhotosLayoutUiState.Create(enabled);
    Assert.Equal(folderEnabled, state.InsertFolderEnabled);
    Assert.Equal(hintVisible, state.ContinueHintVisible);
}
```

- [ ] **Step 2: 增加轻量控件**

使用 `NumericUpDown numImagesPerRow`，`Minimum=1`、`Maximum=4`、默认从配置读取；增加 `CheckBox chkContinueFromCursor` 和常驻行内提示 Label：

```text
请先确认光标位置
图片会从光标所在的空白格或 N/A 格开始。当前行放不下时，插件可能会在这里插入新行。本次不会自动补 N/A；遇到合并单元格等复杂情况会停止，不会强行写入。中途取消会撤销本次接续。
```

不开启模态 CheckedChanged 提示。该提示使用警示图标、主题高对比色和足够留白，但不使用闪烁、纯红底或技术术语。接续开启时禁用“插入文件夹”并提供 ToolTip。新控件设置 Name、AccessibleName、TabIndex，并保持现有动态收放布局。

- [ ] **Step 3: 实现高风险确认和 3 秒前台倒计时**

只有 `BatchInsertPlan.RowInsertions.Count > 0` 或 `RequiresColumnExpansion=true` 时显示确认。`BatchInsertRiskSummary` 必须携带执行模式，弹窗不得把普通模式描述成接续模式。接续模式正文使用已确认文案和实际计划数据：

```text
这次操作会调整表格

将从第 {行} 行、第 {列} 格开始插入 {图片数} 张图片。
插件将新增 {图片行数} 个图片行和 {描述行数} 个描述行。
{需要加列时：表格将从 {原列数} 列增加到 {目标列数} 列。}

原有内容不会被覆盖。执行失败或中途取消时，会撤销本次接续。如果无法保证安全撤销，插件不会开始操作。
```

普通模式因自动加列触发确认时，标题和结构数量保持一致，但结尾改为：

```text
原有图片或文字仍按当前普通插图规则处理。中途取消时，会保留已经插入成功的图片。如果无法安全调整表格，插件不会开始操作。
```

普通模式不得显示“原有内容不会被覆盖”或“撤销本次接续”，避免与既有覆盖和取消语义冲突。

主按钮依次显示 `请阅读以上说明（3）`、`请阅读以上说明（2）`、`请阅读以上说明（1）`、`确认并开始`；次按钮为 `返回检查`。倒计时期间主按钮禁用，次按钮始终可用。窗口 Deactivate 时暂停累计，Activate 后继续；只有累计前台激活时间达到 3 秒才能确认。

`BatchInsertRiskConfirmationState.AdvanceFocusedTime(TimeSpan elapsed)` 是纯状态机，Form 的短周期 Timer 只在窗口激活时调用；测试通过推进虚拟 elapsed 验证，不使用真实 Sleep。屏幕阅读器读取标题、正文和主按钮状态变化。

- [ ] **Step 4: 写倒计时和触发条件测试**

```csharp
[Fact]
public void Confirm_stays_disabled_before_three_focused_seconds()
{
    var state = new BatchInsertRiskConfirmationState(TimeSpan.FromSeconds(3));
    state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(2999));
    Assert.False(state.CanConfirm);
    state.AdvanceFocusedTime(TimeSpan.FromMilliseconds(1));
    Assert.True(state.CanConfirm);
}

[Fact]
public void Current_row_only_plan_does_not_require_second_confirmation()
{
    Assert.False(BatchInsertRiskConfirmationState.RequiresConfirmation(
        insertedRowCount: 0, addedColumnCount: 0));
}
```

- [ ] **Step 5: 配置只持久化列数**

`ConfigService.GetImagesPerRow()` 缺失或非法值返回 2；`SaveImagesPerRow(int)` 只接受 1–4。不得保存 `ContinueFromCursor`。

- [ ] **Step 6: 自动化预设同步**

`InsertPhotosAutomationFormPreset` 增加：

```csharp
public int ImagesPerRow { get; set; } = 2;
public bool ContinueFromCursor { get; set; }
```

UI peek 和 RequestBuilder 必须输出同值。

- [ ] **Step 7: 验证 DPI、键盘和可访问性路径**

手工检查 100%、125%、150%、200% DPI；Tab 顺序依次经过数量、接续、描述、编号、操作按钮；高对比度下提示可读。确认框失去焦点超过 3 秒后返回，主按钮仍不得提前启用；屏幕阅读器能够读出风险正文和倒计时后的可用状态。

- [ ] **Step 8: 测试和提交**

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore --filter "FullyQualifiedName~InsertPhotosLayoutUiStateTests|FullyQualifiedName~BatchInsertRiskConfirmationStateTests|FullyQualifiedName~ConfigServiceImagesPerRowTests|FullyQualifiedName~InsertPhotosAutomation"
git add WordTools/Forms/InsertPhotosForm.cs WordTools/Forms/InsertPhotosRequest.cs WordTools/Forms/BatchInsertRiskConfirmationDialog.cs WordTools/Services/InsertPhotosLayoutUiState.cs WordTools/Services/BatchInsertRiskConfirmationState.cs WordTools/Services/Adapters/BatchInsertRiskConfirmationDialogAdapter.cs WordTools/Services/ConfigService.cs WordTools/Services/InsertPhotosOrchestrator.cs WordTools/Services/InsertPhotosExecutionServices.cs WordTools/Services/InsertPhotosAutomationFormPreset.cs WordTools/Services/InsertPhotosAutomationRequestBuilder.cs WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj WordTools.Tests/InsertPhotosLayoutUiStateTests.cs WordTools.Tests/BatchInsertRiskConfirmationStateTests.cs WordTools.Tests/ConfigServiceImagesPerRowTests.cs
git commit -m "feat: add image row count and continuation controls"
```

### Task 3.2：扩展 headless、FlaUI 和结果收据

**Files:**
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/UiCasePlan.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/Program.cs`
- Modify: `automation/dotnet/BatchInsertUIE2E/DocumentAnalyzer.cs`
- Modify: `automation/ps/Matrix.BatchInsert.ps1`
- Modify: `automation/ps/Matrix.BatchInsertUI.ps1`
- Modify: `automation/lib/expectations.py`
- Modify: `automation/tests/test_batch_insert_expectations.py`
- Modify: `automation/tests/test_batch_insert_ui_expectations.py`

**Interfaces:**
- Produces: 可审计的 N 列与接续结果字段。
- Consumes: UI preset、生产请求和文档分析器。

- [ ] **Step 1: 先写期望层失败测试**

要求每份结果包含：

```text
images_per_row
continue_from_cursor
target_row
target_column
target_validation
replaced_na_count
inserted_row_count
structure_preflight
column_policy
rollback_attempted
rollback_succeeded
    execution_mode
    risk_confirmation_required
    risk_confirm_enabled_before_3s
    risk_confirm_enabled_after_3s
    risk_confirm_elapsed_ms
    risk_confirm_focus_pause_verified
```

- [ ] **Step 2: 动态分析尾部格**

删除 `last_image_row_col2_text` 的固定两列断言；DocumentAnalyzer 返回最后图片行 `1..ImagesPerRow` 全部单元格的文本、图片数和字段数。

- [ ] **Step 3: 增加 UI 场景**

至少包含：4 列普通模式、3 列余数/N/A、从第 3 列 N/A 接续、接续禁用文件夹按钮、无效起始格拒绝、普通模式取消后保留已成功项目、接续取消后整次恢复，以及需要插行/加列时的风险确认倒计时。

真实 `-Direct false` FlaUI 必须先确认主按钮处于禁用状态，尝试在累计前台时间未满 3 秒时继续并证明无法触发执行，再等待控件 `IsEnabled=true` 后点击；不得用固定 `Sleep(3000)` 代替状态等待。另需让确认框失焦超过 3 秒再返回，证明失焦时间未计入 `risk_confirm_elapsed_ms`。Headless/direct 测试可通过显式替身跳过视觉等待，但必须记录 `execution_mode`，不得冒充真实用户路径。

- [ ] **Step 4: 执行期望层测试**

```powershell
python -m pytest automation/tests/test_batch_insert_expectations.py automation/tests/test_batch_insert_ui_expectations.py -q
```

Expected: PASS；pytest 缓存权限警告可记录，但退出码必须为 0。

- [ ] **Step 5: 提交**

```powershell
git add automation/dotnet/BatchInsertE2E automation/dotnet/BatchInsertUIE2E automation/ps/Matrix.BatchInsert.ps1 automation/ps/Matrix.BatchInsertUI.ps1 automation/lib/expectations.py automation/tests/test_batch_insert_expectations.py automation/tests/test_batch_insert_ui_expectations.py
git commit -m "test: cover N-column and continuation insertion paths"
```

---

## Phase 4 — 分层验收与发布判定

### Task 4.1：完整自动化和生产构建

**Files:**
- Modify only if evidence changes: `docs/specs/insert-photos-per-row-and-continue-feasibility.md`
- Create: `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`

**Interfaces:**
- Consumes: Phase 0–3 全部提交。
- Produces: 明确 PASS/FAIL/BLOCKED 的验收收据。

- [x] **Step 1: 单元测试**

  证据（2026-09-16 同 SHA 复核，提交 `f964992`、文档提交 `5b19e34`）：
  `dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore`
  → **442 passed / 0 failed / 0 skipped**，退出码 0（未复制旧的 174 / 403 数字）。
  报告：`reports/insert-photos-remediation-receipt.md` §1。

  ```powershell
  dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release --no-restore
  ```

- [x] **Step 2: 生产项目构建**

  证据（同 SHA）：`MSBuild WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal`
  → 0 error，产物 `WordTools\bin\Release\WordTools.dll`，
  DLL SHA-256 `6b5dd1b337a93fb77acb813fec923d9e5d29226f2eb2f5c1ebbfa073706a6cbc`。

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
  ```

- [x] **Step 3: 构建相关 E2E 工程**

  证据（同 SHA）：`TableStructureGateE2E`、`BatchInsertE2E`、`BatchInsertUIE2E` 三个工程
  `/t:Rebuild /p:Configuration=Release` 均 0 error、退出码 0。
  **有意偏离本步骤的命令**：**不传** `/p:Platform=x64`——x64 会把产物写到 `bin\x64\Release\net48\`，
  而 `Matrix.*.ps1` 只消费 `bin\Release\net48\`，会运行过期 exe 并产生假 PASS
  （该陷阱已在修复计划 Task 3.2 中记录）。`NumberingRefreshE2E` 本轮未重建（未改动相关源码）。

  ```powershell
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation\dotnet\TableStructureGateE2E\TableStructureGateE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation\dotnet\BatchInsertE2E\BatchInsertE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  & 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' automation\dotnet\BatchInsertUIE2E\BatchInsertUIE2E.csproj /t:Rebuild /p:Configuration=Release /v:minimal
  ```

- [x] **Step 4: 真实 Word headless**

  证据（同 SHA，Word 16.0）：`& automation\ps\Invoke-TableStructureGate.ps1` → 退出码 0，
  `reports/table-structure-gate-summary.json` 9/9 `status=PASS`，
  `auto_column_expansion_validated=true`、`continuation_recovery_validated=true`；
  `python -m pytest automation/tests/test_batch_insert_e2e.py --e2e-tier standard -q -m integration`
  → 45 用例矩阵 1 passed、退出码 0。
  **旧的 `column_policy=strict-match` 表述已作废**：当前该字段由生产审计产出，
  取值为 `exact-match` / `expand-with-confirmation` / `expand-declined` / `reject-no-delete` / `reject-strict-mismatch`，
  且扩列已在真实 Word 三路径（接受/拒绝/注入失败）中验证通过。

  ```powershell
  & automation\ps\Invoke-TableStructureGate.ps1
  & automation\ps\Matrix.BatchInsert.ps1
  ```

- [x] **Step 5: 真实 FlaUI**

  证据（同 SHA）：`& automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds "AC-UI-B03;AC-UI-B05;AC-UI-CONT-2;AC-UI-COLUMN-EXPAND" -Direct false -SkipBuild`
  → 退出码 0、4/4 PASS，全部 `execution_mode=flaui`。
  风险确认用例证据：`risk_confirm_enabled_before_3s=false`、
  `risk_confirm_premature_blocked=true`（未满 3 秒无法触发）、
  `risk_confirm_enabled_after_wait=true`、`risk_confirm_elapsed_ms≈4279/8005`；
  失焦暂停由 `AC-UI-CONT-2` 的 `risk_confirm_blur_ms=4004` 与
  `risk_confirm_enabled_while_blurred=false` 证明（字段名与计划措辞不同，语义等价）。
  `AC-UI-COLUMN-EXPAND` 另证明确认框正文「表格将从 2 列增加到 4 列。」与执行后 **2→4**。
  **注：** 完整 FlaUI 矩阵（全部 `AC-UI-*`）未运行，属 `NOT RUN`，见收据 §5。

  ```powershell
  & automation\ps\Matrix.BatchInsertUI.ps1 -Direct false
  ```

- [x] **Step 6: 性能对比**

  证据（同 SHA）：`reports/perf-ab-remediation-2col-4col-expand.csv`（3 场景 × 3 次），
  中位数：匹配 2 列 `total_seconds=0.807` / `insert_images_ms=568`；匹配 4 列 `0.784` / `480`；
  确认后扩列 `0.634` / `433`。硬性条件：`add_picture_count` 9 次全为 4（= 图片数）；
  `cell_availability_count` 9 次全为 0（无额外全表扫描；旧实现为 8）；
  仅扩列运行出现 `column_add_count=2`（= 计划列增量）。未使用 `compare-benchmark.ps1` 的历史基线。

- [x] **Step 7: 写验收收据**

  证据：`reports/insert-photos-remediation-receipt.md`（含 SHA、DLL/E2E 指纹、Word 版本、命令、
  退出码、测试数量、报告文件、列策略、失败/阻塞项、性能中位数与回滚证据），
  并同步更新 `docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md`（§2.0a–§2.0d + §1 总体表重写）。
  未运行的门禁（人工无障碍、完整 FlaUI 矩阵）明确记为 `BLOCKED` / `NOT RUN`，未写「完成」。

- [ ] **Step 8: 更新规格状态**

  **有意不勾选**：本步骤的条件是「所有必需门禁 PASS 后改为 IMPLEMENTED AND VERIFIED」，
  而人工无障碍四项（DPI / Tab / 高对比度 / 屏幕阅读器）**未运行**，条件不成立。
  已按条件的反面执行：`docs/specs/insert-photos-per-row-and-continue-feasibility.md`
  更新为带勾选清单的**明确非发布状态**（6 项已满足、1 项未满足），未写 `IMPLEMENTED AND VERIFIED`。
  待人工验收完成后，本步骤才具备勾选条件。

- [x] **Step 9: 提交收据**

  证据：本次文档提交与修复计划 Task 4.1 的最终提交（见修复计划台账 Task 4.1 Step 4）。
  原始命令中的提交信息保留为历史文本；实际提交信息为
  `docs: reconcile batch insertion release status`。

  ```powershell
  git add docs/specs/insert-photos-per-row-and-continue-feasibility.md docs/superpowers/plans/2026-09-15-insert-photos-acceptance-receipt.md
  git commit -m "docs: record N-column continuation acceptance evidence"
  ```

---

## 5. 阶段退出条件

| 阶段 | 必须满足 | 未满足时 |
|---|---|---|
| Phase 0 | 重叠工作区修改归属明确；恢复语义写入规格；真实 Word 结构闸门有结论 | `BLOCKED`；不得进入生产功能实现 |
| Phase 1 | 单一请求、稳定目标、只读 N 列状态、纯计划、结构化变更、恢复会话全部有测试 | 回退当前任务提交，不带病进入功能层 |
| Phase 2 | 普通 1–4 列、接续、中间插行、描述/编号和刷新兼容通过定向验证 | 不进入 UI 发布态 |
| Phase 3 | UI、配置、headless、FlaUI 参数和收据字段一致 | 不执行最终发布验收 |
| Phase 4 | 单测、生产 MSBuild、真实 Word、真实 FlaUI、恢复和性能证据全部闭合 | 状态保持 `BLOCKED` 或 `PARTIAL` |

## 6. 提交边界

建议提交顺序固定为：

1. `docs: rebaseline batch insert architecture prerequisites`
2. `test: gate Word table structure changes and rollback`
3. `refactor: unify batch insert request contract`
4. `refactor: snapshot and revalidate batch insert target`
5. `refactor: make table inspection read-only and column-aware`
6. `refactor: plan batch image placement before Word writes`
7. `refactor: make Word table structure changes fail closed`
8. `refactor: add recoverable batch insert operation scope`
9. `feat: support one to four images per row`
10. `feat: continue image insertion from selected table cell`
11. `feat: target descriptions and numbering by image column`
12. `test: lock numbering refresh behavior for partial N-column rows`
13. `feat: add image row count and continuation controls`
14. `test: cover N-column and continuation insertion paths`
15. `docs: record N-column continuation acceptance evidence`

每个提交只包含列出的任务文件。任何任务需要扩大到完整拆分 `ImageService`、`ConfigService`、`InsertPhotosForm` 或 `NumberingRefreshPipeline` 时，停止并另写独立计划，不在当前提交中顺手完成。

## 7. 最终完成定义

- 请求参数只在 UI → domain 边界映射一次。
- Executor 不读取全局 Selection，不自行搜索覆盖目标，不自行决定列数或插行位置。
- 所有候选扫描均只读；清理只发生在最终计划的获准目标格。
- 普通模式支持每行 1–4 张；接续模式从当前 Empty/N/A 单元格开始。
- 接续不修改前置列，不覆盖下游内容，不写新 N/A。
- 自动加列只能在真实 Word 闸门通过后启用；否则严格匹配。
- 普通模式取消在文件边界停止并保留已成功项目；接续模式取消或失败时整次恢复，恢复失败阻断发布。
- 编号刷新不会补写无图片列，也不会修改光标前编号。
- 所有测试、构建、真实 Word、FlaUI 和性能结论都有当前 Git SHA 对应的收据。
- 延期的全量上帝模块重构不被误报为本功能未完成，也不被混入功能提交。

## 8. Grill-me 自主审查记录

**审查日期：** 2026-09-15  
**审查方式：** 依据 `grill-me` 规则，从会改变产品语义、数据恢复承诺或发布边界的问题中，每轮只提出一个阻塞项；可由当前代码和仓库证据回答的问题不转交用户。  
**状态：** 五个产品决策阻塞项均已由用户接受推荐方案。当前没有未决产品阻塞项；开始实施仍受 Task 0.1 工作区归属和 Task 0.3 真实 Word 技术闸门约束。

### B-01：取消时究竟保留还是撤销

- **阻塞原因：** “取消保留成功项”与“接续操作整体可恢复”不能同时无条件成立。若不按模式区分，用户无法预期取消后的文档状态，测试也无法判定正确结果。
- **推荐并接受的决定：** 普通模式在文件边界停止，保留已成功项目；接续模式取消则撤销整次接续。接续回滚失败是发布阻断，不允许仅显示警告后继续。
- **写回位置：** Global Constraints、Task 0.2、Task 1.6、Task 2.2、Task 3.2、最终完成定义。

### B-02：操作级恢复覆盖哪些路径

- **阻塞原因：** 把 Word 自定义 UndoRecord 强加给全部旧路径，会无证据扩大兼容性风险；完全不使用操作恢复，又无法兑现接续和结构调整的原子性承诺。
- **推荐并接受的决定：** 接续模式始终要求操作级恢复；普通模式只有计划包含结构调整时才要求。列数已匹配且无结构调整的普通模式保持既有单文件失败/部分成功语义。
- **附加安全约束：** 只有自定义记录确实开始且本次至少发生一次写入时才允许调用 Undo，避免错误撤销用户此前操作。
- **写回位置：** Global Constraints、Task 0.2、Task 1.6、阶段门禁与完成定义。

### B-03：接续能否改变既有表格宽度

- **阻塞原因：** 自动加列或复用旧的固定列宽逻辑可能改变整个表格布局，影响光标前内容，违背“从中间继续而不扰动既有内容”的直觉承诺。
- **推荐并接受的决定：** 接续不得修改既有列宽、AutoFit 或整表宽度策略；无法在原布局中安全执行时，在首次写入前拒绝。普通模式保留现有宽度行为。新增列仅能在 Phase 0 真实 Word 闸门证明安全、且风险确认通过后执行。
- **写回位置：** Global Constraints、TSG-08、Task 1.5、Task 2.2、真实 Word 收据。

### B-04：中间插入新行时继承谁的格式

- **阻塞原因：** 直接调用 Word 行插入可能继承相邻标题行、描述行或其他特殊行的格式；只验证文本不变不足以发现布局污染。
- **推荐并接受的决定：** 新图片行以接续起始图片行为格式模板；存在兼容描述行时以该行为描述模板，否则使用普通模式默认描述样式。只复制允许的格式属性，不复制内容、域、书签、内容控件、批注、修订或嵌套表；无法安全读取或应用时拒绝。
- **写回位置：** TSG-09、Task 1.5、Task 2.2 和生产路径 E2E。

### B-05：风险提示强度与强制等待

- **阻塞原因：** 每次勾选都弹窗会造成提示疲劳；完全不二次确认又无法覆盖中间插行和加列的高影响操作。单纯等待墙钟 3 秒可通过切走窗口绕过，也不证明按钮真的不可用。
- **推荐并接受的决定：** 接续勾选后常驻显示通俗行内说明；只有计划需要中间插行或加列时显示二次确认。主按钮必须在确认框累计保持前台激活至少 3 秒后才启用，失焦暂停累计，“返回检查”始终可用。
- **验证要求：** 纯状态机使用虚拟时间单测；真实 `-Direct false` FlaUI 先证明 3 秒前按钮禁用，再等待 `IsEnabled=true`，并验证失焦时间不计入。禁止用固定 `Sleep(3000)` 冒充状态验证。
- **文案一致性修正：** 已确认的“撤销本次接续”正文只用于接续模式。普通模式因自动加列触发确认时，必须明确沿用普通插图的覆盖规则和“取消保留已成功图片”语义，不得作出相反承诺。
- **写回位置：** Global Constraints、Task 1.5 风险确认边界、Task 3.1 文案与状态机、Task 3.2 结果字段、Phase 4 FlaUI 门禁。

### 自主审查中直接修正、无需用户决策的问题

1. 当前生命周期中的列调整、固定列宽、编号清理和行预分配都属于真实写操作，必须移到文件校验、完整计划、风险确认和所需恢复会话之后。
2. 接续模式下 `ImageService.InsertImageFast` 返回 `false` 与抛异常具有相同事务含义，必须触发整次恢复，不能作为普通单文件失败吞掉。
3. N/A 识别固定为去除首尾空白后按大小写严格等于 `N/A`；小写 `n/a` 是普通文本，接续必须拒绝，避免静默覆盖用户内容。
4. 起始行只允许已识别图片行或完整空白图片行；标题行、描述行和无法识别行都在写入前拒绝。
5. 文件有效性检查必须早于放置计划；没有有效图片时不得产生表格结构或内容写入。
6. 风险确认是 Coordinator 的服务边界，不是只存在于窗体的视觉逻辑；结构计划缺少确认服务或用户拒绝时均保持文档不变。
7. 独立 COM 闸门不能证明生产实现正确，Task 1.5 增加使用真实 `TableStructureService`、格式服务和恢复适配器的生产路径 E2E。
8. 自动加列是构建/运行期能力策略，不是用户可绕过技术闸门的普通开关；闸门未通过时固定降级为严格列匹配。

## 9. 多专业身份视角审查记录

> 说明：以下是同一审查者按不同专业职责进行的角色切换审查，不等同于多位独立专家签字，也不能替代真实 Word、真实 FlaUI 或用户验收。

| 视角 | 结论 | 主要发现与已写回要求 |
|---|---|---|
| 产品负责人 | **通过，但受门禁约束** | 1–4 张、接续起点、N/A 失效、文件夹禁用和取消语义已形成可测试规则。明确区分低风险当前行填充与高风险结构变更，避免所有接续都被重提示打断。 |
| Word/COM 工程 | **通过，但必须先实机证明** | 中间插行、加列、UndoRecord、合并单元格、行格式继承和宽度保持都存在宿主差异。TSG-01 至 TSG-09 是开工门禁，随后还要以生产服务路径复验，不能用独立试验程序替生产接线背书。 |
| 数据安全与恢复 | **通过，但恢复失败阻断发布** | 所有写操作纳入显式计划；接续取消、图片返回 false 和异常都整次恢复。Undo 仅在本次已开始记录且发生写入后调用；受保护对象、复杂合并或不可比较结构采用写前拒绝。 |
| 架构/API | **通过** | 请求只在 UI 到领域边界映射一次；目标快照、只读状态、纯计划、结构服务、风险确认服务和恢复会话职责分离。未要求先完成全部上帝模块拆分，但禁止继续向巨型方法塞入新的定位和结构策略。 |
| 测试与自动化 | **通过，但证据分层不可合并** | 单元测试覆盖纯策略和倒计时；真实 Word 覆盖 COM 结构与恢复；真实 FlaUI 覆盖控件状态、失焦暂停和用户路径；direct/headless 只作快速层，不得替代 `-Direct false`。结果收据必须带 Git SHA 和明确退出码。 |
| UI/UX 与文案 | **通过** | 行内提示和高风险弹窗使用用户能理解的动作、后果和恢复说明，避免 COM、事务、回滚栈等术语。仅高风险结构计划触发二次确认；3 秒等待可中止、可返回检查，不使用闪烁或纯红底制造压力。 |
| 可访问性 | **通过，但需实测** | 新控件必须具备 Name、AccessibleName 和合理 TabIndex；高对比度可读；屏幕阅读器能读出标题、正文及按钮从禁用到可用的变化。DPI 100%–200% 和键盘路径列入 Phase 3 验收。 |
| 性能与资源 | **通过，但需基线** | 纯计划不应引入重复全表扫描；图片插入次数应与图片数一致；旧 2 列与新 4 列在同机同版本做三次中位数对比。没有当前基线时采集同提交 A/B，不引用过期数字。 |
| 交付治理 | **实施前置条件未满足时阻塞** | 当前重叠工作区改动必须先明确归属；每个任务按文件边界提交。任一真实 Word/FlaUI 门禁未运行或失败，规格不得标记为已实现并验证。 |

### 综合审查结论

- **计划完整性：** 通过。需求、模式差异、数据保护、恢复、UI 风险沟通、实现顺序和分层证据已闭合到可执行任务。
- **产品决策状态：** 无未决阻塞项。B-01 至 B-05 均采用用户已接受的推荐项。
- **实施状态：** 尚未开始，不能表述为功能已完成或可发布。
- **开工条件：** 先完成 Task 0.1，确认重叠未提交修改归属；再执行 Task 0.3。`continuation_recovery_validated=false` 或退出码 `20` 时停止接续主体实现。
- **发布条件：** Phase 0–4 的单测、生产 MSBuild、真实 Word、真实 `-Direct false` FlaUI、恢复和性能证据全部形成与当前 Git SHA 对应的收据。
