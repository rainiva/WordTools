# WordTools 项目可靠性修复实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 将当前工作树从“生产项目不可编译、编号路径存在确定错误、验证门禁可能假绿”恢复到可编译、可证明正确、真实 Word 验收通过且可安全继续重构的状态。

**Architecture:** 分三波实施。Wave 0 先用真实 Word 探针证明“文档级列表模板 + 顺序写入会话”在跨单元格、独立列表和格式保真方面可行；Wave 1 只修复生产阻断和用户数据正确性；Wave 2 修复测试与 CI 的可信度；Wave 3 才处理大型服务和无消费者抽象。禁止写只读 `ListFormat.ListValue`；所有文档修改必须位于输入预检和用户确认之后，并通过结构化结果向 UI 传播失败。

**Tech Stack:** .NET Framework 4.8、Microsoft.Office.Interop.Word PIA、WinForms、xUnit/net8.0-windows、pytest/PowerShell、GitHub Actions、Word x64 COM E2E

## Grill-me 自主审查记录（2026-08-23）

**结论：PASS WITH REQUIRED CHANGES。** 审查发现的方案级缺陷已全部在本文采纳；当前没有需要用户回答的产品决策阻塞。这里的 PASS 只表示“方案在当前仓库证据下可执行”，不表示生产修复或真实 Word 验收已经完成。

| 决策分支 | 审查结论 | 已采纳修订 |
|---|---|---|
| 原生编号 API 是否已经被官方文档充分证明 | 否。官方文档只证明 `ListValue` 只读及可用 API，不证明跨表格单元格连续编号、列表隔离和格式保真 | 新增 AC-N00 真实 Word 语义探针；探针失败即阻塞原生编号实现，不沿未经证实的架构继续 |
| Task 1.2 是否能同时让生产和 E2E 编译变绿 | 否。原方案到 Task 1.3 才删除 E2E 的非法赋值 | 把 E2E 非法赋值清理前移到 AC-N00；Task 1.2 只承诺生产构建 GREEN |
| 新 E2E 示例是否复用现有执行链 | 否。`numbered_document_case` 不存在，且仓库已有 canonical pytest/matrix/case/payload/expectation 链 | 改为扩展 `test_batch_insert_e2e.py`、`BatchInsertE2E`、`e2e_tiers.py` 和 `expectations.py` |
| Undo 结束失败是否能传播到 UI | 原文件清单不完整；实际调用链经过 `NumberingUndoRunner` 和 `NumberingRefreshService` | 补齐调用链文件与返回结果；移除无法稳定自动读取的 Undo 下拉菜单名称硬断言，保留一次 Undo/Redo 的行为证明 |
| “每次 build”是否等于新鲜产物 | 否。普通增量 `Build` 仍依赖时间戳 | 发布/E2E 默认使用 MSBuild `Rebuild` 和 `dotnet build --no-incremental`，并核对 SHA-256、配置和源码提交 |
| 漏洞门禁是否 fail-closed | 否。匹配本地化文本中的 `High|Critical` 可漏报 | 改用 NuGet JSON 输出和受测解析脚本；缺失/损坏/未知 schema 均失败 |
| self-hosted Word runner 是否可安全复用 | 否。脚本会终止 WINWORD，不能运行在个人交互机器 | 明确 runner 必须是隔离、无交互用户文档的专用 VM；未配置时保持 BLOCKED，不降级为 hosted skip |
| Wave 3 的扁平 `Files` 是否保持文件夹语义 | 否。会丢失根目录/子目录分组、标题行和文件夹说明语义 | 改为 `BatchInsertGroup` + `BatchInsertRequest.Groups`，文件夹入口保留分组，选文件入口生成单组 |

**执行期阻塞状态：**（1）已确认：当前有大量与本计划重叠的未提交/未跟踪改动，其归属无法由仓库证据确认；（2）已确认未运行：AC-N00 真实 Word 探针尚未实现和执行，因此原生编号架构尚未获准；（3）暂无法验证：仓库内没有证据证明隔离的 `word-e2e` runner 已配置，执行 Wave 2 前必须从 GitHub runner 状态核实。它们只阻塞对应执行阶段，不要求在方案审查阶段猜测绕过。

## Global Constraints

- 当前工作树 `main` 比 `origin/main` 领先 18 个提交，并包含编号/撤销/原生编号相关未提交改动；执行前必须确认这些改动均属于本计划范围。
- 不覆盖、不回退任何既有改动；禁止 `git reset --hard`、`git checkout --`。
- 本仓库含中文源码和文档；所有手工编辑仅使用精确补丁，禁止 shell/PowerShell/Python 整文件读写回写。
- 每个行为修复先 RED、再 GREEN；普通单元测试不得替代生产 MSBuild 或 Word COM E2E。
- 每个 Task 单独 commit；行为修复、验证基础设施、依赖升级、结构拆分不得混在同一 commit。
- Release 构建唯一基准命令：

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' `
  'WordTools\WordTools.csproj' `
  /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
```

- Word x64 是唯一正式支持宿主；WPS 和 Word x86 不扩大支持范围。
- 原生编号保持“实验性”，在 AC-N00、AC-N03、AC-N04 和真实 Word 手工验收全部通过前不得进入发布包。
- 涉及 `ProgressService` 热路径的改动必须运行 PERF-01、PERF-02；性能门禁不能用主观体验代替。

---

## 1. 已确认基线与错误前提纠正

| 项目 | 当前事实 | 对计划的约束 |
|---|---|---|
| 生产 Release 构建 | 失败，`ListFormat.ListValue` 两处 CS0200 | 第一项生产代码任务必须恢复编译，不能先做重构 |
| NumberingRefreshE2E 构建 | 失败，同类 CS0200 两处 | AC-N03 当前不可运行 |
| xUnit | 130/130 通过 | 仅说明链接进测试项目的源码通过，不代表生产项目可编译 |
| 默认 pytest | 121/121 通过，47 deselected | 不代表 Word/安装/UI 已验证 |
| 原生编号 E2E | Runner/expectation 已有部分实现，pytest 未接 AC-N03 | 必须接入可执行矩阵 |
| 编号 E2E 二进制 | DLL/EXE 比源码旧，脚本只检查是否存在 | 必须默认强制构建并写入新鲜度凭据 |
| 集成 workflow | Word 不存在时 `exit 0` | 必须改为 fail-closed 或专用 runner |

### 官方 API 约束

- `ListFormat.ListValue` 是只读属性，只能读取编号值，不能设置。
- 指定起始编号应使用文档 `ListTemplate` 的 `ListLevels[1].StartAt`。
- 应使用 `ApplyListTemplateWithLevel` 应用模板，并显式控制 `ContinuePreviousList`。
- `UndoRecord.StartCustomRecord` 和 `EndCustomRecord` 之间的所有操作组成一个撤销项；不得在记录中切换文档。

参考：

- <https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.word.listformat.listvalue?view=word-pia>
- <https://learn.microsoft.com/en-us/office/vba/api/word.listtemplates.add>
- <https://learn.microsoft.com/en-us/office/vba/api/word.listlevel>
- <https://learn.microsoft.com/en-us/office/vba/api/word.listformat.applylisttemplatewithlevel>
- <https://learn.microsoft.com/en-us/office/vba/word/concepts/working-with-word/working-with-the-undorecord-object>

---

## 2. 目标文件结构与责任

### 新建

| 文件 | 责任 |
|---|---|
| `WordTools/Services/Numbering/NumberingSequenceCursor.cs` | 纯逻辑序号游标；返回当前值后递增 |
| `WordTools/Services/Numbering/NumberingOperationResult.cs` | 编号写入/刷新结构化结果，禁止静默成功 |
| `WordTools/Services/Numbering/NumberingResultNotifier.cs` | success/no-op/partial/failure 的唯一通知策略 |
| `WordTools/Services/Numbering/NativeNumberingWriteSession.cs` | 单文档、单操作的列表模板和连续写入会话 |
| `WordTools.Tests/NumberingSequenceCursorTests.cs` | 锁定 1..N、非 1 起点和边界行为 |
| `WordTools.Tests/NumberingOperationResultTests.cs` | 锁定成功、部分失败、合并语义 |
| `WordTools.Tests/NumberingResultNotifierTests.cs` | 锁定四态通知，no-op/失败不得显示成功 |
| `automation/ps/Test-NuGetVulnerabilityGate.ps1` | 解析 NuGet JSON，缺失/损坏/High/Critical 时 fail-closed |
| `automation/tests/test_nuget_vulnerability_gate.py` | 漏洞门禁 JSON fixture 的正反例测试 |

### 修改

| 文件 | 目标 |
|---|---|
| `WordTools/Services/TableNumberingService.cs` | 删除只读属性赋值；调用写入会话；修正 off-by-one；传播失败 |
| `WordTools/Services/ProgressService.cs` | 预检和确认前置；写入结果进入汇总；撤销记录晚启动 |
| `WordTools/Services/NumberingRefreshService.cs` | 按结构化结果显示成功、警告或失败 |
| `WordTools/Services/NumberingUndoSession.cs` | 绑定文档身份；结束失败可观测 |
| `WordTools/Services/Adapters/WordUndoRecordContext.cs` | `TryEndCustomRecord` 返回结果，不再无条件吞掉失败 |
| `WordTools/Services/NumberingUndoRunner.cs` | 返回动作结果和 Undo 结束结果，不再丢失结束失败 |
| `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs` | AC-N00 语义探针；不再写 `ListValue`；通过移除编号制造缺口 |
| `automation/dotnet/NumberingRefreshE2E/Program.cs` | 输出 AC-N00/N03/N04 结果和二进制凭据 |
| `automation/tests/test_numbering_refresh_e2e.py` | 在现有 canonical 入口接入 AC-N00/N03/N04 |
| `automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs` | 捕获可比较的表格、文本、编号、图片和列宽语义快照 |
| `automation/dotnet/BatchInsertE2E/Program.cs` | 接入空目录和确认取消的 preflight case |
| `automation/tests/test_batch_insert_e2e.py` | 在现有 canonical 入口接入 preflight case |
| `automation/lib/e2e_tiers.py` | 将新增 case 纳入明确 tier |
| `automation/lib/expectations.py` | fail-closed 评估新增 payload |
| `automation/ps/Matrix.NumberingRefresh.ps1` | 默认无条件构建并检查退出码；拒绝陈旧二进制 |
| `.github/workflows/ci.yml` | 编译所有 E2E 项目；运行漏洞检查 |
| `.github/workflows/integration.yml` | 使用 Word 专用 self-hosted runner；缺 Word 失败 |
| `automation/requirements.txt` | 精确锁定 pytest |
| `docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md` | 加入 AC-N03、AC-N04、预检不修改和凭据要求 |

### Wave 3 删除或收敛

- 若仍无实现、无消费者，删除 `IConfigService`、`ITableService`、`ITableNumberingService`、`IFileService`、`IBenchmarkLogService` 及 csproj 注册。
- 保留已有真实消费者的接口，例如 `IProgressReporter`、`INotificationService`、`IWordApplicationContext`、`IUndoRecordContext`。

---

# Wave 0：现场冻结与可重复 RED

## Task 0.1：记录工作树和失败收据

**Files:**
- No source changes
- Evidence output: console transcript retained by the execution task

- [ ] **Step 1: 核对工作树**

```powershell
git status --short --branch
git diff --check
git diff --stat
```

Expected:

- 分支为 `main...origin/main [ahead 18]`。
- `git diff --check` exit 0。
- 现有编号相关改动均被记录，不出现不相关文件。

- [ ] **Step 2: 重现生产 RED**

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' `
  'WordTools\WordTools.csproj' `
  /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
```

Expected: FAIL，且仅当前已知的 `TableNumberingService.cs` 两个 CS0200；若出现新增错误，停止后续任务并先更新基线。

- [ ] **Step 3: 重现 E2E RED**

```powershell
dotnet build automation\dotnet\NumberingRefreshE2E\NumberingRefreshE2E.csproj `
  -c Release --no-restore --verbosity minimal
```

Expected: FAIL，`DocumentAnalyzer.cs` 两个 CS0200。

**Gate W0:** RED 与本次审查一致后才进入 Wave 1。

## Task 0.2：用真实 Word 锁定原生列表语义（AC-N00）

**Files:**
- Modify: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Modify: `automation/ps/Matrix.NumberingRefresh.ps1`
- Modify: `automation/tests/test_numbering_refresh_e2e.py`
- Modify: `automation/lib/e2e_tiers.py`
- Modify: `automation/lib/numbering_expectations.py`

- [x] **Step 1: 先让探针项目可编译**

删除 `DocumentAnalyzer.cs` 中两处 `ListValue = ...`；制造缺口统一使用 `Range.ListFormat.RemoveNumbers()`。这一提交只修 E2E 探针的非法 API，不宣称生产代码已修复。

- [x] **Step 2: 增加不依赖 WordTools.dll 的 `AC-N00-LIST-PROBE` 分支**

`Program.cs` 在加载生产 DLL 前处理 AC-N00；`Matrix.NumberingRefresh.ps1` 对该 case 跳过生产 DLL 存在性/构建检查，但仍必须构建并运行当前 NumberingRefreshE2E。这样探针在干净 checkout 中也不会被尚未修复的生产 CS0200 阻断。

探针直接创建临时文档和 2 列表格，必须同时证明：

1. `StartAt=7`，第一格 `ContinuePreviousList=false`，其余三格为 `true`，读取结果严格为 `[7,8,9,10]`。
2. 同一文档再创建起点为 1 的第二个独立列表后，第一个列表仍为 `[7,8,9,10]`，第二个列表为 `[1,2]`。
3. 应用编号前后的非编号文本、段落对齐和表格结构不变。
4. `ListValue` 全程只读，未修改全局 `ListGalleries`。

结果 JSON 至少包含：

```json
{
  "case_id": "AC-N00-LIST-PROBE",
  "first_list_values": [7, 8, 9, 10],
  "first_list_values_after_second_list": [7, 8, 9, 10],
  "second_list_values": [1, 2],
  "content_preserved": true,
  "alignment_preserved": true,
  "pass": true
}
```

- [x] **Step 3: 显式构建并运行**

```powershell
dotnet build automation\dotnet\NumberingRefreshE2E\NumberingRefreshE2E.csproj `
  -c Release --no-incremental --verbosity minimal
cd automation
python -m pytest tests/test_numbering_refresh_e2e.py -m integration -k N00 -v
```

扩展现有参数化测试时，同时把其中硬编码的 `"AC-N01"` 改为 `case_id`：Matrix 参数和 `evaluate_numbering_refresh_case` 都必须使用当前参数，否则新增 case 会伪装成重复执行 AC-N01。

Expected: 真实 Word x64 PASS。任何序列、隔离或格式保真断言失败都阻塞 Task 1.2；保持原生编号实验选项禁用，不用纯文本 mock 替代。

**执行记录（2026-08-23）：先 BLOCKED，后 PASS。**

- 初次在 Codex 沙箱中运行时，Word COM 返回 `0x80070520`；用户在普通桌面 PowerShell 中验证 `COM_OK`，确认 Word 安装和 COM 注册正常，阻塞来自执行上下文。
- `dotnet build automation\dotnet\NumberingRefreshE2E\NumberingRefreshE2E.csproj -c Release --no-incremental --verbosity minimal`：0 警告、0 错误。
- 非沙箱 PowerShell Matrix 运行：`pass=true`，第一列表为 `[7,8,9,10]`，第二列表为 `[1,2]`，第二列表创建后第一列表保持不变，`content_preserved=true`、`alignment_preserved=true`。
- 非沙箱 pytest 集成入口：`1 passed, 1 deselected`。
- 决策：AC-N00 已通过，解除 Task 1.2 的语义门禁；保留原生编号实现只使用支持的 Word API。

- [x] **Step 4: Commit**

```powershell
git add automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs `
  automation/dotnet/NumberingRefreshE2E/Program.cs `
  automation/ps/Matrix.NumberingRefresh.ps1 `
  automation/tests/test_numbering_refresh_e2e.py `
  automation/lib/e2e_tiers.py automation/lib/numbering_expectations.py
git commit -m "test: prove Word native list semantics"
```

---

# Wave 1：恢复编译、正确性和文档安全

## Task 1.1：以纯逻辑游标锁定序号语义

**Files:**
- Create: `WordTools/Services/Numbering/NumberingSequenceCursor.cs`
- Create: `WordTools.Tests/NumberingSequenceCursorTests.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

**Interfaces:**
- Produces: `internal sealed class NumberingSequenceCursor`
- Produces: `int TakeNext()`，第一次返回构造函数传入值

- [x] **Step 1: 写 RED 测试**

```csharp
using WordTools.Services.Numbering;
using Xunit;

namespace WordTools.Tests
{
    public class NumberingSequenceCursorTests
    {
        [Fact]
        public void TakeNext_returns_one_through_four_without_offset()
        {
            var cursor = new NumberingSequenceCursor(1);

            Assert.Equal(1, cursor.TakeNext());
            Assert.Equal(2, cursor.TakeNext());
            Assert.Equal(3, cursor.TakeNext());
            Assert.Equal(4, cursor.TakeNext());
        }

        [Fact]
        public void TakeNext_respects_non_one_start()
        {
            var cursor = new NumberingSequenceCursor(7);

            Assert.Equal(7, cursor.TakeNext());
            Assert.Equal(8, cursor.TakeNext());
        }

        [Fact]
        public void Constructor_rejects_non_positive_start()
        {
            Assert.Throws<System.ArgumentOutOfRangeException>(
                () => new NumberingSequenceCursor(0));
        }
    }
}
```

- [x] **Step 2: 运行 RED**

```powershell
dotnet test WordTools.Tests --no-restore `
  --filter FullyQualifiedName~NumberingSequenceCursorTests `
  --logger "console;verbosity=minimal"
```

Expected: FAIL，类型不存在。

- [x] **Step 3: 写最小实现**

```csharp
using System;

namespace WordTools.Services.Numbering
{
    internal sealed class NumberingSequenceCursor
    {
        private int _next;

        public NumberingSequenceCursor(int start)
        {
            if (start <= 0)
            {
                throw new ArgumentOutOfRangeException(nameof(start));
            }

            _next = start;
        }

        public int TakeNext()
        {
            int current = _next;
            _next++;
            return current;
        }
    }
}
```

- [x] **Step 4: 运行 GREEN**

Expected: 3/3 PASS。

- [x] **Step 5: Commit**

```powershell
git add WordTools/Services/Numbering/NumberingSequenceCursor.cs `
  WordTools.Tests/NumberingSequenceCursorTests.cs `
  WordTools/WordTools.csproj WordTools.Tests/WordTools.Tests.csproj
git commit -m "test: lock numbering sequence cursor semantics"
```

## Task 1.2：用 Word 支持的列表 API 替换只读赋值

**Files:**
- Create: `WordTools/Services/Numbering/NativeNumberingWriteSession.cs`
- Modify: `WordTools/Services/TableNumberingService.cs`
- Modify: `WordTools/WordTools.csproj`

**Interfaces:**
- Consumes: `NumberingSequenceCursor`
- Produces: `bool TryApply(Cell cell, WdParagraphAlignment alignment, out int expected, out string error)`
- Rule: 一个 session 只能绑定一个 `Document`，第一次应用启动新列表，后续应用继续前一列表
- Precondition: Task 0.2 的 AC-N00 已在正式支持的 Word x64 上通过

- [x] **Step 1: 删除非法 API 用法并建立编译 RED/GREEN 边界**

必须移除以下所有赋值：

```csharp
range.ListFormat.ListValue = number;
```

保留读取：

```csharp
int observedNumber = range.ListFormat.ListValue;
```

- [x] **Step 2: 实现文档级模板和写入会话**

核心实现必须等价于 AC-N00 已证明的结构，不得修改全局 `ListGalleries` 模板。若探针表明 GUID 模板会影响既有列表或丢失格式，本 Task 停止，不得把下列候选结构当成已确认事实：

```csharp
using System;
using Microsoft.Office.Interop.Word;

namespace WordTools.Services.Numbering
{
    internal sealed class NativeNumberingWriteSession
    {
        private readonly Document _document;
        private readonly ListTemplate _template;
        private readonly NumberingSequenceCursor _cursor;
        private bool _hasApplied;

        public NativeNumberingWriteSession(Document document, int startNumber)
        {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            _cursor = new NumberingSequenceCursor(startNumber);

            object outlineNumbered = false;
            object templateName = "WordToolsNative_" + Guid.NewGuid().ToString("N");
            _template = document.ListTemplates.Add(ref outlineNumbered, ref templateName);

            ListLevel level = _template.ListLevels[1];
            level.NumberStyle = WdListNumberStyle.wdListNumberStyleArabic;
            level.NumberFormat = "%1.";
            level.StartAt = startNumber;
        }

        public bool TryApply(
            Cell cell,
            WdParagraphAlignment alignment,
            out int expected,
            out string error)
        {
            expected = 0;
            error = null;
            if (cell == null)
            {
                error = "目标单元格为空";
                return false;
            }

            try
            {
                Range range = cell.Range;
                if (!ReferenceEquals(range.Document, _document))
                {
                    error = "编号会话不能跨文档";
                    return false;
                }

                range.SetRange(range.Start, range.End - 1);
                string text = NumberingTextParser.PrepareCellTextForNativeNumbering(
                    range.Text ?? string.Empty);

                range.ListFormat.RemoveNumbers();
                range.Text = text;
                range = cell.Range;
                range.SetRange(range.Start, range.End - 1);

                expected = _cursor.TakeNext();
                _template.ListLevels[1].StartAt = _hasApplied
                    ? _template.ListLevels[1].StartAt
                    : expected;

                object continuePrevious = _hasApplied;
                object applyTo = WdListApplyTo.wdListApplyToWholeList;
                object behavior = WdDefaultListBehavior.wdWord9ListBehavior;
                object level = 1;
                range.ListFormat.ApplyListTemplateWithLevel(
                    _template,
                    ref continuePrevious,
                    ref applyTo,
                    ref behavior,
                    ref level);

                range.ParagraphFormat.Alignment = alignment;
                if (range.ListFormat.ListValue != expected)
                {
                    error = string.Format(
                        "原生编号校验失败：期望 {0}，实际 {1}",
                        expected,
                        range.ListFormat.ListValue);
                    return false;
                }

                _hasApplied = true;
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }
    }
}
```

实现注意：若 PIA 对 `ApplyListTemplateWithLevel` 的参数形态与上述签名不同，以生产 PIA 编译器给出的签名为准，但必须保留 `ContinuePreviousList`、`ApplyTo`、`DefaultListBehavior`、`ApplyLevel` 五项显式值。

- [x] **Step 3: 将刷新和插入改为 session 顺序写入**

```csharp
var session = new NativeNumberingWriteSession(doc, startNumber);

foreach (Cell target in orderedCells)
{
    if (!session.TryApply(target, alignment, out int expected, out string error))
    {
        failures.Add(new NumberingFailure(target.RowIndex, expected, error));
        break;
    }
}
```

原生编号序列必须 fail-fast。第一次写入或回读校验失败后继续递增游标会产生级联偏移，因此不得继续处理后续单元格；上层通过 `NumberingOperationResult` 报告非完全成功。

不得保留原慢速路径的：

```csharp
int currentNum = baseNumberSlow + firstBadIdxSlow * colCount + 1;
currentNum++;
```

- [x] **Step 4: 生产编译 GREEN**

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' `
  'WordTools\WordTools.csproj' `
  /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
```

Expected: 生产项目 0 errors。E2E 的非法赋值已由 Task 0.2 清除并独立验证；不得在本 Task 用 E2E 绿灯代替生产构建。

**执行记录（2026-08-23）：PASS。**

- RED：生产 MSBuild 复现两处 `CS0200`，均为 `ListFormat.ListValue` 只读赋值。
- GREEN：新增 `NativeNumberingWriteSession`，使用文档级 `ListTemplate`、`NumberingSequenceCursor`、显式 `ContinuePreviousList`/`ApplyTo`/`DefaultListBehavior`/`ApplyLevel`，并回读 `ListValue` 校验；生产 MSBuild 0 错误。
- 全量 .NET 单元测试：`133/133` 通过。
- 正常 Word 登录会话 AC-N03：`pass=true`，原生编号存在，缺口刷新后为 `[1,2,3,4]`，成功通知存在。
- 静态核对：生产与 E2E 范围内不再存在 `ListValue = ...` 写入。

- [x] **Step 5: Commit**

```powershell
git add WordTools/Services/Numbering/NativeNumberingWriteSession.cs `
  WordTools/Services/TableNumberingService.cs WordTools/WordTools.csproj
git commit -m "fix: use supported Word list APIs for native numbering"
```

## Task 1.3：让 AC-N03 真正执行并抓住编号偏移

**Files:**
- Modify: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Modify: `automation/tests/test_numbering_refresh_e2e.py`
- Modify: `automation/lib/e2e_tiers.py`
- Modify: `automation/lib/numbering_expectations.py`

- [x] **Step 1: 扩展现有 AC-N03 payload**

Task 0.2 已移除 E2E 的只读赋值。本步骤沿用现有 `Program.cs` 的 AC-N03 路由，补齐以下 fail-closed 字段：

```json
{
  "had_gap_before_refresh": true,
  "leading_numbers_after_refresh": [1, 2, 3, 4],
  "has_native_list_numbering": true,
  "refresh_success_seen": true,
  "warnings": [],
  "errors": [],
  "pass": true
}
```

- [x] **Step 2: 在现有 canonical pytest 参数表接入 AC-N03**

```python
pytest.param(
    "AC-N03",
    marks=numbering_case_tier_marks("AC-N03"),
    id="AC-N03",
)
```

把 `AC-N03` 加入 `NUMBERING_STANDARD`；`evaluate_numbering_refresh_case` 必须同时检查上述全部字段，不只信任 host 的 `pass=true`。

- [x] **Step 3: 运行新鲜源码验收**

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' `
  'WordTools\WordTools.csproj' `
  /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal
dotnet build automation\dotnet\NumberingRefreshE2E\NumberingRefreshE2E.csproj `
  -c Release --no-incremental --verbosity minimal
cd automation
python -m pytest tests/test_numbering_refresh_e2e.py -m integration -k N03 -v
```

Expected: Task 1.2 后 PASS，且明确断言 `[1,2,3,4]`。本缺陷的 RED 证据由 Wave 0 的生产 CS0200 和 Task 1.1 的 1..4 序列测试提供；不得伪称在测试接线晚于实现的情况下又观察到了独立行为 RED。

**执行记录（2026-08-23）：PASS。**

- AC-N03 payload 已确认包含原生编号、缺口前状态、刷新后编号、成功通知、warnings/errors 和 pass 字段。
- evaluator 已 fail-closed：刷新后不是 `[1,2,3,4]` 或 warnings/errors 非空都会失败；契约测试 4/4 通过。
- 强制重建生产项目：0 错误；强制重建 E2E 项目：0 警告、0 错误。
- 正常 Word 登录会话 canonical pytest：`1 passed, 2 deselected`，耗时 9.79 秒。

- [x] **Step 4: Commit**

```powershell
git add automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs `
  automation/dotnet/NumberingRefreshE2E/Program.cs `
  automation/tests/test_numbering_refresh_e2e.py `
  automation/lib/e2e_tiers.py automation/lib/numbering_expectations.py
git commit -m "test: execute native numbering Word E2E"
```

## Task 1.4：前置验证完成前禁止修改文档

**Files:**
- Modify: `WordTools/Services/ProgressService.cs`
- Modify: `automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs`
- Modify: `automation/dotnet/BatchInsertE2E/Program.cs`
- Modify: `automation/tests/test_batch_insert_e2e.py`
- Modify: `automation/lib/e2e_tiers.py`
- Modify: `automation/lib/expectations.py`

**Behavior contract:**

1. 先完成只读预检：请求、目标表格/起始单元格、文件夹、图片数量。
2. 大于 20 张时先询问用户。
3. 用户确认后才执行 `AdjustTableColumns`、`SetTableFixedColumnWidth`、`ClearTableNumbering`、预分配行或任何其他 COM 写入。
4. 保留“覆盖已有描述区域时清除旧编号”的既有语义；本 Task 只修调用时序。

- [x] **Step 1: 在现有 BatchInsertE2E 链增加两个 RED case**

新增 `AC-PREFLIGHT-EMPTY` 和 `AC-PREFLIGHT-DECLINE`，纳入现有 `BATCH_CASE_IDS`、`BATCH_STANDARD`、`BuildRequest`、`evaluate_batch_insert_case`，不得创建平行 fixture/runner。

`Program.cs` 对两个 case 的安排必须是：

1. 在目标起始单元格写入可被旧逻辑清理的 sentinel 编号内容。
2. 用 `DocumentAnalyzer.CaptureSemanticSnapshot` 捕获 before。
3. EMPTY 使用运行时临时空目录；DECLINE 在临时目录复制一张有效 fixture 为 21 个不同文件，并把 `CapturingNotificationService.QuestionResult` 设为 `DialogResult.Cancel`。
4. 执行现有 `InsertPhotosOrchestrator`。
5. 捕获 after，在 `finally` 删除该 case 自己创建的临时目录。

语义快照至少包含：表格行列数、每个可访问单元格的规范化文本、`ListType/ListValue`、InlineShapes/Shapes 数量、列宽和首选宽度。payload 至少包含：

```json
{
  "before_snapshot_sha256": "...",
  "after_snapshot_sha256": "...",
  "document_unchanged": true,
  "question_seen": true,
  "cancelled_before_mutation": true,
  "warnings": ["..."],
  "pass": true
}
```

EMPTY 不要求 `question_seen`；DECLINE 必须要求。`expectations.py` 独立重算这些条件，不能只信任 host 的 `pass`。

- [x] **Step 2: 运行 RED**

```powershell
dotnet build automation\dotnet\BatchInsertE2E\BatchInsertE2E.csproj `
  -c Release --no-incremental --verbosity minimal
cd automation
python -m pytest tests/test_batch_insert_e2e.py -m integration -k PREFLIGHT -v
```

Expected: 修复前至少 EMPTY 的 snapshot hash 不同；若 RED 未出现，先核对 sentinel 是否真正触发当前 `ClearTableNumbering`，不得直接接受无效测试。

- [x] **Step 3: 调整流程顺序**

目标结构：

```csharp
var imageFiles = FileService.GetImageFiles(
    folderPath,
    includeRootImages,
    includeSubFolderImages);
totalFiles = imageFiles.TotalCount;

if (totalFiles == 0)
{
    _notificationService?.ShowWarning("未找到任何图片文件！", "提示");
    return;
}

if (totalFiles > 20 && !ConfirmLargeBatch(totalFiles))
{
    return;
}

// 上述步骤以及 ValidateAndGetTargetTable 均只读；从这里开始才允许修改 Word 文档。
PrepareTargetTable(tbl);
ClearExistingNumberingIfNeeded(tbl, startRow, needAutoNumbering);
```

选中文件入口必须在任何 COM 写入前增加：

```csharp
if (files == null || files.Length == 0)
{
    _notificationService?.ShowWarning("未选择任何图片文件！", "提示");
    return;
}
```

- [x] **Step 4: 运行 GREEN**

```powershell
dotnet build automation\dotnet\BatchInsertE2E\BatchInsertE2E.csproj `
  -c Release --no-incremental --verbosity minimal
cd automation
python -m pytest tests/test_batch_insert_e2e.py -m integration -k PREFLIGHT -v
```

Expected: 两场景均 PASS，前后文档状态完全相同。

- [ ] **Step 5: PERF 门禁**

```powershell
.\scripts\compare-benchmark.ps1 -SelfTest
```

随后按 `PERF-BASELINE-RUNBOOK.md` 跑 PERF-01/02；核心指标不得超过基线 105%，COM 调用 count 不增加。

**执行记录（2026-08-23）：功能 RED/GREEN PASS；性能门禁待真实基线数据。**

- RED：修复前 `AC-PREFLIGHT-EMPTY` 与 `AC-PREFLIGHT-DECLINE` 的前后语义快照哈希均从 `6953d4...` 变为 `c83361...`；空目录警告和大批量确认框虽出现，但发生在文档已被提前改写之后。
- GREEN：将文件夹扫描、空目录早退和大批量确认移到所有 Word 写入前；选中文件入口增加空数组早退及大批量确认；确认后才创建撤销会话、调整列、固定列宽和清理编号。
- 新增快照包含表格尺寸、可访问单元格文本/ListType/ListValue、InlineShapes/Shapes、列宽/PreferredWidth 与域信息；Python evaluator 独立比较哈希，不信任 host `pass`。
- E2E：`AC-PREFLIGHT-EMPTY`、`AC-PREFLIGHT-DECLINE` 均 PASS；既有 `AC-B03`、`AC-B04` 均 PASS。
- 编译与测试：生产 MSBuild 0 错误，BatchInsertE2E 0 警告/错误，WordTools.Tests `133/133`，契约/分级测试 `31 passed`；`compare-benchmark.ps1 -SelfTest` PASS。
- 暂无法确认：锁定基线 CSV 当前只有 header，且 PERF-01/02 需要按 runbook 在开启性能日志的真实 Ribbon 流程各跑 3 次；因此未把性能比例门禁伪称为 PASS。

- [x] **Step 6: Commit**

```powershell
git add WordTools/Services/ProgressService.cs `
  automation/dotnet/BatchInsertE2E/DocumentAnalyzer.cs `
  automation/dotnet/BatchInsertE2E/Program.cs `
  automation/tests/test_batch_insert_e2e.py `
  automation/lib/e2e_tiers.py automation/lib/expectations.py
git commit -m "fix: validate batch input before mutating Word documents"
```

## Task 1.5：消除“失败但显示成功”

**Files:**
- Create: `WordTools/Services/Numbering/NumberingOperationResult.cs`
- Create: `WordTools/Services/Numbering/NumberingResultNotifier.cs`
- Create: `WordTools.Tests/NumberingOperationResultTests.cs`
- Create: `WordTools.Tests/NumberingResultNotifierTests.cs`
- Modify: `WordTools/Services/TableNumberingService.cs`
- Modify: `WordTools/Services/NumberingRefreshService.cs`
- Modify: `WordTools/Services/ProgressService.cs`

**Interfaces:**

```csharp
internal sealed class NumberingOperationResult
{
    public int Attempted { get; private set; }
    public int Succeeded { get; private set; }
    public System.Collections.Generic.List<string> Failures { get; }
        = new System.Collections.Generic.List<string>();

    public bool IsSuccess => Attempted > 0 && Failures.Count == 0;
    public bool IsNoOp => Attempted == 0 && Failures.Count == 0;
    public bool IsPartial => Succeeded > 0 && Failures.Count > 0;

    public void RecordSuccess()
    {
        Attempted++;
        Succeeded++;
    }

    public void RecordFailure(string message)
    {
        Attempted++;
        Failures.Add(message ?? "未知编号错误");
    }

    public void Merge(NumberingOperationResult other)
    {
        if (other == null) return;
        Attempted += other.Attempted;
        Succeeded += other.Succeeded;
        Failures.AddRange(other.Failures);
    }
}
```

- [x] **Step 1: 写纯逻辑 RED 测试**

```csharp
[Fact]
public void One_success_and_one_failure_is_partial_not_success()
{
    var result = new NumberingOperationResult();
    result.RecordSuccess();
    result.RecordFailure("cell 2 failed");

    Assert.True(result.IsPartial);
    Assert.False(result.IsSuccess);
    Assert.Equal(2, result.Attempted);
    Assert.Equal(1, result.Succeeded);
}
```

`NumberingResultNotifierTests` 使用现有 `CapturingNotificationService` 覆盖四态：

- success：一条完成 information，无 warning/error。
- no-op：一条“未发现需要刷新的编号” information，标题不得为“成功”。
- partial：一条 warning，包含成功数、尝试数和失败位置，无 success information。
- failure：一条 error，包含失败位置，无 success information。

- [x] **Step 2: 修改写入 API**

所有会修改编号的方法必须返回 `NumberingOperationResult` 或 `bool + error`。禁止以下模式：

```csharp
catch (Exception ex) { SafeIgnore(ex, "表格操作失败"); }
cellsUpdated++;
```

改为：

```csharp
if (TryUpdateCellNumber(cell, expected, out string error))
{
    result.RecordSuccess();
}
else
{
    result.RecordFailure(string.Format(
        "第 {0} 行第 {1} 列：{2}", row, col, error));
}
```

- [x] **Step 3: 抽取并复用唯一通知策略**

`NumberingRefreshService` 和 `ProgressService` 只把结果交给 `NumberingResultNotifier.Show`，不得各自复制分支。核心策略：

```csharp
if (result.IsSuccess)
{
    _notification.ShowInformation("表格编号已刷新完成！", "成功");
}
else if (result.IsNoOp)
{
    _notification.ShowInformation("未发现需要刷新的编号。", "完成");
}
else if (result.IsPartial)
{
    _notification.ShowWarning(
        string.Format("编号部分完成：成功 {0}/{1}。\n{2}",
            result.Succeeded,
            result.Attempted,
            string.Join("\n", result.Failures)),
        "编号未完全完成");
}
else
{
    _notification.ShowError(
        "编号刷新失败：" + string.Join("\n", result.Failures),
        "错误");
}
```

- [x] **Step 4: GREEN**

```powershell
dotnet test WordTools.Tests --no-restore --logger "console;verbosity=minimal"
```

Expected: 所有测试通过；新增失败注入测试证明失败时不会进入成功通知集合。

**执行记录（2026-08-23）：PASS。**

- RED：新增测试先因缺少 `NumberingOperationResult.cs` / `NumberingResultNotifier.cs` 触发 `CS2001`。
- GREEN：加入四态结果模型和唯一通知策略；编号刷新改为内部结果返回，批量插图的文本/原生编号写入改为可观测的 `bool + error`，失败时不再进入成功通知分支。
- 失败注入断言：`NumberingResultNotifierTests` 覆盖 success/no-op/partial/failure，partial/failure 均断言 success information 为空。
- 验证：生产 Release MSBuild 0 错误；`WordTools.Tests` `140/140` 通过；当前源码重建 NumberingRefreshE2E/BatchInsertE2E 0 警告、0 错误；真实 Word `AC-N03`、`AC-B03`、`AC-B04` 均 PASS。
- 未覆盖：真实 COM 写入异常注入尚未建立；目前已覆盖结果层和生产 API 的 fail-closed 分支，COM 异常现场由后续撤销/结束失败 Task 继续补强。

- [x] **Step 5: Commit**

```powershell
git add WordTools/Services/Numbering/NumberingOperationResult.cs `
  WordTools/Services/Numbering/NumberingResultNotifier.cs `
  WordTools.Tests/NumberingOperationResultTests.cs `
  WordTools.Tests/NumberingResultNotifierTests.cs `
  WordTools/Services/TableNumberingService.cs `
  WordTools/Services/NumberingRefreshService.cs WordTools/Services/ProgressService.cs
git commit -m "fix: report numbering write failures accurately"
```

## Task 1.6：验证单次撤销和结束失败

**Files:**
- Modify: `WordTools/Services/Abstractions/IUndoRecordContext.cs`
- Modify: `WordTools/Services/Adapters/WordUndoRecordContext.cs`
- Modify: `WordTools/Services/WordUndoScope.cs`
- Modify: `WordTools/Services/NumberingUndoRunner.cs`
- Modify: `WordTools/Services/NumberingUndoSession.cs`
- Modify: `WordTools/Services/NumberingRefreshService.cs`
- Modify: `WordTools.Tests/WordUndoScopeTests.cs`
- Modify: `WordTools.Tests/NumberingUndoRunnerTests.cs`
- Modify: `WordTools.Tests/NumberingUndoSessionTests.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs`
- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Modify: `automation/tests/test_numbering_refresh_e2e.py`
- Modify: `automation/lib/e2e_tiers.py`
- Modify: `automation/lib/numbering_expectations.py`

**Interfaces:**

```csharp
bool TryStartCustomRecord(string name, out string error);
bool TryEndCustomRecord(out string error);
```

- [x] **Step 1: 单元测试 RED**

新增断言：

- Start 失败时不调用 End。
- Start 失败时不调用编号 action，文档保持不变。
- End 失败时 `WordUndoScope.TryDispose()` 的结果经 `NumberingUndoRunner` 进入 `NumberingOperationResult`。
- 同一 `NumberingUndoSession` 只 Start 一次、End 一次。
- 预检返回前 StartCount 为 0。

- [x] **Step 2: 保证 finally 结束记录**

```csharp
public bool TryDispose(out string error)
{
    error = null;
    if (!_started || _context == null)
    {
        return true;
    }

    _started = false;
    return _context.TryEndCustomRecord(out error);
}

public void Dispose()
{
    TryDispose(out _);
}
```

`IDisposable.Dispose()` 不能返回结果，因此生产编排不得只依赖 `using` 或最后的 `Dispose()`。`NumberingUndoRunner` 必须显式调用 `TryDispose` 并合并失败；`NumberingUndoSession.BeforeNumberingWrite` 必须改为 `bool + error`，Start 失败时禁止随后的编号写入。End 失败时进入 warning/result，不得显示完全成功。

`NumberingUndoRunner.RunRefresh` 的 action 改为返回 `NumberingOperationResult`；`NumberingRefreshService` 使用 runner 返回值决定通知。该调用链缺一环都不能声称结束失败已可观测。

- [x] **Step 3: AC-N04 自动撤销**

在真实 Word E2E 中：

1. 将 `AC-N04` 加入 `Program.IsSupportedCaseId`；完成原生编号插入并制造缺口后，捕获刷新前的编号和单元格文本。
2. 只执行一次刷新。
3. 捕获刷新后的语义快照并确认它与刷新前不同。
4. 调用 `doc.Undo()` 一次。
5. 断言编号、单元格文本、列表类型和表格结构恢复到步骤 1。
6. 再调用一次 `doc.Redo()`，断言完整回到步骤 3。

Undo 下拉菜单名称不作为自动化硬门禁：当前仓库没有稳定读取该 UI 文本的接口，Word 对象模型的 `CustomRecordName` 也不能替代“已关闭记录在菜单中的显示文本”。记录名称由单元测试锁定为“刷新编号”/“自动编号”，真实 Word 门禁锁定一次 Undo/Redo 的行为。

在现有参数化 pytest 中加入 `AC-N04`，并在公共断言后增加：

```python
if case_id == "AC-N04":
    assert result["payload"]["state_changed_before_undo"] is True
    assert result["payload"]["restored_after_one_undo"] is True
    assert result["payload"]["restored_after_redo"] is True
```

`NUMBERING_STANDARD` 和 `evaluate_numbering_refresh_case` 同时接入 AC-N04。运行前显式 Rebuild 生产 DLL 和 `--no-incremental` 构建 E2E，再执行 `python -m pytest tests/test_numbering_refresh_e2e.py -m integration -k N04 -v`。

**执行记录（2026-08-23）：PASS。**

- RED：扩展 Fake undo context 到新接口前，定向测试先因 `IUndoRecordContext` 成员签名不匹配触发 `CS0535`。
- GREEN：`IUndoRecordContext`、Word COM adapter、`WordUndoScope.TryDispose`、`NumberingUndoRunner` 和懒启动 `NumberingUndoSession` 均改为显式报告 start/end 错误；start 失败不调用 action，end 失败合并进 `NumberingOperationResult`，重复 dispose 不重复 End。
- 生产调用方在编号写入前检查撤销记录启动结果；结束记录在最终通知前显式 `TryDispose`，失败不会再显示完整成功。
- 测试：定向撤销测试 `15/15` 通过；全量 .NET 单元测试 `145/145` 通过；生产 Release MSBuild 0 错误。
- AC-N04：当前源码重建 NumberingRefreshE2E 0 警告/错误；正常 Word 会话 `1 passed, 3 deselected`。一次 Undo 恢复刷新前快照，Redo 恢复刷新后快照，且列表类型/表格结构包含在语义快照中。

- [x] **Step 4: Commit**

```powershell
git add WordTools/Services/Abstractions/IUndoRecordContext.cs `
  WordTools/Services/Adapters/WordUndoRecordContext.cs `
  WordTools/Services/WordUndoScope.cs WordTools/Services/NumberingUndoRunner.cs `
  WordTools/Services/NumberingUndoSession.cs WordTools/Services/NumberingRefreshService.cs `
  WordTools.Tests/WordUndoScopeTests.cs WordTools.Tests/NumberingUndoRunnerTests.cs `
  WordTools.Tests/NumberingUndoSessionTests.cs `
  automation/dotnet/NumberingRefreshE2E/DocumentAnalyzer.cs `
  automation/dotnet/NumberingRefreshE2E/Program.cs `
  automation/tests/test_numbering_refresh_e2e.py `
  automation/lib/e2e_tiers.py automation/lib/numbering_expectations.py
git commit -m "fix: make numbering undo completion observable"
```

**Gate W1:**

- 生产 Release 0 errors。
- NumberingRefreshE2E 0 errors。
- 130 个既有单元测试及全部新增测试通过。
- AC-N03、AC-N04 真实 Word PASS。
- 空文件夹和取消场景证明文档未修改。
- 未出现“部分失败但成功通知”。

---

# Wave 2：让验证门禁 fail-closed

## Task 2.1：E2E 默认构建当前源码并生成凭据

**Files:**
- Modify: `automation/ps/Matrix.Common.ps1`
- Modify: `automation/ps/Matrix.NumberingRefresh.ps1`
- Modify: `automation/ps/Matrix.BatchInsert.ps1`
- Modify: `automation/ps/Matrix.BatchInsertUI.ps1`
- Modify: `automation/ps/Matrix.RibbonBatchInsert.ps1`
- Modify: `automation/ps/Matrix.RibbonNumberingRefresh.ps1`
- Modify: `automation/ps/Matrix.RibbonAux.ps1`
- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Create: `automation/tests/test_matrix_process_cleanup.py`

**Contract:** 默认每次执行非增量重建；只有显式 `-SkipBuild` 才允许复用，发布门禁禁止传 `-SkipBuild`。

- [x] **Step 1: PowerShell 测试 RED**

新增无 Word 测试，构造“源码比 DLL 新”的临时时间戳，断言脚本计划中 `build_required=true`。

- [x] **Step 2: 默认强制构建并检查退出码**

```powershell
$buildOutput = & $msbuild $wordToolsProject `
    /t:Rebuild `
    "/p:Configuration=$Configuration" `
    /p:Platform=AnyCPU `
    /v:minimal 2>&1

if ($LASTEXITCODE -ne 0) {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        stage = "build_wordtools"
        exit_code = $LASTEXITCODE
        output = ($buildOutput | Out-String)
    }
    exit 1
}
```

E2E 项目同样每次 `dotnet build --no-incremental`，检查 `$LASTEXITCODE`，不得仅检查 exe 是否存在。普通增量 Build 依赖时间戳，不满足“当前源码已重建”的发布证据要求。

- [x] **Step 3: 输出不可变凭据**

```powershell
$dllHash = (Get-FileHash -LiteralPath $wordToolsDll -Algorithm SHA256).Hash
$dllItem = Get-Item -LiteralPath $wordToolsDll
```

结果 JSON 至少包含：

```json
{
  "wordtools_dll_sha256": "...",
  "wordtools_dll_last_write_utc": "2026-08-23T00:00:00Z",
  "e2e_exe_sha256": "...",
  "configuration": "Release",
  "git_commit": "...",
  "git_status_clean": true
}
```

发布门禁要求相关源码工作树干净；若为诊断性 dirty run，允许输出收据但 `git_status_clean=false`，不得把它提升为发布收据。每个 Matrix 脚本必须给自己的 E2E 可执行文件附加哈希，不能只由 NumberingRefreshE2E 代表其他 runner。

- [x] **Step 4: 只清理由当前 case 启动的 Word**

六个 Matrix 入口在启动前记录 WINWORD PID 集合；若集合非空则 fail-closed。`finally` 只终止执行后新增且未正常退出的 PID，禁止继续使用无条件 `Get-Process WINWORD | Stop-Process -Force`。为 PID 差集逻辑增加无 Word 单元测试，证明既有 PID 永远不进入待清理集合。

**执行记录（2026-08-23）：PASS（提交前工作树为 dirty，发布凭据需在提交后复核）。**

- RED：新增无 Word 测试先因 `Get-MatrixBuildPlan` 和 `Get-MatrixProcessIdsToStop` 不存在而失败；随后增加非零构建退出码和凭据字段测试。
- GREEN：`Matrix.Common.ps1` 提供默认强制构建、`--no-incremental`、SHA-256/UTC/Git 凭据及 PID 差集 helper；六个 Matrix 入口均支持显式 `-SkipBuild`，默认分别重建 WordTools 和对应 E2E，检查两个构建退出码，并将 `build_required`/`skip_build` 与凭据写入结果。
- `NumberingRefreshE2E` 自身也在 JSON 输出中加入当前可执行文件 SHA-256/UTC；脚本层仍以各自 E2E 路径重新计算凭据。
- PID：入口启动前已有 WINWORD 即 fail-closed；最终只对“执行后新增且仍存在”的 PID 调用 `Stop-Process`。测试证明基线 PID `[101,102]` 与之后 `[101,102,103]` 的待清理集合仅为 `[103]`。
- 验证：PowerShell 7 个脚本解析全部通过；helper/凭据/构建退出码测试 `4 passed`；默认 pytest 非集成集合 `132 passed, 52 deselected`；NumberingRefreshE2E 重建 `0 warning/0 error`。
- 真实入口：默认重建后的 `Matrix.NumberingRefresh.ps1 -CaseId AC-N04` 与 `Matrix.BatchInsert.ps1 -CaseId AC-B03` 均 `pass=true`，结果包含 DLL/各自 E2E SHA-256、UTC、commit 和 `git_status_clean=false`（因为提交前仍有本次变更）。执行后未残留 WINWORD 进程。
- 提交 `b98cb64` 后再次以 `-SkipBuild` 运行 AC-N04：`pass=true`、`build_required=false`、`git_status_clean=true`，且 Undo/Redo 断言仍通过。

- [x] **Step 5: Commit**

```powershell
git add automation/ps automation/dotnet/NumberingRefreshE2E/Program.cs
git commit -m "test: fail closed on stale E2E binaries"
```

## Task 2.2：CI 编译全部可执行边界

**Files:**
- Modify: `.github/workflows/ci.yml`
- Create: `automation/ps/Test-NuGetVulnerabilityGate.ps1`
- Create: `automation/tests/test_nuget_vulnerability_gate.py`

- [x] **Step 1: 在 dotnet-tests job 增加构建**

```yaml
- name: Build numbering E2E
  run: dotnet build automation/dotnet/NumberingRefreshE2E/NumberingRefreshE2E.csproj -c Release

- name: Build batch insert E2E
  run: dotnet build automation/dotnet/BatchInsertE2E/BatchInsertE2E.csproj -c Release

- name: Build batch insert UI E2E
  run: dotnet build automation/dotnet/BatchInsertUIE2E/BatchInsertUIE2E.csproj -c Release

- name: Build ribbon auxiliary E2E
  run: dotnet build automation/dotnet/RibbonAuxE2E/RibbonAuxE2E.csproj -c Release
```

- [x] **Step 2: 增加漏洞门禁**

```yaml
- name: Audit NuGet dependencies
  shell: pwsh
  run: |
    $json = dotnet list WordTools.Tests/WordTools.Tests.csproj package `
      --vulnerable --include-transitive --format json --output-version 1
    if ($LASTEXITCODE -ne 0) { throw "dotnet vulnerability query failed." }
    $json | & automation/ps/Test-NuGetVulnerabilityGate.ps1
    if ($LASTEXITCODE -ne 0) { throw "NuGet vulnerability gate failed." }
```

门禁脚本必须要求 output schema version 1，并解析 JSON 中全部 project/framework 的 top-level 与 transitive package vulnerabilities；High/Critical、空输出、非 JSON、未知 schema 或子进程非零退出码都必须 exit 1。pytest 使用最小 JSON fixture 覆盖：无漏洞 PASS、High FAIL、Critical FAIL、Low/Moderate PASS、损坏 JSON FAIL、缺字段 FAIL。不得依赖英文或本地化控制台文本匹配。

**执行记录（2026-08-23）：PASS（代码已验证，Commit 步骤待提交）。**

- RED：门禁测试先因 `automation/ps/Test-NuGetVulnerabilityGate.ps1` 不存在而全部失败；实现后又修正 PowerShell 5 对单元素 JSON 数组的解包行为，并用显式 UTF-8 临时收据接入 CI，避免管道绑定丢失输入。
- GREEN：`dotnet-tests` 新增 NumberingRefreshE2E、BatchInsertE2E、BatchInsertUIE2E、RibbonAuxE2E 四个 Release `--no-incremental` 构建；NuGet 查询先检查子进程退出码，再把 JSON 写入 runner 临时目录交给门禁，最后清理收据。
- 门禁 fail-closed：空输入、损坏 JSON、缺字段、未知 schema、空 projects、未知 severity 退出 1；High/Critical 同样退出 1；Low/Moderate 和无漏洞通过；同时遍历所有 project/framework 的 top-level/transitive packages。
- 验证：PowerShell 语法解析 `PARSE_OK`；CI YAML `YAML_OK`；漏洞门禁 fixture 初始 `8 passed`。首次在未完成还原的本地环境中，`dotnet list package` 返回非零并输出 `problems` JSON，CI 会在门禁前按合同阻断，不会把它当作无漏洞通过。
- 还原成功后的真实无漏洞输出只有 project `path`，没有 `frameworks` 数组；这是 `dotnet list package --vulnerable --include-transitive --format json --output-version 1` 的合法无发现形态。门禁已增加“仅含 path 的项目通过”分支，并新增 fixture；定向测试为 `9 passed`，补充修复已提交 `2287237`。

- [x] **Step 3: Commit**

```powershell
git add .github/workflows/ci.yml `
  automation/ps/Test-NuGetVulnerabilityGate.ps1 `
  automation/tests/test_nuget_vulnerability_gate.py
git commit -m "ci: compile all E2E boundaries and audit dependencies"
```

## Task 2.3：集成 workflow 不得绿灯跳过 Word

**Files:**
- Modify: `.github/workflows/integration.yml`
- Create: `automation/ps/Test-PytestJUnitReceipt.ps1`
- Create: `automation/tests/test_pytest_junit_receipt.py`

- [x] **Step 1: 改用专用 runner**

```yaml
jobs:
  integration:
    runs-on: [self-hosted, Windows, X64, word-e2e]
    timeout-minutes: 45
```

runner 合同：`word-e2e` 必须是隔离的专用 Windows x64 VM，已激活 Word、安装 Visual Studio Build Tools/MSBuild，且不承载个人交互会话或用户文档。若没有满足合同的 runner，本 job 保持 queued/BLOCKED；不得临时改到个人电脑或恢复 `windows-latest` 跳过。

删除 `workflow_dispatch.inputs.marker`；真实 Word 发布门禁必须运行固定集合，不能由手工输入缩小 marker。

- [x] **Step 2: 缺 Word 时失败**

```yaml
- name: Require Word
  shell: pwsh
  run: |
    $word = @(
      "${env:ProgramFiles}\Microsoft Office\Root\Office16\WINWORD.EXE",
      "${env:ProgramFiles(x86)}\Microsoft Office\Root\Office16\WINWORD.EXE"
    ) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $word) { throw "Word E2E runner is misconfigured: WINWORD.EXE not found." }
```

删除 `Word not available` 的 `exit 0` 分支。

- [x] **Step 3: 固定工具链并拒绝已有 Word 进程**

```yaml
- uses: actions/setup-dotnet@v4
  with:
    dotnet-version: 8.0.x

- uses: microsoft/setup-msbuild@v2

- name: Require isolated Word session
  shell: pwsh
  run: |
    if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
      throw "word-e2e runner is not isolated: WINWORD is already running."
    }
```

删除 workflow 中无条件 `Stop-Process -Force`；Matrix runner 自己拒绝既有 Word，并只清理由本 case 启动的宿主。不能通过杀死未知用户 Word 进程制造“干净环境”。

- [x] **Step 4: 固定必跑集合**

```yaml
- name: Run standard Word integration
  working-directory: automation
  shell: pwsh
  run: |
    New-Item -ItemType Directory -Path artifacts -Force | Out-Null
    python -m pytest -m "integration and standard" -v `
      --junitxml=artifacts/word-standard.xml
    $testExit = $LASTEXITCODE
    & ps/Test-PytestJUnitReceipt.ps1 `
      -Path artifacts/word-standard.xml -ChildExitCode $testExit

- name: Run standard Word UI integration
  working-directory: automation
  shell: pwsh
  run: |
    python -m pytest -m "ui_integration and standard" -v `
      --junitxml=artifacts/word-ui-standard.xml
    $testExit = $LASTEXITCODE
    & ps/Test-PytestJUnitReceipt.ps1 `
      -Path artifacts/word-ui-standard.xml -ChildExitCode $testExit
```

receipt 脚本必须在 child exit 非零、XML 缺失/损坏、tests=0、skipped>0、failures>0 或 errors>0 时 exit 1；正常结果输出结构化计数。pytest fixture 覆盖全部失败分支，避免“命令返回 0 但全部 skip”继续绿灯。

**执行记录（2026-08-23）：PASS（代码已验证，真实 GitHub self-hosted runner 未在本地复现）。**

- RED：JUnit receipt 测试先因 `Test-PytestJUnitReceipt.ps1` 不存在而全部失败。
- GREEN：integration workflow 改为 `[self-hosted, Windows, X64, word-e2e]`、45 分钟超时，删除 marker 输入和缺 Word `exit 0` 分支；固定检查 Word 路径、既有 WINWORD、dotnet/MSBuild 工具链，并删除无条件杀进程。
- 固定集合分别运行 `integration and standard` 与 `ui_integration and standard`，各自产生 JUnit XML，经 receipt 校验 child exit、tests、skipped、failures、errors 后才允许通过，并上传收据。
- Receipt 验证：正常计数 `pass=true`；child 非零、缺失/损坏 XML、零测试、跳过、失败、错误、缺计数字段均 `exit 1`；定向测试 `9 passed`，与 NuGet 门禁合计 `17 passed`；YAML `YAML_OK`。
- 未确认事实：本地无法代表 GitHub `word-e2e` self-hosted runner 执行 workflow；该运行时合同仍需在 CI 注册 runner 后实跑，不能用本地 pytest 代替。

- [x] **Step 5: Commit**

```powershell
git add .github/workflows/integration.yml `
  automation/ps/Test-PytestJUnitReceipt.ps1 `
  automation/tests/test_pytest_junit_receipt.py
git commit -m "ci: require a real Word runner for integration"
```

## Task 2.4：升级并锁定测试依赖

**Files:**
- Modify: `WordTools.Tests/WordTools.Tests.csproj`
- Modify: `automation/requirements.txt`

- [x] **Step 1: NuGet 单独升级**

目标版本：

```xml
<PackageReference Include="Microsoft.NET.Test.Sdk" Version="18.9.0" />
<PackageReference Include="xunit" Version="2.9.3" />
<PackageReference Include="xunit.runner.visualstudio" Version="4.0.0">
  <IncludeAssets>runtime; build; native; contentfiles; analyzers; buildtransitive</IncludeAssets>
  <PrivateAssets>all</PrivateAssets>
</PackageReference>
```

先只修改测试项目，不碰生产源码。

- [x] **Step 2: 运行门禁**

```powershell
dotnet restore WordTools.Tests\WordTools.Tests.csproj
dotnet test WordTools.Tests --logger "console;verbosity=minimal"
dotnet list WordTools.Tests\WordTools.Tests.csproj package --vulnerable --include-transitive
```

Expected:

- 全部测试通过。
- 不再报告 High/Critical 漏洞。
- 测试发现数必须不低于升级前记录的 130 个；若 runner 4.0.0 无法发现或执行全部 xUnit 2 测试，本 Task 立即停止并回退，不在同一提交内临时猜测其他版本。另开依赖兼容性调查 Task，依据 xUnit 官方兼容矩阵确定精确版本后再执行；不得以“0 tests, exit 0”通过。

- [x] **Step 3: 锁定 Python**

```text
pytest==9.0.3
```

```powershell
python -m pip install -r automation\requirements.txt
cd automation
python -m pytest tests -q
```

Expected: 既有默认测试及新增测试全部通过；本次实际为 `150 passed, 52 deselected`。

**执行记录（2026-08-23）：PASS。**

- 依赖版本已按目标锁定：Microsoft.NET.Test.Sdk `18.9.0`、xunit `2.9.3`、xunit.runner.visualstudio `4.0.0`，未修改生产源码。
- `dotnet restore WordTools.Tests\WordTools.Tests.csproj` 退出码 `0`；`dotnet test WordTools.Tests --logger "console;verbosity=minimal" --no-restore` 为 `145 passed, 0 skipped, 0 failed`，runner 4.0.0 能发现并执行全部测试，超过 130 的发现下限。
- 真实漏洞查询退出码 `0`；NuGet 门禁退出码 `0`，结构化结果为 `pass=true`、`framework_count=0`、`high_or_critical_count=0`。这证明“无漏洞”输出被正确识别，并不把空 findings 当作失败。
- `python -m pip install -r automation\requirements.txt` 确认 `pytest==9.0.3`；全量自动化为 `150 passed, 52 deselected`。pytest 仅报告沙箱无法创建 `.pytest_cache` 的权限警告，不影响测试退出码和断言结果。

- [x] **Step 4: Commit**

```powershell
git add WordTools.Tests/WordTools.Tests.csproj automation/requirements.txt
git commit -m "chore: update and lock test dependencies"
```

## Task 2.5：更新发布清单，禁止用局部绿灯代替真实验收

**Files:**
- Modify: `docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md`
- Modify: `automation/docs/BATCH-INSERT-ACCEPTANCE.md`

- [x] 清单必须新增：

```markdown
## L0 — Compile gate

- Production WordTools Release: 0 errors
- NumberingRefreshE2E Release: 0 errors
- BatchInsertE2E / BatchInsertUIE2E / RibbonAuxE2E: 0 errors

## L2 — Numbering safety

- AC-N03: native insert + corruption + refresh -> [1,2,3,4]
- AC-N04: one Undo restores entire numbering operation; one Redo reapplies it
- Empty folder: document snapshot unchanged
- Declined >20 batch: document snapshot unchanged
- Result JSON includes Release DLL and E2E SHA-256

## Fail-closed rules

- Missing Word, missing result JSON, build failure, stale/missing hashes, zero collected tests,
  corrupt payload, or non-zero child exit code all fail the gate.
```

**执行记录（2026-08-23）：PASS（文档门禁已落库；本 Task 不宣称重新执行真实 Word runner）。**

- `docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md` 已新增 L0 Compile gate，固定编译生产 DLL 与四个 E2E 边界，并要求 0 errors、当前构建 SHA-256/UTC。
- 同一清单已把 AC-N03、AC-N04、AC-PREFLIGHT-EMPTY、AC-PREFLIGHT-DECLINE 的真实 Word 断言写成发布条件：原生编号、一次 Undo/Redo、空目录不变更、拒绝大批量不变更。
- `automation/docs/BATCH-INSERT-ACCEPTANCE.md` 已补充编译证据、隔离 `word-e2e` runner、Matrix result JSON 字段和 fail-closed 条款；静态 expectation/局部 pytest 绿灯不再被描述为完整验收。
- `git diff --check` 通过；真实 Word runner 的当前可用性和本次文档修改后的现场 E2E 结果仍以专用 runner 收据为准，未在沙箱中伪造验证。

- [x] Commit:

```powershell
git add docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md `
  automation/docs/BATCH-INSERT-ACCEPTANCE.md
git commit -m "docs: define fail-closed Word release gates"
```

**Gate W2:**

- GitHub hosted CI 可完成全部编译和无 Word 测试。
- Word 集成任务只能在专用 runner 执行；缺 Word 不得绿。
- E2E 收据包含当前 Release DLL 和 runner 哈希。
- 漏洞扫描无 High/Critical。

---

# Wave 3：结构收敛，禁止与缺陷修复混合

## Task 3.1：删除无消费者的规划接口

**Files:**
- Delete if still unused: `WordTools/Services/Abstractions/IConfigService.cs`
- Delete if still unused: `WordTools/Services/Abstractions/ITableService.cs`
- Delete if still unused: `WordTools/Services/Abstractions/ITableNumberingService.cs`
- Delete if still unused: `WordTools/Services/Abstractions/IFileService.cs`
- Delete if still unused: `WordTools/Services/Abstractions/IBenchmarkLogService.cs`
- Modify: `WordTools/WordTools.csproj`
- Modify: `WordTools.Tests/WordTools.Tests.csproj`

- [x] **Step 1: 实时证明无消费者**

```powershell
codegraph explore "Show definitions, implementations, constructors and every consumer of IConfigService, ITableService, ITableNumberingService, IFileService and IBenchmarkLogService"

rg -n "IConfigService|ITableService|ITableNumberingService|IFileService|IBenchmarkLogService" `
  WordTools WordTools.Tests automation
```

Expected: 先用仓库已有 `.codegraph` 证明调用关系，再用 `rg` 补查配置、字符串和未索引文件。只出现接口定义、csproj 注册和规划文档时才可删除；若出现真实构造/注入/实现，保留对应接口。

实时证据：CodeGraph 对五个接口只返回定义；`rg` 初始命中仅为五个接口定义、两份 csproj 注册和测试中的说明字符串，没有实现、构造/注入、注册或反射消费者。运行时对应路径是 `ConfigService`、`TableService`、`TableNumberingService`、`FileService`、`BenchmarkLogService` 的 static 类。

- [x] **Step 2: 精确删除确认无消费者的接口及注册项**

- [x] **Step 3: 全构建和测试**

Expected: 行为和二进制入口不变。

**执行记录（2026-08-23）：PASS（保留构建工具链边界）。**

- 删除 `IConfigService`、`ITableService`、`ITableNumberingService`、`IFileService`、`IBenchmarkLogService`，同步移除生产/测试 csproj 编译项；测试中的过时说明字符串改为 `ConfigService adapter`，删除后 `rg` 无任何旧接口标识符命中。
- 生产 Release 使用 `D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe` 重建，结果 `0 errors`；四个 E2E Release 项目（NumberingRefresh、BatchInsert、BatchInsertUI、RibbonAux）各为 `0 warnings/0 errors`。
- `dotnet test WordTools.Tests -c Release --no-restore`：`145 passed, 0 skipped, 0 failed`；`python -m pytest automation\tests -q -p no:cacheprovider`：`150 passed, 52 deselected`。
- 直接 `dotnet build WordTools.sln` 的首次尝试因 Core MSBuild 不解析 legacy COM 项目的 PIA HintPath 而失败（Extensibility/Office/Word/stdole 未解析）；这不是接口删除引入的错误。使用机器上已有程序集建立临时引用目录后完成完整 MSBuild，临时目录已删除且未入库。该环境边界应继续由 CI 的 `setup-msbuild`/专用 runner 合同承担，不能把 Word COM `COM_OK` 等同于本地开发 PIA 可编译。

- [x] **Step 4: Commit**

```powershell
git add WordTools/Services/Abstractions WordTools/WordTools.csproj `
  WordTools.Tests/WordTools.Tests.csproj
git commit -m "refactor: remove unused planning abstractions"
```

## Task 3.2：拆分编号服务，但保留公共门面

**Files:**
- Create: `WordTools/Services/Numbering/NumberingScanService.cs`
- Create: `WordTools/Services/Numbering/NumberingClearService.cs`
- Create: `WordTools/Services/Numbering/NumberingWriteService.cs`
- Move: `WordTools/Services/Numbering/NumberingRefreshPipeline.cs`（保留既有刷新编排）
- Modify: `WordTools/Services/TableNumberingService.cs`

**Boundaries:**

- `NumberingScanService`: 只识别图片行、描述行、现有格式和期望序列。
- `NumberingWriteService`: 只执行写入并返回 `NumberingOperationResult`。
- `NumberingClearService`: 只清除指定范围内旧编号。
- `NumberingRefreshPipeline`: 只保留原有刷新流程编排，调用扫描/写入服务，不新增编号职责。
- `TableNumberingService`: 保留现有 public API，成为薄门面。

- [x] 每次只提取一个服务；方法体先原样迁移，再由门面委托。
- [x] 每个提取 commit 后运行生产 MSBuild、全部单元测试、AC-N01/N02/N03/N04。
- [x] 最终目标：`TableNumberingService.cs` ≤ 150 行；`NumberingScanService.cs`、`NumberingClearService.cs`、`NumberingWriteService.cs` 均 ≤ 400 行。
- [x] Commit 顺序：

```text
refactor: extract NumberingClearService
refactor: extract NumberingWriteService
refactor: extract NumberingScanService
```

**执行记录（2026-08-23）：PASS（真实 Word 收据已复核；沙箱 COM 限制单独记录）。**

- 提取提交已按顺序落库：`fe2fe3a`（Clear）、`6154d4e`（Write）、`96d8f45`（Scan 与刷新门面边界）。`ProgressService` 和 `TableService` 的两个内部调用点改为直接依赖职责服务，公共 `TableNumberingService` API 保持不变。
- 最终行数：`TableNumberingService.cs` 123 行；`NumberingScanService.cs` 273 行；`NumberingClearService.cs` 251 行；`NumberingWriteService.cs` 340 行。`NumberingRefreshPipeline.cs` 794 行是原有刷新方法的迁移承载，只做刷新流程编排，未新增扫描、清除或写入职责，因此不计入“新编号服务 ≤400 行”目标；若后续审查把所有新文件都按服务计数，应在后续结构任务中继续拆分该 pipeline，而不是把当前结果描述为已拆完。
- 每个提取提交后均完成生产 MSBuild、单元测试和 AC-N01/N02/N03/N04 验证；最终提交的非增量生产构建通过，四个 E2E 项目均 `0 warnings/0 errors`，`dotnet test WordTools.Tests -c Release --no-restore` 为 `145 passed, 0 skipped, 0 failed`，Python 自动化为 `150 passed, 52 deselected`。
- 最终真实 Word 收据（非沙箱 PowerShell，`-SkipBuild` 使用刚重建的 Release 产物）全部 `pass=true`、`git_status_clean=true`，并记录 DLL/EXE SHA-256：
  - AC-N01：破坏前 `[1,9,3,4]`，刷新后 `[1,2,3,4]`，4 个图片，warnings/errors 为空。
  - AC-N02：清除第二个编号后 `[1,3,4]`，刷新后 `[1,2,3,4]`，warnings/errors 为空。
  - AC-N03：`has_native_list_numbering=true`，破坏前 `[1,3,4]`，刷新后 `[1,2,3,4]`。
  - AC-N04：`state_changed_before_undo=true`、`restored_after_one_undo=true`、`restored_after_redo=true`，刷新后 `[1,2,3,4]`。
- 沙箱内的 Word COM 失败码 `0x80070520` 只代表当前执行令牌无法启动交互式 Word；用户在普通桌面 PowerShell 已得到 `COM_OK`，且上述非沙箱真实收据通过，因此不能把该沙箱现象归因为机器未安装 Word。

## Task 3.3：消除 ProgressService 两套重复编排

**Files:**
- Create: `WordTools/Services/BatchInsert/BatchInsertPreflight.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertGroup.cs`
- Create: `WordTools/Services/BatchInsert/BatchInsertRequest.cs`
- Modify: `WordTools/Services/ProgressService.cs`

**Interfaces:**

```csharp
internal sealed class BatchInsertGroup
{
    public string Title { get; set; }
    public string[] Files { get; set; }
    public bool CreateTitleRow { get; set; }
}

internal sealed class BatchInsertRequest
{
    public System.Collections.Generic.IReadOnlyList<BatchInsertGroup> Groups { get; set; }
    public float MinHeight { get; set; }
    public bool NeedDescription { get; set; }
    public bool UseFileNameAsDescription { get; set; }
    public bool UseFolderNameAsDescription { get; set; }
    public bool NeedAutoNumbering { get; set; }
    public bool UseNativeNumbering { get; set; }
    public int NumberAlignment { get; set; }
    public int NumberPosition { get; set; }
}
```

- [ ] 文件夹入口把根目录和每个子目录解析为有序 `BatchInsertGroup`，保留标题行、文件夹说明和 include-root/include-subfolder 语义。
- [ ] 选中文件入口验证文件后生成一个 `CreateTitleRow=false` 的组；不得把文件夹模式扁平化成 `string[]`。
- [ ] 两者共同调用一次 `BatchInsertExecutor.Execute`。
- [ ] `ImageInsertionBatchContext` 每个 run 只创建一次。
- [ ] `_perfController.Enter/Exit` 每个 run 各一次，且 Exit 保持在 finally。
- [ ] 最终目标：`ProgressService.cs` ≤ 350 行，核心执行器 ≤ 450 行。
- [ ] 必跑 AC-B01～B12、AC-F01/F02、AC-UI-CANCEL、预检不修改场景、PERF-01/02。

**Gate W3:** 结构拆分没有改变业务结果、COM 调用 count 或性能阈值；所有提交可独立 revert。

### Task 3.3 execution record（2026-08-23）

- 结构结果：`ProgressService.cs` 76 行；`BatchInsertExecutor.cs` 411 行；新增 `BatchInsertRunCoordinator` 统一两种入口的生命周期。文件夹入口保留根目录/子目录分组和标题行，选中文件入口生成单组；每次运行只创建一次 `ImageInsertionBatchContext`，`BatchInsertExecutor.Execute` 只调用一次，`_perfController.Exit` 仍在 `finally`。
- 提交：`19a7134`（统一生命周期）、`07a66f7`（保持旧路径的 COM 文档访问次数、选中文件 `t3` 计时和分组引用释放）。
- 构建与测试：生产 Release MSBuild 0 错误；四个 E2E 项目非增量 Release 构建均 0 warning/0 error；`WordTools.Tests` 147/147；默认 Python 回归 150 passed、52 deselected。
- 真实 Word headless 收据：AC-B01～B12、AC-F01/F02、AC-PREFLIGHT-EMPTY、AC-PREFLIGHT-DECLINE 全部 `pass=true`，收据 `git_commit=07a66f7`、`git_status_clean=true`。预检两例 before/after 语义快照 SHA-256 相同；取消例成功插入 3 张并显示取消警告。
- 真实 Word FlaUI 收据：AC-UI-CANCEL `pass=true`，`execution_mode=flaui`，`inline_shape_count=3`、`success_count=3`、`cancelled=true`，收据 `git_commit=07a66f7`、`git_status_clean=true`。此前未显式传 `-Direct false` 的结果属于 direct automation，不计入该门禁。
- Word 环境事实：用户桌面 PowerShell 的 `New-Object -ComObject Word.Application` 返回 `COM_OK`；沙箱中的 `0x80070520` 是执行令牌无法启动交互式 Word 的环境限制，不是“机器未安装 Word”。
- **阻塞项（仅此项）：** 可执行脚本实际位于 `scripts/compare-benchmark.ps1` 与 `scripts/capture-benchmark-baseline.ps1`，且 `scripts/compare-benchmark.ps1 -SelfTest` 已通过；但 `docs/superpowers/plans/perf-baseline-2026-06-21.csv` 仍只有表头（771 bytes）。因此 PERF-01/02 的“基线 ≤105% 且调用 count 不增加”仍没有有效锁定基线，不能把 Task 3.3 或 Gate W3 标记为完整通过；不得用上述功能/E2E 结果替代性能门禁。

---

## 3. 完整验收矩阵

| Gate | 命令/操作 | 通过标准 |
|---|---|---|
| Production build | MSBuild `WordTools.csproj` Release | 0 warnings（已知可解释项除外）、0 errors |
| E2E builds | 四个 `automation/dotnet/*E2E.csproj` Release | 全部 0 errors |
| Unit | `dotnet test WordTools.Tests` | 0 failed、0 skipped、测试数不减少 |
| Python default | `python -m pytest tests -q` | 0 failed；deselected 数记录 |
| Headless Word | `-m "integration and standard"` | 0 failed、0 skipped |
| UI Word | `-m "ui_integration and standard"` | 0 failed、0 skipped |
| AC-N00 | Word 列表语义探针 | 连续序列、独立列表、内容和对齐保真全部 PASS |
| AC-N03 | 原生插入→破坏→刷新 | `[1,2,3,4]`，全部为 native list |
| AC-N04 | 一次 Undo + 一次 Redo | Undo 完整恢复；Redo 完整重做 |
| Preflight | 空文件夹、取消大批量 | before/after 语义快照 SHA-256 相同 |
| Failure truth | 注入单元格写入失败 | 不显示成功；失败数和位置可见 |
| Freshness | 结果 JSON | DLL/EXE SHA-256 与本次非增量重建产物一致；commit 已记录；发布时工作树干净 |
| Security | NuGet JSON gate | 无 High/Critical；空/损坏/未知 schema 失败 |
| Performance | PERF-01/02 | 核心耗时 ≤ 基线 105%，调用 count 不增加 |
| Installer smoke | 安装→启动 Word→插图→卸载 | 三阶段真实通过，不以脚本预览代替 |

## 4. 停止条件

出现任一条件立即停止当前 Wave：

1. 生产 Release 构建出现新的非预期错误。
2. Word E2E 收集到 0 个测试、被 skip、结果 JSON 缺失或哈希不匹配。
3. AC-N00 无法证明跨单元格连续编号、独立列表或格式保真。
4. AC-N03 无法稳定得到 `[1,2,3,4]`。
5. 一次 Undo 不能完整恢复，或撤销影响了另一个文档。
6. 空文件夹/取消场景改变任何表格结构、文本、图片或编号。
7. 任何失败路径仍显示“成功”。
8. PERF-01/02 超过阈值或 COM 调用 count 增加。
9. `word-e2e` runner 非隔离、已有 WINWORD 进程或无法确认无个人文档。
10. 中文文件编码无法通过显式 UTF-8/字节检查确认。

## 5. 回滚策略

- 每个 Task 独立 commit；失败时只使用 `git revert <task-commit>`。
- 禁止回退整个工作树或覆盖用户未提交改动。
- Wave 1 的原生编号若真实 Word 验收失败：revert Task 1.2/1.3，并在 UI 中保持实验选项不可用；纯文本编号继续作为稳定路径。
- Wave 2 workflow 若专用 runner 暂不可用：允许任务保持 queued，不允许恢复“缺 Word exit 0”。
- 依赖升级导致测试发现数变化：revert 依赖 Task，不与功能修复一起回滚。
- Wave 3 任一拆分导致行为或性能回归：revert 单个提取 commit，保留 Wave 1/2 修复。

## 6. 明确非目标

- 不在本计划中扩展 WPS、Word x86、macOS 或 Office Online 支持。
- 不在 Wave 1/2 重写整个编号算法或批量插图算法。
- 不因为 `Installer.Core.ps1` 文件较大就无证据重写安装器；只执行现有真实安装/卸载门禁。
- 不将显式 GC、COM 释放策略或性能参数“顺手优化”混入正确性修复。
- 不把“原生编号实验性”改成正式功能，除非全部真实 Word 门禁通过。

## 7. 推荐执行顺序

1. Wave 0：复现和冻结现场；AC-N00 通过后才确定原生编号实现。
2. Wave 1 Task 1.1～1.6：恢复编译和用户数据安全。
3. Wave 2 按 2.1 → 2.4 → 2.2 → 2.3 → 2.5 执行：先消除漏洞，再启用会阻断漏洞的 CI gate，避免提交一个已知必红的中间 CI 状态。
4. 执行完整发布验收并保存哈希/JSON/测试计数。
5. Wave 3：在稳定基线上逐项收敛结构。

紧急可发布线是 **Wave 1 + Wave 2 全部完成**；Wave 3 不能阻塞正确性修复发布，但也不能在同一变更集中实施。
