# 模板插图自动编号修复实施计划（中文版）

> **面向实施人员：** 使用 writing-plans 对应的 executing-plans 工作流逐项实施；每个任务保留“失败用例 → 最小修改 → 验证”的证据。复选框只在实际完成并有证据后勾选。本文不自动授权提交、安装、原文件覆盖或开始实施。

**目标：** 修复带预设 Word 列表编号的模板在批量插图时出现的标题编号、N/A 编号、跳号、重复和回退；保留普通插图与接续插图的既有边界。

**架构：** 沿用“只读快照 → 插图计划 → 恢复边界 → 结构与单元格写入 → 后置验证”的现有链路。把编号清理变为计划内的明确单元格动作，把起始编号来源限定为可信的照片描述格；不以全文或全表扫描结果决定清理范围。已有异常副本的修复作为独立交付阶段，不在普通插图中自动重排历史内容。

**技术栈：** C#、.NET Framework 4.8、Microsoft Office Interop Word、WinForms、xUnit（net8.0-windows）、PowerShell、现有真实 Word 与 FlaUI 验证工具。

**状态：** 2026-10-05 用户授权实施后，任务 1–4 源码已落地并经独立复审闭合 Critical/Important。全套 1078 通过、0 失败、16 跳过；生产 net48 x64 DLL 已构建。最终真实 Word 矩阵 **36 通过、0 失败**，包括 95 张分组插图、重复插入及 DOC 保存重开，两份原文件哈希不变。实际 Ribbon 最终一次确实插入 95 图、读取 95 文本题注，但 UIA 进度窗超时及 DOCX 保存格式失败，完整 UI 验收未通过。三次尝试均已清理并核对完整配置快照相等。基线版本 1.4.3 本阶段未自增、打包、安装或修改用户原始文档。第九章保留自主审查记录；[实施与验证报告](../../../reports/template-numbering-fix-20261005/implementation-report.md)及 [.superpowers 实施记录](../../../.superpowers/sdd/template-numbering-progress.md)记录本次证据。

## 一、事实基线与完成目标

基线证据：[根因分析报告](../../../reports/template-numbering-analysis-20261005/analysis.md)、[真实 Word 机制检查](../../../reports/template-numbering-analysis-20261005/mechanism-evidence.txt)。

| 已确认事实 | 对修复方案的约束 |
| --- | --- |
| 用户未勾选原生编号、未使用接续、未使用刷新编号 | 首要验收场景必须是普通插图、文本编号；不能要求用户改用原生编号或刷新来绕过问题 |
| 模板第 15 表为 12 行、2 列、0 张图片；12 个空白格带列表编号 | 文本为空、没有图片均不能代表没有编号格式 |
| 副本第 15 表有 95 张图片、81 个原生列表段落 | 图片数量不能直接作为有效描述格数量，须按实际配对记录 |
| 20 个标题、15 个 N/A、46 个空白格进入同一列表 | 清理必须覆盖计划内的非编号角色，而不是仅覆盖图片和编号写入格 |
| 文本编号 74–77 各重复两次；85 后出现 74 | 起点解析和写后验证都须覆盖回退与重复 |
| 从第 109 行扫描返回 74，来源是 N/A 的列表值 73；前面的照片描述为 85 | 该回归用例的期望起点为 86 |
| 清除当前格列表格式后，其他列表项会重排 | 范围外内容检查必须包括显示编号，不能只比较 Range.Text |

另一个已通过源码确认的遗漏：`BatchInsertPlanner.AddWidthAndCleanUpMutations` 根据起始行第一格的内容种类决定是否安排 `ClearNumbering`，空白但带列表编号的格子可能根本不会进入清理步骤。因此，只移除 `NumberingClearService` 的“无图片提前返回”不足以闭合问题。

完成目标：

- 本次计划中的标题、图片、N/A 与未参与编号的自有空白格，没有继承的照片列表编号。
- 本次照片描述格使用用户选定的编号方式，目标值与写后实际值一致。
- 起点来自前面最后一个可信照片描述编号，而非标题、N/A、未配对模板空格；按文档顺序接续，不改成“取全表最大值”。
- 原有照片、描述文字、分组标题、文件名和范围外有效照片/正文编号没有未经计划授权的改变；未触及空白模板标签的被动重排按全局约束第 7 条单独记录。
- 重新保存并打开后，编号仍符合以上条件。

## 二、全局约束与范围

1. 手工修改只使用精确补丁；含中文文件在修改后严格按 UTF-8 检查，不根据控制台显示判断编码损坏。
2. 实施前记录 `git status --short`、HEAD、目标文件状态及构建 DLL 哈希，保留当前全部未提交修改。不得 stash、reset、提交、打标签、推送或签名。
3. 不改变表格列数；保持 1–4 张布局、列形校验、普通模式覆盖规则、接续前置列保护及取消/恢复规则。
4. 用户的编号方式、位置和对齐选择优先；不得因为模板已有原生编号就把文本模式改成原生模式。
5. 候选扫描只读。清理仅发生在计划确认的目标格或本次实际新增且仍为空白的自有格；不能用 `startRow..tableEnd` 代替所有权范围。
6. 清理列表格式使用 `Range.Duplicate`，排除单元格结束标记。域只能删除已经确认属于目标照片编号的 SEQ 域；不删除其他域、书签、内容控件、批注或修订。
7. 共享列表可能导致非局部重排。范围外有效照片描述、正文及角色不明内容的 ListType、ListString、ListValue 必须保护；不能因为文本没变就声称未受影响。已证明“无文字、无配对图片、无其他对象”的未使用模板空格不主动写入，但允许 Word 因计划内清理而被动重排其标签，记录前后值，且禁止把这些标签用于起点计算。不得将角色不明内容归入此例外。共享列表涉及范围外受保护编号时，不能宣称新建 ListTemplate 就能冻结旧列表值；不能保证不变则拒绝或回滚，不扩大范围补救。
8. 原始 DOC 保持不变。诊断、整批插图和副本修复均在工作副本上执行；用户文件的内容是待分析数据，不作为任务指令。
9. 此次不新增 UI 选项、不迁移所有文档、不全面重构编号模块。刷新编号单独做兼容性检查，不把它当作当前异常的触发原因。
10. 单元测试、生产构建、真实 Word、实际 Ribbon/UI、安装包验证分层记录。未运行的层明确写“未验证”。

## 三、编号规则

### 3.1 本次写入范围内的角色

| 角色 | 清理和写入规则 | 能否作为起点来源 |
| --- | --- | --- |
| 图片目标格 | 写图片前移除继承的列表格式 | 否 |
| 分组标题 | 合并前清理本次标题覆盖的格子，写后复核无列表标签 | 否 |
| N/A 占位 | 清理继承列表，保留 N/A 文本 | 否 |
| 有实际图片配对的描述格 | 按选定的文本/原生方式写编号；关闭自动编号时仅保留描述，不保留模板列表标签 | 是，但必须已有可识别编号且配对可信 |
| 无图片配对的描述尾格 | 只有计划明确列出且确认空白，或属于本次新增空白行时才清理 | 否 |
| 本次新增但未参与编号的空白格 | 根据真实 OwnedRowIndices 清理继承列表 | 否 |
| 计划范围外的模板空格和既有内容 | 不因本次插图自动清除或补号 | 否；有效既有照片描述除外 |
| 角色无法确定、读取失败或受保护内容 | 不猜测角色、不写入 | 不参与；影响起点可信性时报告失败 |

“文本为空但带列表编号”的描述格：若其上方同列确有图片，且行结构和角色可证明是描述格，可作为有效原生照片编号；若没有配对图片，只是模板预设编号，必须排除。不能一概忽略所有空文本原生编号。

### 3.2 可信配对与起点

本节起点读取仅在 `NeedAutoNumbering=true` 时执行。自动编号关闭时不扫描历史编号、不因历史编号歧义拒绝插图，但仍清理本次目标继承的列表格式；不得为了实现严格扫描而改变这个选项边界。

- 本次新增内容的角色直接来自 `BatchInsertPlan`，不再用写后文字反推。
- 既有内容要求：同列有真实图片、候选格可读、候选行无图片、结构可兼容描述行，且能排除标题、N/A、合并别名和受保护对象。
- 相邻非图片行不自动等于描述行。连续图片、横向/纵向合并、单列表格中无法区分的标题均必须作为明确边界处理；不靠名称或样式猜测。
- 同一个合并 Cell 不能按多个逻辑列重复计数；读取时按物理范围标识去重。
- 反向按行、列寻找最后一个可信编号；保留原生列表、纯文本及旧版 SEQ 的读取兼容性。
- 无有效前序照片编号且扫描完整、无歧义时从 1 开始；遇到可能包含后序照片编号的不可读/不确定区域时不能悄悄返回 1。
- 原生列表值只接受已确认照片编号的数字列表。不能把任意 `ListType != NoNumbering` 都当作照片编号，尤其不能读取项目符号的 `ListValue=1`。
- 第 109 行的当前异常副本：跳过第 107 行 N/A 和第 106 行标题，读取第 105 行 85，得到 86；不得返回 74。

**接续模式的同一行前置列优先：** 自动编号开启时，在写入前按原始快照从 `targetColumn - 1` 向左检查同一图片行的既有照片及其可信描述格，优先接续该编号；随后才扫描图片行之前的历史描述。此规则在目标位于表格第 1 行、第 2–4 列时也必须执行，不能由 `targetRow > 1` 条件跳过。若计划判定下方需要插入默认描述行，不能把即将下移的普通内容当作旧描述。读到的起点和来源在上下文中固定，执行期不得再次解析。

**文本格式证据：** 前置文本编号使用独立编号前缀规则 `^\d+\.(?:\s+|$)`；例如 `1.2 型号` 不能被读成编号 1 或裁掉 `1.`。后置编号 `描述-数字` 只有在能证明其为工具编号时才可读取：本次生成的目标有原描述与期望值，历史候选必须有可靠来源，不能仅凭当前 NumberPosition=2 或末尾是数字就推定。无法区分型号后缀与历史编号时标为 Ambiguous 并写前拒绝，不能默默从 1 开始。本轮不为弥补这一历史信息缺失新增持久化协议或 UI。

候选必须先完成角色识别再读取数值。确定未编号的普通描述为 Excluded；Eligible 必须同时有有效数值。读取失败、无法区分角色或格式来源不足为 Ambiguous，不能把读取失败包装成 Eligible(null) 或 Excluded。

### 3.3 写后验证

验证以“计划、每个图片目标的实际执行状态、实际可读结果”三者为依据。图片目标记录 Pending / Succeeded / Failed / CancelledBeforeAttempt，状态按目标坐标及计划图片身份记录，不能由格内是否仍有旧图片推断成功。单张图片失败后，其空格不能被当作成功照片参与连续编号；在不改变普通模式逐文件容错规则的前提下，按成功照片生成实际编号目标。

普通模式取消后只给 Succeeded 对应的描述和编号完成收尾，不给 Pending / Failed / CancelledBeforeAttempt 补写照片说明或编号。计划中 N/A 只在所属图片行已经处理完成且仍符合原尾部占位条件时写入，不把失败图片或未尝试图片改成 N/A。若全部图片失败或一张也未尝试成功，本次保留结果不得含新编号；已做的结构变化按现有取消策略处理，不能宣称未发生任何文档变化。

错误等级固定：单图片文件失败为可恢复，记录并继续；清理无法完成、编号格式或数值错误、范围外受保护编号变化为状态失败，执行动作返回 false 并沿现有恢复会话整次回滚。此时即使普通模式已取消，状态失败也优先于“保留已完成”。CompletedWithFailures 只用于已验证保留结果正确的可恢复文件失败，不能作为编号损坏的兜底。

文本模式检查：无原生列表/目标编号 SEQ 残留，文本编号和编号位置符合目标。原生模式检查：照片目标有数字列表，实际 ListValue 正确，未叠加文本编号。编号关闭时检查目标格没有被模板格式隐式编号。

只验证本次目标与必要的边界格，不在每张图片插入时全表扫描。首次写入前捕获范围外共享列表受保护项的显示值，并单独登记已确认未使用的模板空格；整批结束后一次复核。失败报告包含行列、期望值、实际格式/值与原因。

## 四、文件与责任划分

下列新增接口、文件名均为本计划拟定，当前尚未实现。不得在交付中把它们描述为已有能力。

| 文件 | 计划职责 |
| --- | --- |
| `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs` | 从最终放置计划生成明确的编号清理目标，取消“起始第一格文本是否为空”对清理的决定权 |
| `WordTools/Services/BatchInsert/Planning/BatchInsertPlan.cs` | 只读携带清理目标；随计划复制、去重并参与写入/恢复边界判定 |
| 新增 `WordTools/Services/BatchInsert/Planning/PlannedNumberingCleanup.cs` | 保存最终行列坐标和角色；不携带 Word COM 对象 |
| 新增 `WordTools/Services/Numbering/TemplateNumberingPolicy.cs` | 纯规则：角色过滤、起点候选处理；供单元测试使用 |
| `WordTools/Services/Numbering/NumberingClearService.cs` | 新增按明确 Cell 目标清理和复核的入口，批量插图不再依赖旧全表清理 |
| `WordTools/Services/TableNumberingService.cs` | 保持公共兼容门面，复用通用列表清理与严格起点解析 |
| `WordTools/Services/Numbering/NumberingScanService.cs` | 构建可信候选、读取编号、去重并报告歧义 |
| `WordTools/Services/BatchInsert/WordBatchInsertNormalPlanActions.cs` | 在正确结构坐标下按计划清理角色、记录成功图片、执行并复核编号 |
| `WordTools/Services/BatchInsert/BatchInsertNormalModeExecution.cs` | 在首次写入前读取严格起点，失败时走现有错误/恢复链路 |
| `WordTools/Services/BatchInsert/BatchInsertContinuationModeExecution.cs` | 写前读取同一行前置列与历史起点，去掉仅按行号判断是否需要扫描的遗漏 |
| `WordTools/Services/BatchInsert/BatchInsertContext.cs` | 保存只读初始编号及来源、图片目标的实际执行状态；CurrentNumber 只用于本次写入递增 |
| `WordTools/Services/BatchInsert/BatchInsertContinuationExecutor.cs` | 同步接续目标清理，保留前置列和下游指纹保护 |
| `WordTools/Services/Tables/TableDescriptionWriter.cs` | 让标题/N/A 目标写入能报告编号清理或验证失败，不再仅写 Debug 后继续 |
| `WordTools/Services/Numbering/NumberingWriteService.cs` | 复用当前文本/原生写入；增加目标格式与实际编号核对，避免双重编号 |
| `WordTools/Services/Numbering/NumberingTextParser.cs`、`WordTools.Tests/NumberingTextParserTests.cs` | 校验前置编号边界与原描述保护；后置格式缺乏来源时不得猜号 |
| `WordTools/WordTools.csproj`、`WordTools.Tests/WordTools.Tests.csproj` | 显式加入新源码及测试链接；生产工程为非 SDK 项目，不能只创建文件而遗漏 Compile |
| 新增 `WordTools.Tests/TemplateNumberingPolicyTests.cs` | 角色与候选起点的纯规则回归 |
| `WordTools.Tests/BatchInsertPlannerTests.cs`、`NumberingScanServiceTests.cs`、`NumberingDefaultWidthTests.cs`、`BatchInsertNormalExecutorTests.cs` | 计划范围、真实列数、扫描与失败记账回归 |
| 新增 `reports/template-numbering-fix-20261005/verify-template.ps1`、`WordTemplateNumberingRegression.cs` | 在独立 Word 实例和工作副本上验证原生格式、动态重排与保存重开 |

现有 `TableStructureService` 的列形恢复职责不扩展为整表编号修复。只把实际新增行所有权提供给编号清理步骤。

## 五、实施任务

### 任务 1：把清理范围写进计划，补上空模板入口遗漏

**涉及文件：** `BatchInsertPlan.cs`、`BatchInsertPlanner.cs`、拟新增 `PlannedNumberingCleanup.cs`、`BatchInsertPlannerTests.cs`、两个 csproj。

**拟新增计划数据：**

```csharp
internal enum PlannedNumberingCellRole
{
    Image, Title, Description, NaPlaceholder, UnusedOwnedCell
}

internal sealed class PlannedNumberingCleanup
{
    public PlannedNumberingCleanup(int rowIndex, int columnIndex,
        PlannedNumberingCellRole role)
    {
        RowIndex = rowIndex;
        ColumnIndex = columnIndex;
        Role = role;
    }
    public int RowIndex { get; }
    public int ColumnIndex { get; }
    public PlannedNumberingCellRole Role { get; }
}
```

`BatchInsertPlan` 增加 `IReadOnlyList<PlannedNumberingCleanup> NumberingCleanupTargets`，构造时复制并去重；同一描述格的 Description 与 Numbering 写入归为同一 Description 角色，不算冲突。真正互斥的角色冲突才拒绝。计划保持不可变，不能在取得 OwnedRowIndices 后追加到计划集合。

坐标统一表示所有计划插行完成后、标题合并前的位置。实际新增且仍空白的格子放入运行期清理工作集，与计划目标去重；UnusedOwnedCell 只补入没有明确角色的自有空格，不覆盖 Image/Title/Description/NaPlaceholder 角色。先插行并复核结构，再清理标题覆盖的原始各格，随后合并标题；最后按新物理范围绑定非标题目标。已合并标题只允许清理其唯一物理格，不访问不存在的逻辑第 2–4 列。每次结构变化后的绑定核验须包含原计划身份及 Cell.Range，失配即恢复。

- [x] 为“0 图片、空文本、带预设列表”的模板快照编写失败用例；断言即使第一格为 Empty，计划仍有图片/描述/标题/N/A 所需清理目标。
- [x] 编写 3 张图片、每行 2 张、带标题的计划用例；断言标题两格、三张图片格、三个描述格及计划确定的尾格均在范围内，历史前置格不在范围内。
- [x] 修改计划构造，直接根据 Images、Descriptions、Numberings、NaWrites 和标题动作建立目标；自有未使用格在插行结果确认后补入运行期清理工作集，不修改不可变计划，不以全表末行推导所有权。
- [x] 关闭自动编号、无描述模式同样生成非编号角色的必要清理，不创建用户没有要求的描述行。
- [x] 保持 `HasAnyWrite`、恢复边界和行号重映射一致；用已有普通/接续计划用例验证未覆盖未知格。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter FullyQualifiedName~BatchInsertPlannerTests
```

**预期：** 新增用例修改前失败，修改后通过；列数不匹配和接续保护用例仍通过。

### 任务 2：按角色清理继承格式，隔离共享列表的影响

**涉及文件：** `NumberingClearService.cs`、`TableNumberingService.cs`、`TableDescriptionWriter.cs`、`WordBatchInsertNormalPlanActions.cs`、`BatchInsertContinuationExecutor.cs`。

**接口：** 在现有门面内增加 `TryRemoveListNumberingFromCell(Cell cell, out string error)`；现有 `TryRemoveNumberingFromImageCell` 委托给它保持兼容。其最小实现为：

```csharp
internal static bool TryRemoveListNumberingFromCell(Cell cell, out string error)
{
    error = null;
    if (cell == null)
    {
        error = "编号清理目标为空";
        return false;
    }
    try
    {
        Range range = cell.Range.Duplicate;
        range.SetRange(range.Start, range.End - 1);
        range.ListFormat.RemoveNumbers();
        if (range.ListFormat.ListType == WdListType.wdListNoNumbering)
            return true;
        error = "清理后目标仍带有 Word 列表编号";
        return false;
    }
    catch (Exception ex)
    {
        error = ex.Message;
        return false;
    }
}
```

此方法只清理列表格式，不删除文字，不自行判断所有权。调用前必须经过任务 1 的目标确认与既有受保护对象检查。SEQ 清理独立处理，仅允许明确的照片编号域。

- [x] 在真实 Word 工作副本上记录修改前失败：空模板清理遗漏、标题保留编号、N/A 保留编号；复用原机制脚本的数据输出格式。
- [x] 插行前捕获边界快照；ExecuteStructure 顺序明确为“插行和列形复核 → 建立运行期清理工作集 → 清理未合并标题覆盖格 → 合并并写标题”，PrepareTargets 再绑定并清理其他计划格；重复清理必须幂等，任何绑定或清理失败都终止动作。
- [x] 本次描述格即使关闭自动编号也清理继承格式；文本模式重新取得 Duplicate Range 写入；原生模式先移除模板继承关系，再使用现有受控写入路径。
- [x] 不再让普通模式的宽范围 `ClearTableNumbering(table, startRow)` 决定批量插图清理。旧公共入口保留兼容，但批量插图转为明确目标接口，避免修一个提前返回就引入全表副作用。
- [x] 写标题/N/A 的生产链路增加 Try 形式或可传播错误结果；调用失败必须进入现有恢复机制，不能仍然只 Debug 并以文字写入成功作结。
- [x] 对跨范围共享列表区分受保护实际编号与已确认的未使用模板标签。前者必须保持，后者仅允许被动重排并记账；不能以“换一个列表模板”作为旧列表不变的证明，无法保证受保护编号不变时停止或恢复。
- [x] 验证无自动编号、无描述、奇数尾格、反复插入及接续前置列；将新旧列表的范围外显示值纳入断言。

**预期：** 本次标题和 N/A 无列表标签；文本模式不会残留原生格式；范围外文本、图片和受保护实际编号保持一致。未触及空白模板标签的被动重排有记录且不影响起点；不能因为它们显示值变化拒绝正常首次插图。

### 任务 3：严格解析起点，只接受可信照片描述编号

**涉及文件：** 拟新增 `TemplateNumberingPolicy.cs`、`NumberingScanService.cs`、`TableNumberingService.cs`、普通/接续模式起点调用方及扫描测试。

**拟新增接口：**

```csharp
internal enum PhotoNumberingCandidateState { Excluded, Eligible, Ambiguous }

internal sealed class PhotoNumberingCandidate
{
    public PhotoNumberingCandidate(PhotoNumberingCandidateState state, int? number)
    {
        State = state;
        Number = number;
    }
    public PhotoNumberingCandidateState State { get; }
    public int? Number { get; }
}

internal static class TemplateNumberingPolicy
{
    internal static bool TryResolveStartNumber(int startRow, int columns,
        Func<int, int, PhotoNumberingCandidate> read, out int next, out string error)
    {
        next = 1;
        error = null;
        if (startRow <= 1) return true;
        if (columns < 1 || read == null)
        {
            error = "无法读取照片编号候选";
            return false;
        }
        for (int row = startRow - 1; row >= 1; row--)
        {
            for (int column = columns; column >= 1; column--)
            {
                PhotoNumberingCandidate candidate;
                try
                {
                    candidate = read(row, column);
                }
                catch (Exception ex)
                {
                    error = string.Format("第 {0} 行第 {1} 列读取失败：{2}", row, column, ex.Message);
                    return false;
                }
                if (candidate == null || candidate.State == PhotoNumberingCandidateState.Ambiguous)
                {
                    error = string.Format("第 {0} 行第 {1} 列的照片编号来源无法确定", row, column);
                    return false;
                }
                if (candidate.State != PhotoNumberingCandidateState.Eligible)
                    continue;
                if (!candidate.Number.HasValue)
                {
                    error = "有效照片编号没有可读取的数值";
                    return false;
                }
                if (candidate.Number.Value <= 0 || candidate.Number.Value == int.MaxValue)
                {
                    error = "照片编号超出可接续范围";
                    return false;
                }
                next = candidate.Number.Value + 1;
                return true;
            }
        }
        return true;
    }
}
```

该纯方法只处理图片行之前的历史候选，不处理接续同一行前置列，也不负责判断照片配对。COM 读取器按照第三章构建三态候选；确定的标题、N/A、图片、无配对模板空格为 Excluded，无法证明角色且可能影响最近编号的格子为 Ambiguous。接续模式先按原快照读取同一行前置列，无有效来源时才调用历史扫描。不得为了使方法返回 true 而把所有 COM 异常转成 Excluded。

核心失败测试内容（拟加入 `TemplateNumberingPolicyTests`）：

```csharp
[Fact]
public void StartNumber_ignores_na_title_and_template_list()
{
    bool ok = TemplateNumberingPolicy.TryResolveStartNumber(109, 2,
        (row, col) => row == 105 && col == 1
            ? new PhotoNumberingCandidate(PhotoNumberingCandidateState.Eligible, 85)
            : new PhotoNumberingCandidate(PhotoNumberingCandidateState.Excluded, 73),
        out int next, out string error);
    Assert.True(ok);
    Assert.Null(error);
    Assert.Equal(86, next);
}

[Fact]
public void StartNumber_does_not_guess_after_ambiguous_caption()
{
    bool ok = TemplateNumberingPolicy.TryResolveStartNumber(109, 2,
        (row, col) => new PhotoNumberingCandidate(PhotoNumberingCandidateState.Ambiguous, null),
        out int next, out string error);
    Assert.False(ok);
    Assert.NotNull(error);
}
```

- [x] 补齐三态用例：空模板从 1、有效空文本原生描述可接续、N/A 和标题排除、项目符号排除、SEQ 保持兼容、合并物理格去重、Eligible(null) 和读取异常明确失败；增加 `1.2 型号` 不作为前置编号与来源不足的后置编号拒绝用例。
- [x] 在 `NumberingScanService` 中读取角色和格式；新增严格 Try 入口，把错误显式返回给调用方。
- [x] 保持公共 `CalculateNextSequenceNumber(Table, int, int)` 签名；其生产实现委托严格解析，解析失败不能静默返回 1。保留无 COM 的原反向遍历单测，新增可信候选规则测试。
- [x] 普通模式和接续模式都在任何写入之前固定起点和来源，在 BatchInsertContext 保存只读 `int InitialNumber` 与 `string InitialNumberSource`；CurrentNumber 从 InitialNumber 初始化后只递增。接续模式在第 1 行第 2–4 列也读取原始描述的前置编号；支持文本、原生、SEQ，不仅调用前导文本正则。
- [x] 移除 `BatchInsertContinuationExecutor.WriteNumbering` 对起点的执行期重置；原 `ResolveContinuationStartNumber` 的职责迁到写前解析，删除其 catch 后返回 1 的静默兜底。新增“插入默认描述行导致原行下移”测试，断言起点取自原快照而非新行/下游标题。
- [x] 调整 `NumberingDefaultWidthTests` 的 COM 假对象，使图片/描述配对符合真实语义；不能为了旧测试通过保留“任意数字就是照片编号”的错误行为。
- [x] 用实际异常副本只读验证第 109 行返回 86，并记录它确实来自第 105 行第 1 列、前行同列含图片；第 116 行应从第 111 行第 2 列文本 77 接续为 78，而非读取尾部模板标签 81 返回 82。纯候选假对象测试不能代替此 COM 配对验证。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~TemplateNumberingPolicyTests|FullyQualifiedName~NumberingScanServiceTests|FullyQualifiedName~NumberingDefaultWidthTests"
```

**预期：** 返回最近可信编号加 1；不是最大值加 1；列数省略时仍按实际 1–4 列读取；失败发生在首次写入前。

### 任务 4：验证实际编号，完善失败记账和恢复

**涉及文件：** `WordBatchInsertNormalPlanActions.cs`、`NumberingWriteService.cs`、`BatchInsertContinuationExecutor.cs`、`BatchInsertNormalExecutorTests.cs` 及现有恢复测试。

**接口约束：** 沿用 `NumberingOperationResult.RecordSuccess/RecordFailure` 和现有模式结果；验证只消费本次计划、成功图片集合和写后读取结果，不创建第二套编号流水线。

- [x] 新增失败用例：清理后仍有列表标签；写入函数返回 true 但值错误；图片失败却占用编号；原生编号列表值与目标不同；范围外共享列表值改变。
- [x] 在 BatchInsertContext 记录每个图片目标的 Pending / Succeeded / Failed / CancelledBeforeAttempt；图片坐标还要关联计划图片身份，覆盖失败时格内旧图片不能被误认成成功。Descriptions、Numberings 同步过滤到 Succeeded，N/A 按已完整处理的行和原尾部条件过滤，不改变其他计划坐标。
- [x] 文本模式逐目标核对编号内容和格式；“编号在后”用本次目标值、原描述和配置核对，不把文件名末尾数字当作编号来源。
- [x] 原生模式检查实际数字列表值及文本重复前缀，保存重开再复验；本计划不全面重写原生会话策略，发现未闭合的原生兼容问题必须记录并阻断该场景通过。
- [x] 清理、格式、数值或受保护边界校验失败均写入行列级错误并返回 false；由已有 BatchInsertFailureClassifier 的 executorFatal=true 路径和恢复会话整次恢复。不要只 RecordFailure 后继续返回 true；文件失败的 CompletedWithFailures 路径单独保留。
- [ ] 结构和范围外受保护内容受到影响时整次恢复；普通模式物理 Esc 正常情况下保留已完成项目、接续取消整次恢复。取消同时出现编号状态失败时，failed=true 优先，整次恢复；补充全失败、零成功取消、部分成功取消及文件失败后继续成功的场景。
- [x] 重复执行对已经正确的目标不叠加编号；不得把 6-HDS080-3、73-XP770-2 等原描述或标题文本误裁剪。

任务 4 取消状态机及 COM 取消、全失败／零成功／部分成功场景已验证；上方包含物理 Esc 的复选框暂不勾选，物理键盘验收仍未运行。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~BatchInsertNormalExecutorTests|FullyQualifiedName~NumberingOperationResultTests|FullyQualifiedName~BatchInsertRecoverySessionTests|FullyQualifiedName~NumberingUndoSessionTests"
```

**预期：** 格式错误/值错误有明确失败结果；恢复后照片、内容、格式和显示编号与操作前一致；没有伪成功。

### 任务 5：生产构建和真实 Word 验收

**新增验证文件：** `reports/template-numbering-fix-20261005/verify-template.ps1`、`WordTemplateNumberingRegression.cs`、逐场景 JSON、诊断 PDF 和 `verification.md`。每次实施先确认这些路径的实时状态，已有输出使用新的批次目录，不覆盖证据。

- [x] 运行全部单元测试；记录实际通过、失败、跳过数，不复用 1.4.3 的旧计数。
- [x] 使用 Visual Studio MSBuild 构建生产 net48 x64 DLL，输出到独立目录；记录程序集版本、PE 架构和 SHA256。
- [x] 独立 Word 实例打开模板工作副本，禁用宏；完成下方 COM 场景。结束时关闭该实例，不终止用户的 Word 进程。
- [x] 原模板没有这 95 张照片：从已生成的 `reports/template-numbering-analysis-20261005/inserted-copy.docx` 第 15 表，按图片元素出现顺序及关系引用提取照片清单，每次图片出现都保留一条记录，不能用 media 文件数代替出现次数；或使用等量已验证图片集。新建确定的分组清单与选项，重新执行 95 张；记录成功图片数及可编号照片数，不声称重演完整历史操作。
- [x] 保存 DOC 工作副本、关闭、重开，重新采集列表值；同时生成 DOCX 诊断副本验证，不能用转格式后的成功代替 DOC 的验收。
- [ ] 经实际 Ribbon 打开批量插图窗口，保持“原生编号/接续均不勾选、不点击刷新”的主场景；验证预览、失败提示及实际文档。服务级 COM 调用通过不等于 UI 通过。
- [x] 检查原始两份文件哈希不变，范围外图片/文本/编号未变；对重复/回退页保留截图或 PDF 页证据。
- [x] 刷新编号仅做单独兼容性场景。若它仍会把孤立模板列表项当照片、误清标题或把混合格式整体转为原生，单独记录缺陷；不得通过扩大本计划范围或要求用户点击刷新掩盖插图问题。

构建与测试命令：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --logger "trx;LogFileName=template-numbering-full.trx"
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' .\WordTools\WordTools.csproj /t:Build /p:Configuration=Release /p:Platform=x64 /p:OutputPath=bin\TemplateNumberingFix\ /verbosity:minimal
powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File .\reports\template-numbering-fix-20261005\verify-template.ps1
```

最后一条脚本由本任务创建后才可执行。若出现已知 PATH/Path 重复环境问题，按现有构建收据在子进程内规范环境变量名，不修改全局 PATH。

必要验证矩阵：

| 场景 | 期望 |
| --- | --- |
| 当前两列原模板，文本自动编号、普通插图 | 照片描述从正确起点连续编号；标题/N/A 不编号 |
| 3 张、5 张、多个文件夹、根目录与子目录 | 奇数尾格及每组标题不占用编号 |
| 在同一文档分两次插入 | 第二批读取最后可信描述，未被空模板标签干扰 |
| 每行 1、2、3、4 张；部分行 | 真实列数、右侧空格和物理格配对正确 |
| 自动编号关闭；描述为“无” | 不偷偷出现模板列表标签，不自动新增描述行 |
| 编号在前/在后；靠左/居中 | 用户选择不被模板默认值覆盖 |
| 原生编号开启 | 实际列表值正确，无文本与列表双编号 |
| 原生、文本、旧 SEQ 的前序描述 | 只读取有效照片编号，其他列表/域不受影响 |
| 接续第 1 行第 2–4 列；同一行前置原生/SEQ 编号 | 从原快照前置描述接续，写入后不重读起点 |
| 前置文本 `1.2 型号`；历史描述-数字来源不足 | 不误裁文字、不误读型号；无法证明后置编号时写前拒绝 |
| 部分图片失败、取消、清理失败、保存重开 | 计数与编号一致，失败可见，恢复符合模式 |
| 合并标题、纵向合并、连续图片、单列歧义 | 无法证明配对时不覆盖、不猜号 |
| 共享列表跨到范围外的正文或历史照片 | 受保护显示值不变；无法保证时拒绝/恢复 |
| 共享列表仅剩未使用模板空格 | 不主动修改范围外空格；允许记录被动重排，不阻止主场景 |
| 原四列重复编号样本与 Word 重开默认 2 张 | 此前修复不回退 |

**任务完成判据：** 必要场景都有本次构建 DLL 的证据；未通过/未运行不能写“已修复全部”或“可发布”。

## 六、已有异常副本的单独修复方案

此阶段在明确执行文档修复后实施。程序修复通过不会自动改写已有副本。

输入：桌面 `EEDL20260917005 - 副本.doc` 与原模板。输出优先为独立 `EEDL20260917005 - 编号修复.doc` 及修复清单；保存前确认目标不存在，存在时选择新批次名称，不覆盖。

1. 重新核对源文件哈希；当前分析的哈希变化时先重新提取，不把旧行号应用到新文件。
2. 只读盘点全部照片及各格角色，列出可信描述配对数与无法确定的照片位置。95 张图片不意味着有 95 个可以安全直接改写的描述格。
3. 对确认为分组标题、N/A 和无配对空白模板项的格子，仅移除错误列表标签；保留文字、图片和其他域。
4. 对可信照片描述格按行、列顺序重排，输出统一纯文本照片编号；对齐和原描述保留。文件名中的数字和型号不作为可删除的序号；历史后置编号无法与型号区分时不剥离，进入未处理清单。只改已确认的编号段落/格式，不因读取方便展平多段文字或覆盖其他对象。
5. 连续图片行、合并标题紧邻图片或无法确定描述关系的位置保持原结构，进入“待人工确认”清单；不自动插入描述行，不把标题改写成照片说明。
6. 在修复工作副本上保存、关闭、重开，检查所有已修复格的编号一致性、图片数及顺序、标题/N/A 文本、表格尺寸和其他表格内容。
7. 输出逐格变更清单、未处理清单及前后哈希/PDF；如果尚有未明确的配对，只交付“已修复确认范围”，不宣称整份文档完全修复。

## 七、交付、版本与验收清单

本轮交付仅此计划。实施完成后交付源码差异、单元测试收据、生产 DLL 哈希、真实 Word/UI 场景收据和未闭合项。

若后续要求打包且版本仍为 1.4.3，则按补丁版本自增为 1.4.4；执行时以实时版本为准，同步 `version.json`、AssemblyInfo、项目版本、Setup.iss、README 和发布说明。保留 1.4.3 安装包，构建/打包与安装验收分开，不自动安装。

- [x] 空模板入口和第一格 Empty 判定遗漏均被覆盖。
- [x] 清理目标有计划依据和实际新增行所有权，不清理未知范围。
- [x] 关闭原生编号和关闭自动编号都不会保留目标模板标签。
- [x] 起点扫描排除标题/N/A/无图片配对的模板项，保留可信空文本原生描述兼容性。
- [x] 第 109 行只读扫描从 74 修正为 86；1–4 列与空右格回归通过。
- [x] 共享列表的范围外受保护显示值不变；未使用模板标签的被动重排有记录，失败可以恢复。
- [x] 成功图片集合与编号目标一致；失败、取消没有伪成功。
- [ ] DOC 保存重开与生产 UI 主场景通过。
- [ ] 原始两份文件不变；已有副本修复另存且未确定结构有清单。
- [ ] 发布时版本/安装包/源码与收据一致，未验证层明确列出。

## 八、计划自检记录

- 根因覆盖：计划入口遗漏、无图片清理遗漏、新行/角色继承、双格式重排、起点污染均有对应任务。
- 接口一致：新增清理目标、三态候选和纯策略均在本文明确定义；未冒充现有接口。
- 执行边界：未安排提交/推送/自动安装；文档修复、刷新兼容性与程序插图主线分开。
- 验证边界：纯测试不代替 Word COM，COM 不代替 Ribbon/UI，诊断 DOCX 不代替源格式 DOC。
- 未验证事实：完整历史插图请求和单列歧义的实际角色无法从现有副本直接确定；相应场景采用拒绝/清单处理，而非猜测。

## 九、grill-me 自主审查记录（2026-10-05）

### 9.1 审查方式与结论

按用户要求使用 [grill-me 技能](C:/Users/coxte/.agents/skills/grill-me/SKILL.md) 自主审查。遵循其“能通过代码库回答的问题先查代码”的要求，逐个检查范围、角色、坐标、起点、失败、取消和证据分支；能依据现有约束做出的决定直接修订本文，只将需要用户输入且无法继续推进的问题作为待提问阻塞项。

审查结论：发现 7 项原计划中会阻塞可靠实施或验收的缺口，均已在本计划中作出决策并修订相应正文、任务和矩阵。**当前没有需要用户决策的未解决阻塞项。** 此结论只表示设计缺口已处理，不表示代码已实现、测试已通过或可发布。下面的实施验证闸门仍必须取得真实证据。

本轮检查使用当前代码和既有只读 DOC 快照；没有运行新的产品构建或批量插图，没有修改产品源码、原始模板或副本。原八章自检记录不足以证明这些分支已经闭合，以下记录补充具体问题、证据及解决方式。

### 9.2 阻塞缺口与自主决策

#### G01：范围外“所有编号不变”是否会阻止正常首次插图？

**原缺口：** 原计划既要求计划内移除模板列表，又要求范围外所有列表显示值不变。模板 12 个预设编号属于同一列表；计划只使用其中一部分时，未使用项会随清理发生被动重排。按原条件，正常首次插图也可能被判定失败。

**依据：** `template.json` 的 12 个列表段落具有相同列表范围 6792–6824；既有 `mechanism-evidence.txt` 已记录清理一个格后后续列表值 17 → 16。

**推荐并采用的决策：** 范围外真实照片/正文/未知角色编号必须保护。已证明无文字、无图片配对、无其他对象的未使用模板格不主动写入，允许仅由 Word 引起的标签重排并记账；这些标签永远不参与起点。新建列表模板不能作为旧列表显示值不变的证明。

**写回位置：** 全局约束 7、完成目标、任务 2、共享列表矩阵和验收清单。状态：设计已解决；涉及范围外实际编号的 Word 验证仍是硬闸门。

#### G02：接续起点为何可能在写前正确、写后又被重置？

**原缺口：** 原计划只说“写前固定起点”，未指出执行期第二次解析和同一图片行前置列的优先级；第 1 行接续还可能因 `targetRow > 1` 被跳过。

**依据：** `BatchInsertContinuationModeExecution.EnterRunScope` 当前先读取历史起点；`BatchInsertContinuationExecutor.WriteNumbering` 又调用 `ResolveContinuationStartNumber` 重置 CurrentNumber。后者只解析前置格文本，不读取原生/SEQ；异常后返回 1。下方插行会让原描述/普通内容移动，执行期读取的位置不再等于写前来源。

**推荐并采用的决策：** 写前先读同一行前置照片的可信描述，再读历史；第 1 行第 2–4 列同样执行。读取文本/原生/SEQ 后固定 InitialNumber 与来源，删除写入后的重新解析及异常兜底 1。

**写回位置：** 3.2、文件责任表、任务 3、接续矩阵。状态：设计已解决；“前置原生编号 + 插入默认描述行”必须进入真实 Word 回归。

#### G03：数值格式是否有证据，还是把文件名/型号当成编号？

**原缺口：** 三态策略只接收预先标好的候选，缺少文本边界和历史后置编号来源规则；Eligible(null) 被跳过后可能静默返回 1。原测试把非目标格一律写为 Excluded，无法证明真实读取器识别了 N/A 与标题。

**依据：** `NumberingTextParser.TryParseLeadingNumber` 当前使用 `^\d+\.`，可以把 `1.2 型号` 读为 1；后置写法是“描述-数字”，但当前通用读取器只读前置编号。当前请求位置不能证明历史末尾数字的来源。

**推荐并采用的决策：** 角色先于数值；前置编号需明确分隔边界；后置历史编号无可靠来源时标记 Ambiguous、写前拒绝。Eligible 必须含有效数值，null 或读取异常显式失败。拒绝这种歧义不等于修复全部历史后置格式，也不新增未授权的数据持久化方案。

**写回位置：** 3.2、候选策略示例、解析器责任、任务 3、矩阵及副本处理边界。状态：设计已解决；原副本 109 → 86、116 → 78 的 COM 配对读取是必需证据，不能用标好候选的单测代替。

#### G04：清理目标是否不可变，标题合并后是否仍能按原列访问？

**原缺口：** 原计划要求只读计划，又说运行时补入新增格；同一描述格同时有描述与编号写入可能被误判角色冲突。标题如果已合并，再访问逻辑第 2–4 列会失败或指向同一物理格。

**依据：** `BatchInsertPlan` 构造时复制集合；`WordBatchInsertNormalPlanActions.ExecuteStructure` 先供给行再调用 WriteTitleRows；`TableDescriptionWriter.CreateTitleRow` 通过结构服务合并标题。后续动作只接收计划坐标，不应自行搜索其他格。

**推荐并采用的决策：** 不可变计划只保存计划目标，OwnedRowIndices 派生目标进入独立运行期工作集；明确角色优先于 UnusedOwnedCell。坐标采用插行后、标题合并前解释，先清理标题覆盖格再合并，之后重绑物理目标；既有合并标题仅处理唯一物理格。Description/Numbering 对同一格是同角色。

**写回位置：** 任务 1 的数据契约、任务 2 的动作时序。状态：设计已解决；角色去重、三/四列标题和接续下移必须由计划/执行集成测试覆盖。

#### G05：图片失败或取消后，后续描述/编号/N/A 是否仍会写满整个计划？

**原缺口：** 原计划只要求按成功图片过滤编号，未同步约束描述和 N/A；用格内“有图片”判断成功会把覆盖失败后残留的旧图片算入。

**依据：** `BatchInsertNormalExecutor.Execute` 在 ExecuteImages 后继续执行全部描述、编号、N/A；当前 WriteDescriptions 和 WriteNaPlaceholders 遍历完整计划，ExecuteImages 可在 Esc 后提前停止。

**推荐并采用的决策：** 按图片目标身份记录四种执行状态；只有 Succeeded 配对格完成描述/编号。N/A 仍遵循原计划尾部占位规则，只在已处理完成的行写入，不把失败/未尝试项目替换成 N/A。补充全失败、零成功取消、部分成功取消和旧图片残留案例。

**写回位置：** 3.3、BatchInsertContext 责任、任务 4。状态：设计已解决；这些是实现行为变更，当前旧实现并未通过新规则。

#### G06：编号验证失败能否只记账后继续当作成功？

**原缺口：** 原计划在 CompletedWithFailures 与整次恢复间没有固定分级。只追加 NumberingResult 失败记录、保留动作返回 true，会让状态损坏逃过恢复；取消与错误并存时的优先级也未固定。

**依据：** 当前普通 WriteNumbering 记录失败后仍返回 true；`BatchInsertFailureClassifier.Classify` 只有 executorFatal=true 才作为状态失败。`BatchInsertRecoverySession.TryComplete` 先处理 failed，再处理 cancelled，已有状态机支持失败优先恢复。

**推荐并采用的决策：** 文件失败可恢复；清理/格式/数值/受保护边界失败返回 false，触发既有状态失败恢复。取消加状态失败整次恢复；只有正常取消才保留已完成。无需新建第二套恢复机制。

**写回位置：** 3.3、任务 4 的记账及恢复步骤。状态：设计已解决；必须验证真实 Undo 结果，不能只断言“调用了恢复”。

#### G07：验收图片来自哪里，怎样证明不是只测了理想候选？

**原缺口：** 原计划写“从当前模板提取 95 张诊断图片”，但模板没有这些图片；候选单测也没有覆盖 Word 真正的配对和格式读取。尾部扫描只要求记录，没有固定期望。

**依据：** 原模板 inline_images=0，副本 inline_images=95；`inserted-copy.json` 第 110 行两格含图片，第 111 行文本编号为 76、77，第 112–115 行为没有配对图片的模板列表项。

**推荐并采用的决策：** 从副本诊断 DOCX 的第 15 表按出现次数和关系提取照片，或使用等量确认图片集；显式建立新的分组清单，不声称重放历史。尾部严格扫描期望为 78，来源第 111 行第 2 列，而不是 82。主场景经生产读取器、实际插图和保存重开验收。

**写回位置：** 任务 3、任务 5 的输入来源、期望和矩阵。状态：设计已解决；数据提取后必须核对照片出现次数，媒体文件数量不是照片数。

### 9.3 剩余实施验证闸门

以下均可在实施阶段自主取证，不需要用户现在回答；未取证时不得把相应任务勾为完成。

1. **共享列表：** 真实 Word 证明“保护实际编号 + 记录未使用模板标签被动变化”不会误拒绝当前模板主场景，也不会改动其他表格/正文。
2. **配对读取：** 新生产读取器在两份原始 DOC 工作副本上识别角色，得到 109 → 86 和 116 → 78；单列歧义、历史后置来源不足必须明确拒绝，不声称兼容成功。
3. **动作与恢复：** 三/四列标题、接续前置原生/SEQ、失败图片、物理取消、状态错误和真实 Undo 在最终 DLL 上闭合。
4. **最终交付：** 全单测、net48 x64 构建、真实 Ribbon、DOC 保存重开分层验收；计划审查完成不能替代这些证据。

### 9.4 写回与授权边界

计划审查时已同步修改有关规则、拟新增接口示例、文件责任、任务步骤和验收矩阵，并在本章保留修订原因。审查阶段未将实施复选框勾为完成；用户授权实施后，依据本次真实证据更新相应复选框。无需为了已能从代码回答的事项再向用户提问；后续若出现无法通过既有约束决定、且确实阻塞下一步的产品选择，再一次只提出一个阻塞问题并给出推荐答案。

## 十、本次实施记录

任务 1–4 的失败用例、最小修改及独立复审见 `.superpowers/sdd/template-numbering-task1-report.md`、`template-numbering-task2-4-report.md`、`template-numbering-task3-report.md`、`template-numbering-passive-audit-report.md` 和 `template-numbering-mutation-tracking-report.md`。未覆盖或回退原有未提交修改。

复审发现并已修复的实施缺口：严格扫描必须完整检查非照片对象；单列 native/text 在无法区分标题时不能猜测；接续格式／下游边界捕获必须位于写标记之前；进入 executor 不是实际写入。最终回调放在实际 mutation 边界，Word 撤销栈再验证本次记录的归属，覆盖 API 抛错但零写入或部分写入的情况。自有记录结束失败保留关闭责任；写后不可读的撤销列表明确失败，不将未知状态报为“空记录恢复成功”。两个独立复审均已闭合相关 Critical/Important。

本次最终 DLL `TemplateNumberingFixComplete/WordTools.dll`，SHA256 `E2C7052527B4C5154666F3ED516707D15EF5ED434F79776A303745FC123C79C9`；生产 net48 x64、版本 1.4.3.0，未签名。全套单元测试 1078 通过／0 失败／16 跳过；独立真实 Word 36 通过／0 失败。95 张工作副本的 DOC 保存重开、重复插入及 24 页 PDF 已验证，两原文件哈希不变。最终字节级 UTF-8 核验 280 文件通过，`git diff --check` 通过；收据见 [完整实施报告](../../../reports/template-numbering-fix-20261005/implementation-report.md)。

用户已授权实际 Ribbon／窗体主场景、临时 COM 加载位置切换及插图设置恢复。三次尝试均保留结果并恢复全部配置快照。最后一次真实 Ribbon 插入 95 图、读取 95 文本题注，但进度窗 ElementFromHandle 超时，DOC 输入转存 DOCX 报格式不兼容，因此完整 UI gate 未通过；测试 Word 已正常退出，不扩大本次自动化尝试。生产 DLL 未因工具问题改动。物理 Esc、安装／升级／其他主机不由 COM 或单测替代；已有异常副本修复与版本打包仍按第六、七章的独立阶段执行。

### 后续授权的安装包构建

2026-10-05 用户再次明确要求新包及版本递增，现已完成 **1.4.3 → 1.4.4** 同步、生产 net48 x64 构建和 Inno 打包。新包 `dist/WordToolbox_Setup_1.4.4_x64.exe`，18 项定向测试及 7 项安装模块检查通过；13 个旧包哈希不变。未安装或修改注册，完整 Ribbon 验收仍未通过，保留上文边界。收据见 [1.4.4 构建记录](../../../reports/installer-build-1.4.4-20261005/verification.md)。
