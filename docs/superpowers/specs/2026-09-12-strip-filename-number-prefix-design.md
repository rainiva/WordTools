# 插图“文件名作为描述”可选去除文件名前序号 — 设计文档

日期：2026-09-12
状态：已通过需求澄清，待实现

## 背景与目标

批量插图功能支持“文件名作为描述”（`UseFilenameAsDescription`），但文件名常带
`01. 大门.jpg`、`2-车间.jpg` 这类前导序号，用户希望插入描述时可选择去掉序号。

已确认的事实：

- 配置存取在 `WordTools/Services/ConfigService.cs`（`UseFilenameAsDescription` 等键，
  机制为文档属性 + 注册表双写）。
- UI 在 `WordTools/Forms/InsertPhotosForm.cs` 的“描述”单选组
  （`optNeedDescription` / `optNoDescription` / `optUseFilename` / `optUseFolderName`）。
- 执行链路：`InsertPhotosForm` → `InsertPhotosRequest` → `InsertPhotosOrchestrator`
  → `ProgressService` → `BatchInsertPreflight` / `BatchInsertExecutor`
  → `TableService.InsertFileNameDescriptionRow`，最终在 `TableService.cs` 的
  `isFilePath` 分支调用 `FileService.GetFileNameWithoutExtension()` 写入描述单元格。
- 自动化链路 `InsertPhotosAutomationFormPreset` / `InsertPhotosAutomationRequestBuilder`
  构造同样的 `InsertPhotosRequest`，必须同步扩展，否则两条链路行为分叉。
- 现有先例：文件夹名描述路径在 `BatchInsertExecutor.cs:244` 已经无条件执行
  `Regex.Replace(folderName, @"^\d+\s*[\.\-]?\s*", "")` 去序号（规则宽松）。
  本次**不改动**该既有行为，也不复用该宽松正则。

## 需求决策（已与用户确认）

1. 序号识别范围：`x.`、`x-`、`x `（数字+空格）三种形式，`x` 为 1~4 位数字。
   （2026-09-12 实施后经真实用例扩展：原决策仅 `x.`/`x-`，用户的实际文件名
   `105 Hi-pot test.jpg` 为空格分隔，故加入空格形式；已知取舍：`2024 年会合影`
   这类“年份+空格”开头也会被剥离。）
2. 防误删：分隔符（`.` / `-`）后紧跟数字则不视为序号。
   保护 `3.15 消费者权益日.jpg`、`1-2 全景.jpg`、`20240315-现场.jpg` 等。
3. 剥离后结果为空字符串时，回退使用完整文件名（去扩展名）。
4. 选项只作用于“文件名作为描述”，不影响“文件夹名作为描述”。
5. 新选项默认关闭（`false`），不改变任何现有行为，包括自动化链路。

## 剥离规则（纯函数）

在 `WordTools/Services/FileService.cs` 新增内部静态方法：

```csharp
internal static string StripLeadingNumberPrefix(string fileNameWithoutExtension)
```

规则：正则 `^\d{1,4}(?:[.-](?!\d)|\s+)\s*(?![.-])`，匹配则删除匹配段并对结果 `Trim()`；
若结果为空则返回原输入；输入为 `null` / 空白则原样返回。
`.`/`-` 分支要求分隔符后不跟数字（防 `3.15`、`1-2` 误删）；空格分支不限制（放行
`112 3M tape test` 这类数字开头的名称）。末尾 `(?![.-])` 防止 `01 .图` 被剥成 `.图`。

示例：

| 输入 | 输出 |
|------|------|
| `01. 大门` | `大门` |
| `2-车间` | `车间` |
| `105 Hi-pot test` | `Hi-pot test`（空格分隔） |
| `112 3M tape test` | `3M tape test`（空格后名称以数字开头，放行） |
| `105 106 对比测试` | `106 对比测试`（连续两段数字剥第一段，已知取舍） |
| `3.15 消费者权益日` | `3.15 消费者权益日`（`.` 后跟数字，不匹配） |
| `1-2 全景` | `1-2 全景`（`-` 后跟数字，不匹配） |
| `20240315-现场` | `20240315-现场`（超过 4 位且后跟数字，不匹配） |
| `2024 年会合影` | `年会合影`（年份+空格，已知取舍，会剥离） |
| `1` | `1`（无分隔符，不匹配；即便匹配为空也回退） |
| `10000. 图` | `10000. 图`（5 位超出上限） |
| `01 .图` | `01 .图`（数字与分隔符间有空格，剥成 `.图` 无意义，不匹配） |

## 架构与改动点（方案 A：标志全链路传递，描述写表处剥离）

### 配置

- `ConfigService` 新增键 `RemoveFilenameNumberPrefix`，
  提供 `GetRemoveFilenameNumberPrefix(Document doc = null)` /
  `SaveRemoveFilenameNumberPrefix(bool value, Document doc = null)`，
  实现方式完全复用现有 `UseFilenameAsDescription` 的文档属性 + 注册表双写模式。

### UI（InsertPhotosForm）

- 复选框 `chkRemoveNumberPrefix`，文案“去除文件名前序号”，
  **放在描述行下方独立一行**（缩进 x=`S(70)`，与描述面板对齐）。
  原因：描述行 panel 宽 `S(300)` 已被四个单选占满（末尾约 `S(295)`），行内无空间；
  表单高度由 `currentTop` 动态累加（`InsertPhotosForm.cs:146`），新增行不影响其他布局。
- 可见性控制：仅当选中“文件名”单选时 `Visible = true`，其余模式隐藏；
  隐藏时强制 `Checked = false`（避免隐藏状态被持久化或参与插图）。
  在 `DescriptionOption_CheckedChanged` 中统一刷新。
  注意：复选框独占一行，隐藏后该行保留空白间距（窗体为绝对定位布局，不重排）。
  （2026-09-13 由“禁用+置灰”改为“隐藏”，按用户要求日常不可见。）
- 加载顺序约束：`LoadSettings` 必须先设置 `optUseFilename.Checked`，
  再设置 `chkRemoveNumberPrefix.Checked`，避免 CheckedChanged 把载入的值清掉。
- 保存时写回 `ConfigService.SaveRemoveFilenameNumberPrefix`；
  自动化预设路径（`ApplyAutomationFormPreset`）同步设置该复选框。

### 请求对象与传递链

新增 bool 属性 `RemoveFilenameNumberPrefix`，依次穿过：

1. `InsertPhotosRequest`
2. `InsertPhotosAutomationFormPreset`（默认 `false`）
3. `InsertPhotosAutomationRequestBuilder`（透传）
4. `InsertPhotosOrchestrator` → `ProgressService.InsertPhotosWithProgress` /
   `InsertSelectedPhotosWithProgress`（签名加参）
5. `BatchInsertPreflight.BuildRequest` → `BatchInsertRequest`
6. `BatchInsertExecutor.ProcessFileBatch`（签名加参，透传到描述写表调用）

### 描述写入

- `TableService.InsertFileNameDescriptionRow` 增加参数 `removeNumberPrefix`。
- 仅在 `isFilePath == true` 分支生效：
  `displayText = removeNumberPrefix
    ? FileService.StripLeadingNumberPrefix(FileService.GetFileNameWithoutExtension(descriptions[i]))
    : FileService.GetFileNameWithoutExtension(descriptions[i]);`
- `useFolderNameAsDescription` 路径不受新参数影响（保持现有行为）。

## 错误处理与边界

- 剥离函数为纯函数，无 COM 依赖，不抛异常；非法输入原样返回。
- 剥离后为空 → 回退完整文件名（去扩展名），不产生空描述单元格。
- 配置读取失败或键不存在 → 默认 `false`（沿用现有 `GetRegistryValue` 的默认行为）。

## 测试

- `WordTools.Tests` 新增 `FileServiceStripNumberPrefixTests`（或并入现有 FileService 测试文件，
  以仓库现有组织方式为准），覆盖上表全部示例及 `null` / 空串 / 纯空白输入。
- 遵循 RED → GREEN → REFACTOR：先写失败测试，再实现。
- 涉及 Word COM 的 `InsertFileNameDescriptionRow` 不做 COM 级测试；
  通过 `dotnet test` 跑全部单元测试确认无回归。

## 明确不做

- 不修改文件夹名描述现有的宽松去序号行为（独立问题，另议）。
- 不支持 `x、`、`(1)`、`1_` 等其他序号形式。
- 不在序号位数上超过 4 位。

## 自主审查记录（grill-me，2026-09-12）

按设计决策树逐分支质询，可从代码确认的一律查证代码，结论如下：

**Q1 复选框放在描述行行内还是新行？**
查证：`CreateDescriptionOptionsRow`（`InsertPhotosForm.cs:257`）panel 宽 `S(300)`，
四个单选已占至约 `S(295)`，行内放不下文案约 `S(130)` 的复选框；
表单高度由 `currentTop` 动态累加（`InsertPhotosForm.cs:146` `ClientSize = ...currentTop + MARGIN`），
新增一行无副作用。
→ 决策：描述行下方新增独立行，缩进 `S(70)`。已写回“UI”节。

**Q2 切换到非“文件名”选项时，复选框是仅禁用还是同时清除勾选？**
查证：现有 `UpdateAutoNumberingState`（`InsertPhotosForm.cs:584`）对
`chkAutoNumbering` 的处理是禁用 + 强制 `Checked = false` + 置灰。
→ 决策：跟随现有模式（禁用即清除），行为一致、持久化无歧义；
代价是来回切换丢失勾选状态，可接受。已写回“UI”节。
（2026-09-13 更新：应用户要求由“禁用”改为“隐藏”，“隐藏即清除”语义保留。）

**Q3 配置键不存在时的默认值是否确定为 false？**
查证：`GetRegistryValue(keyName, defaultValue = "")`（`ConfigService.cs:111`），
bool 读取按 `"True"` 比较，缺省 `""` → `false`。→ 确认成立。

**Q4 `TableService.InsertFileNameDescriptionRow` 签名改动的波及面？**
查证：仅 2 个调用点，均在 `BatchInsertExecutor.cs:259,371`；
现有参数 `isFilePath = true` 已是可选参数。
→ 决策：新参数 `removeNumberPrefix = false` 可选，调用点改动最小。

**Q5 `ProgressService` 两个方法加参的波及面？**
查证：全仓库 `InsertPhotosWithProgress` / `InsertSelectedPhotosWithProgress`
调用方仅 `InsertPhotosOrchestrator.cs:106,121`（含 `WordTools.Tests` 无直接调用）。
→ 确认改动受控。

**Q6 自动化 preset 新增字段是否会破坏外部配置反序列化？**
查证：`InsertPhotosAutomationFormPreset` 为纯 POCO，仅由代码内工厂方法构造，
不存在 JSON 反序列化路径（`ReadConfigField` 只读 `case_id` 等标量）。
→ 新增 `bool RemoveFilenameNumberPrefix`（默认 `false`）安全。

**Q7 载入配置时复选框被 CheckedChanged 意外清除的风险？**
分析：若先设 `chkRemoveNumberPrefix.Checked = true` 再设 `optUseFilename.Checked = true`，
后者触发刷新时单选尚未处于文件名模式（取决于顺序），可能清掉勾选。
→ 决策：`LoadSettings` 固定顺序“先单选后复选框”。已写回“UI”节。

**Q8 正则边界再演算**（规则 `^\d{1,4}[.-](?!\d)\s*`）：
- `1.`（整个文件名）→ 剥离后为空 → 回退 `1.` ✓
- `1.  `（点后全空格）→ 同上回退 ✓
- `01 .图`（数字与分隔符间有空格）→ 不匹配，原样保留 ✓（有意为之，避免过度匹配）
- `- 图` / `.5 图`（无前导数字）→ 不匹配 ✓
- 调用频率低（每个描述行一次），用静态 `Regex` 即可，无需 `Compiled`。

**Q9 持久化保存时机是否有歧义？**
查证：`SaveSettings`（`InsertPhotosForm.cs:539` 附近）无条件保存三个描述键。
→ 新键同样无条件保存；因 Q2 决定禁用即清除，保存值与界面所见一致，无歧义。

未解决项：无。
