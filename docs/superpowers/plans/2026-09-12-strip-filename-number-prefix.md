# 文件名描述去序号选项 实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 批量插图勾选“文件名作为描述”时，新增可选项自动去除文件名前导序号（`x.` / `x-`，1~4 位数字）。

**Architecture:** 纯函数 `FileService.StripLeadingNumberPrefix` 负责剥离；新 bool 标志
`RemoveFilenameNumberPrefix` 从 UI/自动化预设全链路传递到 `TableService.InsertFileNameDescriptionRow`
的描述写入点，仅作用于 `isFilePath == true` 分支。

**Tech Stack:** C# / .NET Framework 4.8 / Word COM 加载项；测试 xUnit（`WordTools.Tests`，
已通过 `InternalsVisibleTo` 访问 internal 成员）。

**Spec:** `docs/superpowers/specs/2026-09-12-strip-filename-number-prefix-design.md`

## Global Constraints

- 剥离正则固定为 `^\d{1,4}[.-](?!\d)\s*`；剥离后为空回退原文件名（去扩展名）。
- 新配置键名 `RemoveFilenameNumberPrefix`，默认 `false`（缺省读取即为 false）。
- 仅作用于“文件名作为描述”；不改动 `BatchInsertExecutor.cs:244` 文件夹名的既有宽松去序号行为。
- 仓库编码红线：含中文文件只用 Edit/Write 精确补丁，禁止脚本整文件读写。
- 测试命令：`dotnet test WordTools.Tests/WordTools.Tests.csproj`（会连带构建 WordTools 主项目）。
- 每任务结束单独 commit。

---

### Task 1: FileService.StripLeadingNumberPrefix 纯函数

**Files:**
- Modify: `WordTools/Services/FileService.cs`（usings 区 + `GetFileNameWithoutExtension` 附近，行 355-363）
- Test: `WordTools.Tests/FileServiceStripNumberPrefixTests.cs`（新建）

**Interfaces:**
- Produces: `internal static string FileService.StripLeadingNumberPrefix(string fileNameWithoutExtension)`

- [ ] **Step 1: 写失败测试**（新建 `WordTools.Tests/FileServiceStripNumberPrefixTests.cs`）

```csharp
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class FileServiceStripNumberPrefixTests
    {
        [Theory]
        [InlineData("01. 大门", "大门")]
        [InlineData("2-车间", "车间")]
        [InlineData("1.大门", "大门")]
        [InlineData("9999. 末位", "末位")]
        [InlineData("3.15 消费者权益日", "3.15 消费者权益日")] // 分隔符后跟数字 → 不匹配
        [InlineData("1-2 全景", "1-2 全景")]                   // 同上
        [InlineData("20240315-现场", "20240315-现场")]         // 超 4 位且后跟数字
        [InlineData("10000. 图", "10000. 图")]                 // 5 位超出上限
        [InlineData("大门", "大门")]                           // 无序号
        [InlineData("1.", "1.")]                               // 剥离后为空 → 回退
        [InlineData("01 .图", "01 .图")]                       // 数字与分隔符间有空格 → 不匹配
        public void StripLeadingNumberPrefix_cases(string input, string expected)
        {
            Assert.Equal(expected, FileService.StripLeadingNumberPrefix(input));
        }

        [Fact]
        public void StripLeadingNumberPrefix_null_returns_null()
        {
            Assert.Null(FileService.StripLeadingNumberPrefix(null));
        }

        [Fact]
        public void StripLeadingNumberPrefix_whitespace_returns_input()
        {
            Assert.Equal("   ", FileService.StripLeadingNumberPrefix("   "));
        }
    }
}
```

- [ ] **Step 2: 运行确认失败（编译错误即红）**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter FileServiceStripNumberPrefixTests`
Expected: 编译失败，`StripLeadingNumberPrefix` 不存在

- [ ] **Step 3: 实现**

`WordTools/Services/FileService.cs` usings 区加 `using System.Text.RegularExpressions;`，
并在 `GetFileNameWithoutExtension`（行 360 附近）下方新增：

```csharp
        private static readonly Regex LeadingNumberPrefixRegex =
            new Regex(@"^\d{1,4}[.-](?!\d)\s*");

        /// <summary>
        /// 去除文件名前导序号（如 "01."、"2-"）；分隔符后紧跟数字不视为序号，
        /// 剥离后为空则返回原输入
        /// </summary>
        internal static string StripLeadingNumberPrefix(string fileNameWithoutExtension)
        {
            if (string.IsNullOrWhiteSpace(fileNameWithoutExtension))
            {
                return fileNameWithoutExtension;
            }

            var stripped = LeadingNumberPrefixRegex.Replace(fileNameWithoutExtension, string.Empty).Trim();
            return stripped.Length == 0 ? fileNameWithoutExtension : stripped;
        }
```

- [ ] **Step 4: 运行确认通过**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter FileServiceStripNumberPrefixTests`
Expected: 14 个用例全部 PASS

- [ ] **Step 5: Commit**

```bash
git add WordTools/Services/FileService.cs WordTools.Tests/FileServiceStripNumberPrefixTests.cs
git commit -m "feat: FileService.StripLeadingNumberPrefix 去除文件名前导序号"
```

---

### Task 2: ConfigService 新增 RemoveFilenameNumberPrefix 配置键

**Files:**
- Modify: `WordTools/Services/ConfigService.cs`（常量区行 17-19；“描述行配置” region 行 222-296）
- Test: `WordTools.Tests/ConfigServiceRemoveFilenameNumberPrefixTests.cs`（新建，仿 `ConfigServiceNativeNumberingTests.cs`）

**Interfaces:**
- Produces: `public static bool ConfigService.GetRemoveFilenameNumberPrefix(Document doc = null)`
- Produces: `public static void ConfigService.SaveRemoveFilenameNumberPrefix(bool value, Document doc = null)`

- [ ] **Step 1: 写失败测试**

```csharp
using Microsoft.Win32;
using WordTools.Services;
using Xunit;

namespace WordTools.Tests
{
    public class ConfigServiceRemoveFilenameNumberPrefixTests
    {
        private const string RegistryPath = @"Software\WordTools";
        private const string KeyName = "RemoveFilenameNumberPrefix";

        [Fact]
        public void GetRemoveFilenameNumberPrefix_defaults_to_false()
        {
            DeleteKey();
            try
            {
                Assert.False(ConfigService.GetRemoveFilenameNumberPrefix());
            }
            finally
            {
                DeleteKey();
            }
        }

        [Fact]
        public void SaveRemoveFilenameNumberPrefix_persists_value()
        {
            DeleteKey();
            try
            {
                ConfigService.SaveRemoveFilenameNumberPrefix(true);
                Assert.True(ConfigService.GetRemoveFilenameNumberPrefix());
            }
            finally
            {
                DeleteKey();
            }
        }

        private static void DeleteKey()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RegistryPath, writable: true))
            {
                key?.DeleteValue(KeyName, throwOnMissingValue: false);
            }
        }
    }
}
```

- [ ] **Step 2: 运行确认失败**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter ConfigServiceRemoveFilenameNumberPrefixTests`
Expected: 编译失败，方法不存在

- [ ] **Step 3: 实现**

`ConfigService.cs` 常量区（行 19 后）加：

```csharp
        private const string CONFIG_KEY_REMOVE_FILENAME_NUMBER_PREFIX = "RemoveFilenameNumberPrefix";
```

“描述行配置” region 内 `SaveUseFolderNameAsDescription`（行 294）后加：

```csharp
        /// <summary>
        /// 获取是否去除文件名描述的前导序号
        /// </summary>
        public static bool GetRemoveFilenameNumberPrefix(Document doc = null)
        {
            var value = doc != null
                ? GetDocumentProperty(doc, CONFIG_KEY_REMOVE_FILENAME_NUMBER_PREFIX)
                : GetRegistryValue(CONFIG_KEY_REMOVE_FILENAME_NUMBER_PREFIX);
            return value == "True";
        }

        /// <summary>
        /// 保存是否去除文件名描述的前导序号
        /// </summary>
        public static void SaveRemoveFilenameNumberPrefix(bool value, Document doc = null)
        {
            var strValue = value ? "True" : "False";
            if (doc != null)
            {
                SetDocumentProperty(doc, CONFIG_KEY_REMOVE_FILENAME_NUMBER_PREFIX, strValue);
            }
            SetRegistryValue(CONFIG_KEY_REMOVE_FILENAME_NUMBER_PREFIX, strValue);
        }
```

- [ ] **Step 4: 运行确认通过**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter ConfigServiceRemoveFilenameNumberPrefixTests`
Expected: 2 个用例 PASS

- [ ] **Step 5: Commit**

```bash
git add WordTools/Services/ConfigService.cs WordTools.Tests/ConfigServiceRemoveFilenameNumberPrefixTests.cs
git commit -m "feat: ConfigService 新增 RemoveFilenameNumberPrefix 配置键"
```

---

### Task 3: 请求链路传递（Request / Preflight / Coordinator / ProgressService / Orchestrator）

**Files:**
- Modify: `WordTools/Forms/InsertPhotosRequest.cs`（行 16-17 之间加属性）
- Modify: `WordTools/Services/BatchInsert/BatchInsertRequest.cs`（行 10-11 之间加属性）
- Modify: `WordTools/Services/BatchInsert/BatchInsertPreflight.cs`（行 8-19、55-64、67-76、91-100、103-126）
- Modify: `WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs`（行 45-70、73-99）
- Modify: `WordTools/Services/ProgressService.cs`（行 26-51、53-74）
- Modify: `WordTools/Services/InsertPhotosOrchestrator.cs`（行 106-130）

**Interfaces:**
- Consumes: Task 2 的配置键（本任务不涉及读取）
- Produces: `InsertPhotosRequest.RemoveFilenameNumberPrefix`（bool）、`BatchInsertRequest.RemoveFilenameNumberPrefix`（bool）

- [ ] **Step 1: 两个 Request 类加属性**

`InsertPhotosRequest.cs` 在 `UseFileNameAsDescription` 后：

```csharp
        public bool RemoveFilenameNumberPrefix { get; set; }
```

`BatchInsertRequest.cs` 在 `UseFileNameAsDescription` 后：同上属性。

- [ ] **Step 2: BatchInsertPreflight 加参透传**

`CreateFolderRequest` 与 `CreateSelectedRequest` 签名在 `useFolderNameAsDescription` 后加
`bool removeFilenameNumberPrefix`；两处 `CreateRequest(...)` 调用透传；
`CreateRequest` 签名同样加参，并在 initializer 中加：

```csharp
                RemoveFilenameNumberPrefix = removeFilenameNumberPrefix,
```

- [ ] **Step 3: BatchInsertRunCoordinator 加参透传**

`RunFolder` / `RunSelected` 签名在 `useFolderNameAsDescription` 后加
`bool removeFilenameNumberPrefix`，并透传给 `CreateFolderRequest` / `CreateSelectedRequest`
（注意 `CreateFolderRequest` 参数顺序：folderPath, includeRootImages, includeSubFolderImages,
minHeight, needDescription, useFileNameAsDescription, useFolderNameAsDescription,
**removeFilenameNumberPrefix**, needAutoNumbering, ...）。

- [ ] **Step 4: ProgressService 加参透传**

`InsertPhotosWithProgress` / `InsertSelectedPhotosWithProgress` 签名在
`useFolderNameAsDescription` 后加 `bool removeFilenameNumberPrefix`，透传给
`_coordinator.RunFolder` / `_coordinator.RunSelected`。

- [ ] **Step 5: InsertPhotosOrchestrator 透传请求值**

`InsertPhotosOrchestrator.cs:106-130` 两处调用中，在 `request.UseFolderNameAsDescription,`
后各加一行 `request.RemoveFilenameNumberPrefix,`。

- [ ] **Step 6: 构建验证**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter FileServiceStripNumberPrefixTests`
Expected: 编译通过（既有测试仍 PASS；本任务无新行为）

- [ ] **Step 7: Commit**

```bash
git add WordTools/Forms/InsertPhotosRequest.cs WordTools/Services/BatchInsert/BatchInsertRequest.cs WordTools/Services/BatchInsert/BatchInsertPreflight.cs WordTools/Services/BatchInsert/BatchInsertRunCoordinator.cs WordTools/Services/ProgressService.cs WordTools/Services/InsertPhotosOrchestrator.cs
git commit -m "feat: RemoveFilenameNumberPrefix 标志全链路传递"
```

---

### Task 4: 描述写入点生效（BatchInsertExecutor + TableService）

**Files:**
- Modify: `WordTools/Services/BatchInsert/BatchInsertExecutor.cs`（行 68-77 调用、89-101 签名、258-259、370-371）
- Modify: `WordTools/Services/TableService.cs`（行 769-805，**该文件行为 CRLF，Edit 需带 `\r`**）

**Interfaces:**
- Consumes: Task 1 的 `FileService.StripLeadingNumberPrefix`、Task 3 的 `BatchInsertRequest.RemoveFilenameNumberPrefix`
- Produces: `TableService.InsertFileNameDescriptionRow(Table tbl, ref int rowIndex, string[] descriptions, bool isFilePath = true, bool removeNumberPrefix = false)`

- [ ] **Step 1: TableService.InsertFileNameDescriptionRow 加参并在 isFilePath 分支剥离**

签名改为：

```csharp
public static void InsertFileNameDescriptionRow(Table tbl, ref int rowIndex, string[] descriptions, bool isFilePath = true, bool removeNumberPrefix = false)
```

displayText 计算改为：

```csharp
                    string displayText;
                    if (isFilePath)
                    {
                        displayText = FileService.GetFileNameWithoutExtension(descriptions[i]);
                        if (removeNumberPrefix)
                        {
                            displayText = FileService.StripLeadingNumberPrefix(displayText);
                        }
                    }
                    else
                    {
                        displayText = descriptions[i];
                    }
```

- [ ] **Step 2: BatchInsertExecutor 透传**

`ProcessFileBatch` 签名在 `useFolderNameAsDescription` 后加 `bool removeNumberPrefix`；
`Execute` 中调用处（行 68-77）在 `context.Request.UseFolderNameAsDescription,` 后加
`context.Request.RemoveFilenameNumberPrefix,`；
两处 `InsertFileNameDescriptionRow` 调用（行 259、371）末尾加 `removeNumberPrefix`：

```csharp
TableService.InsertFileNameDescriptionRow(tbl, ref rowIndex, currentRowFiles.ToArray(), descriptionsAreFilePaths, removeNumberPrefix);
```

- [ ] **Step 3: 构建验证 + 全量单测**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj`
Expected: 全部 PASS

- [ ] **Step 4: Commit**

```bash
git add WordTools/Services/BatchInsert/BatchInsertExecutor.cs WordTools/Services/TableService.cs
git commit -m "feat: 文件名描述写入点按选项剥离前导序号"
```

---

### Task 5: 自动化链路（Preset + RequestBuilder + ApplyAutomationFormPreset 挂钩）

**Files:**
- Modify: `WordTools/Services/InsertPhotosAutomationFormPreset.cs`（行 19-23 附近加属性；**该文件每行间有空行，编辑时按 Read 显示原样匹配**）
- Modify: `WordTools/Services/InsertPhotosAutomationRequestBuilder.cs`（行 50-62）
- Test: `WordTools.Tests/InsertPhotosAutomationGateTests.cs`（既有，确认不回归即可）

**Interfaces:**
- Consumes: Task 3 的 `InsertPhotosRequest.RemoveFilenameNumberPrefix`
- Produces: `InsertPhotosAutomationFormPreset.RemoveFilenameNumberPrefix`（bool，默认 false）

- [ ] **Step 1: Preset 加属性**

在 `UseFolderNameAsDescription` 属性后加：

```csharp
        public bool RemoveFilenameNumberPrefix { get; set; }
```

不改任何工厂方法（默认 false 即保持现有自动化行为）。

- [ ] **Step 2: RequestBuilder 透传**

`CreateRequestFromPreset` 的 initializer 在 `UseFolderNameAsDescription = preset.UseFolderNameAsDescription,` 后加：

```csharp
                RemoveFilenameNumberPrefix = preset.RemoveFilenameNumberPrefix,
```

- [ ] **Step 3: 构建验证 + 自动化相关测试**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj --filter "InsertPhotosAutomationGateTests|AutomationAdapterTests"`
Expected: PASS

- [ ] **Step 4: Commit**

```bash
git add WordTools/Services/InsertPhotosAutomationFormPreset.cs WordTools/Services/InsertPhotosAutomationRequestBuilder.cs
git commit -m "feat: 自动化链路透传 RemoveFilenameNumberPrefix（默认关闭）"
```

---

### Task 6: UI（InsertPhotosForm 复选框 + 状态联动 + 配置读写 + 请求组装）

**Files:**
- Modify: `WordTools/Forms/InsertPhotosForm.cs`
  - 字段声明区（行 36-38 附近）
  - `InitializeComponent`（行 140 后插入新行调用）
  - 新增 `CreateRemoveNumberPrefixRow`（仿 `CreateDescriptionOptionsRow`，行 257-328）
  - `DescriptionOption_CheckedChanged`（行 559-562）
  - 新增 `UpdateRemoveNumberPrefixState`
  - `LoadConfiguration`（行 498 后）
  - `SaveConfiguration`（行 541 后）
  - `ApplyAutomationFormPreset`（行 652 后）
  - 两个请求组装处（行 733-747、800-812）

**Interfaces:**
- Consumes: Task 2 的 `ConfigService.Get/SaveRemoveFilenameNumberPrefix`、Task 3 的
  `InsertPhotosRequest.RemoveFilenameNumberPrefix`、Task 5 的 preset 属性

- [ ] **Step 1: 字段声明**

```csharp
        private CheckBox chkRemoveNumberPrefix;
```

- [ ] **Step 2: 新增行创建方法并在 InitializeComponent 中挂接**

`CreateDescriptionOptionsRow(ref currentTop);`（行 140）后插入
`CreateRemoveNumberPrefixRow(ref currentTop);`。新方法：

```csharp
        private void CreateRemoveNumberPrefixRow(ref int topPos)
        {
            chkRemoveNumberPrefix = new CheckBox
            {
                Text = "去除文件名前序号",
                Location = new DrawingPoint(S(70), topPos),
                Size = new Size(S(150), CTRL_HEIGHT),
                Font = Theme.Fonts.Default,
                ForeColor = Theme.Colors.Text,
                BackColor = Theme.Colors.Background
            };
            Controls.Add(chkRemoveNumberPrefix);

            topPos += LINE_SPACING;
        }
```

- [ ] **Step 3: 状态联动**

新增方法（放 `UpdateAutoNumberingState` 旁）：

```csharp
        private void UpdateRemoveNumberPrefixState()
        {
            bool enabled = optUseFilename.Checked;
            chkRemoveNumberPrefix.Enabled = enabled;
            chkRemoveNumberPrefix.ForeColor = enabled ? Theme.Colors.Text : Theme.Colors.TextDisabled;
            if (!enabled)
            {
                chkRemoveNumberPrefix.Checked = false;
            }
        }
```

`DescriptionOption_CheckedChanged` 改为：

```csharp
        private void DescriptionOption_CheckedChanged(object sender, EventArgs e)
        {
            UpdateAutoNumberingState();
            UpdateRemoveNumberPrefixState();
        }
```

- [ ] **Step 4: LoadConfiguration / SaveConfiguration**

`LoadConfiguration` 在单选设置块（行 498）之后加（顺序约束：必须在单选之后，
避免 CheckedChanged 清掉载入值）：

```csharp
                chkRemoveNumberPrefix.Checked = ConfigService.GetRemoveFilenameNumberPrefix(doc);
```

`SaveConfiguration` 在 `SaveUseFolderNameAsDescription`（行 541）后加：

```csharp
                ConfigService.SaveRemoveFilenameNumberPrefix(chkRemoveNumberPrefix.Checked, doc);
```

- [ ] **Step 5: ApplyAutomationFormPreset**

在单选设置块（行 632-652）之后加（同样必须在单选之后）：

```csharp
            chkRemoveNumberPrefix.Checked = preset.RemoveFilenameNumberPrefix;
```

- [ ] **Step 6: 两处请求组装**

两个 `PendingRequest = new InsertPhotosRequest { ... }`（行 733、800）的 initializer 中
`UseFolderNameAsDescription = useFolderNameAsDescription,` 后各加：

```csharp
                    RemoveFilenameNumberPrefix = chkRemoveNumberPrefix.Checked,
```

- [ ] **Step 7: 全量构建 + 测试**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj`
Expected: 全部 PASS（UI 无 COM 级测试，编译通过 + 既有测试不回归为准）

- [ ] **Step 8: Commit**

```bash
git add WordTools/Forms/InsertPhotosForm.cs
git commit -m "feat: 插图窗体新增“去除文件名前序号”选项并持久化"
```

---

### Task 7: 收尾验证

- [ ] **Step 1: 全量测试**

Run: `dotnet test WordTools.Tests/WordTools.Tests.csproj`
Expected: 全部 PASS

- [ ] **Step 2: spec 对照自查**

逐项核对 spec “需求决策” 5 条与“明确不做” 3 条，确认实现一致；
确认 `BatchInsertExecutor.cs:244` 文件夹名逻辑未被触碰。

- [ ] **Step 3: 汇报**

区分：改了什么 / 验证了什么 / 未验证项（真实 Word 中的端到端插入需手动或自动化矩阵验证）。
