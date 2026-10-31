# 文件夹递归深度与分组标题格式实施方案

> **执行说明：** 实施时按任务逐项执行并核对结果，可使用 `executing-plans` 技能。步骤使用复选框跟踪。本文件只制定方案，不构成功能实施、提交、打包或安装的授权；是否使用子代理由后续执行指令决定。

**目标：** 为“插入文件夹”增加扫描深度下拉框和文件夹标题格式下拉框，让多层目录中的图片按各自文件夹独立成组插入。

**架构：** 沿用“窗体状态 → 输入 DTO → 唯一请求工厂 → 编排器 → 预检分组 → 现有计划器及执行器”的流程。目录扫描产出有序分组，统计与插入消费同一批数据；显示标题和图片说明使用的文件夹名称分别传递。

**技术栈：** C#、Windows Forms、.NET Framework 4.8、Word COM；单元测试使用现有 `net8.0-windows` / xUnit 项目。不新增第三方依赖。

**状态：** 2026-10-05 已实施核心功能、设置、UI 和自动化入口，单测、生产构建及定向真实 Word 验证通过。第一轮方案审查记录见第十节，实施结果与未验证项见第十一节；下方任务复选框保留原始计划，完成情况以第十一节为准。

## 一、需求与推荐规则

### 1. 已确认需求

- 功能适用于“插入文件夹”。
- 扫描深度使用下拉框。
- 图片按各自实际所在的文件夹独立分组，不将深层图片汇总到第一层目录。
- 文件夹标题格式可选“当前文件夹名称”或“相对路径”。

### 2. 本方案采用的建议值

以下是为了使实施方案具体而提出的默认设计，尚未作为用户已确认的要求。

| 项目 | 建议规则 | 理由 |
|---|---|---|
| 深度选项 | 1 层、2 层、3 层、全部层级 | 覆盖常见目录结构；无需数字输入 |
| 默认深度 | 1 层 | 保持现有扫描范围 |
| 默认标题格式 | 当前文件夹名称 | 保持现有标题显示 |
| 文件夹顺序 | 同级名称自然排序，父文件夹在其子文件夹之前 | 同一分支在文档中连续出现 |
| 图片顺序 | 每个文件夹内按文件名自然排序 | 沿用现有规则，如 1、2、10 |
| 设置保存 | 与现有目录范围设置使用相同作用域和保存时机 | 不建立独立配置体系 |
| 无权访问、目录在扫描时消失 | 扫描失败，反馈具体目录，在插图前终止 | 避免悄悄遗漏图片 |
| 目录链接、联接点等重解析目录 | 在需要扫描的范围内遇到时拒绝本次扫描并提示 | 首版避免循环、跨目录和重复扫描 |

目录链接规则是保守的首版建议，不表示现有程序已有此行为。若后续要求自动跳过，应另行明确跳过清单如何向用户反馈，不能只吞掉异常。

### 3. 深度定义

- 所选文件夹是第 0 层；其图片由“根目录”复选框独立控制。
- 1 层：包含直属子文件夹中的图片。
- 2 层：再包含孙级文件夹中的图片。
- 3 层：再向下包含一层。
- 全部层级：扫描所有普通目录，仍遵守访问失败与目录链接规则。
- 不勾选“子目录”时，不访问子目录；禁用扫描深度控件但保留选值。
- 中间目录没有图片时不创建空分组，但只要深度允许，仍继续扫描其子目录。
- 达到深度上限后不枚举下一层目录，避免访问不在范围内的路径。

### 4. 标题定义

假设所选文件夹是 `D:\照片`：

| 图片所在目录 | 当前文件夹名称 | 相对路径 |
|---|---|---|
| `D:\照片` | 照片 | 照片 |
| `D:\照片\车间A` | 车间A | 车间A |
| `D:\照片\车间A\设备1` | 设备1 | 车间A\设备1 |

- 相对路径不包含盘符或所选根目录名称。
- 两种格式都不改变分组身份：用完整规范目录路径区分文件夹，不能用标题作字典键。
- “当前文件夹名称”允许同名标题，不自动追加编号或更换用户所选格式。
- 标题格式只影响分组标题，不改变图片说明来源、自动编号规则、图片行布局。
- 现有标题清理、编号前缀等行为需保持；本功能不顺带修改其算法。

### 5. 顺序示例

```text
照片
├─ 根图2.jpg
├─ 根图10.jpg
├─ 车间2
│  ├─ 图1.jpg
│  ├─ 图10.jpg
│  └─ 设备1
│     └─ 图2.jpg
└─ 车间10
   └─ 图1.jpg
```

选择根目录和子目录、深度 2、相对路径时，分组顺序为：

1. 照片：根图2、根图10。
2. 车间2：图1、图10。
3. 车间2\设备1：图2。
4. 车间10：图1。

这里的顺序来自文件名排序，不读取资源管理器当前的时间排序、降序或其他视图状态。“选择文件”模式继续保留输入文件列表的顺序。

## 二、当前实现与影响范围

仓库根目录：`D:\Project\WordTools`。下列相对路径均以此为基准。

| 位置 | 核对到的现状 | 本次影响 |
|---|---|---|
| `WordTools/Forms/InsertPhotosForm.cs` | `CreateScopeRow` 提供根目录、子目录复选框 | 增加两个下拉框及控件状态投影 |
| `WordTools/Services/InsertPhotos/Presentation/InsertPhotosFormState.cs` | 保存窗体状态与自动化快照 | 增加深度及标题格式 |
| `WordTools/Services/InsertPhotos/InsertPhotosInput.cs`、`InsertPhotosRequest.cs`、`InsertPhotosRequestFactory.cs` | 输入 DTO 经唯一工厂形成不可变请求 | 扩展参数并统一校验 |
| `WordTools/Services/FileService.cs` | 三参数 `GetImageFiles` 只读直属子目录；图片自然排序 | 增加有序、多层扫描入口 |
| `WordTools/Services/BatchInsert/BatchInsertPreflight.cs` | 将目录集合重新按末级名称排序，生成标题 | 改为消费扫描顺序，生成所选标题 |
| `WordTools/Services/InsertPhotosOrchestrator.cs` | 自动化入口和普通执行均存在计数扫描；后续分组再次扫描 | 先构建批量请求，再使用 `CountFiles()` |
| `WordTools/Services/BatchInsert/BatchInsertGroup.cs` | 标题和文件列表 | 增加原始文件夹名称，避免标题承担说明来源 |
| `WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs` | 复制标题到计划分组 | 同时复制文件夹名称 |
| `WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs` | 文件夹名说明目前取自 `group.Title` | 普通模式改用独立文件夹名称 |
| `WordTools/Services/Numbering/NumberingScanService.cs` | 未编号型号说明通过与前方分组标题匹配来排除歧义 | 为相对路径标题补充末级名称匹配，保留既有结构与保护检查 |
| `WordTools/Services/Settings/` | 用户默认、文档覆盖、会话设置各有职责 | 新键接入目录范围已有作用域 |

注意：不能仅调用现有两参数 `GetImageFiles(folderPath, true)` 实现递归。该入口将所有图片汇总到一个列表，不能满足按各自文件夹分组。

### 全局实施约束

- 实施前重新读取目标文件和 Git 状态；当前工作区存在大量既有修改，不覆盖、不回退、不批量格式化。
- 只使用精确补丁；含中文文件以显式编码读取，不能从终端显示推断编码损坏。
- 使用 .NET Framework 4.8 可用的 API；不能直接引入仅较新 .NET 支持的 `Path.GetRelativePath`。
- 复用 `Theme`、`UiToolkit`、`S(...)` DPI 缩放，保持当前窗体风格。
- 文件夹接续插图仍在磁盘扫描前拒绝；“选择文件”功能沿用现有规则。
- 不修改版本号、安装器、COM 注册或签名；打包、安装和 Git 提交均不包含在本方案中。
- 新建文件必须先验证不存在；新增源码需分别加入生产项目显式编译项和测试项目链接项。
- 注释说明深度、顺序、链接拒绝、路径边界和标题/说明分离的原因。

## 三、任务 1：选项契约与请求传递

**文件：**

- 新建：`WordTools/Services/FolderInsertOptions.cs`。
- 修改：`WordTools/Services/InsertPhotos/InsertPhotosInput.cs`。
- 修改：`WordTools/Services/InsertPhotos/InsertPhotosRequest.cs`。
- 修改：`WordTools/Services/InsertPhotos/InsertPhotosRequestFactory.cs`。
- 修改：`WordTools/WordTools.csproj`、`WordTools.Tests/WordTools.Tests.csproj`。
- 测试：新增 `WordTools.Tests/FolderInsertOptionsTests.cs`，扩展 `WordTools.Tests/InsertPhotosRequestFactoryTests.cs`。

**约定接口：**

```csharp
namespace WordTools.Services
{
    public enum FolderTitleFormat
    {
        CurrentFolderName = 0,
        RelativePath = 1
    }

    public sealed class FolderInsertOptions
    {
        // 0 只表示不限层级；根目录是否包含仍由独立范围开关决定。
        public FolderInsertOptions(int maxDepth = 1,
            FolderTitleFormat titleFormat = FolderTitleFormat.CurrentFolderName)
        {
            if (maxDepth != 0 && maxDepth != 1 && maxDepth != 2 && maxDepth != 3)
                throw new System.ArgumentOutOfRangeException(nameof(maxDepth));
            if (titleFormat != FolderTitleFormat.CurrentFolderName &&
                titleFormat != FolderTitleFormat.RelativePath)
                throw new System.ArgumentOutOfRangeException(nameof(titleFormat));
            MaxDepth = maxDepth;
            TitleFormat = titleFormat;
        }

        public int MaxDepth { get; }
        public FolderTitleFormat TitleFormat { get; }
    }
}
```

- [ ] 新增默认值、各合法值及 `-1`、`4`、非法枚举的单元测试，先确认新增契约不存在时失败。
- [ ] 新增以上契约；不将下拉框中文文本作为业务参数。
- [ ] 输入 DTO 增加 `FolderMaxDepth = 1` 和 `FolderTitleFormat = CurrentFolderName`；不可变请求增加只读 `FolderOptions`。
- [ ] 请求工厂在文件夹模式创建 `FolderInsertOptions` 并传入请求构造函数；选择文件模式使用默认选项，不让未使用的目录设置影响选文件请求。
- [ ] 扩展请求字段映射测试，保留“无公共构造函数/属性 setter”的现有合同测试。

核心测试：

```csharp
[Theory]
[InlineData(0)]
[InlineData(1)]
[InlineData(2)]
[InlineData(3)]
public void Accepted_depth_is_preserved(int depth)
{
    var options = new FolderInsertOptions(depth, FolderTitleFormat.RelativePath);
    Assert.Equal(depth, options.MaxDepth);
    Assert.Equal(FolderTitleFormat.RelativePath, options.TitleFormat);
}

[Theory]
[InlineData(-1)]
[InlineData(4)]
public void Invalid_depth_is_rejected(int depth)
{
    Assert.Throws<ArgumentOutOfRangeException>(() => new FolderInsertOptions(depth));
}
```

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~FolderInsertOptionsTests|FullyQualifiedName~InsertPhotosRequestFactoryTests"
```

预期：新增测试和现有工厂测试通过；既有编号归一和图片数组所有权规则保持。

## 四、任务 2：有深度限制的有序目录扫描

**文件：**

- 修改：`WordTools/Services/FileService.cs`。
- 测试：新增 `WordTools.Tests/FolderImageScanTests.cs`。

**输出接口：**

```csharp
// 以下类型与方法作为 FileService 的成员。
public sealed class FolderImageGroup
{
    public FolderImageGroup(string folderPath, string[] files)
    {
        FolderPath = folderPath;
        Files = files;
    }
    public string FolderPath { get; }
    public string[] Files { get; }
}

public static IReadOnlyList<FolderImageGroup> ScanImageFolders(
    string rootPath, bool includeRootImages, bool includeSubFolderImages,
    FolderInsertOptions options)
```

- [ ] 使用临时目录写失败测试，构造第 0～4 层、无图中间目录、同名末级目录和 `图2.jpg`、`图10.jpg`。
- [ ] 采用栈实现深度优先遍历，不用无限递归调用栈；每个目录只收集其直属图片。
- [ ] 同级调用新的严格目录枚举方法并复用现有自然排序，然后倒序压栈，保证弹出顺序正确。
- [ ] 达到深度上限立即停止向下枚举；不勾选子目录时只处理根目录。
- [ ] 访问失败或重解析目录拒绝时向上传递带路径的异常；不返回部分成功列表。
- [ ] 新增只供本次扫描使用的严格枚举方法，复用 `SupportedExtensions` 和自然排序；不能调用遇到 `Directory.Exists=false` 就返回空的旧方法。

扫描核心实现设计：

```csharp
public static IReadOnlyList<FolderImageGroup> ScanImageFolders(
    string rootPath, bool includeRootImages, bool includeSubFolderImages,
    FolderInsertOptions options)
{
    if (options == null) throw new ArgumentNullException(nameof(options));
    var result = new List<FolderImageGroup>();
    if (string.IsNullOrEmpty(rootPath)) return result;
    if (!includeRootImages && !includeSubFolderImages) return result;

    var pending = new Stack<Tuple<string, int>>();
    pending.Push(Tuple.Create(Path.GetFullPath(rootPath), 0));
    while (pending.Count > 0)
    {
        var item = pending.Pop();
        string folder = item.Item1;
        int depth = item.Item2;
        try
        {
            var attributes = File.GetAttributes(folder);
            if ((attributes & FileAttributes.Directory) == 0)
                throw new IOException("所选路径不是文件夹。");
            // 拒绝需要遍历的链接目录，避免循环和越出所选范围。
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException("扫描范围内包含目录链接或联接点。");

            if (depth > 0 || includeRootImages)
            {
                string[] files = GetRootImageFilesStrict(folder);
                if (files.Length > 0)
                    result.Add(new FolderImageGroup(folder, files));
            }

            if (!includeSubFolderImages ||
                (options.MaxDepth != 0 && depth >= options.MaxDepth))
                continue;

            string[] children = GetSubfoldersStrict(folder);
            for (int i = children.Length - 1; i >= 0; i--)
                pending.Push(Tuple.Create(children[i], depth + 1));
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new IOException("无法读取文件夹：" + folder, ex);
        }
        catch (IOException ex)
        {
            throw new IOException("文件夹扫描失败：" + folder + "。" + ex.Message, ex);
        }
    }
    return result;
}

private static string[] GetRootImageFilesStrict(string folderPath)
{
    var files = new List<string>();
    // 不用 Directory.Exists 探测后降级为空：读取失败必须终止整次扫描。
    foreach (var extension in SupportedExtensions)
        files.AddRange(Directory.GetFiles(folderPath, "*" + extension,
            SearchOption.TopDirectoryOnly));
    return NaturalSortFiles(files.ToArray());
}

private static string[] GetSubfoldersStrict(string folderPath)
{
    return NaturalSortFolders(Directory.GetDirectories(folderPath));
}
```

兼容边界：新入口对非空但不存在的目录明确报错；保留旧 `GetImageFiles` / `CountTotalImageFiles` 接口供其他调用者使用，不顺带改变它们的历史行为。新严格 helper 不执行“目录不存在就返回空”的降级读取。文件系统不是事务快照：目录在实际枚举时消失或权限不足必须传播异常；枚举成功之后发生的变化仍交由既有文件有效性和插入失败处理，不能承诺捕捉所有变化。

**测试期望表：**

| 输入 | 应得到的图片层级 |
|---|---|
| 根目录开、子目录关 | 仅第 0 层 |
| 根目录关、深度 1 | 仅第 1 层 |
| 根目录开、深度 2 | 第 0、1、2 层 |
| 深度 3 | 最深第 3 层 |
| 全部层级 | 包含第 4 层 |
| 中间目录无图、下层有图 | 深度允许时仍包含下层分组 |
| 两个分支各有“设备1” | 保留两个不同路径分组 |

在 fixture 中将扫描结果映射为相对路径数组，断言 `车间2`、`车间2\设备1`、`车间10`；断言每组 `图2.jpg` 在 `图10.jpg` 前。追加严格 helper 不存在目录测试，断言 `DirectoryNotFoundException`，并通过整次扫描入口断言包含路径的 `IOException`，不得得到空列表。生产扫描不新增可变全局测试钩子；竞态删除只作为受控手工检查，不以时序不稳定的测试替代确定性异常合同。使用 GUID 独立临时目录，清理仅限该测试目录；重解析测试需在可创建联接点的受控目录运行，条件不具备时记录未运行，不能伪报通过。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~FolderImageScanTests"
```

预期：层级范围、父子顺序、自然排序、空目录穿透通过；不存在的目录显式失败。

## 五、任务 3：标题格式、说明分离与扫描结果复用

**文件：**

- 修改：`WordTools/Services/FolderInsertOptions.cs`。
- 修改：`WordTools/Services/BatchInsert/BatchInsertPreflight.cs`。
- 修改：`WordTools/Services/BatchInsert/BatchInsertGroup.cs`。
- 修改：`WordTools/Services/BatchInsert/BatchInsertPlanPreparationService.cs`。
- 修改：`WordTools/Services/BatchInsert/Planning/BatchInsertPlanner.cs`。
- 修改：`WordTools/Services/Numbering/NumberingScanService.cs`。
- 修改：`WordTools/Services/InsertPhotosOrchestrator.cs`。
- 测试：`WordTools.Tests/BatchInsertPreflightTests.cs`、`BatchInsertPlannerTests.cs`、`BatchInsertPlanPreparationServiceTests.cs`、`PhotoNumberingComTests.cs`、`FolderInsertOptionsTests.cs`。

### 1. 标题与说明的独立数据

- [ ] `BatchInsertGroup` 增加 `FolderName`，生产文件夹分组同时赋值标题与末级文件夹名。
- [ ] `BatchInsertPlanningGroup` 构造函数尾部增加 `string folderName = null`，并新增只读 `FolderName`；为现有选文件和测试调用兼容，缺省时回退原 `Title`。
- [ ] `BatchInsertPlanPreparationService` 复制 `group.FolderName`。
- [ ] 普通模式的 `BuildDescriptionValue` 在 `FolderName` 模式返回 `CleanGroupTitle(group.FolderName)`；接续模式仍保持原来选文件的行为。
- [ ] 增加回归测试：标题为 `车间A\设备1` 时，文件夹名说明仍是 `设备1`；文件名说明、手动说明、无说明模式不改变。

关键投影：

```csharp
// BatchInsertPlanningGroup 构造函数内：
FolderName = folderName ?? Title;

// BatchInsertPlanPreparationService 内：
groups.Add(new BatchInsertPlanningGroup(
    group.Title, validFiles, group.CreateTitleRow, group.FolderName));

// 普通模式的文件夹名说明分支：
return CleanGroupTitle(group != null ? group.FolderName : string.Empty);
```

### 1.1 相对路径标题与编号扫描兼容（审查补入，必须与说明分离一起实施）

源码证据：`NumberingScanService.ReadPhotoCandidate` 对 `XP770-2` 这类数字后缀说明调用 `IsUnnumberedGroupDescription`；后者找到可信的全宽分组标题后，按 `CleanGroupTitle(title)` 精确比较。标题变为 `车间A\73-XP770-2`、说明保持 `XP770-2` 时，原比较失败，会将本工具生成的未编号说明判为歧义并阻止后续自动编号。

- [ ] 保留旧标题整体匹配，以兼容已有文档。
- [ ] 仅在现有可信标题、连续图片/说明配对、列形和保护对象检查全部通过后，增加合法相对目录标题的末级名称匹配；不能全局改为后缀匹配。
- [ ] `FolderInsertOptions` 增加纯文本静态方法 `TryReadRelativeFolderName(string title, out string folderName)`；不读取文件系统、不调用 `Path.GetFullPath`，因为此处处理的是已存入 Word 的标题。
- [ ] 标题必须至少包含两个由反斜杠分隔的合法目录名；空段、`.`、`..`、绝对路径、盘符、UNC、正斜杠、非法文件名字符全部拒绝。
- [ ] 提取原始末级名称后，再调用已有 `CleanGroupTitle`，保持数字前缀处理与生成说明一致。
- [ ] `IsUnnumberedGroupDescription` 只替换最终文本比较表达式；不得跳过 `TryReadUnnumberedFullWidthTitle` 或连续配对校验，也不得改变已有单列表格的歧义规则。

纯文本方法设计：

```csharp
public static bool TryReadRelativeFolderName(string title, out string folderName)
{
    folderName = null;
    if (string.IsNullOrEmpty(title)) return false;
    string[] parts = title.Split('\\');
    if (parts.Length < 2) return false;
    char[] invalid = System.IO.Path.GetInvalidFileNameChars();
    foreach (string part in parts)
    {
        if (part.Length == 0 || part == "." || part == ".." ||
            part.IndexOfAny(invalid) >= 0) return false;
    }
    folderName = parts[parts.Length - 1];
    return true;
}
```

在严格标题读取成功后的匹配顺序：

```csharp
if (string.Equals(text, BatchInsert.Planning.BatchInsertPlanner.CleanGroupTitle(title),
    StringComparison.Ordinal)) return true;
string folderName;
return FolderInsertOptions.TryReadRelativeFolderName(title, out folderName)
    && string.Equals(text, BatchInsert.Planning.BatchInsertPlanner.CleanGroupTitle(folderName),
        StringComparison.Ordinal);
```

沿用 `PhotoNumberingComTests` 现有 `PhotoTable` 假对象测试，增加标题 `车间A\73-XP770-2`、说明 `XP770-2`、前方编号 58 的场景：2/3/4 列都必须算出 59，且 `Writes=0`；无历史编号时必须从 1 开始。对相对标题重复现有负面场景：型号不匹配、说明为 `XP770-2-86`、受保护/不可读/非全宽/非居中标题、原生编号或 SEQ 标题、配对中断都继续拒绝。单列表格不扩大原有接受范围。

这些测试使用模拟 COM 对象，只证明识别逻辑；真实 Word 中插入相对路径分组后再次自动编号仍需任务 5 单独验收。

### 2. 标题生成与分组

- [ ] `FolderInsertOptions` 增加 `BuildTitle(string rootPath, string folderPath)`，按规范路径与目录分隔符检查边界，不能只比较无分隔符的字符串前缀。
- [ ] 根目录使用现有 `FileService.GetFolderName`；子目录相对路径通过已校验的根目录前缀截取，实现兼容 .NET Framework 4.8。
- [ ] `CreateFolderRequest` 增加末尾可选参数 `FolderInsertOptions folderOptions = null`，缺省创建旧行为选项。
- [ ] 继续在磁盘扫描前拒绝 `ContinueFromCursor`。
- [ ] 调用新扫描入口，按返回列表顺序建立组；删除本入口对末级文件夹名称的全局重新排序。

标题方法设计：

```csharp
public string BuildTitle(string rootPath, string folderPath)
{
    string root = System.IO.Path.GetFullPath(rootPath);
    string folder = System.IO.Path.GetFullPath(folderPath);
    string prefix = root.TrimEnd(System.IO.Path.DirectorySeparatorChar,
        System.IO.Path.AltDirectorySeparatorChar) + System.IO.Path.DirectorySeparatorChar;
    bool isRoot = string.Equals(root.TrimEnd('\\', '/'),
        folder.TrimEnd('\\', '/'), System.StringComparison.OrdinalIgnoreCase);
    if (!isRoot && !folder.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase))
        throw new System.ArgumentException("分组目录不在所选文件夹范围内。", nameof(folderPath));
    if (isRoot || TitleFormat == FolderTitleFormat.CurrentFolderName)
        return FileService.GetFolderName(folder);
    return folder.Substring(prefix.Length);
}
```

测试覆盖根目录尾部分隔符、中文与空格、同名分支、`D:\照片2` 不能被当成 `D:\照片` 的子目录，以及 UNC 路径边界。不增加自动截断长标题的业务规则；长标题换行由现有 Word 行为处理并进行实际验证。

### 3. 统计与执行共用请求

- [ ] 普通执行先调用 `BuildBatchInsertRequest(request)`，再取 `batchRequest.CountFiles()` 创建进度服务，最后 `progressService.Run(batchRequest)`。
- [ ] 自动化执行先建立同一批量请求并据其计数创建 headless 服务；提取私有 `ExecutePrepared(BatchInsertRequest batchRequest, InsertPhotosExecutionServices services)` 作为共同执行方法，不能返回普通 `Execute` 再扫描。
- [ ] 将 `request.FolderOptions` 传入文件夹预检；外部提供的服务继续原样使用。
- [ ] 保持延迟执行在模态窗体关闭后开始；扫描失败由现有错误反馈处理，尚未插图时不能提示部分完成。

编排顺序必须是：

```text
输入请求 → 构建一次 BatchInsertRequest → CountFiles()
         → 创建/选用执行服务 → ExecutePrepared → ProgressService.Run
```

计数指扫描得到的候选图片数；随后现有有效性校验可能拒绝坏图片，此差异不是再次扫描或漏计，沿用既有失败明细流程。扫描完成后文件被删除或改变，由现有验证/插入失败处理接管，不宣称文件系统快照保证。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~BatchInsertPreflightTests|FullyQualifiedName~BatchInsertPlannerTests|FullyQualifiedName~BatchInsertPlanPreparationServiceTests|FullyQualifiedName~InsertPhotosUiEntryEquivalenceTests|FullyQualifiedName~PhotoNumberingComTests|FullyQualifiedName~FolderInsertOptionsTests"
```

预期：深度 1 默认行为与原用例相同；深度 2 相对路径标题顺序正确；说明不随标题格式改变；相对路径下的未编号型号说明不误阻塞后续编号；既有负面识别及选文件接续规则保持。

## 六、任务 4：设置、窗体和自动化入口

**文件：**

- 设置模型：`WordTools/Services/Settings/InsertPhotosSettingsSnapshot.cs`。
- 设置读写：`RegistryInsertPhotosSettingsStore.cs`、`WordDocumentInsertPhotosSettingsStore.cs`。
- 设置解析与保存：`InsertPhotosSettingsResolver.cs`、`InsertPhotosSettingsService.cs`、`InsertPhotosSettingsCommandMapper.cs`。
- 窗体状态：`WordTools/Services/InsertPhotos/Presentation/InsertPhotosFormState.cs`。
- 窗体与 presenter：`WordTools/Forms/InsertPhotosForm.cs`、`WordTools/Services/InsertPhotos/InsertPhotosPresenter.cs`。
- 自动化：`WordTools/Services/InsertPhotosAutomationFormPreset.cs`、`InsertPhotosAutomationRequestBuilder.cs`。
- 测试：现有 `RegistryInsertPhotosSettingsStoreTests.cs`、`InsertPhotosSettingsResolverTests.cs`、`InsertPhotosSettingsContractTests.cs`、`SettingsWriteFailureTests.cs`、`WordDocumentSettingsReadOnlyTests.cs`、`InsertPhotosPresenterTests.cs`、`InsertPhotosFormLayoutTests.cs`、`InsertPhotosUiEntryEquivalenceTests.cs`、`InsertPhotosAutomationGateTests.cs`。

上述设置目录的简写文件名均位于 `WordTools/Services/Settings/`；测试简写文件名均位于 `WordTools.Tests/`。

### 1. 设置作用域及兼容

- [ ] 用户记录、有效快照、保存命令、窗体状态增加 `FolderMaxDepth` 和 `FolderTitleFormat`；文档记录使用可空字段表达缺失。
- [ ] 新增同名注册表键和文档自定义属性，存稳定数值字符串：深度 `0/1/2/3`，标题格式 `0/1`；不保存中文标签。
- [ ] 遵循当前包含范围的作用域：有文档时使用有效文档值，否则使用键默认；无文档时使用用户默认。
- [ ] 老文档缺失新属性时使用 1 层和当前文件夹名称，不因用户最近选过“全部层级”而扩大旧文档扫描范围。
- [ ] 缺失或非法持久化数据读为兼容默认值；有效请求中的非法参数由任务 1 明确拒绝，两种边界不能混淆。
- [ ] `ApplyToUser`、`ApplyToDocument` 和 mapper 传递新字段，继续走现有显式保存入口；读取不写入介质。
- [ ] mapper 尾部增加可选参数以保留旧调用：`int folderMaxDepth = 1, FolderTitleFormat folderTitleFormat = FolderTitleFormat.CurrentFolderName`。
- [ ] 将新值纳入保存失败和只读文档测试；保留已存在的分作用域错误汇总语义。

解析器的期望规则：

```text
hasDocument=true，属性合法：文档值 / DocumentOverride
hasDocument=true，属性缺失或非法：兼容默认 / KeyDefault
hasDocument=false：用户有效值 / UserDefault
```

### 2. 窗体布局

建议在现有目录路径下面保留两行，不将所有控件挤进一行：

```text
范围：      ☑ 根目录    ☑ 子目录    扫描深度：[1 层       ▾]
文件夹标题：[当前文件夹名称 ▾]     仅用于插入文件夹
```

- [ ] 新控件使用 `ComboBoxStyle.DropDownList`，分别命名 `cmbFolderDepth`、`cmbFolderTitleFormat`，增加准确的 `AccessibleName`。
- [ ] 显式建立显示值与业务值映射，不以深度下拉框索引直接充当深度：“全部层级”必须映射为 `0`。
- [ ] “子目录”取消时禁用深度控件、保留原选值；根目录和子目录都未勾选的校验继续保留。
- [ ] 标题控件保持可见；只有根目录时两种格式结果相同，不额外弹出提示。
- [ ] 接续插图勾选时保持原“插入文件夹”禁用规则，目录选项不影响选择文件。
- [ ] 修改 `CaptureState`、`ApplyState`、状态快照和 presenter 的 `BuildInput`；选文件模式使用默认目录参数。
- [ ] 更新 Tab 顺序、后续行位置和窗体高度；不得仅调大高度而遗漏按钮、提示行和 DPI 缩放。
- [ ] 100%、150%、200% 缩放及键盘导航验证，无裁切、重叠、遮挡；不引入额外边框或大型解释区。

业务映射固定为：

```csharp
int[] depthValues = { 1, 2, 3, 0 };
FolderTitleFormat[] titleValues =
{
    FolderTitleFormat.CurrentFolderName,
    FolderTitleFormat.RelativePath
};
```

### 3. 自动化入口等价

- [ ] preset 增加两个字段，默认沿用旧行为。
- [ ] `ApplyAutomationPreset` 和 `CreateInputFromPreset` 均传递新值；工厂负责最终校验，不在自动化入口另写默认规则。
- [ ] 自动化快照新增 `folder_max_depth`、`folder_title_format`；保留旧字段及其含义。
- [ ] 核对快照比较和固定字段列表，新增字段导致的合同变化必须显式更新预期，不放宽全部断言。
- [ ] 增加“深度 2 + 相对路径”的窗体/自动化请求等价测试，并保留默认旧预设测试。

运行：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj --filter "FullyQualifiedName~Settings|FullyQualifiedName~InsertPhotosPresenterTests|FullyQualifiedName~InsertPhotosFormLayoutTests|FullyQualifiedName~InsertPhotosUiEntryEquivalenceTests|FullyQualifiedName~InsertPhotosAutomationGateTests"
```

预期：默认兼容、文档作用域、用户作用域、只读和失败路径通过；表单、预设入口传递相同选项。

## 七、任务 5：综合验证与交付

**文件：** 按实施后的实际改动核对上述源码和测试；如补充用户说明，精确修改 `README.md` 的插入文件夹功能段落，保持既有版本和其他修改。

- [ ] 实施前记录相关测试基线和既有失败；不要将未修改功能的历史失败归因于本任务，也不能掩盖新增回归。
- [ ] 所有定向测试通过后运行一次完整单测：

```powershell
dotnet test .\WordTools.Tests\WordTools.Tests.csproj
```

- [ ] 使用已在本机确认存在的 MSBuild 构建生产加载项：

```powershell
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' .\WordTools\WordTools.csproj /p:Configuration=Release /p:Platform=AnyCPU /verbosity:minimal
```

不要直接运行 `build.bat` 代替纯构建；该脚本还包含签名相关准备和发布/系统操作。若执行时工具路径有变化，先重新查证路径。

- [ ] 核对实际补丁仅包含本功能，执行 `git diff --check`；对既有修改中的文件使用小范围 diff 审阅，不能以整个工作区差异作为本次成果。
- [ ] 使用真实图片和测试文档执行以下 Word 验收：

| 场景 | 验收结果 |
|---|---|
| 默认 1 层、当前名称 | 与现有功能分组范围一致 |
| 深度 2、当前名称 | 孙级目录独立成组 |
| 深度 2、相对路径 | 标题含父目录，文件夹名说明仅含末级名称 |
| 相对路径标题、型号数字后缀说明，再次自动编号 | `车间A\73-XP770-2` / `XP770-2` 不误判为后置照片编号；有历史 58 时接为 59 |
| 全部层级、空中间目录 | 深层图片纳入，不产生空组 |
| 仅根目录 | 不扫描子目录，根标题正确 |
| 不含根目录 | 根图片不插入，子目录层数仍从所选根计算 |
| 两个分支同名目录 | 不合并，保持各自组与图片顺序 |
| 时间排序与文件名排序不同 | 插入仍按文件名自然排序 |
| 不可访问目录/目录链接 | 插图前显式失败，不写入部分目录结果 |
| 选择文件、接续插图 | 沿用输入顺序与原接续规则 |
| 100%/150%/200% DPI | 下拉框与按钮可见，无重叠，键盘可操作 |
| 扫描后个别图片失效 | 现有失败明细可见，不误报完整成功 |

- [ ] 若需要加载新的 DLL 或重新注册插件，先确认执行授权与实际加载路径；纯构建通过不代表已加载新版本。
- [ ] 交付分别列出：源码与配置变化、单测结果、生产构建结果、真实 Word 验收结果、未运行项。没有真实 Word 证据时明确标为“未验证”。

## 八、复杂度、风险与范围

**评估：** 核心遍历算法较简单；包含设置作用域、入口等价、标题与说明分离及真实 Word 验证后，属于中等规模的局部功能。无需重写图片插入引擎，但不能只加一个下拉框就算完成。

主要风险：

1. 深度边界错一层，或者根目录关闭后误改层数起点。
2. 对所有目录按末级名字排序，打散同一目录分支。
3. 相对路径标题误改变文件夹名图片说明。
4. 默认值或作用域导致旧文档自动扩大扫描范围。
5. 自动化与窗体参数不同，计数仍走旧一层扫描。
6. 目录链接、权限失败或扫描期间路径变化导致漏图或重复遍历。
7. 全部层级对大目录可能增加扫描等待；本轮不增加后台扫描架构或新扫描进度 UI，不承诺大目录性能提升。

范围限制：不新增按时间排序、目录筛选、跨文件夹合并、图片数量上限、长标题截断、目录树预览。编号仅增加本功能需要的相对标题识别兼容，不重写编号算法、不放宽结构或保护证据；不修改 COM 生命周期或安装器。

方案评审重点：深度选项是否采用 1/2/3/全部、默认是否保持兼容、设置是否随文档保存、目录链接是否采用首版拒绝规则。以上建议可在执行前调整；已确认的两种标题格式和各自文件夹分组要求必须保留。

## 九、方案自检

- [x] 已确认需求与建议规则分别标注。
- [x] 深度定义包含根目录独立开关与空中间目录。
- [x] 使用有序列表，未依赖字典枚举顺序。
- [x] 标题格式与文件夹名图片说明分离。
- [x] 补充相对路径标题与已有编号扫描的匹配兼容任务及负面测试。
- [x] 扫描示例改用严格枚举，移除缺失目录静默返回空的路径。
- [x] 计数与执行使用同一批量请求。
- [x] 兼容 .NET Framework 4.8，列明新源码编译项。
- [x] 验证覆盖单位逻辑、入口、设置、构建和真实 Word，各层证据分别报告。
- [x] 不包含隐含提交、打包、安装或覆盖既有改动。
- [x] 核心功能已实施，已执行单测、生产构建及定向真实 Word 验证；未覆盖的验收项目见第十一节。

## 十、grill-me 自主审查记录（2026-10-05，第一轮）

**审查方式：** 按 grill-me 的决策树逐支追问；遵照本轮用户要求，自主回答可从源码判断的问题，只报告阻塞项。未调用子代理，未修改功能代码，未运行功能测试或构建。

**审查范围：** 深度起点与范围开关、遍历与排序、目录失败处理、相对路径边界、标题与说明、已有编号识别、请求工厂、统计复用、设置作用域、旧入口兼容、UI 状态和验收证据。

**阻塞判断：** 只有会使方案示例违反其承诺、产生功能回归，或让实施者必须自行补出关键行为的遗漏才列为阻塞。已有合理默认且可逆的产品建议不自动升格为需用户回答的问题。

| 编号 | 自主追问与源码证据 | 后果 | 本轮处理 | 状态 |
|---|---|---|---|---|
| B1 | 扫描前确认目录存在，是否足以保证后续读取失败会报错？否。`FileService.GetImageFiles`、`GetSubfolders` 都在 `Directory.Exists=false` 时返回空；原扫描示例调用了它们。 | 目录在读取前消失或存在探测失败，可能被当成无图目录，违反“扫描失败不返回部分成功”的规则。 | 任务 2 改为直接调用目录枚举 API 的严格 helper；保留旧接口行为，增加缺失路径异常测试，明确不承诺文件系统事务快照。 | 方案层已关闭；实现及异常测试待执行。 |
| B2 | 分组显示标题与说明分开以后，下次编号扫描还能识别本工具生成的型号说明吗？不能保证。`NumberingScanService.IsUnnumberedGroupDescription` 仍将说明与清理后的完整标题比较；现有 `PhotoNumberingComTests` 锁定这条识别规则。 | 相对标题 `车间A\73-XP770-2` 与说明 `XP770-2` 不匹配，型号数字后缀被判为歧义，阻塞后续自动编号。 | 任务 3 增加合法相对标题的末级名称匹配；保留完整标题匹配及全部结构/保护检查，补正负测试和真实 Word 验收。同步修正影响范围与“不修改编号”表述。 | 方案层已关闭；实现、识别测试及 Word 验收待执行。 |

**结论：** 本轮发现 2 项阻塞，均已通过本文件的实施任务和示例修订解决。当前没有必须向用户提问才能继续制定方案的阻塞项；不代表功能已实现、测试已通过或真实 Word 已验收。第一区分出的默认值、保存规则与目录链接处理仍为建议，不记录为用户已批准。

## 十一、实施与验证记录（2026-10-05）

### 1. 执行授权与检查点

用户指令为“提交所有更改，然后开始实施”。实施前的全部工作区改动已提交为 `e7f5692`（1227 个文件，包括已有源码、测试、方案及历史验收资料），随后创建 `feature/folder-recursion-options` 分支。提交后使用正常环境核对工作区干净；受限环境对部分历史测试目录显示的删除并非真实删除，未进行恢复或清理。

本轮按本方案建议实施 1/2/3/全部、默认 1 层、默认当前名称、既有文档/用户设置作用域和目录链接拒绝规则。用户后续的实施授权取代了原文“仅制定方案”的执行限制；不包含推送、合并、安装或发布。

### 2. 完成的任务

| 任务 | 结果 |
|---|---|
| 任务 1：契约 | 新增 `FolderInsertOptions`、标题枚举和唯一工厂校验；选文件不消费目录参数；生产/测试编译项已加入 |
| 任务 2：扫描 | 迭代深度优先扫描，父目录先于后代，同级/图片自然排序，空中间目录继续遍历，按深度停止枚举，异常传播，重解析目录拒绝 |
| 任务 3：分组及说明 | 显示标题与原始目录名分离；计数与执行复用一次批量请求；严格编号扫描兼容相对标题，保留已有保护和结构证据 |
| 任务 4：设置及入口 | 新键接入用户/文档存储和来源解析；两种下拉框、禁用/保留选值、Tab 顺序、快照、preset、三入口映射完成 |
| 任务 5：验证 | 全量测试、生产构建、真实显示窗体、定向 Word COM、目录联接点检查和复审已完成；完整验收仍有下列缺口 |

实施采用两处局部调整：严格图片/目录枚举直接内联在新扫描方法中，不额外增加重复 helper；目录选项控件构建放入 `InsertPhotosForm.FolderOptions.cs` 部分文件，以满足现有 1104 行架构门禁，未放宽门禁。

### 3. 审查发现与修复

- 非法 UI preset 深度 `4` 原本会映射成“全部层级”，而 headless 工厂拒绝：现在通过未选中状态和原始值保留，让最终工厂统一拒绝；有效用户选择可覆盖原值。文件夹请求先校验再保存，失败不写设置；选文件继续忽略未使用的目录参数。
- 无效文档属性原本被默认化为非空值并标记 `DocumentOverride`：现在保留为 `null`，由解析器给出兼容默认和 `KeyDefault`。
- 为第 3 层增加真实图片 fixture，避免深度 2 与深度 3 测试覆盖相同数据。
- 独立源码复审确认上述问题关闭，无剩余阻塞。

### 4. 验证证据

| 层次 | 实际结果 | 证据 |
|---|---|---|
| 实施前单测 | 1111 通过、16 跳过、0 失败 | 本轮基线命令输出 |
| 最终完整单测 | 1199 通过、17 跳过、0 失败 | `reports/folder-options-20261005/folder-options-final.trx` |
| 实际显示窗体布局 | 当前宿主 DPI 下 15 通过、0 跳过、0 失败 | `reports/folder-options-20261005/folder-options-layout-final.trx` |
| 生产 .NET Framework 4.8 构建 | Release / AnyCPU 成功，输出为 x64 加载项 | `WordTools/bin/Release/WordTools.dll` |
| 定向真实 Word | 8 个深度×标题格式组合，以及相对型号说明后再次编号/保存重开，共 9 场景通过 | `reports/folder-options-20261005/word-run/result.txt` 和同目录测试文档 |
| 最终 DLL 的真实文档设置 | 无效属性为 `KeyDefault`、有效新属性保存/读取，2 项通过 | `reports/folder-options-20261005/final-settings.txt` |
| 联接点实际目录检查 | 深度 1 不进入第 2 层链接；深度 2 明确拒绝并反馈路径，2 项通过 | `reports/folder-options-20261005/scan-boundaries.txt` |

最终生产 DLL SHA-256：`597B5EE2F6795901E35A214BD89613458D5C6CF426C95497737FB20AE418CED7`。

说明：9 场景 Word 测试在审查修正前的生产构建上运行；之后只改变非法 preset/属性处理及来源标记，核心扫描/插入/编号逻辑未再改变。最终构建另做了真实属性测试和最终窗体/单测验证，不将不同产物的证据混称为同一次执行。

受限环境初次 MSBuild 因 `PATH/Path` 重复环境项出现 `MSB3883`；正常环境执行同一构建成功，未修改全局环境。测试脚本遇到旧 C# 编译语法和 PowerShell COM late-binding 问题后，改用强类型 C# COM 调用；这些是测试工具失败，未作为功能通过证据。遗留的空测试 Word 实例通过唯一 PID、启动时间和无打开文档的检查后正常关闭，未关闭其他实例。

### 5. 未验证项及交付边界

- 未分别切换 100%/150%/200% 的独立真实屏幕会话；仅验证当前宿主 DPI 的真实窗体几何和联动。
- 未做物理键盘人工验收；Tab 顺序为控件测试证据。
- 未运行真实 ACL 拒绝或时序竞态删除的人工场景；缺失目录异常合同和实际链接边界已验证。
- 未运行隔离 HKCU 真实写入验收；注册表设置合同通过 fake 端口验证，真实 Word 文档属性已验证。
- 未新增后台扫描或大目录性能基准；全部层级仍可能增加主线程等待。
- 未更新版本号、打包、安装或重新注册插件；真实 Word 测试直接加载构建 DLL，并非已安装入口验收。
- 新功能改动保留在功能分支工作区，未再次提交、合并或推送。

完整执行摘要见 `reports/folder-options-20261005/verification.md`。
