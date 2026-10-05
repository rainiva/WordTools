# WordTools 双机开发与验收

开发机执行根目录 `Sync-WordTools.ps1`，目标机为 `LAPTOP-17OSCVQK`，共享路径为 `\\LAPTOP-17OSCVQK\WordTools`。沿用 SmartGuard 的单向复制方案：默认预览，显式 `-Apply` 才复制，不删除目标多余文件。

## 1. 准备目标目录

在目标机创建专用空目录（例如 `D:\Project\WordTools`），通过资源管理器共享为 `WordTools`，给开发机登录使用的账号授予共享与文件系统写权限。在开发机资源管理器打开 `\\LAPTOP-17OSCVQK\WordTools`，完成 Windows 登录；凭据不写入脚本。

目标目录用于接收开发机快照。同步前暂停两侧编辑、构建和 Git 操作，并关闭目标机 Word。目标机若已产生独立修改，先另行保存再同步；`-Apply` 会覆盖同名文件，也会复制开发机的 `.git`。

## 2. 在开发机预览、复制

```powershell
cd D:\Project\WordTools
.\Sync-WordTools.ps1
.\Sync-WordTools.ps1 -Apply
```

自定义路径：

```powershell
.\Sync-WordTools.ps1 -SourcePath D:\Project\WordTools -TargetShare '\\LAPTOP-17OSCVQK\WordTools'
```

脚本按字节复制源码，包括未提交修改与未跟踪文件，不进行文本解码或重写。排除 `bin/obj`、NuGet 包目录、IDE/测试缓存、发布输出、自动化运行报告与截图，以及 `.env`、签名私钥等文件。版本管理中的历史 `reports/` 保留作参考，不能作为目标机当前验收结果。未提交的取消信号接口和适配器会随源码复制。

该方案不是镜像：源端删除的文件不会从目标端删除。首次使用空目录；后续预览若报告多余文件，先核对来源与目标机修改，不直接删除。需要精确验收快照时使用新的空目录并调整共享路径。链接式 Git worktree 不适用本脚本。

## 3. 目标机环境

- Windows 与 **64 位 Microsoft Word**；当前产品正式支持 Word64。
- Visual Studio 的“.NET 桌面开发”和“Office/SharePoint 开发”组件、.NET Framework 4.8 targeting pack，以及 Office PIA。
- .NET 8 SDK（单测目标为 `net8.0-windows`）、Git、Python 与 `automation/requirements.txt` 中的依赖。
- 单测还依赖 `%WINDIR%\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL`，需确认 Office/PIA 安装完整。

从目标机的本地目录构建和运行，不在 UNC 共享路径直接注册 DLL。开发机注册表、COM 注册状态及 SDK/Office 安装不会随文件复制。

## 4. 目标机重新构建与基础验证

以下命令逐条执行；任一步非零退出就停止，处理失败后再继续。构建、Word COM 与 UI 矩阵串行运行。

```powershell
cd D:\Project\WordTools
git status --short
git log -1 --oneline

# Locate Visual Studio MSBuild; do not use the old Framework MSBuild.
$vswherePath = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$msbuildPaths = @(& $vswherePath -latest -products * -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe')
if ($msbuildPaths.Count -eq 0) { throw 'Visual Studio MSBuild not found.' }
& $msbuildPaths[0] WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU

dotnet test WordTools.Tests\WordTools.Tests.csproj -c Release
python -m pip install -r automation\requirements.txt
python -m pytest automation/tests -q -m 'not integration and not ui_integration'
Get-FileHash WordTools\bin\Release\WordTools.dll -Algorithm SHA256
```

产品工程显式编译为 x64，配置名仍为 `AnyCPU`。普通 `dotnet build` 不能替代生产 MSBuild 构建口径。

## 5. 注册与真实 Word 验收

关闭 Word，在目标机**管理员 PowerShell**、本地仓库根目录执行现有唯一注册 CLI：

```powershell
.\installer\Registration\Invoke-WordToolsRegistration.ps1 -Operation Register -Host Word -Bitness x64 -DllPath "$PWD\WordTools\bin\Release\WordTools.dll" -PreviewOnly
.\installer\Registration\Invoke-WordToolsRegistration.ps1 -Operation Register -Host Word -Bitness x64 -DllPath "$PWD\WordTools\bin\Release\WordTools.dll"
```

检查注册结果成功后，用普通交互会话运行真实 Word 无界面案例；这些脚本默认也会构建 E2E 工程：

```powershell
.\automation\ps\Matrix.BatchInsert.ps1 -CaseIds 'AC-B03;AC-B06;AC-CONT-CANCEL'
```

关闭所有 Word 实例，再运行真实 FlaUI（`Direct=false`）：

```powershell
.\automation\ps\Matrix.BatchInsertUI.ps1 -CaseIds 'AC-UI-B03;AC-UI-B05;AC-UI-CONT-2' -Direct false
```

当前 Task 10/10b 尚缺的验收重点：普通插入中物理 **Esc 按住态**确实取消并保留完成项；接续取消整次回滚；接续进度窗完整开闭时序；普通插入一次 Ctrl+Z 撤销整批。自动化的注入取消或 `Document.Undo()` 不等同于物理键盘验收。

记录目标机 Word 版本/位数、Git HEAD 与工作区状态、Release DLL SHA-256、实际命令与结果、UI 观察和截图。两台机器 HEAD 相同不代表未提交源码相同；同步期间冻结源树，并核对关键文件哈希。构建、单测、真实 COM、FlaUI 与人工结果分别记录，旧机收据不能代替本机验收。
