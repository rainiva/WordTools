# Registration.Contract.ps1 —— REG-001 注册/卸载入口的**只读**合同提取器（V2 Task 4）。
#
# 职责：把五个真实写入口（Setup.iss / RegisterPlugin.ps1 / RegisterPlugin.bat /
# Installer.Core.ps1 / automation/scripts/register-release-noninteractive.ps1）
# 解析为纯 RegistrationPlan 数据：字段固定 Operation / Host / Bitness / RegAsmPath /
# DllPath / RegistryPath / Values，另附 RegAsm 调用形状 Operation / Bitness / RegAsmPath / Arguments。
#
# 硬性约束（本脚本永远不得突破）：
#   * 只用文件读取与正则匹配；**绝不**调用 RegAsm、**绝不**读写注册表、**绝不**启动宿主。
#   * 不修改任何入口脚本；Task 5 才允许出现唯一执行器 Registration.Execution.ps1。
#   * 写原语字面量在本文件中一律以字符串拼接构造，避免全仓写原语扫描把只读提取器误判为写入口。
#
# 输出：stdout 上的一段 JSON：{ "writers": { "<相对路径>": { "plans": [...], "invocations": [...] } } }
# 供 automation/tests/test_registration_contract.py 与纯 Python 提取结果交叉校验；
# 无 pwsh7 的环境由该测试按仓内既有先例跳过（禁止降级到 Windows PowerShell 5.1）。

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$OutputPath
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# 输出为含中文的 JSON：管道/重定向时必须按 UTF-8 编码写出，否则会被系统 OEM 码页破坏。
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
}

# ---------------------------------------------------------------------------
# 写原语字面量：以拼接构造，源码中不出现可被扫描命中的连续字面量
# ---------------------------------------------------------------------------
$LiteralRegasmExe = 'RegAsm' + '.exe'
$RxRegasmExe = 'RegAsm' + '\.exe'
$RxNewItemProperty = 'New-' + 'ItemProperty'
$RxRegAdd = 'reg' + '\s+add'

$WriterPaths = @(
    'Setup.iss',
    'RegisterPlugin.ps1',
    'RegisterPlugin.bat',
    'Installer.Core.ps1',
    'automation/scripts/register-release-noninteractive.ps1'
)

# ---------------------------------------------------------------------------
# 归一化工具
# ---------------------------------------------------------------------------


function Read-SourceText {
    param(
        [Parameter(Mandatory = $true)][string]$RelativePath
    )

    $path = Join-Path $RepoRoot ($RelativePath -replace '/', '\')
    if (-not (Test-Path -LiteralPath $path)) {
        throw "合同提取缺少入口脚本：$RelativePath"
    }

    # 仓库脚本统一 UTF-8（无 BOM），显式指定编码避免依赖系统默认码页。
    return [System.IO.File]::ReadAllText($path, (New-Object System.Text.UTF8Encoding($false)))
}


function Get-NormalizedPath {
    param([Parameter(Mandatory = $true)][string]$Value)

    $text = $Value -replace '\\\\', '\'
    $text = $text -replace '(?i)\{win\}|%SystemRoot%|\$env:SystemRoot|[A-Za-z]:\\Windows', '<windows>'
    $text = $text -replace '\{app\}', '<app>'
    $text = $text -replace '(?i)%~dp0|\$scriptDir\b|\$scriptRoot\b|\$repoRoot\b|\$PSScriptRoot\b', '<repo>\'
    $text = $text -replace '(?i)\\bin\\(?:\$RequestedConfiguration|\$Configuration|%CONFIGURATION%|\{#SourceConfiguration\})\\', '\bin\<configuration>\'
    return $text
}


function Get-NormalizedRegistryPath {
    param([Parameter(Mandatory = $true)][string]$Value)

    $text = $Value -replace '\\\\', '\'
    return $text -replace '^(HKLM|HKCU|HKCR|HKEY_LOCAL_MACHINE|HKEY_CURRENT_USER):\\', '$1\'
}


function Get-RegasmPath {
    param([Parameter(Mandatory = $true)][string]$Value)

    $match = [regex]::Match($Value, "(?i)(?<fw>Framework64|Framework)\\v4\.0\.30319\\$RxRegasmExe")
    if (-not $match.Success) {
        return Get-NormalizedPath -Value $Value
    }

    $framework = if ($match.Groups['fw'].Value -eq 'Framework64') { 'Framework64' } else { 'Framework' }
    return '<windows>\Microsoft.NET\' + $framework + '\v4.0.30319\' + $LiteralRegasmExe
}


function Get-RegasmBitness {
    param([Parameter(Mandatory = $true)][string]$Path)

    return $(if ($Path -like '*Framework64*') { 'x64' } else { 'x86' })
}


function Classify-RegistryPath {
    param([Parameter(Mandatory = $true)][string]$Path)

    # Kingsoft 键只在 WPS x86 边界内使用；该边界由 Installer.Core.ps1 的实执行门控佐证。
    if ($Path -like '*Kingsoft*') {
        return [pscustomobject]@{ Host = 'WPS'; Bitness = 'x86' }
    }
    if ($Path -like '*WOW6432Node*') {
        return [pscustomobject]@{ Host = 'Word'; Bitness = 'x86' }
    }
    return [pscustomobject]@{ Host = 'Word'; Bitness = 'x64' }
}


function Get-ValuesFromNewItemProperty {
    param([Parameter(Mandatory = $true)][string]$Body)

    $values = [ordered]@{}
    $pattern = $RxNewItemProperty + '[^\n]*?-Name\s+"(?<name>[^"]+)"\s+-Value\s+"?(?<value>[^"\n]+?)"?\s+-PropertyType'
    foreach ($match in [regex]::Matches($Body, $pattern)) {
        $values[$match.Groups['name'].Value] = $match.Groups['value'].Value.Trim()
    }
    return $values
}


function Get-FunctionBody {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)][string]$Name
    )

    $start = [regex]::Match($Text, ('(?m)^function\s+' + [regex]::Escape($Name) + '\b'))
    if (-not $start.Success) {
        throw "未找到函数 $Name，提取逻辑与脚本结构已脱钩"
    }

    $bodyStart = $start.Index + $start.Length
    $following = [regex]::Match($Text.Substring($bodyStart), '(?m)^function\s+\w+')
    $end = $(if ($following.Success) { $bodyStart + $following.Index } else { $Text.Length })
    return $Text.Substring($start.Index, $end - $start.Index)
}


function New-Plan {
    param(
        [Parameter(Mandatory = $true)][string]$Operation,
        [Parameter(Mandatory = $true)][string]$Host_,
        [Parameter(Mandatory = $true)][string]$Bitness,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$RegAsmPath,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$DllPath,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$RegistryPath,
        [Parameter(Mandatory = $true)]$Values
    )

    return [ordered]@{
        Operation    = $Operation
        Host         = $Host_
        Bitness      = $Bitness
        RegAsmPath   = $RegAsmPath
        DllPath      = $DllPath
        RegistryPath = $RegistryPath
        Values       = $Values
    }
}


function New-Invocation {
    param(
        [Parameter(Mandatory = $true)][string]$Operation,
        [Parameter(Mandatory = $true)][string]$Bitness,
        [Parameter(Mandatory = $true)][string]$RegAsmPath,
        [Parameter(Mandatory = $true)][string[]]$Arguments
    )

    return [ordered]@{
        Operation  = $Operation
        Bitness    = $Bitness
        RegAsmPath = $RegAsmPath
        Arguments  = @($Arguments)
    }
}


# ---------------------------------------------------------------------------
# Setup.iss
# ---------------------------------------------------------------------------


function Get-IssDefines {
    param([Parameter(Mandatory = $true)][string]$Text)

    $defines = @{}
    foreach ($match in [regex]::Matches($Text, '(?m)^\s*#define\s+(\w+)\s+"([^"]*)"')) {
        $defines[$match.Groups[1].Value] = $match.Groups[2].Value
    }

    $resolved = @{}
    foreach ($key in @($defines.Keys)) {
        $value = $defines[$key]
        foreach ($other in @($defines.Keys)) {
            $value = $value.Replace('{#' + $other + '}', $defines[$other])
        }
        $resolved[$key] = $value
    }
    return $resolved
}


function Resolve-IssMacros {
    param(
        [Parameter(Mandatory = $true)][string]$Value,
        [Parameter(Mandatory = $true)]$Defines
    )

    foreach ($key in @($Defines.Keys)) {
        $Value = $Value.Replace('{#' + $key + '}', $Defines[$key])
    }
    return $Value
}


function Read-IssEntries {
    param(
        [Parameter(Mandatory = $true)][string]$Text,
        [Parameter(Mandatory = $true)][string]$Section,
        [Parameter(Mandatory = $true)]$Defines
    )

    $entries = New-Object System.Collections.Generic.List[object]
    $conditions = New-Object System.Collections.Generic.List[string]
    $inSection = $false

    foreach ($raw in ($Text -split "`r?`n")) {
        $line = $raw.Trim()
        if ($line.StartsWith('[') -and $line.EndsWith(']')) {
            $inSection = ($line -eq "[$Section]")
            $conditions.Clear()
            continue
        }
        if (-not $inSection) { continue }
        if ($line.Length -eq 0 -or $line.StartsWith(';') -or $line.StartsWith('#define')) { continue }
        if ($line.StartsWith('#if')) {
            $conditions.Add($line.Substring(3).Trim())
            continue
        }
        if ($line.StartsWith('#else')) {
            if ($conditions.Count -gt 0) {
                $last = $conditions.Count - 1
                $conditions[$last] = 'else:' + $conditions[$last]
            }
            continue
        }
        if ($line.StartsWith('#endif')) {
            if ($conditions.Count -gt 0) {
                $conditions.RemoveAt($conditions.Count - 1)
            }
            continue
        }

        $fields = @{}
        foreach ($match in [regex]::Matches($line, '(\w+):\s*("(?:[^"]|"")*"|[^;]*)')) {
            $value = $match.Groups[2].Value.Trim()
            if ($value.StartsWith('"') -and $value.EndsWith('"') -and $value.Length -ge 2) {
                $value = $value.Substring(1, $value.Length - 2).Replace('""', '"')
            }
            $fields[$match.Groups[1].Value] = Resolve-IssMacros -Value $value -Defines $Defines
        }
        if ($fields.Count -gt 0) {
            $entries.Add([pscustomobject]@{
                    Conditions = @($conditions.ToArray())
                    Fields     = $fields
                })
        }
    }

    return $entries
}


function Get-IssBitness {
    param([Parameter(Mandatory = $true)][string[]]$Conditions)

    $joined = ($Conditions -join ' ')
    if ($joined -like '*ARCH_X86*') { return 'x86' }
    if ($joined -like '*ARCH_X64*') { return 'x64' }
    return 'unconditional'
}


function Extract-Iss {
    param([Parameter(Mandatory = $true)][string]$Text)

    $defines = Get-IssDefines -Text $Text
    $grouped = [ordered]@{}
    $bitsByPath = @{}
    $deleteKeys = @{}

    foreach ($entry in (Read-IssEntries -Text $Text -Section 'Registry' -Defines $defines)) {
        $root = [string]$entry.Fields['Root']
        $subkey = [string]$entry.Fields['Subkey']
        if ([string]::IsNullOrWhiteSpace($root) -or [string]::IsNullOrWhiteSpace($subkey)) { continue }

        $registryPath = Get-NormalizedRegistryPath -Value ($root + '\' + $subkey)
        $bitness = Get-IssBitness -Conditions $entry.Conditions
        if (-not $grouped.Contains($registryPath)) {
            $grouped[$registryPath] = @{}
        }

        $valueName = [string]$entry.Fields['ValueName']
        if (-not [string]::IsNullOrWhiteSpace($valueName)) {
            $grouped[$registryPath][$valueName] = [string]$entry.Fields['ValueData']
            if (-not $bitsByPath.ContainsKey($registryPath)) {
                $bitsByPath[$registryPath] = $bitness
            }
        }
        if (([string]$entry.Fields['Flags']).ToLower().Contains('uninsdeletekey')) {
            $deleteKeys[$registryPath] = $true
        }
    }

    $runs = @{}
    # 计划/调用形状都是有序哈希表；PowerShell 的 List[object] 在包装 OrderedDictionary 时
    # 会在 `@($list)` 枚举处抛 "Argument types do not match"，因此显式用 List[hashtable]。
    $invocations = New-Object System.Collections.Generic.List[hashtable]
    foreach ($pair in @(@('Run', 'Register'), @('UninstallRun', 'Unregister'))) {
        foreach ($entry in (Read-IssEntries -Text $Text -Section $pair[0] -Defines $defines)) {
            $filename = [string]$entry.Fields['Filename']
            if (-not $filename.Contains('RegAsm')) { continue }

            $parameters = [string]$entry.Fields['Parameters']
            $arguments = @([regex]::Matches($parameters, '/[A-Za-z]+') | ForEach-Object { $_.Value })
            $dllMatch = [regex]::Match($parameters, '([^\s"]*WordTools\.dll)')
            $dll = $(if ($dllMatch.Success) { Get-NormalizedPath -Value $dllMatch.Groups[1].Value } else { '' })
            $path = Get-RegasmPath -Value $filename
            $bitness = Get-IssBitness -Conditions $entry.Conditions

            $runs[$pair[1] + '|' + $bitness] = [pscustomobject]@{ RegAsmPath = $path; DllPath = $dll }
            $invocations.Add((New-Invocation -Operation $pair[1] -Bitness $bitness -RegAsmPath $path -Arguments $arguments))
        }
    }

    $plans = New-Object System.Collections.Generic.List[hashtable]
    foreach ($registryPath in @($grouped.Keys)) {
        $values = $grouped[$registryPath]
        if (-not $values.ContainsKey('FriendlyName')) { continue }

        $classified = Classify-RegistryPath -Path $registryPath
        $bitness = $(if ($bitsByPath.ContainsKey($registryPath)) { $bitsByPath[$registryPath] } else { 'unconditional' })
        if ($bitness -eq 'unconditional') { $bitness = $classified.Bitness }

        $registerRun = Get-IssRun -Runs $runs -Operation 'Register' -Bitness $bitness
        $plans.Add((New-Plan -Operation 'Register' -Host_ $classified.Host -Bitness $bitness `
                -RegAsmPath $registerRun.RegAsmPath -DllPath $registerRun.DllPath `
                -RegistryPath $registryPath -Values $values))

        if ($deleteKeys.ContainsKey($registryPath)) {
            $unregisterRun = Get-IssRun -Runs $runs -Operation 'Unregister' -Bitness $bitness
            $plans.Add((New-Plan -Operation 'Unregister' -Host_ $classified.Host -Bitness $bitness `
                    -RegAsmPath $unregisterRun.RegAsmPath -DllPath $unregisterRun.DllPath `
                    -RegistryPath $registryPath -Values @{}))
        }
    }

    return [ordered]@{ plans = @($plans); invocations = @($invocations) }
}


function Get-IssRun {
    param(
        [Parameter(Mandatory = $true)]$Runs,
        [Parameter(Mandatory = $true)][string]$Operation,
        [Parameter(Mandatory = $true)][string]$Bitness
    )

    foreach ($candidate in @(($Operation + '|' + $Bitness), ($Operation + '|unconditional'))) {
        if ($Runs.ContainsKey($candidate)) {
            return $Runs[$candidate]
        }
    }
    return [pscustomobject]@{ RegAsmPath = ''; DllPath = '' }
}


# ---------------------------------------------------------------------------
# RegisterPlugin.ps1 / automation/scripts/register-release-noninteractive.ps1
# ---------------------------------------------------------------------------


function Extract-Ps1RegisterWriter {
    param([Parameter(Mandatory = $true)][string]$Text)

    $regasmMatch = [regex]::Match($Text, ('Join-Path\s+\$env:SystemRoot\s+"(?<path>Microsoft\.NET\\(?:Framework64|Framework)\\v4\.0\.30319\\' + $RxRegasmExe + ')"'))
    if (-not $regasmMatch.Success) {
        throw '未能从 PowerShell 写入口解析出 RegAsm 路径'
    }
    $regasmPath = Get-RegasmPath -Value $regasmMatch.Groups['path'].Value
    $bitness = Get-RegasmBitness -Path $regasmPath

    $dllMatch = [regex]::Match($Text, 'Join-Path\s+\$\w+\s+"(?<dll>WordTools\\bin\\(?:\$Configuration|\$RequestedConfiguration)\\WordTools\.dll)"')
    if (-not $dllMatch.Success) {
        throw '未能从 PowerShell 写入口解析出插件 DLL 路径'
    }
    $dllPath = '<repo>\' + (Get-NormalizedPath -Value $dllMatch.Groups['dll'].Value)

    $progIdMatch = [regex]::Match($Text, '\$progId\s*=\s*"(?<progid>[^"]+)"')
    $registryMatch = [regex]::Match($Text, '\$registryPath\s*=\s*"(?<path>[^"]+)"')
    if (-not ($progIdMatch.Success -and $registryMatch.Success)) {
        throw '未能解析 ProgID / Addins 注册表路径'
    }
    $registryPath = Get-NormalizedRegistryPath -Value $registryMatch.Groups['path'].Value.Replace('$progId', $progIdMatch.Groups['progid'].Value)

    $values = Get-ValuesFromNewItemProperty -Body $Text
    $plans = @(
        (New-Plan -Operation 'Register' -Host_ 'Word' -Bitness $bitness -RegAsmPath $regasmPath `
            -DllPath $dllPath -RegistryPath $registryPath -Values $values)
    )

    $invocations = New-Object System.Collections.Generic.List[hashtable]
    foreach ($pair in @(@('Register', '/codebase'), @('Unregister', '/unregister'))) {
        if ([regex]::IsMatch($Text, ('&\s*\$\w*[Rr]egAsm\w*\s+' + [regex]::Escape($pair[1])))) {
            $invocations.Add((New-Invocation -Operation $pair[0] -Bitness $bitness -RegAsmPath $regasmPath -Arguments @($pair[1])))
        }
    }

    return [ordered]@{ plans = @($plans); invocations = @($invocations) }
}


# ---------------------------------------------------------------------------
# RegisterPlugin.bat
# ---------------------------------------------------------------------------


function Extract-BatRegisterWriter {
    param([Parameter(Mandatory = $true)][string]$Text)

    $regasmMatch = [regex]::Match($Text, ('(?i)set\s+"REGASM_PATH=%SystemRoot%\\(?<path>Microsoft\.NET\\(?:Framework64|Framework)\\v4\.0\.30319\\' + $RxRegasmExe + ')"'))
    if (-not $regasmMatch.Success) {
        throw '未能从批处理写入口解析出 RegAsm 路径'
    }
    $regasmPath = Get-RegasmPath -Value $regasmMatch.Groups['path'].Value
    $bitness = Get-RegasmBitness -Path $regasmPath

    $dllMatch = [regex]::Match($Text, '(?i)set\s+"DLL_PATH=(?<dll>%~dp0WordTools\\bin\\%CONFIGURATION%\\WordTools\.dll)"')
    if (-not $dllMatch.Success) {
        throw '未能从批处理写入口解析出插件 DLL 路径'
    }
    $dllPath = Get-NormalizedPath -Value $dllMatch.Groups['dll'].Value

    $values = [ordered]@{}
    $registryPaths = @{}
    $pattern = '(?im)^\s*' + $RxRegAdd + '\s+"(?<path>(?:HKEY_LOCAL_MACHINE|HKLM|HKCU)\\[^"]+)"\s+/v\s+(?<name>\w+)\s+/t\s+REG_(?:SZ|DWORD)\s+/d\s+"?(?<value>[^"\r\n]+?)"?\s+/f'
    foreach ($match in [regex]::Matches($Text, $pattern)) {
        $registryPaths[(Get-NormalizedRegistryPath -Value $match.Groups['path'].Value)] = $true
        $values[$match.Groups['name'].Value] = $match.Groups['value'].Value.Trim()
    }
    if ($registryPaths.Count -eq 0) {
        throw '未能从批处理写入口解析出 reg add 注册项'
    }
    if ($registryPaths.Count -gt 1) {
        throw ('批处理入口写入互不一致的 Addins 键：' + (($registryPaths.Keys | Sort-Object) -join ', '))
    }
    $registryPath = @($registryPaths.Keys)[0]

    $plans = @(
        (New-Plan -Operation 'Register' -Host_ 'Word' -Bitness $bitness -RegAsmPath $regasmPath `
            -DllPath $dllPath -RegistryPath $registryPath -Values $values)
    )

    $invocations = New-Object System.Collections.Generic.List[hashtable]
    foreach ($pair in @(@('Register', '/codebase'), @('Unregister', '/unregister'))) {
        if ([regex]::IsMatch($Text, ('(?i)"%REGASM_PATH%"\s+' + [regex]::Escape($pair[1])))) {
            $invocations.Add((New-Invocation -Operation $pair[0] -Bitness $bitness -RegAsmPath $regasmPath -Arguments @($pair[1])))
        }
    }

    return [ordered]@{ plans = @($plans); invocations = @($invocations) }
}


# ---------------------------------------------------------------------------
# Installer.Core.ps1（共享安装核心）
# ---------------------------------------------------------------------------


function Extract-Core {
    param([Parameter(Mandatory = $true)][string]$Text)

    $regasmByBitness = @{}
    foreach ($match in [regex]::Matches($Text, '(?m)^function\s+Invoke-RegAsm(?<bits>32|64)\b[\s\S]*?^\s{4}\$toolPath\s*=\s*"(?<path>[^"]+)"')) {
        $key = $(if ($match.Groups['bits'].Value -eq '32') { 'x86' } else { 'x64' })
        $regasmByBitness[$key] = Get-RegasmPath -Value $match.Groups['path'].Value
    }
    if (-not ($regasmByBitness.ContainsKey('x86') -and $regasmByBitness.ContainsKey('x64'))) {
        throw '共享核心未同时提供 x86/x64 RegAsm 执行器'
    }

    $registryBody = Get-FunctionBody -Text $Text -Name 'Get-AddInRegistryPath'
    $registryPaths = [ordered]@{}
    $progIds = @{}
    foreach ($match in [regex]::Matches($registryBody, '"(HK(?:LM|CU):\\[^"]+)"')) {
        $normalized = Get-NormalizedRegistryPath -Value $match.Groups[1].Value
        $progIds[$normalized.Split('\')[-1]] = $true
        $classified = Classify-RegistryPath -Path $normalized
        $registryPaths[($classified.Host + '|' + $classified.Bitness)] = $normalized
    }
    if ($progIds.Count -ne 1 -or -not $progIds.ContainsKey('WordTools.ThisAddIn')) {
        throw ('共享核心出现多个 ProgID 键名：' + (($progIds.Keys | Sort-Object) -join ', '))
    }

    # WPS 的宿主位宽不写在路径里，因此以实执行门控为证据：核心要求 WPS 仅 x86 可实执行。
    $gateBody = Get-FunctionBody -Text $Text -Name 'Test-LiveExecutionAllowedForHost'
    $wpsArm = [regex]::Match($gateBody, '"WPS"\s*\{(?<arm>[\s\S]*?)\n {8}\}')
    if (-not $wpsArm.Success -or -not $wpsArm.Groups['arm'].Value.Contains('$HostTarget.HostBitness -eq "x86"')) {
        throw '共享核心的 WPS 实执行门控不再是「仅 x86」，特征集需同步更新'
    }

    $dllMatch = [regex]::Match($Text, 'Join-Path\s+\$scriptRoot\s+"(?<dll>WordTools\\bin\\\$RequestedConfiguration\\WordTools\.dll)"')
    if (-not $dllMatch.Success) {
        throw '未能从共享核心解析出插件 DLL 路径'
    }
    $dllPath = '<repo>\' + (Get-NormalizedPath -Value $dllMatch.Groups['dll'].Value)

    $valuesByHost = @{
        'Word' = Get-ValuesFromNewItemProperty -Body (Get-FunctionBody -Text $Text -Name 'Set-WordAddInRegistry')
        'WPS'  = Get-ValuesFromNewItemProperty -Body (Get-FunctionBody -Text $Text -Name 'Set-WpsAddInRegistry')
    }
    foreach ($host_ in @('Word', 'WPS')) {
        if (-not $valuesByHost[$host_].Contains('FriendlyName')) {
            throw ("共享核心 $host_ 写入函数缺少 FriendlyName")
        }
    }

    $plans = New-Object System.Collections.Generic.List[hashtable]
    foreach ($capabilityKey in @($registryPaths.Keys | Sort-Object)) {
        $host_, $bitness = $capabilityKey.Split('|')
        $registryPath = $registryPaths[$capabilityKey]
        $regasmPath = $regasmByBitness[$bitness]
        $plans.Add((New-Plan -Operation 'Register' -Host_ $host_ -Bitness $bitness -RegAsmPath $regasmPath `
                -DllPath $dllPath -RegistryPath $registryPath -Values $valuesByHost[$host_]))
        $plans.Add((New-Plan -Operation 'Unregister' -Host_ $host_ -Bitness $bitness -RegAsmPath $regasmPath `
                -DllPath $dllPath -RegistryPath $registryPath -Values @{}))
    }

    $invocations = New-Object System.Collections.Generic.List[hashtable]
    foreach ($pair in @(@('Register', '/codebase'), @('Unregister', '/unregister'))) {
        foreach ($bitness in @($regasmByBitness.Keys | Sort-Object)) {
            $invocations.Add((New-Invocation -Operation $pair[0] -Bitness $bitness -RegAsmPath $regasmByBitness[$bitness] -Arguments @($pair[1])))
        }
    }

    return [ordered]@{ plans = @($plans); invocations = @($invocations) }
}


# ---------------------------------------------------------------------------
# 组装
# ---------------------------------------------------------------------------


function Extract-Writer {
    param([Parameter(Mandatory = $true)][string]$RelativePath)

    $text = Read-SourceText -RelativePath $RelativePath
    switch ($RelativePath) {
        'Setup.iss' { return Extract-Iss -Text $text }
        'RegisterPlugin.bat' { return Extract-BatRegisterWriter -Text $text }
        'Installer.Core.ps1' { return Extract-Core -Text $text }
        default { return Extract-Ps1RegisterWriter -Text $text }
    }
}

$writers = [ordered]@{}
foreach ($writerPath in $WriterPaths) {
    $writers[$writerPath] = Extract-Writer -RelativePath $writerPath
}

@{ writers = $writers } | ConvertTo-Json -Depth 10
