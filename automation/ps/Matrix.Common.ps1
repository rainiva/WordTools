# Shared helpers for WordTools multi-host matrix automation.

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Get-MatrixRepoRoot {
    param(
        [string]$StartPath = $PSScriptRoot
    )

    # 全程使用普通字符串路径：Resolve-Path 返回 PathInfo（有 .Path），
    # 而 Get-Item 返回 DirectoryInfo（没有 .Path）。两者混用会在
    # Set-StrictMode -Version Latest 下于第二轮循环抛「找不到属性 Path」。
    $current = (Resolve-Path -LiteralPath $StartPath).ProviderPath
    while (-not [string]::IsNullOrWhiteSpace($current)) {
        if (Test-Path -LiteralPath (Join-Path $current "WordTools.sln")) {
            return $current
        }

        $parent = Split-Path -Parent $current
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $current) {
            break
        }

        $current = $parent
    }

    throw "Unable to locate WordTools repository root from '$StartPath'."
}

function Write-MatrixJsonResult {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Payload
    )

    $json = $Payload | ConvertTo-Json -Depth 20 -Compress:$false
    Write-Output $json
}

function Get-MatrixBuildPlan {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$ArtifactPath,

        [switch]$SkipBuild
    )

    $artifact = Get-Item -LiteralPath $ArtifactPath -ErrorAction SilentlyContinue
    $sourceNewestUtc = $null
    if (Test-Path -LiteralPath $SourceRoot) {
        $sourceFiles = @(Get-ChildItem -LiteralPath $SourceRoot -File -Recurse -ErrorAction SilentlyContinue |
                Where-Object {
                    $_.FullName -notmatch '[\\/](bin|obj|\.git|\.pytest_cache)[\\/]'
                })
        if ($sourceFiles.Count -gt 0) {
            $sourceNewestUtc = ($sourceFiles | Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1).LastWriteTimeUtc
        }
    }

    $sourceNewer = $false
    if ($null -eq $artifact) {
        $sourceNewer = $true
    }
    elseif ($null -ne $sourceNewestUtc) {
        $sourceNewer = $sourceNewestUtc -gt $artifact.LastWriteTimeUtc
    }

    return [ordered]@{
        build_required = -not [bool]$SkipBuild
        skip_build = [bool]$SkipBuild
        artifact_exists = $null -ne $artifact
        source_newer_than_artifact = $sourceNewer
        source_newest_utc = if ($null -eq $sourceNewestUtc) { $null } else { $sourceNewestUtc.ToString("o") }
        artifact_last_write_utc = if ($null -eq $artifact) { $null } else { $artifact.LastWriteTimeUtc.ToString("o") }
    }
}

function Get-MatrixProcessIds {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    return @(Get-Process -Name $Name -ErrorAction SilentlyContinue |
        Select-Object -ExpandProperty Id)
}

function Get-MatrixProcessIdsToStop {
    param(
        [int[]]$Before = @(),
        [int[]]$After = @()
    )

    $beforeSet = @{}
    foreach ($processId in @($Before)) {
        $beforeSet[[string]$processId] = $true
    }

    return @($After |
        Where-Object { -not $beforeSet.ContainsKey([string]$_) } |
        Sort-Object -Unique)
}

function Stop-MatrixProcessIds {
    param(
        [int[]]$ProcessIds = @()
    )

    foreach ($processId in @($ProcessIds)) {
        Stop-Process -Id $processId -Force -ErrorAction SilentlyContinue
    }
}

function Get-MatrixGitEvidence {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RepoRoot
    )

    $git = Get-Command git.exe -ErrorAction SilentlyContinue
    if ($null -eq $git) {
        return [ordered]@{
            git_commit = $null
            git_status_clean = $false
        }
    }

    $commitOutput = @(& $git.Source -c core.excludesFile=NUL -C $RepoRoot rev-parse HEAD 2>$null)
    $commitExitCode = $LASTEXITCODE
    $commit = if ($commitExitCode -eq 0) { (($commitOutput | ForEach-Object { [string]$_ }) -join "").Trim() } else { $null }

    $statusOutput = @(& $git.Source -c core.excludesFile=NUL -C $RepoRoot status --porcelain --untracked-files=all 2>$null)
    $statusExitCode = $LASTEXITCODE
    $statusText = ($statusOutput | ForEach-Object { [string]$_ }) -join "`n"

    return [ordered]@{
        git_commit = if ([string]::IsNullOrWhiteSpace($commit)) { $null } else { $commit }
        git_status_clean = $commitExitCode -eq 0 -and $statusExitCode -eq 0 -and [string]::IsNullOrWhiteSpace($statusText)
    }
}

function Get-MatrixFileSha256 {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $stream = [System.IO.File]::OpenRead((Resolve-Path -LiteralPath $Path).Path)
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        return ([System.BitConverter]::ToString($sha256.ComputeHash($stream))).Replace("-", "").ToLowerInvariant()
    }
    finally {
        $sha256.Dispose()
        $stream.Dispose()
    }
}

function Get-MatrixArtifactCredentials {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WordToolsDll,

        [Parameter(Mandatory = $true)]
        [string]$E2EExecutable,

        [Parameter(Mandatory = $true)]
        [string]$Configuration,

        [Parameter(Mandatory = $true)]
        [string]$RepoRoot
    )

    $dll = Get-Item -LiteralPath $WordToolsDll -ErrorAction Stop
    $e2e = Get-Item -LiteralPath $E2EExecutable -ErrorAction Stop
    $gitEvidence = Get-MatrixGitEvidence -RepoRoot $RepoRoot

    return [ordered]@{
        wordtools_dll_sha256 = Get-MatrixFileSha256 -Path $dll.FullName
        wordtools_dll_last_write_utc = $dll.LastWriteTimeUtc.ToString("o")
        e2e_exe_sha256 = Get-MatrixFileSha256 -Path $e2e.FullName
        e2e_exe_last_write_utc = $e2e.LastWriteTimeUtc.ToString("o")
        configuration = $Configuration
        git_commit = $gitEvidence.git_commit
        git_status_clean = $gitEvidence.git_status_clean
    }
}

function Add-MatrixArtifactCredentials {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Payload,

        [Parameter(Mandatory = $true)]
        [string]$WordToolsDll,

        [Parameter(Mandatory = $true)]
        [string]$E2EExecutable,

        [Parameter(Mandatory = $true)]
        [string]$Configuration,

        [Parameter(Mandatory = $true)]
        [string]$RepoRoot
    )

    $merged = [ordered]@{}
    foreach ($property in $Payload.PSObject.Properties) {
        $merged[$property.Name] = $property.Value
    }

    $credentials = Get-MatrixArtifactCredentials `
        -WordToolsDll $WordToolsDll `
        -E2EExecutable $E2EExecutable `
        -Configuration $Configuration `
        -RepoRoot $RepoRoot
    foreach ($entry in $credentials.GetEnumerator()) {
        $merged[$entry.Key] = $entry.Value
    }

    return [pscustomobject]$merged
}

function Invoke-MatrixWordToolsRebuild {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RepoRoot,

        [Parameter(Mandatory = $true)]
        [string]$Configuration
    )

    $dotnetOverride = [string]$env:WORDTOOLS_MATRIX_DOTNET
    $useSdkMsBuild = -not [string]::IsNullOrWhiteSpace($dotnetOverride)
    $msbuild = if ($useSdkMsBuild) { $dotnetOverride } else { Find-MsBuild }
    if ([string]::IsNullOrWhiteSpace($msbuild) -or -not (Test-Path -LiteralPath $msbuild -PathType Leaf)) {
        return [ordered]@{
            exit_code = 127
            output = if ($useSdkMsBuild) { 'Configured dotnet executable not found.' } else { 'MSBuild not found.' }
        }
    }

    $project = Join-Path $RepoRoot "WordTools\WordTools.csproj"
    try {
        $buildArguments = @($project, '/t:Rebuild', "/p:Configuration=$Configuration", '/p:Platform=AnyCPU', '/v:minimal')
        if ($useSdkMsBuild) { $buildArguments = @('msbuild') + $buildArguments }
        $output = @(& $msbuild @buildArguments 2>&1)
        $exitCode = $LASTEXITCODE
        return [ordered]@{
            exit_code = $exitCode
            build_tool = if ($useSdkMsBuild) { 'dotnet-msbuild' } else { 'msbuild' }
            build_tool_path = $msbuild
            output = (($output | ForEach-Object { [string]$_ }) -join "`n")
        }
    }
    catch {
        return [ordered]@{
            exit_code = 1
            output = $_.Exception.Message
        }
    }
}

function Invoke-MatrixE2ERebuild {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath,

        [Parameter(Mandatory = $true)]
        [string]$Configuration
    )

    $dotnet = [string]$env:WORDTOOLS_MATRIX_DOTNET
    if ([string]::IsNullOrWhiteSpace($dotnet)) { $dotnet = 'dotnet' }
    elseif (-not (Test-Path -LiteralPath $dotnet -PathType Leaf)) {
        return [ordered]@{ exit_code = 127; output = 'Configured dotnet executable not found.' }
    }
    try {
        $output = @(& $dotnet build $ProjectPath -c $Configuration --no-incremental --verbosity minimal 2>&1)
        $exitCode = $LASTEXITCODE
        return [ordered]@{
            exit_code = $exitCode
            build_tool = 'dotnet-build'
            build_tool_path = $dotnet
            output = (($output | ForEach-Object { [string]$_ }) -join "`n")
        }
    }
    catch {
        return [ordered]@{
            exit_code = 1
            output = $_.Exception.Message
        }
    }
}

function Get-ExecutableBitness {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        return $null
    }

    $resolved = (Resolve-Path -LiteralPath $Path).Path
    $stream = [System.IO.File]::OpenRead($resolved)
    try {
        $reader = New-Object System.IO.BinaryReader($stream)
        $stream.Seek(0x3C, [System.IO.SeekOrigin]::Begin) | Out-Null
        $peOffset = $reader.ReadInt32()
        $stream.Seek($peOffset + 4, [System.IO.SeekOrigin]::Begin) | Out-Null
        $machine = $reader.ReadUInt16()
    }
    finally {
        $stream.Dispose()
    }

    switch ($machine) {
        0x014c { return "32" }
        0x8664 { return "64" }
        default { return $null }
    }
}

function Get-RegistryExePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$AppName
    )

    $views = @(
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry64; Label = "AppPaths:Registry64" },
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry32; Label = "AppPaths:Registry32" },
        @{ Hive = [Microsoft.Win32.RegistryHive]::CurrentUser; View = [Microsoft.Win32.RegistryView]::Registry64; Label = "AppPathsUser:Registry64" },
        @{ Hive = [Microsoft.Win32.RegistryHive]::CurrentUser; View = [Microsoft.Win32.RegistryView]::Registry32; Label = "AppPathsUser:Registry32" }
    )

    foreach ($entry in $views) {
        $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey($entry.Hive, $entry.View)
        $subKey = $baseKey.OpenSubKey("Software\Microsoft\Windows\CurrentVersion\App Paths\$AppName")
        if ($null -eq $subKey) {
            $baseKey.Dispose()
            continue
        }

        try {
            $path = [string]$subKey.GetValue("")
            if (-not [string]::IsNullOrWhiteSpace($path) -and (Test-Path -LiteralPath $path)) {
                return [ordered]@{
                    path = $path
                    source = $entry.Label
                }
            }
        }
        finally {
            $subKey.Dispose()
            $baseKey.Dispose()
        }
    }

    return $null
}

function Find-WpsExecutable {
    $candidates = New-Object System.Collections.Generic.List[string]

    $appPath = Get-RegistryExePath -AppName "wps.exe"
    if ($null -ne $appPath) {
        $candidates.Add([string]$appPath.path) | Out-Null
    }

    $roots = @(
        ${env:ProgramFiles},
        ${env:ProgramFiles(x86)},
        (Join-Path $env:LOCALAPPDATA "Kingsoft\WPS Office")
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    foreach ($root in $roots) {
        if (-not (Test-Path -LiteralPath $root)) {
            continue
        }

        Get-ChildItem -LiteralPath $root -Filter "wps.exe" -Recurse -ErrorAction SilentlyContinue |
            ForEach-Object { $candidates.Add($_.FullName) | Out-Null }
    }

    return @($candidates | Select-Object -Unique)
}

function Get-OfficeVersionLine {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExecutablePath
    )

    if (-not (Test-Path -LiteralPath $ExecutablePath)) {
        return $null
    }

    $versionInfo = (Get-Item -LiteralPath $ExecutablePath).VersionInfo
    if ($null -eq $versionInfo) {
        return $null
    }

    return [string]$versionInfo.ProductVersion
}

function Invoke-InstallerCoreIfAvailable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RepoRoot,

        [Parameter(Mandatory = $true)]
        [ValidateSet("Probe", "Plan", "Register", "Unregister")]
        [string]$Mode,

        [string]$Architecture = "Auto",
        [string]$Configuration = "Release",
        [string]$RequestedHost = "Both",
        [string]$OutputPath,
        [ValidateSet("PreviewOnly", "Live")]
        [string]$ExecutionIntent = "PreviewOnly"
    )

    $corePath = Join-Path $RepoRoot "Installer.Core.ps1"
    if (-not (Test-Path -LiteralPath $corePath)) {
        return $null
    }

    $arguments = @{
        Mode = $Mode
        Architecture = $Architecture
        Configuration = $Configuration
        RequestedHost = $RequestedHost
        ExecutionIntent = $ExecutionIntent
    }

    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $arguments.OutputPath = $OutputPath
    }

    $raw = & $corePath @arguments
    if ($null -eq $raw) {
        return $null
    }

    $text = if ($raw -is [System.Array]) {
        ($raw | ForEach-Object { [string]$_ }) -join "`n"
    }
    else {
        [string]$raw
    }

    $text = $text.Trim()
    if ($text.StartsWith("{")) {
        return $text | ConvertFrom-Json
    }

    return $null
}

function Get-WordAddInRegistryCandidates {
    param(
        [string]$ProgId = "WordTools.ThisAddIn",
        [ValidateSet("32", "64", "")]
        [string]$ExpectedBitness = "64"
    )

    $paths = New-Object System.Collections.Generic.List[string]
    $paths.Add("HKCU:\Software\Microsoft\Office\Word\Addins\$ProgId") | Out-Null

    if ($ExpectedBitness -eq "32") {
        $paths.Add("HKLM:\Software\WOW6432Node\Microsoft\Office\Word\Addins\$ProgId") | Out-Null
    }
    else {
        $paths.Add("HKLM:\Software\Microsoft\Office\Word\Addins\$ProgId") | Out-Null
    }

    return @($paths | Select-Object -Unique)
}

function Test-WordAddInRegistryPresent {
    param(
        [string]$ProgId = "WordTools.ThisAddIn",
        [ValidateSet("32", "64", "")]
        [string]$ExpectedBitness = "64"
    )

    foreach ($path in (Get-WordAddInRegistryCandidates -ProgId $ProgId -ExpectedBitness $ExpectedBitness)) {
        if (Test-Path -LiteralPath $path) {
            return [ordered]@{
                present = $true
                registry_path = $path
                load_behavior = (Get-ItemProperty -LiteralPath $path -ErrorAction SilentlyContinue).LoadBehavior
            }
        }
    }

    return [ordered]@{
        present = $false
        registry_path = $null
        load_behavior = $null
    }
}

function Get-PluginPaths {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RepoRoot,
        [string]$Configuration = "Release"
    )

    return [ordered]@{
        x86 = Join-Path $RepoRoot "WordTools\bin\$Configuration\WordTools.dll"
        x64 = Join-Path $RepoRoot "WordTools\bin\$Configuration\WordTools.dll"
        prog_id = "WordTools.ThisAddIn"
        word_addin_key = "HKCU:\Software\Microsoft\Office\Word\Addins\WordTools.ThisAddIn"
    }
}

function Find-MsBuild {
    $candidates = @(
        "D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe",
        "${env:ProgramFiles(x86)}\Microsoft Visual Studio\2019\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
    )

    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) {
            return $candidate
        }
    }

    $command = Get-Command msbuild.exe -ErrorAction SilentlyContinue
    if ($command) {
        return $command.Source
    }

    return $null
}
