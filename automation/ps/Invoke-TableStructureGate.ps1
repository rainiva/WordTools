# Layer: independent real-Word COM technical gate for Word table structure capabilities.
#
# Runs the contracted TSG-* cases from TableStructureGateE2E.exe and aggregates the result into
# reports/table-structure-gate-summary.json. Exit code contract (fixed):
#   0  = strict column validation AND owned row normalization AND continuation recovery validated
#   10 = strict column validation NOT validated (the write-before rejection guarantee is unproven)
#   20 = continuation recovery NOT validated (main continuation feature is BLOCKED)
#   30 = owned row normalization NOT validated (the single structural exception is unproven)
#
# 2026-09-16 column boundary: historical TSG-01..TSG-04 validated automatic column expansion, which
# no longer exists. They are no longer registered, so they can never influence this verdict.

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$CaseIds = "",
    [ValidateSet("true", "false")]
    [string]$Visible = "false",
    [string]$Configuration = "Release",
    [string]$ExePath,
    [string]$ReportDirectory,
    [switch]$SkipBuild
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "Matrix.Common.ps1")

$allCaseIds = @(
    "TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09",
    "TSG-10", "TSG-11", "TSG-12", "TSG-13", "TSG-14"
)
$strictColumnCaseIds = @("TSG-13", "TSG-14")
$ownedRowCaseIds = @("TSG-10", "TSG-11", "TSG-12")
$continuationCaseIds = @("TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09")

function Resolve-GateRepoRoot {
    <#
        Walks up from the script directory to the folder holding WordTools.sln.

        Matrix.Common.ps1's Get-MatrixRepoRoot cannot be used here: after the first iteration it
        continues with Get-Item, whose System.IO.DirectoryInfo has no .Path property, and
        Set-StrictMode -Version Latest turns that into a hard failure. Paths are carried as plain
        strings here so the strict mode cannot trip on provider objects.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$StartPath
    )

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

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Resolve-GateRepoRoot -StartPath $PSScriptRoot
}

$repoRootPath = (Resolve-Path -LiteralPath $RepoRoot).Path
$projectPath = Join-Path $repoRootPath "automation\dotnet\TableStructureGateE2E\TableStructureGateE2E.csproj"
$projectDir = Split-Path -Parent $projectPath
$defaultExe = Join-Path $projectDir ("bin\x64\{0}\net48\TableStructureGateE2E.exe" -f $Configuration)
if ([string]::IsNullOrWhiteSpace($ExePath)) {
    $ExePath = $defaultExe
}
elseif (-not [System.IO.Path]::IsPathRooted($ExePath)) {
    $ExePath = Join-Path $repoRootPath $ExePath
}

if ([string]::IsNullOrWhiteSpace($ReportDirectory)) {
    $ReportDirectory = Join-Path $repoRootPath "reports"
}
elseif (-not [System.IO.Path]::IsPathRooted($ReportDirectory)) {
    $ReportDirectory = Join-Path $repoRootPath $ReportDirectory
}

if ([string]::IsNullOrWhiteSpace($CaseIds)) {
    $casesToRun = $allCaseIds
}
else {
    $casesToRun = @($CaseIds.Split(@(';', ','), [System.StringSplitOptions]::RemoveEmptyEntries) |
        ForEach-Object { $_.Trim() } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
}

New-Item -ItemType Directory -Force -Path $ReportDirectory | Out-Null

# ---------------------------------------------------------------------------
# Build helpers
# ---------------------------------------------------------------------------

function Test-ToolTaskPipeSupport {
    <#
        MSBuild's ToolTask (Exec/Csc, ...) starts child processes with captured output pipes.
        Some locked-down environments deny pipe creation, which makes MSBuild unable to compile
        even a trivial project. Detect that once so the script can fall back to an explicit csc
        invocation instead of reporting a bogus build failure.
    #>
    $probeProject = Join-Path ([System.IO.Path]::GetTempPath()) ("tsg-pipe-probe-" + [guid]::NewGuid().ToString("N") + ".proj")
    $probeOutput = Join-Path ([System.IO.Path]::GetTempPath()) ("tsg-pipe-probe-" + [guid]::NewGuid().ToString("N") + ".txt")
    $probeXml = @"
<Project DefaultTargets="Probe" xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
  <Target Name="Probe">
    <Exec Command="cmd /c exit 0" />
    <WriteLinesToFile File="$probeOutput" Lines="ok" Overwrite="true" />
  </Target>
</Project>
"@

    try {
        [System.IO.File]::WriteAllText($probeProject, $probeXml)
        $msbuild = Find-MsBuild
        if ([string]::IsNullOrWhiteSpace($msbuild)) {
            return $false
        }

        $probeLog = & $msbuild $probeProject /t:Probe /nologo /v:quiet 2>&1
        return (Test-Path -LiteralPath $probeOutput)
    }
    catch {
        return $false
    }
    finally {
        Remove-Item -LiteralPath $probeProject -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $probeOutput -Force -ErrorAction SilentlyContinue
    }
}

function Invoke-CscFallbackBuild {
    <#
        Compiles the project with the standalone Roslyn csc.exe, using inherited stdio only.
        This mirrors what the SDK does: net48 reference assemblies from the targeting pack, the
        restored Microsoft.Office.Interop.Word PIA, plus an Office interop reference when the
        PIA declares a dependency on it.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$ProjectDir,
        [Parameter(Mandatory = $true)][string]$OutputExe,
        [Parameter(Mandatory = $true)][string]$Configuration
    )

    $cscCandidates = @(
        (Join-Path (Split-Path -Parent (Find-MsBuild)) "Roslyn\csc.exe"),
        "D:\Apps\Visual Studio\MSBuild\Current\Bin\Roslyn\csc.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\Roslyn\csc.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\Roslyn\csc.exe",
        "${env:ProgramFiles}\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\Roslyn\csc.exe"
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    $csc = $cscCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ([string]::IsNullOrWhiteSpace($csc)) {
        # Last resort: the framework csc inside the .NET Framework directory.
        $frameworkCsc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
        if (Test-Path -LiteralPath $frameworkCsc) {
            $csc = $frameworkCsc
        }
    }

    if ([string]::IsNullOrWhiteSpace($csc)) {
        throw "No Roslyn csc.exe found for the fallback build."
    }

    $referenceRoot = "C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8"
    if (-not (Test-Path -LiteralPath $referenceRoot)) {
        throw "Missing .NET Framework 4.8 targeting pack at $referenceRoot"
    }

    $frameworkAssemblies = @(
        "mscorlib.dll", "System.dll", "System.Core.dll", "System.Data.dll", "System.Xml.dll",
        "System.Xml.Linq.dll", "System.Drawing.dll", "System.Windows.Forms.dll",
        "System.Configuration.dll", "System.Numerics.dll", "System.Runtime.Serialization.dll",
        "System.IO.Compression.dll", "System.IO.Compression.FileSystem.dll",
        "System.Transactions.dll", "System.Net.Http.dll", "System.Dynamic.dll",
        "Microsoft.CSharp.dll"
    )

    $arguments = New-Object System.Collections.Generic.List[string]
    $arguments.Add("-nologo")
    $arguments.Add("-target:exe")
    $arguments.Add("-platform:x64")
    $arguments.Add("-langversion:latest")
    $arguments.Add("-optimize+")
    $arguments.Add("-nostdlib+")
    $arguments.Add("-define:TRACE;RELEASE;NETFRAMEWORK;NET48")
    $arguments.Add("-out:$OutputExe")

    foreach ($name in $frameworkAssemblies) {
        $path = Join-Path $referenceRoot $name
        if (Test-Path -LiteralPath $path) {
            $arguments.Add("-r:$path")
        }
    }

    # Locate the restored interop assemblies from the NuGet global packages folder so the build
    # does not depend on machine-wide Office PIAs.
    $nugetRoot = if (-not [string]::IsNullOrWhiteSpace($env:NUGET_PACKAGES)) {
        $env:NUGET_PACKAGES
    }
    else {
        Join-Path $env:USERPROFILE ".nuget\packages"
    }

    $interopCandidates = @(Get-ChildItem -Path (Join-Path $nugetRoot "microsoft.office.interop.word") `
            -Filter "Microsoft.Office.Interop.Word.dll" -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match '[\\/]lib[\\/]net20[\\/]' })
    if ($interopCandidates.Count -eq 0) {
        $interopCandidates = @(Get-ChildItem -Path (Join-Path $nugetRoot "microsoft.office.interop.word") `
                -Filter "Microsoft.Office.Interop.Word.dll" -Recurse -ErrorAction SilentlyContinue)
    }

    if ($interopCandidates.Count -eq 0) {
        throw "Missing Microsoft.Office.Interop.Word reference assembly; run 'dotnet restore' on $ProjectDir first."
    }

    $arguments.Add("-r:$($interopCandidates[0].FullName)")

    # The PIA declares a dependency on the Office core interop assembly. Prefer the copy next to
    # the PIA, then the machine GAC.
    $officeCandidates = @()
    $officeCandidates += @(Get-ChildItem -Path (Join-Path $nugetRoot "microsoft.office.core") `
            -Filter "Office.dll" -Recurse -ErrorAction SilentlyContinue)
    $officeCandidates += @(Get-ChildItem -Path "C:\Windows\assembly\GAC_MSIL\office" `
            -Filter "OFFICE.DLL" -Recurse -ErrorAction SilentlyContinue)
    $officeCandidates += @(Get-ChildItem -Path "C:\Windows\Microsoft.NET\assembly\GAC_MSIL\office" `
            -Filter "OFFICE.DLL" -Recurse -ErrorAction SilentlyContinue)
    $officeCandidates += @(Get-ChildItem -Path "D:\Apps\Visual Studio\Common7\IDE\PrivateAssemblies" `
            -Filter "Office.dll" -Recurse -ErrorAction SilentlyContinue)

    if ($officeCandidates.Count -gt 0) {
        $arguments.Add("-r:$($officeCandidates[0].FullName)")
    }

    $sources = @(Get-ChildItem -LiteralPath $ProjectDir -Filter "*.cs" -File | Select-Object -ExpandProperty FullName)
    foreach ($source in $sources) {
        $arguments.Add($source)
    }

    $outputDirectory = Split-Path -Parent $OutputExe
    New-Item -ItemType Directory -Force -Path $outputDirectory | Out-Null

    & $csc @arguments
    if ($LASTEXITCODE -ne 0) {
        throw "csc fallback build failed with exit code $LASTEXITCODE"
    }

    if (-not (Test-Path -LiteralPath $OutputExe)) {
        throw "csc fallback build reported success but produced no $OutputExe"
    }

    $configPath = [System.IO.Path]::ChangeExtension($OutputExe, ".exe.config")
    $configXml = @"
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <startup>
    <supportedRuntime version="v4.0" sku=".NETFramework,Version=v4.8" />
  </startup>
</configuration>
"@
    [System.IO.File]::WriteAllText($configPath, $configXml)
}

function Invoke-GateBuild {
    param(
        [Parameter(Mandatory = $true)][string]$RepoRoot,
        [Parameter(Mandatory = $true)][string]$ProjectPath,
        [Parameter(Mandatory = $true)][string]$OutputExe,
        [Parameter(Mandatory = $true)][string]$Configuration
    )

    $result = [ordered]@{
        method = $null
        output = $null
    }

    $pipeSupport = Test-ToolTaskPipeSupport
    if ($pipeSupport) {
        $msbuild = Find-MsBuild
        if (-not [string]::IsNullOrWhiteSpace($msbuild)) {
            $msbuildOutput = & $msbuild $ProjectPath /t:Rebuild "/p:Configuration=$Configuration" /p:Platform=x64 /v:minimal 2>&1
            $exitCode = $LASTEXITCODE
            $result.method = "msbuild"
            $result.output = (($msbuildOutput | ForEach-Object { [string]$_ }) -join "`n")
            if ($exitCode -eq 0 -and (Test-Path -LiteralPath $OutputExe)) {
                return $result
            }
        }
    }

    $result.method = if ($pipeSupport) { "csc-fallback" } else { "csc-fallback (MSBuild ToolTask pipes denied by host policy)" }
    $fallbackOutput = & {
        Invoke-CscFallbackBuild -ProjectDir (Split-Path -Parent $ProjectPath) -OutputExe $OutputExe -Configuration $Configuration
    } 2>&1
    $result.output = (($fallbackOutput | ForEach-Object { [string]$_ }) -join "`n")
    if (-not (Test-Path -LiteralPath $OutputExe)) {
        throw "Gate build failed: $($result.output)"
    }

    return $result
}

# ---------------------------------------------------------------------------
# Write the summary and exit
# ---------------------------------------------------------------------------

function Write-GateSummary {
    param(
        [Parameter(Mandatory = $true)][object]$Cases,
        [Parameter(Mandatory = $true)][string]$ReportDirectory,
        [Parameter(Mandatory = $true)][string]$RepoRoot,
        [string]$Note
    )

    $statusOf = @{}
    foreach ($case in $Cases) {
        $statusOf[[string]$case.case_id] = [string]$case.status
    }

    # A Generic.List[object] cannot be embedded directly in a hashtable/ordered literal here:
    # `[ordered]@{ cases = @($Cases) }` fails with "Argument types do not match" in PowerShell 7,
    # which is why this summary was never written. Copy the cases into a plain object[] instead.
    $caseArray = @()
    foreach ($case in $Cases) {
        $caseArray += $case
    }

    $strictColumnValidated = $true
    foreach ($caseId in $strictColumnCaseIds) {
        if ($statusOf[$caseId] -ne "PASS") {
            $strictColumnValidated = $false
        }
    }

    $ownedRowValidated = $true
    foreach ($caseId in $ownedRowCaseIds) {
        if ($statusOf[$caseId] -ne "PASS") {
            $ownedRowValidated = $false
        }
    }

    $continuationValidated = $true
    foreach ($caseId in $continuationCaseIds) {
        if ($statusOf[$caseId] -ne "PASS") {
            $continuationValidated = $false
        }
    }

    # Severity order: an unproven write-before rejection is the most dangerous (it can rewrite the
    # user's table), then the continuation feature itself, then the single owned-row exception.
    if (-not $strictColumnValidated) {
        $exitCode = 10
    }
    elseif (-not $continuationValidated) {
        $exitCode = 20
    }
    elseif (-not $ownedRowValidated) {
        $exitCode = 30
    }
    else {
        $exitCode = 0
    }

    $wordVersion = $null
    $gitCommit = $null
    foreach ($case in $Cases) {
        if ([string]::IsNullOrWhiteSpace($wordVersion) -and -not [string]::IsNullOrWhiteSpace([string]$case.word_version)) {
            $wordVersion = [string]$case.word_version
        }
        if ([string]::IsNullOrWhiteSpace($gitCommit) -and -not [string]::IsNullOrWhiteSpace([string]$case.git_commit)) {
            $gitCommit = [string]$case.git_commit
        }
    }

    if ([string]::IsNullOrWhiteSpace($gitCommit)) {
        $gitCommit = (Get-MatrixGitEvidence -RepoRoot $RepoRoot).git_commit
    }

    $summary = [ordered]@{
        cases                              = $caseArray
        strict_column_validation_validated = $strictColumnValidated
        owned_row_normalization_validated  = $ownedRowValidated
        continuation_recovery_validated    = $continuationValidated
        exit_code                          = $exitCode
        report_directory                   = $ReportDirectory
        word_version                       = $wordVersion
        git_commit                         = $gitCommit
    }
    if (-not [string]::IsNullOrWhiteSpace($Note)) {
        $summary.gate_note = $Note
    }

    $summaryPath = Join-Path $ReportDirectory "table-structure-gate-summary.json"
    $summaryJson = $summary | ConvertTo-Json -Depth 40
    [System.IO.File]::WriteAllText($summaryPath, $summaryJson, (New-Object System.Text.UTF8Encoding($false)))

    Write-Output $summaryJson
    return $exitCode
}

function New-BlockedCaseReport {
    param(
        [Parameter(Mandatory = $true)][string]$CaseId,
        [Parameter(Mandatory = $true)][string]$Reason
    )

    return [ordered]@{
        case_id           = $CaseId
        status            = "BLOCKED"
        before            = $null
        after             = $null
        rollback_verified = $false
        word_version      = $null
        git_commit        = $null
        error             = $Reason
    }
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

$baselineWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")
$gateNote = $null

try {
    if (-not $SkipBuild) {
        $build = Invoke-GateBuild `
            -RepoRoot $repoRootPath `
            -ProjectPath $projectPath `
            -OutputExe $ExePath `
            -Configuration $Configuration
        $gateNote = "build=" + $build.method
    }

    if (-not (Test-Path -LiteralPath $ExePath)) {
        throw "Gate executable missing: $ExePath"
    }

    $caseReports = New-Object System.Collections.Generic.List[object]
    foreach ($caseId in $casesToRun) {
        $exeArgs = @("-CaseId", $caseId, "-RepoRoot", $repoRootPath, "-Visible", $Visible)
        $caseOutput = & $ExePath @exeArgs 2>&1
        $caseExitCode = $LASTEXITCODE
        $caseText = (($caseOutput | ForEach-Object { [string]$_ }) -join "`n").Trim()

        $report = $null
        if (-not [string]::IsNullOrWhiteSpace($caseText)) {
            $lastLine = @($caseText -split "`r?`n" | Where-Object { $_.Trim().StartsWith("{") } | Select-Object -Last 1)
            if ($lastLine.Count -gt 0) {
                try {
                    $report = $lastLine[0].Trim() | ConvertFrom-Json
                }
                catch {
                    $report = $null
                }
            }
        }

        if ($null -eq $report) {
            $report = [pscustomobject](New-BlockedCaseReport -CaseId $caseId `
                    -Reason ("host produced no parseable report (exit $caseExitCode): " + $caseText))
        }

        $caseReports.Add($report)
    }

    $exitCode = Write-GateSummary `
        -Cases $caseReports `
        -ReportDirectory $ReportDirectory `
        -RepoRoot $repoRootPath `
        -Note $gateNote
    exit $exitCode
}
catch {
    $caseReports = New-Object System.Collections.Generic.List[object]
    foreach ($caseId in $casesToRun) {
        $caseReports.Add([pscustomobject](New-BlockedCaseReport -CaseId $caseId -Reason $_.Exception.Message))
    }

    Write-GateSummary `
        -Cases $caseReports `
        -ReportDirectory $ReportDirectory `
        -RepoRoot $repoRootPath `
        -Note ("gate-failure: " + $_.Exception.Message) | Out-Null
    exit 20
}
finally {
    $afterWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")
    $ownedWordProcessIds = @(Get-MatrixProcessIdsToStop -Before $baselineWordProcessIds -After $afterWordProcessIds)
    Stop-MatrixProcessIds -ProcessIds $ownedWordProcessIds
}
