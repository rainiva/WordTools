# Layer: Ribbon auxiliary UI E2E — logging toggles (AC-R01) and about dialog (AC-R02).

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$CaseId = "AC-R01",
    [string]$Configuration = "Release",
    [switch]$SkipBuild
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "Matrix.Common.ps1")

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Get-MatrixRepoRoot -StartPath $PSScriptRoot
}

$repoRootPath = (Resolve-Path -LiteralPath $RepoRoot).Path
$auxProject = Join-Path $repoRootPath "automation\dotnet\RibbonAuxE2E\RibbonAuxE2E.csproj"
$auxExe = Join-Path $repoRootPath ("automation\dotnet\RibbonAuxE2E\bin\{0}\net48\RibbonAuxE2E.exe" -f $Configuration)
$wordToolsDll = Join-Path $repoRootPath ("WordTools\bin\{0}\WordTools.dll" -f $Configuration)
$buildPlan = Get-MatrixBuildPlan -SourceRoot (Join-Path $repoRootPath "WordTools") -ArtifactPath $wordToolsDll -SkipBuild:$SkipBuild
$baselineWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")

if ($baselineWordProcessIds.Count -gt 0) {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        stage = "preflight"
        error = "Word is already running; close all Word instances before Ribbon auxiliary E2E."
    }
    exit 1
}

if (-not $SkipBuild) {
    $wordBuild = Invoke-MatrixWordToolsRebuild -RepoRoot $repoRootPath -Configuration $Configuration
    if ($wordBuild.exit_code -ne 0) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            stage = "build_wordtools"
            build_required = $buildPlan.build_required
            exit_code = $wordBuild.exit_code
            output = $wordBuild.output
        }
        exit 1
    }
}

if (-not $SkipBuild) {
    $e2eBuild = Invoke-MatrixE2ERebuild -ProjectPath $auxProject -Configuration $Configuration
    if ($e2eBuild.exit_code -ne 0) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            stage = "build_e2e"
            build_required = $buildPlan.build_required
            exit_code = $e2eBuild.exit_code
            output = $e2eBuild.output
        }
        exit 1
    }
}

$missingArtifacts = @(@($wordToolsDll, $auxExe) | Where-Object { -not (Test-Path -LiteralPath $_) })
if ($missingArtifacts.Count -gt 0) {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        stage = "preflight_artifacts"
        build_required = $buildPlan.build_required
        error = "Required artifact missing: $($missingArtifacts -join ', ')"
    }
    exit 1
}

$preCaseWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")
$unexpectedWordProcessIds = @(Get-MatrixProcessIdsToStop -Before $baselineWordProcessIds -After $preCaseWordProcessIds)
if ($unexpectedWordProcessIds.Count -gt 0) {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        stage = "preflight"
        error = "Unexpected Word process started before E2E execution."
        process_ids = $unexpectedWordProcessIds
    }
    exit 1
}

$arguments = @(
    "-CaseId", $CaseId,
    "-RepoRoot", $repoRootPath,
    "-Visible", "true"
)

$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $auxExe
$psi.Arguments = ($arguments | ForEach-Object { if ($_ -match '\s') { """$_""" } else { $_ } }) -join ' '
$psi.UseShellExecute = $false
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.CreateNoWindow = $true

$process = $null
try {
    $process = [System.Diagnostics.Process]::Start($psi)
    $stdout = $process.StandardOutput.ReadToEnd()
    $stderr = $process.StandardError.ReadToEnd()
    $process.WaitForExit()

    $text = ($stdout + "`n" + $stderr).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            error = "RibbonAuxE2E produced no output"
        }
        exit 1
    }

    $jsonLine = ($text -split "`n" | Where-Object { $_.TrimStart().StartsWith('{') } | Select-Object -Last 1)
    if ([string]::IsNullOrWhiteSpace($jsonLine)) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            error = "RibbonAuxE2E output did not contain JSON"
            raw_output = $text
        }
        exit 1
    }

    $payload = $jsonLine | ConvertFrom-Json
    $payload = Add-MatrixArtifactCredentials `
        -Payload $payload `
        -WordToolsDll $wordToolsDll `
        -E2EExecutable $auxExe `
        -Configuration $Configuration `
        -RepoRoot $repoRootPath
    $payload | Add-Member -NotePropertyName build_required -NotePropertyValue $buildPlan.build_required -Force
    $payload | Add-Member -NotePropertyName skip_build -NotePropertyValue ([bool]$SkipBuild) -Force
    Write-MatrixJsonResult -Payload $payload
    if (-not $payload.pass) {
        exit 1
    }
    exit 0
}
catch {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        error = $_.Exception.Message
    }
    exit 1
}
finally {
    $afterWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")
    $ownedWordProcessIds = @(Get-MatrixProcessIdsToStop -Before $baselineWordProcessIds -After $afterWordProcessIds)
    Stop-MatrixProcessIds -ProcessIds $ownedWordProcessIds
}
