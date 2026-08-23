# Layer: batch insert orchestration E2E via BatchInsertE2E.exe + real Word COM.

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$CaseId = "AC-B03",
    [string]$CaseIds = "",
    [ValidateSet("true", "false")]
    [string]$Visible = "false",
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
$wordToolsDll = Join-Path $repoRootPath ("WordTools\bin\{0}\WordTools.dll" -f $Configuration)
$e2eProject = Join-Path $repoRootPath "automation\dotnet\BatchInsertE2E\BatchInsertE2E.csproj"
$e2eExe = Join-Path $repoRootPath ("automation\dotnet\BatchInsertE2E\bin\{0}\net48\BatchInsertE2E.exe" -f $Configuration)
$buildPlan = Get-MatrixBuildPlan -SourceRoot (Join-Path $repoRootPath "WordTools") -ArtifactPath $wordToolsDll -SkipBuild:$SkipBuild
$baselineWordProcessIds = @(Get-MatrixProcessIds -Name "WINWORD")

if ($baselineWordProcessIds.Count -gt 0) {
    Write-MatrixJsonResult -Payload @{
        case_id = $CaseId
        pass = $false
        stage = "preflight"
        error = "Word is already running; close all Word instances before batch-insert E2E."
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
    $e2eBuild = Invoke-MatrixE2ERebuild -ProjectPath $e2eProject -Configuration $Configuration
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

$missingArtifacts = @(@($wordToolsDll, $e2eExe) | Where-Object { -not (Test-Path -LiteralPath $_) })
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

$fixturesScript = Join-Path $repoRootPath "automation\scripts\generate-fixtures.ps1"
$templatePath = Join-Path $repoRootPath "automation\assets\table-template.docx"
if (-not (Test-Path -LiteralPath $templatePath)) {
    & $fixturesScript | Out-Null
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

try {
    $exeArgs = @("-RepoRoot", $repoRootPath, "-Visible", $Visible)
    if (-not [string]::IsNullOrWhiteSpace($CaseIds)) {
        $exeArgs += @("-CaseIds", $CaseIds)
    }
    else {
        $exeArgs += @("-CaseId", $CaseId)
    }

    $output = & $e2eExe @exeArgs 2>&1
    $text = ($output | Out-String).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            error = "BatchInsertE2E produced no output"
        }
        exit 1
    }

    $payload = $text | ConvertFrom-Json
    $payload = Add-MatrixArtifactCredentials `
        -Payload $payload `
        -WordToolsDll $wordToolsDll `
        -E2EExecutable $e2eExe `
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
