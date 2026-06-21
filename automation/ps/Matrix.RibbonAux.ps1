# Layer: Ribbon auxiliary UI E2E — logging toggles (AC-R01) and about dialog (AC-R02).

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$CaseId = "AC-R01",
    [string]$Configuration = "Release"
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

if (-not (Test-Path -LiteralPath $wordToolsDll)) {
    $msbuild = Find-MsBuild
    if ($null -eq $msbuild) {
        $msbuild = "D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe"
    }
    if (-not (Test-Path -LiteralPath $msbuild)) {
        Write-MatrixJsonResult -Payload @{
            case_id = $CaseId
            pass = $false
            error = "WordTools.dll missing and MSBuild not found."
        }
        exit 1
    }
    & $msbuild (Join-Path $repoRootPath "WordTools\WordTools.csproj") /p:Configuration=$Configuration /p:Platform=AnyCPU /v:minimal | Out-Null
}

if (-not (Test-Path -LiteralPath $auxExe)) {
    & dotnet build $auxProject -c $Configuration | Out-Null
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

Write-Output $jsonLine
try {
    $payload = $jsonLine | ConvertFrom-Json
}
catch {
    exit 1
}
if (-not $payload.pass) {
    exit 1
}
exit 0
