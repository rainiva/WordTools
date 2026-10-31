param(
    [string]$Configuration = "Release",
    [ValidateSet('None', 'Patch', 'Minor', 'Major')]
    [string]$Bump = 'None'
)

$ErrorActionPreference = "Stop"

$repoRoot = $PSScriptRoot
if ($Bump -ne 'None') { throw 'Bump versions explicitly with sync-version.ps1 before packaging.' }
if ($Configuration -ne 'Release') { throw 'Installer candidates must use Release configuration.' }
. (Join-Path $repoRoot 'installer/Packaging/CandidateGate.ps1')
$candidateDll = Join-Path $repoRoot 'WordTools/bin/Release/WordTools.dll'
# A version-matching old DLL is not source evidence: always rebuild the current project.
# Input drift blocks admission; version projections are validated without rewriting sources.
$buildInputs = Invoke-WordToolsReleaseRebuild -RepoRoot $repoRoot
$candidate = Test-WordToolsPackageCandidate -RepoRoot $repoRoot -DllPath $candidateDll
$appVersion = $candidate.Version

function Find-IsccPath {
    $candidates = @(
        "D:\Apps\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
        "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
    )

    foreach ($candidate in $candidates) {
        if (Test-Path $candidate) {
            return $candidate
        }
    }

    $command = Get-Command ISCC.exe -ErrorAction SilentlyContinue
    if ($command) {
        return $command.Source
    }

    throw "ISCC.exe was not found. Please install Inno Setup 6 first."
}

function Build-Installer([string]$IsccPath, [string]$ArchitectureSwitch) {
    if ($buildInputs -cne (Get-WordToolsBuildInputFingerprint -RepoRoot $repoRoot)) { throw 'Build inputs changed after Release rebuild; packaging is blocked.' }
    $null = Test-WordToolsPackageCandidate -RepoRoot $repoRoot -DllPath $candidateDll -ExpectedHash $candidate.Sha256
    $arguments = @(
        "/D$ArchitectureSwitch",
        "/DSourceConfiguration=$Configuration",
        "/DMyAppVersion=$appVersion",
        (Join-Path $repoRoot 'Setup.iss')
    )

    & $IsccPath @arguments
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to build installer for $ArchitectureSwitch."
    }
}

$isccPath = Find-IsccPath
Write-Host "Using ISCC: $isccPath" -ForegroundColor Cyan

Build-Installer -IsccPath $isccPath -ArchitectureSwitch "ARCH_X86"
Build-Installer -IsccPath $isccPath -ArchitectureSwitch "ARCH_X64"

Write-Host ""
Write-Host "Installer build completed:" -ForegroundColor Green
Write-Host "  dist\\WordToolbox_Setup_${appVersion}_x86.exe"
Write-Host "  dist\\WordToolbox_Setup_${appVersion}_x64.exe"
