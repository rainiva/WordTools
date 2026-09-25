# Non-interactive COM registration for automation (requires admin).
param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent (Split-Path -Parent $scriptDir)
$dllPath = Join-Path $repoRoot "WordTools\bin\$Configuration\WordTools.dll"
$ngenPath = Join-Path $env:SystemRoot "Microsoft.NET\Framework64\v4.0.30319\ngen.exe"
# REG-001: this script only locates the release DLL and forwards parameters to the single writer.
$registrationCli = Join-Path $repoRoot "installer\Registration\Invoke-WordToolsRegistration.ps1"

if (-not (Test-Path $dllPath)) {
    throw "Missing DLL: $dllPath"
}

if (-not (Test-Path $registrationCli)) {
    throw "Missing registration executor: $registrationCli"
}

Write-Output "Registration executor: $registrationCli"
& $registrationCli -Operation Register -Host Word -Bitness x64 -DllPath $dllPath | Out-Null
if ($LASTEXITCODE -ne 0) {
    throw "Registration executor failed with exit code $LASTEXITCODE"
}

if (Test-Path $ngenPath) {
    & $ngenPath install $dllPath | Out-Null
}

Write-Output "Registered $dllPath"
