# Run on the development computer. Default: preview only. Add -Apply to copy.
# One-way copy, including .git and uncommitted source; no destination deletions.
# Use a dedicated target checkout and pause editing/Git operations on both computers.
# ASCII-only so Windows PowerShell 5.1 can read this script without a UTF-8 BOM.
[CmdletBinding()]
param(
    [string]$SourcePath = $PSScriptRoot,
    [ValidatePattern('^\\\\[^\\]+\\[^\\]+(?:\\.*)?$')]
    [string]$TargetShare = '\\LAPTOP-17OSCVQK\WordTools',
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'
if (-not [IO.Path]::IsPathRooted($SourcePath)) { throw 'SourcePath must be an absolute path.' }
if (-not (Test-Path -LiteralPath $SourcePath -PathType Container)) {
    throw "Source not found: $SourcePath. Run this script on the development computer."
}
$sourceDirectory = (Get-Item -LiteralPath $SourcePath).FullName
if (-not (Test-Path -LiteralPath (Join-Path $sourceDirectory 'WordTools.sln') -PathType Leaf)) {
    throw 'SourcePath must point to the WordTools repository root.'
}
if (Test-Path -LiteralPath (Join-Path $sourceDirectory '.git') -PathType Leaf) {
    throw 'This source uses a Git worktree or linked repository. Use the main checkout for this copy workflow.'
}
if (-not (Test-Path -LiteralPath $TargetShare -PathType Container)) {
    throw "Cannot access $TargetShare. Create the WordTools share on the target computer, then open it in File Explorer and sign in."
}
if (Test-Path -LiteralPath (Join-Path $TargetShare '.git') -PathType Leaf) {
    throw 'The destination is a linked Git checkout. Use a separate directory for the copied repository.'
}

# Copy source bytes verbatim. Build and registration are performed locally on the target;
# source-machine binaries/caches and signing credentials must not become acceptance inputs.
$copyArguments = @(
    $sourceDirectory, $TargetShare,
    '/E', '/Z', '/R:2', '/W:2', '/COPY:DAT', '/DCOPY:DAT', '/XJ',
    '/XD', 'bin', 'obj', '.vs', 'packages', 'TestResults',
    '.pytest_cache', '__pycache__', '.venv', 'venv', '.codegraph',
    'graphify-out', 'dist', 'Output', 'publish',
    (Join-Path $sourceDirectory 'automation\reports'),
    (Join-Path $sourceDirectory 'automation\screenshots'),
    '/XF', '*.pfx', '*.snk', '*.key', '.env', '.env.*', '*.pyc', '*.suo', '*.user'
)
if (-not $Apply) { $copyArguments += '/L' }
Write-Host "Source: $sourceDirectory"
Write-Host "Target: $TargetShare"
if ($Apply) { Write-Host 'Mode: COPY (existing destination files may be overwritten)' }
else { Write-Host 'Mode: PREVIEW (no files copied)' }

& robocopy.exe @copyArguments
$copyExitCode = $LASTEXITCODE
if ($copyExitCode -ge 8) { throw "Robocopy failed, exit code $copyExitCode. Review the output above." }
Write-Host "Robocopy completed, exit code $copyExitCode."
if (-not $Apply) { Write-Host 'Review the preview, then run again with -Apply.' }
exit 0
