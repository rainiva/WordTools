# Layer 2: verify plugin registry entries were removed.

[CmdletBinding()]
param(
    [string]$RepoRoot,
    [string]$ProgId = "WordTools.ThisAddIn",
    [ValidateSet("32", "64", "")]
    [string]$ExpectedWordBitness = "64"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "Matrix.Common.ps1")

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Get-MatrixRepoRoot
}

$wordClean = $true
foreach ($path in (Get-WordAddInRegistryCandidates -ProgId $ProgId -ExpectedBitness $ExpectedWordBitness)) {
    if (Test-Path -LiteralPath $path) {
        $wordClean = $false
        break
    }
}

Write-MatrixJsonResult -Payload ([ordered]@{
    layer = "verify_cleanup"
    word_clean = [bool]$wordClean
    pass = [bool]$wordClean
})
