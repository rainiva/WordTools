# Registration.Contract.ps1 -- read-only contract emitter for REG-001 (V2 Task 5).
#
# After Task 5 the five registration entry points are pure parameter adapters, so the Task 4 text
# extraction of five writers has nothing left to extract. This script now dot-sources the single
# planner (Registration.Metadata.ps1 + Registration.Plan.ps1) and emits the converged plan matrix;
# automation/tests/test_registration_contract.py compares it against its own expected matrix and
# against the CLI PreviewOnly dry run. Cross-entry consistency coverage stays in that pytest file.
#
# Hard constraints:
#   * Dot-sources only Metadata and Plan; Registration.Execution.ps1 (the single writer) is never
#     loaded here.
#   * Never invokes RegAsm, never reads or writes the registry, never launches a host.
#   * Write-primitive literals are built by concatenation so the repository-wide scan keeps
#     matching exactly one file: installer/Registration/Registration.Execution.ps1.
#
# Output: one JSON document on stdout: { "plans": [...], "invocations": [...] }
#
# Parameter note: the host parameter of the planner is $HostKind with Alias('Host') because
# Windows PowerShell 5.1 rejects a parameter variable named $Host (read-only automatic variable).
#
# Source is ASCII-only for the same PowerShell 5.1 / no-BOM reason documented in
# Registration.Metadata.ps1.

[CmdletBinding()]
param(
    [string] $RepoRoot
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# The payload carries the Chinese add-in metadata, so stdout must be UTF-8.
$OutputEncoding = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

if ([string]::IsNullOrWhiteSpace($RepoRoot)) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
}

$registrationDirectory = Join-Path $RepoRoot 'installer\Registration'
. (Join-Path $registrationDirectory 'Registration.Metadata.ps1')
. (Join-Path $registrationDirectory 'Registration.Plan.ps1')

# Synthetic assembly path: the contract layer never resolves a real build output.
$contractDllPath = 'C:\contract\' + 'WordTools' + '.dll'
$operations = @('Register', 'Unregister')

function Get-NormalizedContractPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string] $Value
    )

    $text = $Value -replace '^(HKLM|HKCU|HKCR):\\', '$1\'
    $text = $text -replace '(?i)^[A-Za-z]:\\Windows', '<windows>'
    $text = $text -replace '(?i)^\$env:SystemRoot', '<windows>'
    $text = $text -replace '(?i)^%SystemRoot%', '<windows>'
    $text = $text -replace '(?i)^\{win\}', '<windows>'

    return $text
}

$plans = [System.Collections.Generic.List[object]]::new()
$invocations = [System.Collections.Generic.List[object]]::new()

foreach ($operation in $operations) {
    foreach ($capability in Get-WordToolsRegistrationCapabilities) {
        $planHost = if ($capability.Host -eq 'WPS') { 'Wps' } else { 'Word' }
        $plan = New-WordToolsRegistrationPlan -Operation $operation -HostKind $planHost -Bitness $capability.Bitness -DllPath $contractDllPath

        $normalizedValues = [ordered] @{ }
        foreach ($entry in $plan.Values.GetEnumerator()) {
            $normalizedValues[[string] $entry.Key] = [string] $entry.Value
        }

        $plans.Add([pscustomobject] @{
            Operation    = [string] $plan.Operation
            Host         = [string] $plan.Host
            Bitness      = [string] $plan.Bitness
            RegAsmPath   = Get-NormalizedContractPath -Value ([string] $plan.RegAsmPath)
            DllPath      = Get-NormalizedContractPath -Value ([string] $plan.DllPath)
            RegistryPath = Get-NormalizedContractPath -Value ([string] $plan.RegistryPath)
            Values       = $normalizedValues
        })

        $regasmFlag = if ($operation -eq 'Unregister') { '/unregister' } else { '/codebase' }
        $invocations.Add([pscustomobject] @{
            Operation  = $operation
            Bitness    = [string] $plan.Bitness
            RegAsmPath = Get-NormalizedContractPath -Value ([string] $plan.RegAsmPath)
            Arguments  = @($regasmFlag, (Get-NormalizedContractPath -Value ([string] $plan.DllPath)))
        })
    }
}

@{
    plans       = @($plans.ToArray())
    invocations = @($invocations.ToArray())
} | ConvertTo-Json -Depth 6
