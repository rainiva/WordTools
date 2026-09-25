# Invoke-WordToolsRegistration.ps1 -- the single registration CLI adapter (REG-001, V2 Task 5).
#
# Loads only Metadata / Plan / Execution and calls the single executor. Every registration entry
# point (Setup.iss, RegisterPlugin.ps1, RegisterPlugin.bat, Installer.Core.ps1,
# automation/scripts/register-release-noninteractive.ps1) uses this exact parameter shape, so the
# five former RegAsm / add-in-registry writers cannot drift apart again.
#
# Parameter note: the brief names the host parameter "Host"; Windows PowerShell 5.1 forbids a
# parameter variable called $Host (read-only automatic variable), so the local variable is
# $HostKind with Alias('Host') and the public call shape `-Host Word` is unchanged.
#
# Source is ASCII-only for the same PowerShell 5.1 / no-BOM reason documented in
# Registration.Metadata.ps1.

[CmdletBinding()]
param(
    [ValidateSet('Register', 'Unregister')]
    [string] $Operation,

    [Alias('Host')]
    [ValidateSet('Word', 'Wps')]
    [string] $HostKind,

    [ValidateSet('x86', 'x64')]
    [string] $Bitness,

    [Parameter(Mandatory = $true)]
    [string] $DllPath,

    [switch] $PreviewOnly
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# The JSON payload carries the Chinese add-in metadata, so the console output encoding must be
# UTF-8; otherwise Windows PowerShell writes it with the OEM/ANSI codepage and corrupts it.
$OutputEncoding = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

. (Join-Path $PSScriptRoot 'Registration.Metadata.ps1')
. (Join-Path $PSScriptRoot 'Registration.Plan.ps1')
. (Join-Path $PSScriptRoot 'Registration.Execution.ps1')

$plan = New-WordToolsRegistrationPlan -Operation $Operation -HostKind $HostKind -Bitness $Bitness -DllPath $DllPath
$result = Invoke-WordToolsRegistrationPlan -Plan $plan -PreviewOnly:$PreviewOnly

$result | ConvertTo-Json -Depth 8
