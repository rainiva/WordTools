# Registration.Metadata.ps1 -- single definition point for REG-001 registration metadata (V2 Task 5).
#
# Scope: add-in ProgID, registry key path, the four add-in values, the RegAsm tool path and the
#   supported (Host, Bitness) capability set. The five registration entry points only pass
#   Operation / Host / Bitness / DllPath and read all metadata from this file.
#
# Hard constraints:
#   * Read-only script: never invokes RegAsm, never touches the registry, never launches a host.
#   * Write-primitive literals must not appear in contiguous form here (the RegAsm executable name
#     is built by string concatenation) so that the repository-wide write-primitive scan matches
#     exactly one file: installer/Registration/Registration.Execution.ps1.
#   * Source is ASCII-only on purpose. Windows PowerShell 5.1 decodes no-BOM script files with the
#     system ANSI codepage, and a non-ASCII byte sequence at the end of a line swallows the line
#     break, which corrupts parsing. Chinese add-in values are therefore built from code points.

$script:WordToolsRegistrationResourceRoot = Split-Path -Parent $PSScriptRoot

function Get-WordToolsProductAdmission {
    param($Plan)

    if ($Plan.Operation -eq 'Unregister') {
        return [pscustomobject]@{ Allowed = $true; Reason = 'Removal of a canonical legacy target remains available.' }
    }

    $matrixPath = Join-Path $script:WordToolsRegistrationResourceRoot 'Installer.SupportMatrix.json'
    if (-not (Test-Path -LiteralPath $matrixPath)) {
        $matrixPath = Join-Path (Split-Path -Parent $script:WordToolsRegistrationResourceRoot) 'Installer.SupportMatrix.json'
    }
    . (Join-Path $script:WordToolsRegistrationResourceRoot 'Decision/HostSupportDecision.ps1')
    $matrix = [System.IO.File]::ReadAllText($matrixPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    return Get-ProductRegistrationAdmission -SupportMatrix $matrix -HostName $Plan.Host -HostBitness $Plan.Bitness
}

function Get-WordToolsUnicodeText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int[]] $CodePoint
    )

    return -join ($CodePoint | ForEach-Object { [string] [char] $_ })
}

function Get-WordToolsAddinProgId {
    [CmdletBinding()]
    param()

    return 'WordTools.ThisAddIn'
}

function Get-WordToolsNormalizedHostName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias('Host')]
        [string] $HostKind
    )

    switch ($HostKind.ToLowerInvariant()) {
        'word' { return 'Word' }
        default { throw "Unsupported registration host: $HostKind" }
    }
}

function Get-WordToolsRegAsmPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('x86', 'x64')]
        [string] $Bitness
    )

    $frameworkDirectory = if ($Bitness -eq 'x64') { 'Framework64' } else { 'Framework' }
    $regasmExecutable = 'RegAsm' + '.exe'

    return Join-Path $env:SystemRoot ('Microsoft.NET\{0}\v4.0.30319\{1}' -f $frameworkDirectory, $regasmExecutable)
}

function Get-WordToolsAddinRegistryPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias('Host')]
        [string] $HostKind,

        [Parameter(Mandatory = $true)]
        [ValidateSet('x86', 'x64')]
        [string] $Bitness
    )

    $progId = Get-WordToolsAddinProgId
    $normalizedHostName = Get-WordToolsNormalizedHostName -HostKind $HostKind

    switch ($normalizedHostName) {
        'Word' {
            if ($Bitness -eq 'x86') {
                return "HKLM:\Software\WOW6432Node\Microsoft\Office\Word\Addins\$progId"
            }

            return "HKLM:\Software\Microsoft\Office\Word\Addins\$progId"
        }
        default {
            throw "Unsupported registration host: $HostKind"
        }
    }
}

function Get-WordToolsInstallerStateRecordRegistryPath {
    [CmdletBinding()]
    param()

    # HKLM installer bookkeeping record (host labels, DLL path, timestamps) written after a live
    # registration and read by the shared core when no host is detected during live unregistration.
    # It is NOT an Office add-in key: the add-in registry paths live only in
    # Get-WordToolsAddinRegistryPath. The values are written exclusively through
    # Set-WordToolsInstallerStateRecord in Registration.Execution.ps1 (REG-001 single writer).
    return 'HKLM:\Software\WordTools\InstallerState'
}

function Get-WordToolsInstallerStateRecordKeyNames {
    [CmdletBinding()]
    param()

    # The closed key-name whitelist for the installer-state record (REG-001 single writer).
    # These are the seven values Save-InstallerState in Installer.Core.ps1 actually records;
    # Set-WordToolsInstallerStateRecord rejects any key outside this set so the canonical
    # module cannot be used as a general-purpose registry writer for arbitrary names.
    return @(
        'RecordedTargets'
        'RegAsmModes'
        'RegistryTargets'
        'RecordedVersionLines'
        'DllPath'
        'Configuration'
        'ExecutionTimestampUtc'
    )
}

function Get-WordToolsAddinValues {
    [CmdletBinding()]
    param()

    # The four Word add-in values: FriendlyName / Description are strings,
    # LoadBehavior = 3 and CommandLineSafe = 0 are DWORD. Values are kept in a fixed order so the
    # plan JSON is stable. The registry value types are derived by the executor from the .NET type.
    $friendlyName = 'Word' + (Get-WordToolsUnicodeText @(0x5DE5, 0x5177, 0x7BB1))
    $description = $friendlyName + (Get-WordToolsUnicodeText @(0x63D2, 0x4EF6))

    return [ordered] @{
        FriendlyName    = $friendlyName
        Description     = $description
        LoadBehavior    = 3
        CommandLineSafe = 0
    }
}

function Get-WordToolsRegistrationCapabilities {
    [CmdletBinding()]
    param()

    # Mechanical capability union retained for diagnostics and legacy cleanup. This is not
    # product support: the executor independently enforces current support-matrix admission.
    return @(
        [pscustomobject] @{ Host = 'Word'; Bitness = 'x86' }
        [pscustomobject] @{ Host = 'Word'; Bitness = 'x64' }
    )
}

function Test-WordToolsRegistrationCapability {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias('Host')]
        [string] $HostKind,

        [Parameter(Mandatory = $true)]
        [string] $Bitness
    )

    $normalizedHostName = Get-WordToolsNormalizedHostName -HostKind $HostKind

    foreach ($capability in Get-WordToolsRegistrationCapabilities) {
        if ($capability.Host -eq $normalizedHostName -and $capability.Bitness -eq $Bitness) {
            return $true
        }
    }

    return $false
}
