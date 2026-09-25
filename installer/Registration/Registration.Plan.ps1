# Registration.Plan.ps1 -- pure registration plan builder for REG-001 (V2 Task 5).
#
# New-WordToolsRegistrationPlan is a pure function: it returns a fixed-shape PSCustomObject and
# never invokes RegAsm and never touches the registry. Every field comes from
# Registration.Metadata.ps1, so no caller can inject a registry path, an add-in value or a tool path.
#
# Parameter note: the plan signature in the Task 5 brief names the host parameter "Host".
# Windows PowerShell 5.1 rejects a parameter variable called $Host ("VariableNotWritable", it is a
# read-only automatic variable), so the local variable is $HostKind with an Alias('Host'); the
# public call shape `-Host Word` is unchanged.
#
# Source is ASCII-only for the same PowerShell 5.1 / no-BOM reason documented in
# Registration.Metadata.ps1.

function New-WordToolsRegistrationPlan {
    [CmdletBinding()]
    param(
        [ValidateSet('Register', 'Unregister')]
        [string] $Operation,

        [Alias('Host')]
        [ValidateSet('Word', 'Wps')]
        [string] $HostKind,

        [ValidateSet('x86', 'x64')]
        [string] $Bitness,

        [string] $DllPath
    )

    if ([string]::IsNullOrWhiteSpace($Operation)) {
        throw 'Registration plan requires an Operation (Register or Unregister).'
    }

    if ([string]::IsNullOrWhiteSpace($DllPath)) {
        throw "Registration plan requires a DllPath; $Operation cannot be planned without the add-in assembly path."
    }

    if (-not (Test-WordToolsRegistrationCapability -HostKind $HostKind -Bitness $Bitness)) {
        $supportedCapabilities = (Get-WordToolsRegistrationCapabilities | ForEach-Object {
            '{0} {1}' -f $_.Host, $_.Bitness
        }) -join ', '

        throw "The single registration planner does not support Host=$HostKind Bitness=$Bitness for $Operation. Supported capabilities: $supportedCapabilities"
    }

    $normalizedHostName = Get-WordToolsNormalizedHostName -HostKind $HostKind

    $values = if ($Operation -eq 'Register') {
        Get-WordToolsAddinValues
    }
    else {
        [ordered] @{ }
    }

    return [pscustomobject] @{
        Operation    = $Operation
        Host         = $normalizedHostName
        Bitness      = $Bitness
        RegAsmPath   = Get-WordToolsRegAsmPath -Bitness $Bitness
        DllPath      = $DllPath
        RegistryPath = Get-WordToolsAddinRegistryPath -HostKind $normalizedHostName -Bitness $Bitness
        Values       = $values
    }
}
