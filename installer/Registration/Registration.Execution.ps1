# Registration.Execution.ps1 -- the ONLY registry-writing module in this repository
# (REG-001, V2 Task 5). Every registration entry point (Setup.iss, RegisterPlugin.ps1,
# RegisterPlugin.bat, Installer.Core.ps1, automation/scripts/register-release-noninteractive.ps1)
# delegates to this executor through New-WordToolsRegistrationPlan.
#
# Contract:
#   * Invoke-WordToolsRegistrationPlan is the only function allowed to call RegAsm or to write
#     Office add-in registry keys.
#   * PreviewOnly returns the command list and the write manifest without any side effect.
#   * Live executes step by step and reports Succeeded / ExitCode / Rollback per step; a failed
#     step throws instead of returning a fake success.
#   * The add-in values, registry paths and tool paths all come from the plan; this file never
#     accepts a caller supplied registry path or add-in value.
#   * The only other registry write kept here is the HKLM installer-state bookkeeping record
#     (Set-/Remove-WordToolsInstallerStateRecord below). Its key path is fixed in
#     Registration.Metadata.ps1, values are plain strings supplied by the shared core, and it
#     never touches add-in registration. Set-WordToolsInstallerStateRecord additionally rejects
#     any value name outside the closed 7-key whitelist defined in Registration.Metadata.ps1, so
#     this canonical module cannot be used as a general-purpose registry writer. REG-001 requires
#     every registry write primitive in the repository to live inside this single module.
#
# Source is ASCII-only for the same PowerShell 5.1 / no-BOM reason documented in
# Registration.Metadata.ps1.

function Get-WordToolsRegistryValueType {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Value
    )

    if ($Value -is [string]) {
        return 'String'
    }

    if ($Value -is [int] -or $Value -is [long] -or $Value -is [uint32]) {
        return 'DWord'
    }

    throw "Unsupported add-in value type: $($Value.GetType().Name)"
}

function Get-WordToolsRegAsmInvokerName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string] $Bitness
    )

    # Stable label kept for the existing result shapes (Installer state records and the matrix
    # helpers read RegAsmInvoker); it is data, not a function that still exists.
    $legacyInvokerName = if ($Bitness -eq 'x86') { 'Invoke-RegAsm32' } else { 'Invoke-RegAsm64' }

    return $legacyInvokerName
}

function Invoke-WordToolsNativeTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string] $ToolPath,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]] $ArgumentList
    )

    $stdoutPath = [System.IO.Path]::GetTempFileName()
    $stderrPath = [System.IO.Path]::GetTempFileName()

    try {
        $process = Start-Process -FilePath $ToolPath -ArgumentList $ArgumentList -PassThru -Wait -WindowStyle Hidden -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
        $stdoutText = if (Test-Path -LiteralPath $stdoutPath) { [System.IO.File]::ReadAllText($stdoutPath) } else { '' }
        $stderrText = if (Test-Path -LiteralPath $stderrPath) { [System.IO.File]::ReadAllText($stderrPath) } else { '' }
        $combinedOutput = @($stdoutText.Trim(), $stderrText.Trim()) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

        return [pscustomobject] @{
            ExitCode       = [int] $process.ExitCode
            StandardOutput = $stdoutText.Trim()
            StandardError  = $stderrText.Trim()
            CombinedOutput = ($combinedOutput -join [Environment]::NewLine).Trim()
        }
    }
    finally {
        if (Test-Path -LiteralPath $stdoutPath) {
            Remove-Item -LiteralPath $stdoutPath -Force -ErrorAction SilentlyContinue
        }

        if (Test-Path -LiteralPath $stderrPath) {
            Remove-Item -LiteralPath $stderrPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Get-WordToolsRegAsmArgument {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string] $Operation,

        [Parameter(Mandatory = $true)]
        [string] $DllPath
    )

    $flag = if ($Operation -eq 'Unregister') { '/unregister' } else { '/codebase' }

    return [pscustomobject] @{
        Flag         = $flag
        ArgumentList = @($flag, $DllPath)
        CommandLine  = '{0} "{1}"' -f $flag, $DllPath
    }
}

function Get-WordToolsRegAsmStep {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Plan,

        [switch] $PreviewOnly
    )

    $invocation = Get-WordToolsRegAsmArgument -Operation $Plan.Operation -DllPath $Plan.DllPath

    if ($PreviewOnly) {
        # Pure manifest: no filesystem probe, no registry probe, no process start.
        return [pscustomobject] @{
            Step          = 'RegAsm'
            InvokerName   = Get-WordToolsRegAsmInvokerName -Bitness $Plan.Bitness
            ExecutionMode = 'PreviewOnly'
            ToolPath      = $Plan.RegAsmPath
            DllPath       = $Plan.DllPath
            Arguments     = $invocation.ArgumentList
            CommandLine   = $invocation.CommandLine
            WouldRun      = $false
        }
    }

    if (-not (Test-Path -LiteralPath $Plan.RegAsmPath)) {
        throw "RegAsm tool not found: $($Plan.RegAsmPath)"
    }

    if (-not (Test-Path -LiteralPath $Plan.DllPath)) {
        throw "Plugin DLL not found: $($Plan.DllPath)"
    }

    $toolInvocation = Invoke-WordToolsNativeTool -ToolPath $Plan.RegAsmPath -ArgumentList $invocation.ArgumentList
    $exitCode = [int] $toolInvocation.ExitCode

    return [pscustomobject] @{
        Step          = 'RegAsm'
        InvokerName   = Get-WordToolsRegAsmInvokerName -Bitness $Plan.Bitness
        ExecutionMode = 'Live'
        ToolPath      = $Plan.RegAsmPath
        DllPath       = $Plan.DllPath
        Arguments     = $invocation.ArgumentList
        CommandLine   = $invocation.CommandLine
        WouldRun      = $true
        ExitCode      = $exitCode
        ToolOutput    = $toolInvocation.CombinedOutput
        Succeeded     = ($exitCode -eq 0)
        Error         = if ($exitCode -eq 0) { $null } else { "RegAsm exited with code $exitCode. $($toolInvocation.CombinedOutput)".Trim() }
    }
}

function Get-WordToolsAddinRegistryStep {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Plan,

        [switch] $PreviewOnly
    )

    $isRegister = $Plan.Operation -eq 'Register'

    if ($PreviewOnly) {
        # Pure manifest: the write list is reported without probing or touching the registry.
        return [pscustomobject] @{
            Step          = if ($isRegister) { 'AddinsRegistryWrite' } else { 'AddinsRegistryRemove' }
            ExecutionMode = 'PreviewOnly'
            RegistryPath  = $Plan.RegistryPath
            Values        = $Plan.Values
            WouldRun      = $false
        }
    }

    if ($isRegister) {
        $valuesWritten = [System.Collections.Generic.List[string]]::new()

        if (-not (Test-Path -LiteralPath $Plan.RegistryPath)) {
            New-Item -Path $Plan.RegistryPath -Force | Out-Null
        }

        foreach ($entry in $Plan.Values.GetEnumerator()) {
            $propertyType = Get-WordToolsRegistryValueType -Value $entry.Value
            New-ItemProperty -Path $Plan.RegistryPath -Name $entry.Key -Value $entry.Value -PropertyType $propertyType -Force | Out-Null
            $valuesWritten.Add([string] $entry.Key)
        }

        return [pscustomobject] @{
            Step          = 'AddinsRegistryWrite'
            ExecutionMode = 'Live'
            RegistryPath  = $Plan.RegistryPath
            Values        = $Plan.Values
            ValuesWritten = @($valuesWritten.ToArray())
            WouldRun      = $true
            Succeeded     = $true
        }
    }

    $removed = $false
    if (Test-Path -LiteralPath $Plan.RegistryPath) {
        Remove-Item -LiteralPath $Plan.RegistryPath -Recurse -Force
        $removed = $true
    }

    return [pscustomobject] @{
        Step          = 'AddinsRegistryRemove'
        ExecutionMode = 'Live'
        RegistryPath  = $Plan.RegistryPath
        Values        = $Plan.Values
        Removed       = $removed
        WouldRun      = $true
        Succeeded     = $true
    }
}

function Undo-WordToolsRegistrationPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Plan
    )

    # Best-effort rollback of a live Register plan: drop the add-in key again and run the
    # companion /unregister invocation. Failures are reported, never hidden.
    $rollbackErrors = [System.Collections.Generic.List[string]]::new()
    $rollbackActions = [System.Collections.Generic.List[string]]::new()

    try {
        if (Test-Path -LiteralPath $Plan.RegistryPath) {
            Remove-Item -LiteralPath $Plan.RegistryPath -Recurse -Force
            $rollbackActions.Add('RemoveAddinsRegistryKey')
        }
    }
    catch {
        $rollbackErrors.Add("Registry key rollback failed: $($_.Exception.Message)")
    }

    try {
        if ((Test-Path -LiteralPath $Plan.RegAsmPath) -and (Test-Path -LiteralPath $Plan.DllPath)) {
            $invocation = Get-WordToolsRegAsmArgument -Operation 'Unregister' -DllPath $Plan.DllPath
            $toolInvocation = Invoke-WordToolsNativeTool -ToolPath $Plan.RegAsmPath -ArgumentList $invocation.ArgumentList
            $rollbackActions.Add('RegAsmUnregister')

            if ([int] $toolInvocation.ExitCode -ne 0) {
                $rollbackErrors.Add("Rollback RegAsm unregister exited with code $([int] $toolInvocation.ExitCode). $($toolInvocation.CombinedOutput)".Trim())
            }
        }
        else {
            $rollbackErrors.Add('Rollback RegAsm unregister skipped: tool or plugin DLL not found.')
        }
    }
    catch {
        $rollbackErrors.Add("Rollback RegAsm unregister failed: $($_.Exception.Message)")
    }

    return [pscustomobject] @{
        Attempted = $true
        Succeeded = ($rollbackErrors.Count -eq 0)
        Actions   = @($rollbackActions.ToArray())
        Errors    = @($rollbackErrors.ToArray())
    }
}

function Set-WordToolsInstallerStateRecord {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary] $Values
    )

    # Installer-state bookkeeping writer (see the header contract): fixed key path from
    # Registration.Metadata.ps1, string values only, no add-in registration involvement.
    # The key-name whitelist is defined in Registration.Metadata.ps1; reject any key outside
    # it BEFORE touching the registry so this canonical module can never be used to write
    # arbitrary value names.
    $allowedKeys = Get-WordToolsInstallerStateRecordKeyNames
    $unknownKeys = @($Values.Keys | ForEach-Object { [string] $_ } | Where-Object { $allowedKeys -notcontains $_ })

    if ($unknownKeys.Count -gt 0) {
        throw ("Set-WordToolsInstallerStateRecord received unknown installer-state key(s): {0}. Allowed keys: {1}" -f `
            ($unknownKeys -join ', '), ($allowedKeys -join ', '))
    }

    $registryPath = Get-WordToolsInstallerStateRecordRegistryPath

    if (-not (Test-Path -LiteralPath $registryPath)) {
        New-Item -Path $registryPath -Force | Out-Null
    }

    $valuesWritten = [System.Collections.Generic.List[string]]::new()

    foreach ($entry in $Values.GetEnumerator()) {
        $name = [string] $entry.Key
        New-ItemProperty -Path $registryPath -Name $name -Value ([string] $entry.Value) -PropertyType String -Force | Out-Null
        $valuesWritten.Add($name)
    }

    return [pscustomobject] @{
        RegistryPath  = $registryPath
        ExecutionMode = 'Live'
        ValuesWritten = @($valuesWritten.ToArray())
    }
}

function Remove-WordToolsInstallerStateRecord {
    [CmdletBinding()]
    param()

    $registryPath = Get-WordToolsInstallerStateRecordRegistryPath
    $removed = $false

    if (Test-Path -LiteralPath $registryPath) {
        Remove-Item -LiteralPath $registryPath -Recurse -Force
        $removed = $true
    }

    return [pscustomobject] @{
        RegistryPath  = $registryPath
        ExecutionMode = 'Live'
        Removed       = $removed
    }
}

function Invoke-WordToolsRegistrationPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Plan,

        [switch] $PreviewOnly
    )

    foreach ($requiredField in @('Operation', 'Host', 'Bitness', 'RegAsmPath', 'DllPath', 'RegistryPath', 'Values')) {
        if ($null -eq $Plan -or -not ($Plan.PSObject.Properties.Name -contains $requiredField)) {
            throw "Invoke-WordToolsRegistrationPlan requires a plan built by New-WordToolsRegistrationPlan; missing field '$requiredField'."
        }
    }

    if ($Plan.Operation -notin @('Register', 'Unregister')) {
        throw "Unsupported registration operation in plan: $($Plan.Operation)"
    }

    # Rebuild trusted targets before admission: a caller-created object cannot substitute an
    # arbitrary registry path or executable into the canonical executor.
    $canonical = New-WordToolsRegistrationPlan -Operation $Plan.Operation -HostKind $Plan.Host -Bitness $Plan.Bitness -DllPath $Plan.DllPath
    foreach ($field in @('RegAsmPath', 'RegistryPath')) {
        if ($Plan.$field -ne $canonical.$field) { throw "Noncanonical registration plan field: $field" }
    }
    $Plan = $canonical
    $admission = Get-WordToolsProductAdmission -Plan $Plan
    if (-not $PreviewOnly -and -not $admission.Allowed) {
        throw "Product support admission denied: $($admission.Reason)"
    }

    if ($PreviewOnly) {
        return [pscustomobject] @{
            ExecutionMode = 'PreviewOnly'
            Admission     = $admission
            Operation     = $Plan.Operation
            Plan          = $Plan
            Steps         = @(
                Get-WordToolsRegAsmStep -Plan $Plan -PreviewOnly
                Get-WordToolsAddinRegistryStep -Plan $Plan -PreviewOnly
            )
        }
    }

    $regAsmStep = Get-WordToolsRegAsmStep -Plan $Plan

    if (-not $regAsmStep.Succeeded) {
        throw $regAsmStep.Error
    }

    $registryError = $null
    $registryStep = $null

    try {
        $registryStep = Get-WordToolsAddinRegistryStep -Plan $Plan
    }
    catch {
        $registryError = $_.Exception.Message
    }

    if ($null -ne $registryError) {
        $rollback = if ($Plan.Operation -eq 'Register') {
            Undo-WordToolsRegistrationPlan -Plan $Plan
        }
        else {
            [pscustomobject] @{
                Attempted = $false
                Succeeded = $true
                Actions   = @()
                Errors    = @()
            }
        }

        $rollbackText = ($rollback.Errors -join ' | ')
        throw "Add-in registry step failed for $($Plan.RegistryPath): $registryError Rollback attempted=$($rollback.Attempted) succeeded=$($rollback.Succeeded) actions=$($rollback.Actions -join ',') errors=$rollbackText".Trim()
    }

    return [pscustomobject] @{
        ExecutionMode = 'Live'
        Operation     = $Plan.Operation
        Plan          = $Plan
        Steps         = @($regAsmStep, $registryStep)
        Succeeded     = $true
        Rollback      = [pscustomobject] @{
            Attempted = $false
            Succeeded = $true
            Actions   = @()
            Errors    = @()
        }
    }
}
