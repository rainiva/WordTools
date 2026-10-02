[CmdletBinding()]
param(
    [ValidateSet("Probe", "Plan", "Register", "Unregister")]
    [string]$Mode = "Probe",

    [ValidateSet("PreviewOnly", "Live")]
    [string]$ExecutionIntent = "PreviewOnly",

    [ValidateSet("Auto", "x86", "x64")]
    [string]$Architecture = "Auto",

    [ValidateSet("Debug", "Release", "Debug_verify")]
    [string]$Configuration = "Debug",

    [Alias("Host")]
    [ValidateSet("Word", "WPS", "Both")]
    [string]$RequestedHost = "Word",

    [string]$OutputPath,

    [string]$SummaryTextPath,

    [string]$DllPathOverride,

    [string]$EvidenceLabel,

    [switch]$AllowSelfElevation,

    [switch]$LiveElevatedRelaunch,

    [switch]$RunNgen,

    [switch]$AppendEvidenceMarkdown,

    [string]$EvidenceMarkdownPath

    # REG-001 收敛：原 -Mode WpsAddinsWlExperiment 专用的
    # $Action/$ProgId/$ValuePayload/$ExperimentId/$EvidenceDir 参数已随该实验模式一并删除；
    # WPS AddinsWl 写入旁路不得在本文件重现。
)

# Usage example for the probe gate:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\Installer.Core.ps1 -Mode Probe

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

# REG-001 收敛：注册元数据、计划与唯一执行器一律来自 installer/Registration。
# 本文件不再自带任何 RegAsm 调用或 Office/WPS Addins 注册表写入实现；
# 真正的写盘动作只发生在 installer/Registration/Registration.Execution.ps1。
$script:RegistrationExecutorDirectory = Join-Path (Split-Path -Parent $PSCommandPath) "installer\Registration"
. (Join-Path $script:RegistrationExecutorDirectory "Registration.Metadata.ps1")
. (Join-Path $script:RegistrationExecutorDirectory "Registration.Plan.ps1")
. (Join-Path $script:RegistrationExecutorDirectory "Registration.Execution.ps1")
. (Join-Path (Split-Path -Parent $PSCommandPath) "installer\Discovery\HostDiscovery.ps1")
. (Join-Path (Split-Path -Parent $PSCommandPath) "installer\Decision\HostSupportDecision.ps1")
. (Join-Path (Split-Path -Parent $PSCommandPath) "installer\Evidence\EvidenceReport.ps1")

function Write-LiveProgress {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [ConsoleColor]$Color = [ConsoleColor]::DarkCyan
    )

    if ($ExecutionIntent -ne "Live") {
        return
    }

    Write-Host ("[Installer] " + $Message) -ForegroundColor $Color
}

function Get-SupportMatrixPath {
    $scriptRoot = Split-Path -Parent $PSCommandPath
    return Join-Path $scriptRoot "Installer.SupportMatrix.json"
}

function Get-DefaultEvidenceMarkdownPath {
    $scriptRoot = Split-Path -Parent $PSCommandPath
    return Join-Path $scriptRoot "docs\installer\host-detection-matrix.md"
}

function Get-SupportMatrix {
    $matrixPath = Get-SupportMatrixPath

    if (-not (Test-Path -LiteralPath $matrixPath)) {
        throw "Support matrix file not found: $matrixPath"
    }

    return Get-Content -LiteralPath $matrixPath -Raw | ConvertFrom-Json
}

function Save-ProbeOutput {
    param(
        [Parameter(Mandatory = $true)]
        [string]$JsonText,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($TargetPath)) {
        return
    }

    $fullPath = [System.IO.Path]::GetFullPath($TargetPath)
    $parentDirectory = [System.IO.Path]::GetDirectoryName($fullPath)
    if (-not [string]::IsNullOrWhiteSpace($parentDirectory)) {
        [System.IO.Directory]::CreateDirectory($parentDirectory) | Out-Null
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($fullPath, $JsonText, $utf8NoBom)
}

function Save-TextOutput {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($TargetPath)) {
        return
    }

    $fullPath = [System.IO.Path]::GetFullPath($TargetPath)
    $parentDirectory = [System.IO.Path]::GetDirectoryName($fullPath)
    if (-not [string]::IsNullOrWhiteSpace($parentDirectory)) {
        [System.IO.Directory]::CreateDirectory($parentDirectory) | Out-Null
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($fullPath, $Text, $utf8NoBom)
}

function New-LiveFailurePayload {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord
    )

    return [pscustomobject]@{
        ProbeMode      = $Operation
        EvidenceLabel  = $EvidenceLabel
        ProbedAtUtc    = $ProbeResult.ProbedAtUtc
        SupportState   = $ProbeResult.SupportState
        SupportSummary = $ProbeResult.SupportSummary
        Hosts          = $ProbeResult.Hosts
        LiveFailure    = [pscustomobject]@{
            Operation        = $Operation
            ExecutionMode    = "Live"
            Succeeded        = $false
            ErrorType        = $ErrorRecord.Exception.GetType().FullName
            ErrorMessage     = $ErrorRecord.Exception.Message
            ScriptStackTrace = $ErrorRecord.ScriptStackTrace
        }
    }
}




function Ensure-EvidenceMarkdownTable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetPath
    )

    $fullPath = [System.IO.Path]::GetFullPath($TargetPath)
    $parentDirectory = [System.IO.Path]::GetDirectoryName($fullPath)
    if (-not [string]::IsNullOrWhiteSpace($parentDirectory)) {
        [System.IO.Directory]::CreateDirectory($parentDirectory) | Out-Null
    }

    if (-not (Test-Path -LiteralPath $fullPath)) {
        $text = Get-InitialEvidenceMarkdown
    }
    else {
        $text = ConvertTo-EvidenceMarkdown -ExistingText ([System.IO.File]::ReadAllText($fullPath))
    }

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($fullPath, $text, $utf8NoBom)
}

function Append-ProbeEvidenceMarkdown {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [AllowEmptyString()]
        [string]$TargetPath
    )

    $resolvedPath = $TargetPath
    if ([string]::IsNullOrWhiteSpace($resolvedPath)) {
        $resolvedPath = Get-DefaultEvidenceMarkdownPath
    }

    Ensure-EvidenceMarkdownTable -TargetPath $resolvedPath

    $fullPath = [System.IO.Path]::GetFullPath($resolvedPath)
    $row = Get-ProbeEvidenceMarkdownRow -ProbeResult $ProbeResult -ValidationStage (Get-ValidationStageForProbeResult -ProbeResult $ProbeResult)

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $currentText = [System.IO.File]::ReadAllText($fullPath)
    [System.IO.File]::WriteAllText($fullPath, $currentText.TrimEnd() + [Environment]::NewLine + $row + [Environment]::NewLine, $utf8NoBom)
}
















function Get-RegAsmPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostBitness
    )

    # REG-001: 路径来自唯一元数据 Registration.Metadata.ps1；未知位宽仍返回 $null（旧语义）。
    switch ($HostBitness) {
        "x86" { return Get-WordToolsRegAsmPath -Bitness "x86" }
        "x64" { return Get-WordToolsRegAsmPath -Bitness "x64" }
        default { return $null }
    }
}

function Get-AddInRegistryPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [string]$HostBitness = "x64"
    )

    # REG-001: Addins 键路径只在 Registration.Metadata.ps1 定义一次；未知宿主/位宽仍返回 $null。
    if ($HostName -notin @("Word", "WPS")) {
        return $null
    }

    if ($HostBitness -notin @("x86", "x64")) {
        return $null
    }

    return Get-WordToolsAddinRegistryPath -HostKind $HostName -Bitness $HostBitness
}

function Get-NgenPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostBitness
    )

    switch ($HostBitness) {
        "x86" { return "C:\Windows\Microsoft.NET\Framework\v4.0.30319\ngen.exe" }
        "x64" { return "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\ngen.exe" }
        default { return $null }
    }
}





function Get-RequestedProbeResult {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture,

        [Parameter(Mandatory = $true)]
        [string]$RequestedHost
    )

    $requestedSelection = Get-RequestedProbeHosts -ProbeResult $ProbeResult -RequestedArchitecture $RequestedArchitecture -RequestedHost $RequestedHost
    $scopedHosts = [System.Collections.Generic.List[object]]::new()

    foreach ($hostTarget in $requestedSelection.Hosts) {
        $scopedHosts.Add($hostTarget)
    }

    return [pscustomobject]@{
        ProbeMode      = $ProbeResult.ProbeMode
        EvidenceLabel  = $ProbeResult.EvidenceLabel
        ProbedAtUtc    = $ProbeResult.ProbedAtUtc
        SupportState   = $ProbeResult.SupportState
        SupportSummary = Get-SupportSummary -Hosts $scopedHosts -SupportMatrix (Get-SupportMatrix)
        Hosts          = @($scopedHosts.ToArray())
    }
}

function Test-IsAdministrator {
    $currentIdentity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($currentIdentity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}


function Assert-LiveExecutionAdministrator {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation
    )

    if (-not (Test-IsAdministrator)) {
        throw ("Live {0} requires an elevated administrator PowerShell session because RegAsm /codebase writes machine-level COM registration." -f $Operation.ToLowerInvariant())
    }
}

function Get-LiveSelfElevationArgumentList {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation
    )

    $argumentList = [System.Collections.Generic.List[string]]::new()
    $argumentList.Add("-NoProfile")
    $argumentList.Add("-ExecutionPolicy")
    $argumentList.Add("Bypass")
    $argumentList.Add("-File")
    $argumentList.Add($PSCommandPath)
    $argumentList.Add("-Mode")
    $argumentList.Add($Operation)
    $argumentList.Add("-ExecutionIntent")
    $argumentList.Add("Live")
    $argumentList.Add("-RequestedHost")
    $argumentList.Add($RequestedHost)
    $argumentList.Add("-Architecture")
    $argumentList.Add($Architecture)
    $argumentList.Add("-Configuration")
    $argumentList.Add($Configuration)
    $argumentList.Add("-AllowSelfElevation")
    $argumentList.Add("-LiveElevatedRelaunch")

    if ($RunNgen) {
        $argumentList.Add("-RunNgen")
    }

    if (-not [string]::IsNullOrWhiteSpace($DllPathOverride)) {
        $argumentList.Add("-DllPathOverride")
        $argumentList.Add($DllPathOverride)
    }

    if (-not [string]::IsNullOrWhiteSpace($EvidenceLabel)) {
        $argumentList.Add("-EvidenceLabel")
        $argumentList.Add($EvidenceLabel)
    }

    if (-not [string]::IsNullOrWhiteSpace($OutputPath)) {
        $argumentList.Add("-OutputPath")
        $argumentList.Add($OutputPath)
    }

    if (-not [string]::IsNullOrWhiteSpace($SummaryTextPath)) {
        $argumentList.Add("-SummaryTextPath")
        $argumentList.Add($SummaryTextPath)
    }

    return @($argumentList.ToArray())
}

function Invoke-SelfElevatedLiveExecution {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation
    )

    if ($LiveElevatedRelaunch) {
        throw "Live $Operation re-entered the self-elevation path unexpectedly."
    }

    $elevatedArguments = Get-LiveSelfElevationArgumentList -Operation $Operation

    try {
        $process = Start-Process -FilePath "powershell.exe" -Verb RunAs -ArgumentList $elevatedArguments -PassThru -Wait -WindowStyle Hidden
    }
    catch {
        throw "Unable to relaunch the shared installer core with administrator privileges. Please approve the UAC prompt and try again. $($_.Exception.Message)"
    }

    if ($process.ExitCode -ne 0) {
        if (-not [string]::IsNullOrWhiteSpace($SummaryTextPath) -and (Test-Path -LiteralPath $SummaryTextPath)) {
            throw ([System.IO.File]::ReadAllText([System.IO.Path]::GetFullPath($SummaryTextPath))).Trim()
        }

        throw "The elevated live $Operation session exited with code $($process.ExitCode) before the shared installer core confirmed completion."
    }

    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        return [pscustomobject]@{
            Operation      = $Operation
            ExecutionMode  = "Live"
            RelaunchMode   = "ElevatedChildProcess"
            Completed      = $true
            OutputCaptured = $false
        }
    }

    $resolvedOutputPath = [System.IO.Path]::GetFullPath($OutputPath)
    if (-not (Test-Path -LiteralPath $resolvedOutputPath)) {
        throw "The elevated live $Operation session completed without writing the expected result file: $resolvedOutputPath"
    }

    $savedJson = [System.IO.File]::ReadAllText($resolvedOutputPath)
    return $savedJson | ConvertFrom-Json
}

function Get-PluginDllPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestedConfiguration
    )

    $scriptRoot = Split-Path -Parent $PSCommandPath
    return Join-Path $scriptRoot "WordTools\bin\$RequestedConfiguration\WordTools.dll"
}

function Get-EffectiveDllPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestedConfiguration,

        [AllowEmptyString()]
        [string]$RequestedOverride
    )

    if (-not [string]::IsNullOrWhiteSpace($RequestedOverride)) {
        return $RequestedOverride
    }

    return Get-PluginDllPath -RequestedConfiguration $RequestedConfiguration
}

function Invoke-NativeToolCapture {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolPath,

        [Parameter(Mandatory = $true)]
        [string[]]$ArgumentList
    )

    $stdoutPath = [System.IO.Path]::GetTempFileName()
    $stderrPath = [System.IO.Path]::GetTempFileName()

    try {
        $process = Start-Process -FilePath $ToolPath -ArgumentList $ArgumentList -PassThru -Wait -WindowStyle Hidden -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
        $stdoutText = if (Test-Path -LiteralPath $stdoutPath) { [System.IO.File]::ReadAllText($stdoutPath) } else { "" }
        $stderrText = if (Test-Path -LiteralPath $stderrPath) { [System.IO.File]::ReadAllText($stderrPath) } else { "" }
        $combinedOutput = @($stdoutText.Trim(), $stderrText.Trim()) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

        return [pscustomobject]@{
            ExitCode       = $process.ExitCode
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



function Get-PlanRegistrationPlan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $dryRunPlan = Get-DryRunRegistrationPlan -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $registerPreviewPlan = Get-RegisterPreviewPlan -ProbeResult $ProbeResult

    return [pscustomobject]@{
        ExecutionMode           = $dryRunPlan.ExecutionMode
        PlanSummary             = $dryRunPlan.PlanSummary
        Targets                 = $dryRunPlan.Targets
        LiveReadinessSummary    = $registerPreviewPlan.LiveReadinessSummary
        InstallerHandoffSummary = $registerPreviewPlan.InstallerHandoffSummary
        MigrationChecklist      = $registerPreviewPlan.MigrationChecklist
        InstallerPreviewReport  = $registerPreviewPlan.InstallerPreviewReport
    }
}

function Get-RegisterPreviewPlan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $scopedProbeResult = Get-RequestedProbeResult -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $dryRunPlan = Get-DryRunRegistrationPlan -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $targets = [System.Collections.Generic.List[object]]::new()
    $previewableTargetCount = 0

    foreach ($target in $dryRunPlan.Targets) {
        $previewTarget = Get-RegisterPreviewTarget -DryRunTarget $target
        $wouldExecute = [bool]$previewTarget.WouldExecute
        if ($wouldExecute) {
            $previewableTargetCount++
        }

        $targets.Add($previewTarget)
    }

    [object[]]$hostRuleSummaries = @(Get-PreviewHostRuleSummaries -Targets $targets)
    $liveReadinessSummary = Get-LiveReadinessSummary -HostRuleSummaries $hostRuleSummaries
    [object[]]$operationManifest = @(Get-PreviewOperationManifest -Targets $targets)
    $installerHandoffSummary = Get-InstallerHandoffSummary -ProbeResult $scopedProbeResult -OperationManifest $operationManifest
    $liveEntrypointStatus = Get-LiveEntrypointStatus
    $migrationChecklist = Get-MigrationChecklist -ProbeResult $scopedProbeResult -LiveReadinessSummary $liveReadinessSummary -LiveEntrypointStatus $liveEntrypointStatus
    $installerPreviewReport = Get-InstallerPreviewReport -Operation "Register" -ProbeResult $scopedProbeResult -OperationManifest $operationManifest -InstallerHandoffSummary $installerHandoffSummary -MigrationChecklist $migrationChecklist

    return [pscustomobject]@{
        Operation              = "Register"
        ExecutionMode          = "PreviewOnly"
        PreviewableCount       = $previewableTargetCount
        RegisterPreviewSummary = Get-PreviewSummary -Targets $targets -ExecutionVerb "register" -NoEligibleDecision "Preview-only register mode found no live-registration-eligible targets."
        HostRuleSummaries      = $hostRuleSummaries
        LiveReadinessSummary   = $liveReadinessSummary
        OperationManifest      = $operationManifest
        InstallerHandoffSummary = $installerHandoffSummary
        LiveEntrypointStatus   = $liveEntrypointStatus
        MigrationChecklist     = $migrationChecklist
        InstallerPreviewReport = $installerPreviewReport
        Targets                = $targets
    }
}

function Get-UnregisterPreviewPlan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $scopedProbeResult = Get-RequestedProbeResult -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $requestedSelection = Get-RequestedProbeHosts -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $targets = [System.Collections.Generic.List[object]]::new()
    $previewableTargetCount = 0

    foreach ($detectedHost in $requestedSelection.Hosts) {
        $previewTarget = Get-UnregisterPreviewTarget -DetectedHost $detectedHost
        $wouldExecute = [bool]$previewTarget.WouldExecute

        if ($wouldExecute) {
            $previewableTargetCount++
        }

        $targets.Add($previewTarget)
    }

    [object[]]$hostRuleSummaries = @(Get-PreviewHostRuleSummaries -Targets $targets)
    $liveReadinessSummary = Get-LiveReadinessSummary -HostRuleSummaries $hostRuleSummaries
    [object[]]$operationManifest = @(Get-PreviewOperationManifest -Targets $targets)
    $installerHandoffSummary = Get-InstallerHandoffSummary -ProbeResult $scopedProbeResult -OperationManifest $operationManifest
    $liveEntrypointStatus = Get-LiveEntrypointStatus
    $migrationChecklist = Get-MigrationChecklist -ProbeResult $scopedProbeResult -LiveReadinessSummary $liveReadinessSummary -LiveEntrypointStatus $liveEntrypointStatus
    $installerPreviewReport = Get-InstallerPreviewReport -Operation "Unregister" -ProbeResult $scopedProbeResult -OperationManifest $operationManifest -InstallerHandoffSummary $installerHandoffSummary -MigrationChecklist $migrationChecklist

    return [pscustomobject]@{
        Operation                = "Unregister"
        ExecutionMode            = "PreviewOnly"
        PreviewableCount         = $previewableTargetCount
        UnregisterPreviewSummary = Get-PreviewSummary -Targets $targets -ExecutionVerb "unregister" -NoEligibleDecision "Preview-only unregister mode found no live-unregistration-eligible targets."
        HostRuleSummaries        = $hostRuleSummaries
        LiveReadinessSummary     = $liveReadinessSummary
        OperationManifest        = $operationManifest
        InstallerHandoffSummary  = $installerHandoffSummary
        LiveEntrypointStatus     = $liveEntrypointStatus
        MigrationChecklist       = $migrationChecklist
        InstallerPreviewReport   = $installerPreviewReport
        Targets                  = $targets
    }
}





function Get-LiveEntrypointStatus {
    return [pscustomobject]@{
        ExecutionMode                  = "PreviewOnly"
        SharedCoreOwnsLiveRegistration = $true
        ReroutedEntrypoints            = @("RegisterPlugin.ps1", "RegisterPlugin.bat", "Setup.iss")
        PendingEntrypoints             = @()
        CurrentEntrypoints             = @("RegisterPlugin.ps1", "RegisterPlugin.bat", "Setup.iss")
        MigrationDecision              = "RegisterPlugin.ps1, RegisterPlugin.bat, and Setup.iss now delegate live registration to Installer.Core.ps1 for currently supported hosts."
    }
}



function Get-RegisterPreviewTarget {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DryRunTarget
    )

    switch ($DryRunTarget.HostName) {
        "Word" { return Get-RegisterPreviewTargetForWordHost -DryRunTarget $DryRunTarget }
        "WPS" { return Get-RegisterPreviewTargetForWpsHost -DryRunTarget $DryRunTarget }
        default { return Get-RegisterPreviewTargetForWpsHost -DryRunTarget $DryRunTarget }
    }
}

function Get-RegisterPreviewTargetForWordHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DryRunTarget
    )

    $wouldExecute = [bool]$DryRunTarget.WouldRegister

    return [pscustomobject]@{
        HostName        = $DryRunTarget.HostName
        HostBitness     = $DryRunTarget.HostBitness
        SupportStatus   = $DryRunTarget.SupportStatus
        Operation       = "Register"
        ExecutionMode   = "PreviewOnly"
        DispatchHandler = "Register-WordHost"
        HandlerPreview  = Register-WordHost -HostTarget $DryRunTarget -PreviewOnly
        WouldExecute    = $wouldExecute
        ProgId          = $DryRunTarget.ProgId
        RegAsmPath      = $DryRunTarget.RegAsmPath
        RegistryPath    = $DryRunTarget.RegistryPath
        PlannedActions  = $DryRunTarget.PlannedActions
        DecisionReason  = if ($wouldExecute) {
            "Preview-only register mode would execute the current live-enabled registration path, but live registration remains disabled in the shared core."
        }
        else {
            "Preview-only register mode would skip this Word target because it is not live-registration-eligible yet."
        }
    }
}

function Get-RegisterPreviewTargetForWpsHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DryRunTarget
    )

    return [pscustomobject]@{
        HostName        = $DryRunTarget.HostName
        HostBitness     = $DryRunTarget.HostBitness
        SupportStatus   = $DryRunTarget.SupportStatus
        Operation       = "Register"
        ExecutionMode   = "PreviewOnly"
        DispatchHandler = "Register-WpsHost"
        HandlerPreview  = Register-WpsHost -HostTarget $DryRunTarget -PreviewOnly
        WouldExecute    = $false
        ProgId          = $DryRunTarget.ProgId
        RegAsmPath      = $DryRunTarget.RegAsmPath
        RegistryPath    = $DryRunTarget.RegistryPath
        PlannedActions  = @("SkipRegistration")
        DecisionReason  = "Preview-only register mode would route WPS through a dedicated WPS handler in the future, but live WPS registration is not enabled yet."
    }
}

function Get-UnregisterPreviewTarget {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DetectedHost
    )

    switch ($DetectedHost.HostName) {
        "Word" { return Get-UnregisterPreviewTargetForWordHost -DetectedHost $DetectedHost }
        "WPS" { return Get-UnregisterPreviewTargetForWpsHost -DetectedHost $DetectedHost }
        default { return Get-UnregisterPreviewTargetForWpsHost -DetectedHost $DetectedHost }
    }
}

function Get-UnregisterPreviewTargetForWordHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DetectedHost
    )

    # REG-001: ProgID 也来自唯一元数据，预览投影不再自带字面量。
    $progId = Get-WordToolsAddinProgId
    $regAsmPath = Get-RegAsmPath -HostBitness $DetectedHost.HostBitness
    $registryPath = Get-AddInRegistryPath -HostName $DetectedHost.HostName -HostBitness $DetectedHost.HostBitness
    $wouldExecute = $DetectedHost.SupportStatus -eq "supported" -and -not [string]::IsNullOrWhiteSpace($regAsmPath) -and -not [string]::IsNullOrWhiteSpace($registryPath)

    return [pscustomobject]@{
        HostName        = $DetectedHost.HostName
        HostBitness     = $DetectedHost.HostBitness
        SupportStatus   = $DetectedHost.SupportStatus
        Operation       = "Unregister"
        ExecutionMode   = "PreviewOnly"
        DispatchHandler = "Unregister-WordHost"
        HandlerPreview  = Unregister-WordHost -HostTarget $DetectedHost -PreviewOnly
        WouldExecute    = $wouldExecute
        ProgId          = $progId
        RegAsmPath      = $regAsmPath
        RegistryPath    = $registryPath
        PlannedActions  = if ($wouldExecute) {
            @("UnregisterComCodebase", "RemoveWordAddInRegistry", "OptionallyUninstallNgen")
        }
        else {
            @("SkipUnregister")
        }
        DecisionReason  = if ($wouldExecute) {
            "Preview-only unregister mode would remove the supported Word x64 registration path, but live unregistration remains disabled in the shared core."
        }
        else {
            "Preview-only unregister mode would skip this Word target because it is not live-unregistration-eligible yet."
        }
    }
}

function Get-UnregisterPreviewTargetForWpsHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$DetectedHost
    )

    return [pscustomobject]@{
        HostName        = $DetectedHost.HostName
        HostBitness     = $DetectedHost.HostBitness
        SupportStatus   = $DetectedHost.SupportStatus
        Operation       = "Unregister"
        ExecutionMode   = "PreviewOnly"
        DispatchHandler = "Unregister-WpsHost"
        HandlerPreview  = Unregister-WpsHost -HostTarget $DetectedHost -PreviewOnly
        WouldExecute    = $false
        ProgId          = Get-WordToolsAddinProgId
        RegAsmPath      = Get-RegAsmPath -HostBitness $DetectedHost.HostBitness
        RegistryPath    = Get-AddInRegistryPath -HostName $DetectedHost.HostName -HostBitness $DetectedHost.HostBitness
        PlannedActions  = @("SkipUnregister")
        DecisionReason  = "Preview-only unregister mode would route WPS through a dedicated WPS handler in the future, but live WPS unregistration is not enabled yet."
    }
}

# REG-001 收敛：Invoke-RegAsm32 / Invoke-RegAsm64 与 Set-/Remove-*AddInRegistry 四个写入函数已删除；
# RegAsm 调用与 Office/WPS Addins 键写入统一由 installer/Registration/Registration.Execution.ps1 承担。

function Invoke-NgenForHost {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DllPath,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [switch]$Uninstall
    )

    $ngenPath = Get-NgenPath -HostBitness $HostBitness
    if ([string]::IsNullOrWhiteSpace($ngenPath) -or -not (Test-Path -LiteralPath $ngenPath)) {
        return [pscustomobject]@{
            ExecutionMode = "Live"
            ToolPath      = $ngenPath
            Attempted     = $false
            Succeeded     = $false
            SkippedReason = "NGen tool not found."
        }
    }

    $toolInvocation = if ($Uninstall) {
        Invoke-NativeToolCapture -ToolPath $ngenPath -ArgumentList @("uninstall", $DllPath)
    }
    else {
        Invoke-NativeToolCapture -ToolPath $ngenPath -ArgumentList @("install", $DllPath)
    }

    $exitCode = [int]$toolInvocation.ExitCode

    return [pscustomobject]@{
        ExecutionMode = "Live"
        ToolPath      = $ngenPath
        Attempted     = $true
        Succeeded     = ($exitCode -eq 0)
        ExitCode      = $exitCode
        Action        = if ($Uninstall) { "Uninstall" } else { "Install" }
        ToolOutput    = $toolInvocation.CombinedOutput
    }
}

function New-SkippedNgenResult {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [Parameter(Mandatory = $true)]
        [string]$Reason
    )

    return [pscustomobject]@{
        ExecutionMode = "Live"
        ToolPath      = Get-NgenPath -HostBitness $HostBitness
        Attempted     = $false
        Succeeded     = $false
        Action        = "Install"
        SkippedReason = $Reason
    }
}



function Get-WordToolsHostRegistrationPlan {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$DllPath
    )

    # REG-001: 注册计划只由唯一计划器产出；不在能力集合内的组合（如 WPS x64）返回 $null，
    # 由预览层给出等价描述，实执行一律被拒绝。
    if (-not (Test-WordToolsRegistrationCapability -HostKind $HostName -Bitness $HostBitness)) {
        return $null
    }

    return New-WordToolsRegistrationPlan -Operation "Register" -HostKind $HostName -Bitness $HostBitness -DllPath $DllPath
}

function Get-WordToolsHostUnregistrationPlan {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$DllPath
    )

    # REG-001: 卸载计划与注册计划出自同一唯一计划器与同一能力守卫，保证卸载目标等价。
    if (-not (Test-WordToolsRegistrationCapability -HostKind $HostName -Bitness $HostBitness)) {
        return $null
    }

    return New-WordToolsRegistrationPlan -Operation "Unregister" -HostKind $HostName -Bitness $HostBitness -DllPath $DllPath
}

function Get-WordToolsHostRegAsmStep {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation,

        $Plan,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$DllPath,

        [switch]$PreviewOnly
    )

    if ($null -ne $Plan -and -not $PreviewOnly) {
        throw "Internal error: the registration executor must be invoked without -PreviewOnly for a live step."
    }

    if ($null -ne $Plan) {
        $previewExecution = Invoke-WordToolsRegistrationPlan -Plan $Plan -PreviewOnly
        return @($previewExecution.Steps | Where-Object { $_.Step -eq 'RegAsm' })[0]
    }

    # 预览报告用等价描述：该宿主/位宽组合不在唯一计划器能力集合内，任何真实写入都不会发生。
    $regAsmFlag = if ($Operation -eq 'Unregister') { "/unregister" } else { "/codebase" }
    $legacyInvokerName = if ($HostBitness -eq 'x86') { "Invoke-RegAsm32" } else { "Invoke-RegAsm64" }

    return [pscustomobject]@{
        Step          = "RegAsm"
        InvokerName   = $legacyInvokerName
        ExecutionMode = "PreviewOnly"
        ToolPath      = Get-RegAsmPath -HostBitness $HostBitness
        WouldRun      = $false
        DllPath       = $DllPath
        Arguments     = "$regAsmFlag `"$DllPath`""
    }
}

function Get-WordToolsHostRegistrationStep {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Execution,

        [Parameter(Mandatory = $true)]
        [string]$StepKind
    )

    if ($StepKind -eq 'RegAsm') {
        return @($Execution.Steps | Where-Object { $_.Step -eq 'RegAsm' })[0]
    }

    return @($Execution.Steps | Where-Object { $_.Step -ne 'RegAsm' })[0]
}

function Register-WordHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [string]$DllPath = "<WordTools.dll>",

        [switch]$RunNgen,

        [switch]$PreviewOnly
    )

    $liveExecutionAllowed = Test-LiveExecutionAllowedForHost -HostTarget $HostTarget
    # REG-001: 计划与执行都来自唯一注册模块；本处只做参数适配与结果形状映射。
    $registrationPlan = Get-WordToolsHostRegistrationPlan -HostName $HostTarget.HostName -HostBitness $HostTarget.HostBitness -DllPath $DllPath
    $regAsmPreview = Get-WordToolsHostRegAsmStep -Operation "Register" -Plan $registrationPlan -HostBitness $HostTarget.HostBitness -DllPath $DllPath -PreviewOnly
    $registryTarget = Get-AddInRegistryPath -HostName $HostTarget.HostName -HostBitness $HostTarget.HostBitness

    if ($PreviewOnly) {
        return [pscustomobject]@{
            HandlerName     = "Register-WordHost"
            ExecutionMode   = "PreviewOnly"
            RegAsmInvoker   = $regAsmPreview.InvokerName
            RegAsmPreview   = $regAsmPreview
            RegistryTarget  = $registryTarget
            HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Register" -HandlerName "Register-WordHost" -PreferredRegAsmInvoker $regAsmPreview.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
            WouldRun        = $false
        }
    }

    if (-not $liveExecutionAllowed) {
        throw "Live Word registration is not allowed for $($HostTarget.HostName) $($HostTarget.HostBitness)."
    }

    if ($null -eq $registrationPlan) {
        throw "Live Word registration for $($HostTarget.HostName) $($HostTarget.HostBitness) has no canonical registration plan; REG-001 forbids bypass writers."
    }

    Write-LiveProgress ("Registering {0} {1}: running the canonical registration writer (RegAsm + COM add-in registry)..." -f $HostTarget.HostName, $HostTarget.HostBitness)
    $registrationExecution = Invoke-WordToolsRegistrationPlan -Plan $registrationPlan
    $regAsmResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "RegAsm"
    $registryResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "Registry"
    $ngenResult = if ($RunNgen) {
        Write-LiveProgress ("Registering {0} {1}: running NGen precompilation..." -f $HostTarget.HostName, $HostTarget.HostBitness)
        Invoke-NgenForHost -DllPath $DllPath -HostBitness $HostTarget.HostBitness
    }
    else {
        Write-LiveProgress ("Registering {0} {1}: skipping NGen for faster completion." -f $HostTarget.HostName, $HostTarget.HostBitness)
        New-SkippedNgenResult -HostBitness $HostTarget.HostBitness -Reason "NGen was skipped by default for faster registration. Re-run with -RunNgen to enable precompilation."
    }

    return [pscustomobject]@{
        HandlerName     = "Register-WordHost"
        ExecutionMode   = "Live"
        RegAsmInvoker   = $regAsmResult.InvokerName
        RegAsmResult    = $regAsmResult
        RegistryTarget  = $registryTarget
        RegistryResult  = $registryResult
        NgenResult      = $ngenResult
        HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Register" -HandlerName "Register-WordHost" -PreferredRegAsmInvoker $regAsmResult.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
        WouldRun        = $true
    }
}

function Register-WpsHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [string]$DllPath = "<WordTools.dll>",

        [switch]$RunNgen,

        [switch]$PreviewOnly
    )

    $liveExecutionAllowed = Test-LiveExecutionAllowedForHost -HostTarget $HostTarget
    # REG-001: 计划与执行都来自唯一注册模块；本处只做参数适配与结果形状映射。
    $registrationPlan = Get-WordToolsHostRegistrationPlan -HostName "WPS" -HostBitness $HostTarget.HostBitness -DllPath $DllPath
    $regAsmPreview = Get-WordToolsHostRegAsmStep -Operation "Register" -Plan $registrationPlan -HostBitness $HostTarget.HostBitness -DllPath $DllPath -PreviewOnly
    $registryTarget = Get-AddInRegistryPath -HostName "WPS"

    if ($PreviewOnly) {
        return [pscustomobject]@{
            HandlerName     = "Register-WpsHost"
            ExecutionMode   = "PreviewOnly"
            RegAsmInvoker   = $regAsmPreview.InvokerName
            RegAsmPreview   = $regAsmPreview
            RegistryTarget  = $registryTarget
            HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Register" -HandlerName "Register-WpsHost" -PreferredRegAsmInvoker $regAsmPreview.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
            WouldRun        = $false
        }
    }

    if (-not $liveExecutionAllowed) {
        throw "Live WPS registration is not allowed for $($HostTarget.HostName) $($HostTarget.HostBitness)."
    }

    if ($null -eq $registrationPlan) {
        throw "Live WPS registration for $($HostTarget.HostName) $($HostTarget.HostBitness) has no canonical registration plan; REG-001 forbids bypass writers."
    }

    Write-LiveProgress ("Registering {0} {1}: running the canonical registration writer (RegAsm + COM add-in registry)..." -f $HostTarget.HostName, $HostTarget.HostBitness)
    $registrationExecution = Invoke-WordToolsRegistrationPlan -Plan $registrationPlan
    $regAsmResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "RegAsm"
    $registryResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "Registry"
    $ngenResult = if ($RunNgen) {
        Write-LiveProgress ("Registering {0} {1}: running NGen precompilation..." -f $HostTarget.HostName, $HostTarget.HostBitness)
        Invoke-NgenForHost -DllPath $DllPath -HostBitness $HostTarget.HostBitness
    }
    else {
        Write-LiveProgress ("Registering {0} {1}: skipping NGen for faster completion." -f $HostTarget.HostName, $HostTarget.HostBitness)
        New-SkippedNgenResult -HostBitness $HostTarget.HostBitness -Reason "NGen was skipped by default for faster registration. Re-run with -RunNgen to enable precompilation."
    }

    return [pscustomobject]@{
        HandlerName     = "Register-WpsHost"
        ExecutionMode   = "Live"
        RegAsmInvoker   = $regAsmResult.InvokerName
        RegAsmResult    = $regAsmResult
        RegistryTarget  = $registryTarget
        RegistryResult  = $registryResult
        NgenResult      = $ngenResult
        HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Register" -HandlerName "Register-WpsHost" -PreferredRegAsmInvoker $regAsmResult.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
        WouldRun        = $true
    }
}

function Unregister-WordHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [string]$DllPath = "<WordTools.dll>",

        [switch]$PreviewOnly
    )

    $liveExecutionAllowed = Test-LiveExecutionAllowedForHost -HostTarget $HostTarget
    # REG-001: 卸载同样只经唯一计划器与唯一执行器；此处只做形状映射。
    $registrationPlan = Get-WordToolsHostUnregistrationPlan -HostName $HostTarget.HostName -HostBitness $HostTarget.HostBitness -DllPath $DllPath
    $regAsmPreview = Get-WordToolsHostRegAsmStep -Operation "Unregister" -Plan $registrationPlan -HostBitness $HostTarget.HostBitness -DllPath $DllPath -PreviewOnly
    $registryTarget = Get-AddInRegistryPath -HostName $HostTarget.HostName -HostBitness $HostTarget.HostBitness

    if ($PreviewOnly) {
        return [pscustomobject]@{
            HandlerName     = "Unregister-WordHost"
            ExecutionMode   = "PreviewOnly"
            RegAsmInvoker   = $regAsmPreview.InvokerName
            RegAsmPreview   = $regAsmPreview
            RegistryTarget  = $registryTarget
            HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Unregister" -HandlerName "Unregister-WordHost" -PreferredRegAsmInvoker $regAsmPreview.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
            WouldRun        = $false
        }
    }

    if (-not $liveExecutionAllowed) {
        throw "Live Word unregistration is not allowed for $($HostTarget.HostName) $($HostTarget.HostBitness)."
    }

    if ($null -eq $registrationPlan) {
        throw "Live Word unregistration for $($HostTarget.HostName) $($HostTarget.HostBitness) has no canonical registration plan; REG-001 forbids bypass writers."
    }

    Write-LiveProgress ("Unregistering {0} {1}: running the canonical registration writer (RegAsm + COM add-in registry)..." -f $HostTarget.HostName, $HostTarget.HostBitness)
    $registrationExecution = Invoke-WordToolsRegistrationPlan -Plan $registrationPlan
    $regAsmResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "RegAsm"
    $registryResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "Registry"
    $ngenResult = Invoke-NgenForHost -DllPath $DllPath -HostBitness $HostTarget.HostBitness -Uninstall

    return [pscustomobject]@{
        HandlerName     = "Unregister-WordHost"
        ExecutionMode   = "Live"
        RegAsmInvoker   = $regAsmResult.InvokerName
        RegAsmResult    = $regAsmResult
        RegistryTarget  = $registryTarget
        RegistryResult  = $registryResult
        NgenResult      = $ngenResult
        HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Unregister" -HandlerName "Unregister-WordHost" -PreferredRegAsmInvoker $regAsmResult.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
        WouldRun        = $true
    }
}

function Unregister-WpsHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [string]$DllPath = "<WordTools.dll>",

        [switch]$PreviewOnly
    )

    $liveExecutionAllowed = Test-LiveExecutionAllowedForHost -HostTarget $HostTarget
    # REG-001: 卸载同样只经唯一计划器与唯一执行器；此处只做形状映射。
    $registrationPlan = Get-WordToolsHostUnregistrationPlan -HostName "WPS" -HostBitness $HostTarget.HostBitness -DllPath $DllPath
    $regAsmPreview = Get-WordToolsHostRegAsmStep -Operation "Unregister" -Plan $registrationPlan -HostBitness $HostTarget.HostBitness -DllPath $DllPath -PreviewOnly
    $registryTarget = Get-AddInRegistryPath -HostName "WPS"

    if ($PreviewOnly) {
        return [pscustomobject]@{
            HandlerName     = "Unregister-WpsHost"
            ExecutionMode   = "PreviewOnly"
            RegAsmInvoker   = $regAsmPreview.InvokerName
            RegAsmPreview   = $regAsmPreview
            RegistryTarget  = $registryTarget
            HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Unregister" -HandlerName "Unregister-WpsHost" -PreferredRegAsmInvoker $regAsmPreview.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
            WouldRun        = $false
        }
    }

    if (-not $liveExecutionAllowed) {
        throw "Live WPS unregistration is not allowed for $($HostTarget.HostName) $($HostTarget.HostBitness)."
    }

    if ($null -eq $registrationPlan) {
        throw "Live WPS unregistration for $($HostTarget.HostName) $($HostTarget.HostBitness) has no canonical registration plan; REG-001 forbids bypass writers."
    }

    Write-LiveProgress ("Unregistering {0} {1}: running the canonical registration writer (RegAsm + COM add-in registry)..." -f $HostTarget.HostName, $HostTarget.HostBitness)
    $registrationExecution = Invoke-WordToolsRegistrationPlan -Plan $registrationPlan
    $regAsmResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "RegAsm"
    $registryResult = Get-WordToolsHostRegistrationStep -Execution $registrationExecution -StepKind "Registry"
    $ngenResult = Invoke-NgenForHost -DllPath $DllPath -HostBitness $HostTarget.HostBitness -Uninstall

    return [pscustomobject]@{
        HandlerName     = "Unregister-WpsHost"
        ExecutionMode   = "Live"
        RegAsmInvoker   = $regAsmResult.InvokerName
        RegAsmResult    = $regAsmResult
        RegistryTarget  = $registryTarget
        RegistryResult  = $registryResult
        NgenResult      = $ngenResult
        HostRuleSummary = New-HostRuleSummary -HostTarget $HostTarget -Operation "Unregister" -HandlerName "Unregister-WpsHost" -PreferredRegAsmInvoker $regAsmResult.InvokerName -RegistryTargets @($registryTarget) -LiveExecutionAllowed $liveExecutionAllowed
        WouldRun        = $true
    }
}



function Get-HostInventory {
    $supportMatrix = Get-SupportMatrix
    $inventory = [System.Collections.Generic.List[object]]::new()
    $allCandidates = @()
    $probeHosts = if ($Mode -in @("Plan", "Register", "Unregister")) {
        Get-RequestedHostNames -RequestedHost $RequestedHost
    }
    else {
        @("Word", "WPS")
    }

    if ($probeHosts -contains "Word") {
        Write-LiveProgress "Inspecting installed Word hosts..."
        $allCandidates += Get-InstalledWordCandidates
    }

    if ($probeHosts -contains "WPS") {
        Write-LiveProgress "Inspecting installed WPS hosts..."
        $allCandidates += Get-InstalledWpsCandidates
    }

    foreach ($candidate in $allCandidates) {
        $bitness = Get-ExecutableBitness -ExecutablePath $candidate.ExecutablePath
        $supportDecision = Get-SupportDecision -SupportMatrix $supportMatrix -HostName $candidate.HostName -HostBitness $bitness

        $inventory.Add([pscustomobject]@{
                HostName         = $candidate.HostName
                ExecutablePath   = $candidate.ExecutablePath
                ProbeSource      = $candidate.ProbeSource
                DetectionReason  = "Detected from " + $candidate.ProbeSource
                HostBitness      = $bitness
                VersionLine      = Get-ExecutableVersionLine -ExecutablePath $candidate.ExecutablePath
                SupportState     = $supportDecision.SupportStatus
                RegistrationView = $supportDecision.RegistrationView
                SupportStatus    = $supportDecision.SupportStatus
                ValidationStage  = $supportDecision.ValidationStage
                ActivationRoute  = $supportDecision.ActivationRoute
                InstallState     = "detected"
                UiEvidenceState  = Get-UiEvidenceState -ValidationStage $supportDecision.ValidationStage
                P0EvidenceState  = Get-P0EvidenceState -ValidationStage $supportDecision.ValidationStage
                DiagnosticsBundleId = Get-DiagnosticsBundleId -HostName $candidate.HostName -HostBitness $bitness -EvidenceLabel $EvidenceLabel
                SupportReason    = $supportDecision.SupportReason
                AmbiguityReason  = $supportDecision.AmbiguityReason
                WpsRecon         = if ($candidate.HostName -eq "WPS") { Get-WpsReconData -ExecutablePath $candidate.ExecutablePath -HostBitness $bitness } else { $null }
            })
    }

    return [pscustomobject]@{
        ProbeMode      = $Mode
        EvidenceLabel  = $EvidenceLabel
        ProbedAtUtc    = [DateTime]::UtcNow.ToString("o")
        SupportState   = $supportMatrix
        SupportSummary = Get-SupportSummary -Hosts $inventory -SupportMatrix $supportMatrix
        Hosts          = $inventory
    }
}


function Get-InstallerStateRegistryPath {
    # REG-001: 安装状态记录键路径同样只在唯一元数据模块定义；本函数只做只读委托。
    return Get-WordToolsInstallerStateRecordRegistryPath
}

function Save-InstallerState {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ExecutionResult
    )

    $hostLabels = @($ExecutionResult.Targets | ForEach-Object { "{0} {1}" -f $_.HostRuleSummary.HostName, $_.HostRuleSummary.HostBitness })
    $regAsmModes = @($ExecutionResult.Targets | ForEach-Object {
            if ($_.RegAsmInvoker -eq "Invoke-RegAsm32") { "x86" }
            elseif ($_.RegAsmInvoker -eq "Invoke-RegAsm64") { "x64" }
        } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    $registryTargets = @($ExecutionResult.Targets | ForEach-Object { $_.RegistryTarget } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
    $recordedVersionLines = @($ExecutionResult.Targets | ForEach-Object {
            if ($_.HostRuleSummary.PSObject.Properties.Name -contains "VersionLine" -and -not [string]::IsNullOrWhiteSpace([string]$_.HostRuleSummary.VersionLine)) {
                "{0} {1}={2}" -f $_.HostRuleSummary.HostName, $_.HostRuleSummary.HostBitness, [string]$_.HostRuleSummary.VersionLine
            }
        } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)

    # REG-001 收敛：本文件不再直接写注册表；安装状态记录一律经唯一注册模块写入。
    $stateValues = [ordered] @{
        RecordedTargets       = ($hostLabels -join ";")
        RegAsmModes           = ($regAsmModes -join ";")
        RegistryTargets       = ($registryTargets -join ";")
        RecordedVersionLines  = ($recordedVersionLines -join ";")
        DllPath               = [string]$ExecutionResult.DllPath
        Configuration         = [string]$ExecutionResult.Configuration
        ExecutionTimestampUtc = [DateTime]::UtcNow.ToString("o")
    }

    Set-WordToolsInstallerStateRecord -Values $stateValues | Out-Null
}

function Get-InstallerState {
    $registryPath = Get-InstallerStateRegistryPath
    if (-not (Test-Path -LiteralPath $registryPath)) {
        return $null
    }

    return [pscustomobject]@{
        RegistryPath     = $registryPath
        RecordedTargets  = [string](Get-ItemPropertyValue -Path $registryPath -Name "RecordedTargets" -ErrorAction SilentlyContinue)
        RegAsmModes      = [string](Get-ItemPropertyValue -Path $registryPath -Name "RegAsmModes" -ErrorAction SilentlyContinue)
        RegistryTargets  = [string](Get-ItemPropertyValue -Path $registryPath -Name "RegistryTargets" -ErrorAction SilentlyContinue)
        RecordedVersionLines = [string](Get-ItemPropertyValue -Path $registryPath -Name "RecordedVersionLines" -ErrorAction SilentlyContinue)
        DllPath          = [string](Get-ItemPropertyValue -Path $registryPath -Name "DllPath" -ErrorAction SilentlyContinue)
        Configuration    = [string](Get-ItemPropertyValue -Path $registryPath -Name "Configuration" -ErrorAction SilentlyContinue)
        ExecutionTimestampUtc = [string](Get-ItemPropertyValue -Path $registryPath -Name "ExecutionTimestampUtc" -ErrorAction SilentlyContinue)
    }
}

function Get-LiveEligibleHostsFromInstallerState {
    $state = Get-InstallerState
    $resolvedArchitecture = Resolve-RequestedArchitecture -RequestedArchitecture $Architecture
    $requestedHosts = Get-RequestedHostNames -RequestedHost $RequestedHost
    $supportMatrix = Get-SupportMatrix
    $eligibleHosts = [System.Collections.Generic.List[object]]::new()
    $recordedVersionLinesByLabel = @{}

    if ($null -eq $state -or [string]::IsNullOrWhiteSpace($state.RecordedTargets)) {
        return [pscustomobject]@{
            ResolvedArchitecture = $resolvedArchitecture
            RequestedHosts       = $requestedHosts
            EligibleHosts        = @()
        }
    }

    foreach ($versionEntry in ([string]$state.RecordedVersionLines -split ";" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $versionSeparatorIndex = $versionEntry.IndexOf("=")
        if ($versionSeparatorIndex -le 0 -or $versionSeparatorIndex -ge ($versionEntry.Length - 1)) {
            continue
        }

        $versionLabel = $versionEntry.Substring(0, $versionSeparatorIndex).Trim()
        $versionLine = $versionEntry.Substring($versionSeparatorIndex + 1).Trim()
        if ([string]::IsNullOrWhiteSpace($versionLabel) -or [string]::IsNullOrWhiteSpace($versionLine)) {
            continue
        }

        $recordedVersionLinesByLabel[$versionLabel] = $versionLine
    }

    foreach ($label in ($state.RecordedTargets -split ";" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })) {
        $hostTarget = $null
        $hostName = $null
        $hostBitness = $null
        $separatorIndex = $label.LastIndexOf(" ")

        if ($separatorIndex -gt 0 -and $separatorIndex -lt ($label.Length - 1)) {
            $hostName = $label.Substring(0, $separatorIndex).Trim()
            $hostBitness = $label.Substring($separatorIndex + 1).Trim()
        }

        if ([string]::IsNullOrWhiteSpace($hostName) -or [string]::IsNullOrWhiteSpace($hostBitness)) {
            continue
        }

        $supportDecision = Get-SupportDecision -SupportMatrix $supportMatrix -HostName $hostName -HostBitness $hostBitness
        $diagnosticsEvidenceLabel = if (-not [string]::IsNullOrWhiteSpace([string]$state.ExecutionTimestampUtc)) {
            [string]$state.ExecutionTimestampUtc
        }
        else {
            [string]$state.Configuration
        }
        $hostTarget = [pscustomobject]@{
            HostName            = $hostName
            HostBitness         = $hostBitness
            VersionLine         = if ($recordedVersionLinesByLabel.ContainsKey($label)) { [string]$recordedVersionLinesByLabel[$label] } else { "unknown" }
            SupportState        = $supportDecision.SupportStatus
            SupportStatus       = $supportDecision.SupportStatus
            ValidationStage     = $supportDecision.ValidationStage
            ActivationRoute     = $supportDecision.ActivationRoute
            InstallState        = "recorded"
            UiEvidenceState     = Get-UiEvidenceState -ValidationStage $supportDecision.ValidationStage
            P0EvidenceState     = Get-P0EvidenceState -ValidationStage $supportDecision.ValidationStage
            DiagnosticsBundleId = Get-DiagnosticsBundleId -HostName $hostName -HostBitness $hostBitness -EvidenceLabel $diagnosticsEvidenceLabel
            SupportReason       = $supportDecision.SupportReason
            RegistrationView    = $supportDecision.RegistrationView
            AmbiguityReason     = $supportDecision.AmbiguityReason
        }

        if (-not $requestedHosts.Contains($hostTarget.HostName)) {
            continue
        }

        if (-not (Test-RequestedArchitectureMatchesHost -RequestedArchitecture $Architecture -HostTarget $hostTarget)) {
            continue
        }

        if (-not (Test-LiveExecutionAllowedForHost -HostTarget $hostTarget)) {
            continue
        }

        $eligibleHosts.Add($hostTarget)
    }

    return [pscustomobject]@{
        ResolvedArchitecture = $resolvedArchitecture
        RequestedHosts       = $requestedHosts
        EligibleHosts        = @($eligibleHosts.ToArray())
    }
}

function Clear-InstallerState {
    # REG-001 收敛：状态记录的删除同样由唯一注册模块承担。
    Remove-WordToolsInstallerStateRecord | Out-Null
}




function Invoke-LiveRegisterExecution {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $selection = Get-LiveEligibleHosts -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $dllPath = Get-EffectiveDllPath -RequestedConfiguration $Configuration -RequestedOverride $DllPathOverride

    Write-LiveProgress "Resolving live registration inputs..."

    if (-not (Test-Path -LiteralPath $dllPath)) {
        throw "Plugin DLL not found: $dllPath"
    }

    if ($selection.EligibleHosts.Count -eq 0) {
        throw "No live-registration-eligible host matched the current request. Only hosts that are currently live-enabled by the support matrix and host rule gate are allowed."
    }

    Assert-LiveExecutionAdministrator -Operation "Register"
    Write-LiveProgress ("Live registration will apply to {0} host(s)." -f $selection.EligibleHosts.Count)

    $targetResults = [System.Collections.Generic.List[object]]::new()
    foreach ($eligibleHost in $selection.EligibleHosts) {
        switch ($eligibleHost.HostName) {
            "Word" {
                $targetResults.Add((Register-WordHost -HostTarget $eligibleHost -DllPath $dllPath -RunNgen:$RunNgen))
            }
            "WPS" {
                $targetResults.Add((Register-WpsHost -HostTarget $eligibleHost -DllPath $dllPath -RunNgen:$RunNgen))
            }
            default {
                throw "Unsupported live register host: $($eligibleHost.HostName)"
            }
        }
    }

    $executionResult = [pscustomobject]@{
        Operation             = "Register"
        ExecutionMode         = "Live"
        RequestedArchitecture = $selection.ResolvedArchitecture
        RequestedHost         = $RequestedHost
        Configuration         = $Configuration
        DllPath               = $dllPath
        AppliedTargetCount    = $targetResults.Count
        Targets               = @($targetResults.ToArray())
        OverallDecision       = "Live registration completed for $($targetResults.Count) host."
    }

    Save-InstallerState -ExecutionResult $executionResult
    return $executionResult
}

function Invoke-LiveUnregisterExecution {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $selection = Get-LiveEligibleHosts -ProbeResult $ProbeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
    $dllPath = Get-EffectiveDllPath -RequestedConfiguration $Configuration -RequestedOverride $DllPathOverride

    if (-not (Test-Path -LiteralPath $dllPath)) {
        throw "Plugin DLL not found: $dllPath"
    }

    if ($selection.EligibleHosts.Count -eq 0) {
        $selection = Get-LiveEligibleHostsFromInstallerState
    }

    if ($selection.EligibleHosts.Count -eq 0) {
        throw "No live-unregistration-eligible host matched the current request. Only hosts that are currently live-enabled by the support matrix and host rule gate are allowed."
    }

    Assert-LiveExecutionAdministrator -Operation "Unregister"

    $targetResults = [System.Collections.Generic.List[object]]::new()
    foreach ($eligibleHost in $selection.EligibleHosts) {
        switch ($eligibleHost.HostName) {
            "Word" {
                $targetResults.Add((Unregister-WordHost -HostTarget $eligibleHost -DllPath $dllPath))
            }
            "WPS" {
                $targetResults.Add((Unregister-WpsHost -HostTarget $eligibleHost -DllPath $dllPath))
            }
            default {
                throw "Unsupported live unregister host: $($eligibleHost.HostName)"
            }
        }
    }

    $executionResult = [pscustomobject]@{
        Operation             = "Unregister"
        ExecutionMode         = "Live"
        RequestedArchitecture = $selection.ResolvedArchitecture
        RequestedHost         = $RequestedHost
        Configuration         = $Configuration
        DllPath               = $dllPath
        AppliedTargetCount    = $targetResults.Count
        Targets               = @($targetResults.ToArray())
        OverallDecision       = "Live unregistration completed for $($targetResults.Count) host."
    }

    Clear-InstallerState
    return $executionResult
}

switch ($Mode) {
    "Probe" {
        $probeResult = Get-HostInventory
        if ($AppendEvidenceMarkdown) {
            Append-ProbeEvidenceMarkdown -ProbeResult $probeResult -TargetPath $EvidenceMarkdownPath
        }

        $json = $probeResult | ConvertTo-Json -Depth 8
        Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
        Save-TextOutput -Text (Get-ProbeDecisionSummaryText -ProbeResult $probeResult) -TargetPath $SummaryTextPath
        $json
        break
    }
    "Plan" {
        $probeResult = Get-HostInventory
        $requestedProbeResult = Get-RequestedProbeResult -ProbeResult $probeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
        $planResult = [pscustomobject]@{
            ProbeMode        = $Mode
            EvidenceLabel    = $EvidenceLabel
            ProbedAtUtc      = $probeResult.ProbedAtUtc
            SupportState     = $probeResult.SupportState
            SupportSummary   = $requestedProbeResult.SupportSummary
            Hosts            = $requestedProbeResult.Hosts
            RegistrationPlan = Get-PlanRegistrationPlan -ProbeResult $requestedProbeResult
        }

        $json = $planResult | ConvertTo-Json -Depth 8
        Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
        Save-TextOutput -Text (Get-DryRunDecisionSummaryText -ProbeResult $requestedProbeResult -DryRunPlan $planResult.RegistrationPlan) -TargetPath $SummaryTextPath
        $json
        break
    }
    "Register" {
        $probeResult = Get-HostInventory
        $requestedProbeResult = Get-RequestedProbeResult -ProbeResult $probeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
        $registerPlan = Get-RegisterPreviewPlan -ProbeResult $probeResult
        $registerResult = [pscustomobject]@{
            ProbeMode      = $Mode
            EvidenceLabel  = $EvidenceLabel
            ProbedAtUtc    = $probeResult.ProbedAtUtc
            SupportState   = $probeResult.SupportState
            SupportSummary = $probeResult.SupportSummary
            Hosts          = $probeResult.Hosts
            RegisterPlan   = $registerPlan
        }

        if ($ExecutionIntent -eq "Live") {
            if ($AllowSelfElevation -and -not $LiveElevatedRelaunch -and -not (Test-IsAdministrator)) {
                $elevatedRegisterResult = Invoke-SelfElevatedLiveExecution -Operation "Register"
                $elevatedJson = $elevatedRegisterResult | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $elevatedJson -TargetPath $OutputPath
                $elevatedJson
                break
            }

            try {
                $registerExecution = Invoke-LiveRegisterExecution -ProbeResult $probeResult
                $registerResult | Add-Member -NotePropertyName RegisterExecution -NotePropertyValue $registerExecution

                $json = $registerResult | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
                Save-TextOutput -Text (Get-LiveResultSummaryText -Operation "Register" -Succeeded $true -DetailMessage $registerExecution.OverallDecision) -TargetPath $SummaryTextPath

                $registerResult
            }
            catch {
                $failurePayload = New-LiveFailurePayload -Operation "Register" -ProbeResult $probeResult -ErrorRecord $_
                $json = $failurePayload | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
                Save-TextOutput -Text (Get-LiveResultSummaryText -Operation "Register" -Succeeded $false -DetailMessage $_.Exception.Message) -TargetPath $SummaryTextPath
                throw
            }
            break
        }

        $json = $registerResult | ConvertTo-Json -Depth 8
        Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
        Save-TextOutput -Text (Get-InstallerDecisionSummaryText -ProbeResult $requestedProbeResult -PreviewPlan $registerPlan) -TargetPath $SummaryTextPath
        $json
        break
    }
    "Unregister" {
        $probeResult = Get-HostInventory
        $requestedProbeResult = Get-RequestedProbeResult -ProbeResult $probeResult -RequestedArchitecture $Architecture -RequestedHost $RequestedHost
        $unregisterPlan = Get-UnregisterPreviewPlan -ProbeResult $probeResult
        $unregisterResult = [pscustomobject]@{
            ProbeMode       = $Mode
            EvidenceLabel   = $EvidenceLabel
            ProbedAtUtc     = $probeResult.ProbedAtUtc
            SupportState    = $probeResult.SupportState
            SupportSummary  = $probeResult.SupportSummary
            Hosts           = $probeResult.Hosts
            UnregisterPlan  = $unregisterPlan
        }

        if ($ExecutionIntent -eq "Live") {
            if ($AllowSelfElevation -and -not $LiveElevatedRelaunch -and -not (Test-IsAdministrator)) {
                $elevatedUnregisterResult = Invoke-SelfElevatedLiveExecution -Operation "Unregister"
                $elevatedJson = $elevatedUnregisterResult | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $elevatedJson -TargetPath $OutputPath
                $elevatedJson
                break
            }

            try {
                $unregisterExecution = Invoke-LiveUnregisterExecution -ProbeResult $probeResult
                $unregisterResult | Add-Member -NotePropertyName UnregisterExecution -NotePropertyValue $unregisterExecution

                $json = $unregisterResult | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
                Save-TextOutput -Text (Get-LiveResultSummaryText -Operation "Unregister" -Succeeded $true -DetailMessage $unregisterExecution.OverallDecision) -TargetPath $SummaryTextPath

                $unregisterResult
            }
            catch {
                $failurePayload = New-LiveFailurePayload -Operation "Unregister" -ProbeResult $probeResult -ErrorRecord $_
                $json = $failurePayload | ConvertTo-Json -Depth 8
                Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
                Save-TextOutput -Text (Get-LiveResultSummaryText -Operation "Unregister" -Succeeded $false -DetailMessage $_.Exception.Message) -TargetPath $SummaryTextPath
                throw
            }
            break
        }

        $json = $unregisterResult | ConvertTo-Json -Depth 8
        Save-ProbeOutput -JsonText $json -TargetPath $OutputPath
        Save-TextOutput -Text (Get-InstallerDecisionSummaryText -ProbeResult $requestedProbeResult -PreviewPlan $unregisterPlan) -TargetPath $SummaryTextPath
        $json
        break
    }
}
