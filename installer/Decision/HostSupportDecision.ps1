# Pure host support and readiness decisions over supplied facts.

function Get-DryRunRegistrationPlan {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,
        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture,
        [Parameter(Mandatory = $true)]
        [string]$RequestedHost
    )

    $requestedSelection = Get-RequestedProbeHosts -ProbeResult $ProbeResult -RequestedArchitecture $RequestedArchitecture -RequestedHost $RequestedHost
    $targets = [System.Collections.Generic.List[object]]::new()

    foreach ($detectedHost in $requestedSelection.Hosts) {
        $progId = Get-WordToolsAddinProgId
        $regAsmPath = Get-RegAsmPath -HostBitness $detectedHost.HostBitness
        $registryPath = Get-AddInRegistryPath -HostName $detectedHost.HostName -HostBitness $detectedHost.HostBitness
        $wouldRegister = Test-LiveExecutionAllowedForHost -HostTarget $detectedHost

        $targets.Add([pscustomobject]@{
                HostName         = $detectedHost.HostName
                HostBitness      = $detectedHost.HostBitness
                SupportStatus    = $detectedHost.SupportStatus
                ExecutionMode    = "DryRun"
                WouldRegister    = $wouldRegister
                ProgId           = $progId
                RegAsmPath       = $regAsmPath
                RegistryPath     = $registryPath
                PlannedActions   = if ($wouldRegister) {
                    @("RegisterComCodebase", "WriteWordAddInRegistry", "OptionallyInstallNgen")
                }
                else {
                    @("SkipRegistration")
                }
                DecisionReason   = if ($wouldRegister) {
                    "Supported host detected. Dry-run shows the future Word x64 registration path without executing it."
                }
                else {
                    "Registration would be skipped because this host is not yet supported by the live registration entrypoint."
                }
            })
    }

    $supportedTargetLabels = [System.Collections.Generic.List[string]]::new()
    $plannedButNotRegistrableLabels = [System.Collections.Generic.List[string]]::new()
    $skippedTargetLabels = [System.Collections.Generic.List[string]]::new()
    $requiredRegAsmModes = [System.Collections.Generic.List[string]]::new()
    $registryWrites = [System.Collections.Generic.List[string]]::new()
    $plannedActionUnion = [System.Collections.Generic.List[string]]::new()
    $registrableTargetCount = 0
    $skippedTargetCount = 0

    foreach ($target in $targets) {
        $targetLabel = "{0} {1}" -f $target.HostName, $target.HostBitness

        if ($target.SupportStatus -eq "supported" -and -not $supportedTargetLabels.Contains($targetLabel)) {
            $supportedTargetLabels.Add($targetLabel)
        }

        if ($target.WouldRegister) {
            $registrableTargetCount++

            if (($target.HostBitness -eq "x86" -or $target.HostBitness -eq "x64") -and -not $requiredRegAsmModes.Contains($target.HostBitness)) {
                $requiredRegAsmModes.Add($target.HostBitness)
            }

            if (-not [string]::IsNullOrWhiteSpace($target.RegistryPath) -and -not $registryWrites.Contains($target.RegistryPath)) {
                $registryWrites.Add($target.RegistryPath)
            }

            foreach ($action in $target.PlannedActions) {
                if (-not [string]::IsNullOrWhiteSpace($action) -and -not $plannedActionUnion.Contains($action)) {
                    $plannedActionUnion.Add($action)
                }
            }
        }
        else {
            $skippedTargetCount++

            if (-not $skippedTargetLabels.Contains($targetLabel)) {
                $skippedTargetLabels.Add($targetLabel)
            }

            if ($target.SupportStatus -eq "planned" -and -not $plannedButNotRegistrableLabels.Contains($targetLabel)) {
                $plannedButNotRegistrableLabels.Add($targetLabel)
            }
        }
    }

    $overallDecision = if ($registrableTargetCount -gt 0) {
        "Would register $registrableTargetCount supported host in dry-run mode without executing any live registration."
    }
    else {
        "Would not register any detected host in dry-run mode because no live-registration-eligible targets were found."
    }

    return [pscustomobject]@{
        ExecutionMode = "DryRun"
        PlanSummary   = [pscustomobject]@{
            ExecutionMode                = "DryRun"
            DetectedTargetCount          = $targets.Count
            RegistrableTargetCount       = $registrableTargetCount
            SkippedTargetCount           = $skippedTargetCount
            SupportedTargetLabels        = $supportedTargetLabels
            PlannedButNotRegistrableLabels = $plannedButNotRegistrableLabels
            SkippedTargetLabels          = $skippedTargetLabels
            RequiredRegAsmModes          = $requiredRegAsmModes
            RegistryWrites               = $registryWrites
            PlannedActionUnion           = $plannedActionUnion
            OverallDecision              = $overallDecision
        }
        Targets       = $targets
    }
}

function Get-ValidationStageForProbeResult {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $evidenceLabel = [string]$ProbeResult.EvidenceLabel
    $supportedHosts = @($ProbeResult.SupportSummary.SupportedHosts)
    $experimentalHosts = @($ProbeResult.SupportSummary.ExperimentalHosts)
    $plannedHosts = @($ProbeResult.SupportSummary.PlannedHosts)

    if ($evidenceLabel.IndexOf("UiLoadFailure", [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
        return "ui failed"
    }

    if ($supportedHosts.Count -gt 0) {
        return "formal p0 passed"
    }

    if ($experimentalHosts.Count -gt 0) {
        return "experimental ui passed"
    }

    if ($plannedHosts.Count -gt 0) {
        return "probe only"
    }

    return "probe only"
}

function Get-UiEvidenceState {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ValidationStage
    )

    switch ($ValidationStage) {
        "formal p0 passed" { return "passed" }
        "experimental ui passed" { return "passed" }
        "ui failed" { return "failed" }
        "probe only" { return "pending" }
        default { return "unknown" }
    }
}

function Get-P0EvidenceState {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ValidationStage
    )

    switch ($ValidationStage) {
        "formal p0 passed" { return "passed" }
        "experimental ui passed" { return "pending" }
        "ui failed" { return "blocked" }
        "probe only" { return "pending" }
        default { return "unknown" }
    }
}

function Get-PlannedStatus {
    param(
        [Parameter(Mandatory = $true)]
        [object]$SupportMatrix,

        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$Bitness
    )

    foreach ($target in $SupportMatrix.targets) {
        if ($target.host -eq $HostName -and $target.bitness -eq $Bitness) {
            return $target.status
        }
    }

    return "unknown"
}

function Get-RegistrationView {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostBitness
    )

    switch ($HostBitness) {
        "x86" { return "Registry32" }
        "x64" { return "Registry64" }
        default { return "Unknown" }
    }
}

function Get-ProductRegistrationAdmission {
    param($SupportMatrix, [string]$HostName, [string]$HostBitness)

    $decision = Get-SupportDecision -SupportMatrix $SupportMatrix -HostName $HostName -HostBitness $HostBitness
    # Formal support and the activation route are independent of the mechanical capability
    # set used by diagnostics and cleanup. Product expansion requires both policy and code.
    return [pscustomobject]@{
        Allowed = ($decision.SupportStatus -eq 'supported' -and $decision.ValidationStage -eq 'formal p0 passed' -and $decision.ActivationRoute -eq 'WordComAddin' -and $HostName -eq 'Word' -and $HostBitness -eq 'x64')
        Reason = $decision.SupportReason
    }
}

function Get-AmbiguityReason {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [Parameter(Mandatory = $true)]
        [string]$RegistrationView
    )

    if ($HostBitness -eq "unknown") {
        return "Bitness could not be determined from the detected executable image."
    }

    if ($RegistrationView -eq "Unknown") {
        return "Registration view could not be determined for the detected host bitness."
    }

    return $null
}

function Get-SupportDecision {
    param(
        [Parameter(Mandatory = $true)]
        [object]$SupportMatrix,

        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness
    )

    $registrationView = Get-RegistrationView -HostBitness $HostBitness
    $ambiguityReason = Get-AmbiguityReason -HostBitness $HostBitness -RegistrationView $registrationView

    foreach ($target in $SupportMatrix.targets) {
        if ($target.host -eq $HostName -and $target.bitness -eq $HostBitness) {
            return [pscustomobject]@{
                SupportStatus    = $target.status
                ValidationStage  = $target.validationStage
                ActivationRoute  = $target.activationRoute
                SupportReason    = $target.note
                RegistrationView = $registrationView
                AmbiguityReason  = $ambiguityReason
            }
        }
    }

    return [pscustomobject]@{
        SupportStatus    = "unknown"
        ValidationStage  = "unknown"
        ActivationRoute  = "unknown"
        SupportReason    = "No support-matrix entry matched the detected host and bitness."
        RegistrationView = $registrationView
        AmbiguityReason  = $ambiguityReason
    }
}

function Resolve-RequestedArchitecture {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture
    )

    return $RequestedArchitecture
}

function Test-RequestedArchitectureMatchesHost {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture,

        [Parameter(Mandatory = $true)]
        [object]$HostTarget
    )

    if ($RequestedArchitecture -eq "Auto") {
        return $true
    }

    $resolvedArchitecture = Resolve-RequestedArchitecture -RequestedArchitecture $RequestedArchitecture
    return $HostTarget.HostBitness -eq $resolvedArchitecture
}

function Get-RequestedHostNames {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestedHost
    )

    switch ($RequestedHost) {
        "Word" { return @('Word') }
        default { throw "Unsupported requested host: $RequestedHost" }
    }
}

function Get-RequestedProbeHosts {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture,

        [Parameter(Mandatory = $true)]
        [string]$RequestedHost
    )

    $requestedHosts = Get-RequestedHostNames -RequestedHost $RequestedHost
    $matchingHosts = [System.Collections.Generic.List[object]]::new()

    foreach ($detectedHost in $ProbeResult.Hosts) {
        if (-not $requestedHosts.Contains($detectedHost.HostName)) {
            continue
        }

        if (-not (Test-RequestedArchitectureMatchesHost -RequestedArchitecture $RequestedArchitecture -HostTarget $detectedHost)) {
            continue
        }

        $matchingHosts.Add($detectedHost)
    }

    return [pscustomobject]@{
        RequestedHosts = $requestedHosts
        Hosts          = @($matchingHosts.ToArray())
    }
}

function Test-LiveExecutionAllowedForHost {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget
    )

    $regAsmPath = Get-RegAsmPath -HostBitness $HostTarget.HostBitness
    $registryPath = Get-AddInRegistryPath -HostName $HostTarget.HostName -HostBitness $HostTarget.HostBitness

    switch ($HostTarget.HostName) {
        "Word" {
            return $HostTarget.SupportStatus -eq "supported" -and $HostTarget.HostBitness -eq 'x64' -and -not [string]::IsNullOrWhiteSpace($regAsmPath) -and -not [string]::IsNullOrWhiteSpace($registryPath)
        }
        default {
            return $false
        }
    }
}

function Get-LiveReadinessSummary {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$HostRuleSummaries
    )

    $liveReadyHostLabels = [System.Collections.Generic.List[string]]::new()
    $previewOnlyHostLabels = [System.Collections.Generic.List[string]]::new()
    $experimentalHostLabels = [System.Collections.Generic.List[string]]::new()
    $probePendingHostLabels = [System.Collections.Generic.List[string]]::new()
    $blockedHostLabels = [System.Collections.Generic.List[string]]::new()

    foreach ($summary in $HostRuleSummaries) {
        $hostLabel = "{0} {1}" -f $summary.HostName, $summary.HostBitness

        if ($summary.LiveExecutionAllowed) {
            $liveReadyHostLabels.Add($hostLabel)
            continue
        }

        switch ($summary.CurrentSupportStatus) {
            "supported" { $previewOnlyHostLabels.Add($hostLabel) }
            "experimental" { $experimentalHostLabels.Add($hostLabel) }
            "planned" { $probePendingHostLabels.Add($hostLabel) }
            default { $blockedHostLabels.Add($hostLabel) }
        }
    }

    $overallDecision = if ($liveReadyHostLabels.Count -gt 0) {
        if ($experimentalHostLabels.Count -gt 0) {
            "Live readiness has $($liveReadyHostLabels.Count) host ready for live execution, $($previewOnlyHostLabels.Count) supported host still gated behind preview-only enforcement, and $($experimentalHostLabels.Count) experimental host still waiting on formal validation."
        }
        else {
            "Live readiness has $($liveReadyHostLabels.Count) host ready for live execution and $($previewOnlyHostLabels.Count) additional host still gated behind preview-only enforcement."
        }
    }
    elseif ($previewOnlyHostLabels.Count -gt 0) {
        if ($experimentalHostLabels.Count -gt 0) {
            "All currently supported detected hosts remain preview-only, and experimental hosts are still waiting on formal validation before they can become live-eligible."
        }
        else {
            "All currently supported detected hosts remain preview-only; live execution is still disabled in the shared installer core."
        }
    }
    elseif ($experimentalHostLabels.Count -gt 0) {
        if ($probePendingHostLabels.Count -gt 0) {
            "Detected hosts include experimental and probe-pending targets. Experimental hosts still need formal validation, and planned hosts still need probe completion before they can advance to live execution."
        }
        else {
            "Detected hosts are currently experimental and still need formal validation before they can advance to live execution."
        }
    }
    elseif ($probePendingHostLabels.Count -gt 0) {
        "Detected hosts remain probe-pending and cannot advance to live execution until support validation completes."
    }
    else {
        "No detected hosts are currently ready for live execution."
    }

    return [pscustomobject]@{
        ExecutionMode          = "PreviewOnly"
        DetectedHostCount      = $HostRuleSummaries.Count
        LiveReadyHostCount     = $liveReadyHostLabels.Count
        PreviewOnlyHostCount   = $previewOnlyHostLabels.Count
        ExperimentalHostCount  = $experimentalHostLabels.Count
        ProbePendingHostCount  = $probePendingHostLabels.Count
        BlockedHostCount       = $blockedHostLabels.Count
        LiveReadyHostLabels    = @($liveReadyHostLabels.ToArray())
        PreviewOnlyHostLabels  = @($previewOnlyHostLabels.ToArray())
        ExperimentalHostLabels = @($experimentalHostLabels.ToArray())
        ProbePendingHostLabels = @($probePendingHostLabels.ToArray())
        BlockedHostLabels      = @($blockedHostLabels.ToArray())
        OverallDecision        = $overallDecision
    }
}

function Get-InstallerHandoffSummary {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$OperationManifest
    )

    $supportedHosts = [System.Collections.Generic.List[string]]::new()
    $experimentalHosts = [System.Collections.Generic.List[string]]::new()
    $unsupportedHosts = [System.Collections.Generic.List[string]]::new()

    foreach ($detectedHost in $ProbeResult.Hosts) {
        $hostLabel = "{0} {1}" -f $detectedHost.HostName, $detectedHost.HostBitness
        switch ([string]$detectedHost.SupportStatus) {
            "supported" {
                $supportedHosts.Add($hostLabel)
            }
            "experimental" {
                $experimentalHosts.Add($hostLabel)
            }
            default {
                $unsupportedHosts.Add($hostLabel)
            }
        }
    }

    $liveCapableHosts = @(
        $OperationManifest |
            Where-Object { $_.LiveExecutionAllowed } |
            ForEach-Object { $_.HostLabel }
    )

    $decision = if ($liveCapableHosts.Count -gt 0) {
        if ($experimentalHosts.Count -gt 0) {
            "Supported hosts are available for shared-core live registration through the rerouted installer and script entrypoints. Experimental hosts remain preview-only until formal P0 validation completes."
        }
        else {
            "Supported hosts are available for shared-core live registration through the rerouted installer and script entrypoints."
        }
    }
    elseif ($supportedHosts.Count -gt 0) {
        if ($experimentalHosts.Count -gt 0) {
            "Detected supported hosts remain preview-only, and experimental hosts also remain outside live execution until formal validation completes."
        }
        else {
            "Detected supported hosts remain preview-only and are not currently live-routable."
        }
    }
    elseif ($experimentalHosts.Count -gt 0) {
        if ($unsupportedHosts.Count -gt 0) {
            "Only experimental or planned hosts were detected. They remain preview-only until formal support validation completes."
        }
        else {
            "Only experimental hosts were detected. They remain preview-only until formal P0 validation completes."
        }
    }
    elseif ($unsupportedHosts.Count -gt 0) {
        "Detected hosts are not currently supported for live registration and remain preview-only."
    }
    else {
        "No supported hosts were detected, so the installer handoff remains a preview-only no-op."
    }

    return [pscustomobject]@{
        ExecutionMode       = "PreviewOnly"
        DetectedHostCount   = $ProbeResult.Hosts.Count
        SupportedHostCount  = $supportedHosts.Count
        ExperimentalHostCount = $experimentalHosts.Count
        UnsupportedHostCount = $unsupportedHosts.Count
        PreviewActionCount  = $OperationManifest.Count
        SupportedHosts      = @($supportedHosts.ToArray())
        ExperimentalHosts   = @($experimentalHosts.ToArray())
        UnsupportedHosts    = @($unsupportedHosts.ToArray())
        LiveCapableHosts    = @($liveCapableHosts)
        UserFacingDecision  = $decision
    }
}

function Get-MigrationChecklist {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [object]$LiveReadinessSummary,

        [Parameter(Mandatory = $true)]
        [object]$LiveEntrypointStatus
    )

    $blockingItems = [System.Collections.Generic.List[string]]::new()

    $deferredSupportTargets = [System.Collections.Generic.List[string]]::new()

    foreach ($pendingEntrypoint in $LiveEntrypointStatus.PendingEntrypoints) {
        $blockingItems.Add("$pendingEntrypoint has not been rerouted to Installer.Core.ps1 yet.")
    }

    if ($LiveReadinessSummary.PreviewOnlyHostCount -gt 0) {
        $blockingItems.Add("Detected supported hosts are still gated behind preview-only enforcement.")
    }

    foreach ($target in $ProbeResult.SupportState.targets) {
        if ($target.status -eq "planned" -or $target.status -eq "experimental") {
            $deferredSupportTargets.Add(("{0} {1}" -f $target.host, $target.bitness))
        }
    }

    $readyToReroute = ($blockingItems.Count -eq 0)
    $overallDecision = if ($readyToReroute) {
        "Live entrypoint reroute is complete for currently supported hosts. Remaining experimental and planned targets still require formal validation before support expansion."
    } else {
        "The unified installer core now owns the live script path for validated hosts, but the full installer cutover is not ready yet."
    }

    return [pscustomobject]@{
        ExecutionMode                  = "PreviewOnly"
        ReadyToRerouteLiveEntrypoints = $readyToReroute
        BlockingItems                  = @($blockingItems.ToArray())
        DeferredSupportTargets         = @($deferredSupportTargets.ToArray())
        OverallDecision                = $overallDecision
    }
}

function Get-HostRuleEnablementCondition {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [bool]$LiveExecutionAllowed
    )

    if ($Operation -eq 'Unregister') {
        return 'Legacy cleanup is allowed for canonical mechanical targets regardless of current product support; preview performs no writes.'
    }
    $supportStatus = if ($HostTarget.PSObject.Properties.Name -contains "SupportStatus") {
        [string]$HostTarget.SupportStatus
    }
    else {
        "unknown"
    }

    if ($HostTarget.HostName -eq "Word") {
        if ($LiveExecutionAllowed) {
            return "Live $Operation for Word is enabled when the host remains supported and both the RegAsm path and Word add-in registry target resolve successfully. The shared core can execute live Word registration for the current live-enabled Word path when invoked through a live entrypoint."
        }

        return "Live $Operation for Word is only eligible when the host remains supported and both the RegAsm path and Word add-in registry target resolve successfully. This host is not currently eligible for live execution through the shared core."
    }

    return "Unsupported host cannot execute live $Operation."
}

function New-HostRuleSummary {
    param(
        [Parameter(Mandatory = $true)]
        [object]$HostTarget,

        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [string]$HandlerName,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$PreferredRegAsmInvoker,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$RegistryTargets,

        [Parameter(Mandatory = $true)]
        [bool]$LiveExecutionAllowed
    )

    $supportStatus = if ($HostTarget.PSObject.Properties.Name -contains "SupportStatus") {
        [string]$HostTarget.SupportStatus
    }
    else {
        "unknown"
    }

    $normalizedRegistryTargets = @(
        $RegistryTargets | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    )

    return [pscustomobject]@{
        ExecutionMode         = "PreviewOnly"
        HostName              = $HostTarget.HostName
        HostBitness           = $HostTarget.HostBitness
        VersionLine           = if ($HostTarget.PSObject.Properties.Name -contains "VersionLine") { [string]$HostTarget.VersionLine } else { "unknown" }
        Operation             = $Operation
        HandlerName           = $HandlerName
        CurrentSupportStatus  = $supportStatus
        EnablementCondition   = Get-HostRuleEnablementCondition -HostTarget $HostTarget -Operation $Operation -LiveExecutionAllowed $LiveExecutionAllowed
        PreferredRegAsmInvoker = $PreferredRegAsmInvoker
        RegistryTargets       = $normalizedRegistryTargets
        LiveExecutionAllowed  = $LiveExecutionAllowed
    }
}

function Get-PreviewSummary {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Targets,

        [Parameter(Mandatory = $true)]
        [string]$ExecutionVerb,

        [Parameter(Mandatory = $true)]
        [string]$NoEligibleDecision
    )

    $requiredRegAsmModes = [System.Collections.Generic.List[string]]::new()
    $registryWrites = [System.Collections.Generic.List[string]]::new()
    $plannedActionUnion = [System.Collections.Generic.List[string]]::new()
    $previewableTargetCount = 0
    $skippedTargetCount = 0

    foreach ($target in $Targets) {
        if ($target.WouldExecute) {
            $previewableTargetCount++

            if (($target.HostBitness -eq "x86" -or $target.HostBitness -eq "x64") -and -not $requiredRegAsmModes.Contains($target.HostBitness)) {
                $requiredRegAsmModes.Add($target.HostBitness)
            }

            if (-not [string]::IsNullOrWhiteSpace($target.RegistryPath) -and -not $registryWrites.Contains($target.RegistryPath)) {
                $registryWrites.Add($target.RegistryPath)
            }

            foreach ($action in $target.PlannedActions) {
                if (-not [string]::IsNullOrWhiteSpace($action) -and -not $plannedActionUnion.Contains($action)) {
                    $plannedActionUnion.Add($action)
                }
            }
        }
        else {
            $skippedTargetCount++
        }
    }

    $overallDecision = if ($previewableTargetCount -gt 0) {
        "Preview-only $ExecutionVerb mode found $previewableTargetCount eligible target without executing any live $ExecutionVerb action."
    }
    else {
        $NoEligibleDecision
    }

    return [pscustomobject]@{
        ExecutionMode        = "PreviewOnly"
        DetectedTargetCount  = $Targets.Count
        PreviewableTargetCount = $previewableTargetCount
        SkippedTargetCount   = $skippedTargetCount
        RequiredRegAsmModes  = $requiredRegAsmModes
        RegistryWrites       = $registryWrites
        PlannedActionUnion   = $plannedActionUnion
        OverallDecision      = $overallDecision
    }
}

function Get-SupportSummary {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$Hosts,

        [Parameter(Mandatory = $true)]
        [object]$SupportMatrix
    )

    $detectedHosts = [System.Collections.Generic.List[string]]::new()
    $supportedHosts = [System.Collections.Generic.List[string]]::new()
    $experimentalHosts = [System.Collections.Generic.List[string]]::new()
    $plannedHosts = [System.Collections.Generic.List[string]]::new()
    $unmappedHosts = [System.Collections.Generic.List[string]]::new()
    $missingExpectedHosts = [System.Collections.Generic.List[string]]::new()
    $ambiguousHosts = [System.Collections.Generic.List[string]]::new()

    foreach ($detectedHost in $Hosts) {
        $hostLabel = "{0} {1}" -f $detectedHost.HostName, $detectedHost.HostBitness
        $detectedHosts.Add($hostLabel)

        switch ($detectedHost.SupportStatus) {
            "supported" { $supportedHosts.Add($hostLabel) }
            "experimental" { $experimentalHosts.Add($hostLabel) }
            "planned" { $plannedHosts.Add($hostLabel) }
            "unknown" { $unmappedHosts.Add($hostLabel) }
        }

        if ($detectedHost.HostBitness -eq "unknown" -or $detectedHost.RegistrationView -eq "Unknown") {
            $ambiguousHosts.Add($hostLabel)
        }
    }

    foreach ($target in $SupportMatrix.targets) {
        $expectedLabel = "{0} {1}" -f $target.host, $target.bitness
        if (-not $detectedHosts.Contains($expectedLabel)) {
            $missingExpectedHosts.Add($expectedLabel)
        }
    }

    return [pscustomobject]@{
        DetectedHosts        = $detectedHosts
        SupportedHosts       = $supportedHosts
        ExperimentalHosts    = $experimentalHosts
        PlannedHosts         = $plannedHosts
        UnmappedHosts        = $unmappedHosts
        MissingExpectedHosts = $missingExpectedHosts
        AmbiguousHosts       = $ambiguousHosts
    }
}

function Test-LegacyCleanupAllowedForHost {
    param($HostTarget)
    # Removal must remain possible after support is downgraded; canonical metadata still
    # limits targets, so cleanup never permits arbitrary paths or new activation.
    return $HostTarget.HostName -eq 'Word' -and $HostTarget.HostBitness -in @('x86','x64')
}

function Get-LiveEligibleHosts {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [string]$RequestedArchitecture,

        [Parameter(Mandatory = $true)]
        [string]$RequestedHost,
        [ValidateSet('Register','Unregister')][string]$Operation = 'Register'
    )

    $resolvedArchitecture = Resolve-RequestedArchitecture -RequestedArchitecture $RequestedArchitecture
    $requestedHosts = Get-RequestedHostNames -RequestedHost $RequestedHost
    $eligibleHosts = [System.Collections.Generic.List[object]]::new()

    foreach ($detectedHost in $ProbeResult.Hosts) {
        if (-not $requestedHosts.Contains($detectedHost.HostName)) {
            continue
        }

        if (-not (Test-RequestedArchitectureMatchesHost -RequestedArchitecture $RequestedArchitecture -HostTarget $detectedHost)) {
            continue
        }

        $allowed = if ($Operation -eq 'Unregister') { Test-LegacyCleanupAllowedForHost -HostTarget $detectedHost } else { Test-LiveExecutionAllowedForHost -HostTarget $detectedHost }
        if (-not $allowed) {
            continue
        }

        $eligibleHosts.Add($detectedHost)
    }

    return [pscustomobject]@{
        ResolvedArchitecture = $resolvedArchitecture
        RequestedHosts       = $requestedHosts
        EligibleHosts        = @($eligibleHosts.ToArray())
    }
}
