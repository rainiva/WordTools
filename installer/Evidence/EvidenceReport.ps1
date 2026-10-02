# Evidence formatting over already classified host and operation results.

function Get-InitialEvidenceMarkdown {
    $initialText = @(
        "# Host Detection Matrix",
        "",
        "This file stores probe evidence for future installer support expansion.",
        "",
        "## Rules",
        "",
        "- Do not mark a host and bitness combination as supported without real probe evidence.",
        "- Do not change the current Word x64 live registration path during the probe phase.",
        "- Do not route WPS detection or registration through the live Word flow before validation is complete.",
        "",
        "## Validation Stages",
        "",
        "Use the following stage labels when recording probe or acceptance evidence:",
        "",
        "- `probe only`: host detection or reconnaissance exists, but no real UI proof exists yet",
        "- `ui failed`: a real UI validation attempt happened and did not surface the `WordTools` entry",
        "- `experimental ui passed`: the host surfaced a real UI entry, but `P0` is not yet a formal supported path",
        "- `formal p0 passed`: real UI and formal `P0` acceptance both passed for the tested version line",
        "",
        "## Pending Validation Matrix",
        "",
        "| Host | Bitness | Support state | Validation stage | Evidence |",
        "| --- | --- | --- | --- | --- |",
        "| Word | x86 | Planned | probe only | Not yet collected |",
        "| Word | x64 | Supported | formal p0 passed | Current machine validated in existing evidence set |",
        "| WPS | x86 | Experimental | experimental ui passed | Historical UI failure recorded on 2026-05-24; AddinsWl experiment confirmed a real UI entry on 2026-05-26, but P0 remains pending |",
        "| WPS | x64 | Planned | probe only | Not yet collected |",
        "",
        "## Probe Evidence Log",
        "",
        "| Evidence Label | Probed At (UTC) | Validation Stage | Detected Hosts | Supported Hosts | Planned Hosts | Missing Expected Hosts | Ambiguous Hosts |",
        "| --- | --- | --- | --- | --- | --- | --- | --- |"
    ) -join [Environment]::NewLine

    return $initialText + [Environment]::NewLine
}

function ConvertTo-EvidenceMarkdown {
    param([AllowEmptyString()][string]$ExistingText)

    $normalizedText = $existingText
    $legacyHeader = "| Evidence Label | Probed At (UTC) | Detected Hosts | Planned Hosts | Missing Expected Hosts | Ambiguous Hosts |"
    $legacySeparator = "| --- | --- | --- | --- | --- | --- |"
    $newHeader = "| Evidence Label | Probed At (UTC) | Detected Hosts | Supported Hosts | Planned Hosts | Missing Expected Hosts | Ambiguous Hosts |"
    $newSeparator = "| --- | --- | --- | --- | --- | --- | --- |"
    $phasedHeader = "| Evidence Label | Probed At (UTC) | Validation Stage | Detected Hosts | Supported Hosts | Planned Hosts | Missing Expected Hosts | Ambiguous Hosts |"
    $phasedSeparator = "| --- | --- | --- | --- | --- | --- | --- | --- |"
    $legacyPendingHeader = "| Host | Bitness | Probe status | Evidence |"
    $legacyPendingSeparator = "| --- | --- | --- | --- |"
    $phasedPendingHeader = "| Host | Bitness | Support state | Validation stage | Evidence |"
    $phasedPendingSeparator = "| --- | --- | --- | --- | --- |"

    if ($normalizedText.Contains($legacyHeader)) {
        $normalizedText = $normalizedText.Replace($legacyHeader, $newHeader)
    }

    if ($normalizedText.Contains($legacySeparator) -and -not $normalizedText.Contains($newSeparator)) {
        $normalizedText = $normalizedText.Replace($legacySeparator, $newSeparator)
    }

    if ($normalizedText.Contains($newHeader)) {
        $normalizedText = $normalizedText.Replace($newHeader, $phasedHeader)
    }

    if ($normalizedText.Contains($newSeparator)) {
        $normalizedText = $normalizedText.Replace($newSeparator, $phasedSeparator)
    }

    if ($normalizedText.Contains($legacyPendingHeader)) {
        $normalizedText = $normalizedText.Replace($legacyPendingHeader, $phasedPendingHeader)
    }

    if ($normalizedText.Contains($legacyPendingSeparator) -and -not $normalizedText.Contains($phasedPendingSeparator)) {
        $normalizedText = $normalizedText.Replace($legacyPendingSeparator, $phasedPendingSeparator)
    }

    if (-not $normalizedText.Contains("## Validation Stages")) {
        $validationStageSection = @(
            "",
            "## Validation Stages",
            "",
            "Use the following stage labels when recording probe or acceptance evidence:",
            "",
            "- `probe only`: host detection or reconnaissance exists, but no real UI proof exists yet",
            "- `ui failed`: a real UI validation attempt happened and did not surface the `WordTools` entry",
            "- `experimental ui passed`: the host surfaced a real UI entry, but `P0` is not yet a formal supported path",
            "- `formal p0 passed`: real UI and formal `P0` acceptance both passed for the tested version line"
        ) -join [Environment]::NewLine

        if ($normalizedText.Contains("## Pending Validation Matrix")) {
            $pendingIndex = $normalizedText.IndexOf("## Pending Validation Matrix", [System.StringComparison]::Ordinal)
            $prefix = $normalizedText.Substring(0, $pendingIndex).TrimEnd()
            $suffix = $normalizedText.Substring($pendingIndex)
            $normalizedText = $prefix + $validationStageSection + [Environment]::NewLine + $suffix
        }
        else {
            $normalizedText = $normalizedText.TrimEnd() + $validationStageSection + [Environment]::NewLine
        }
    }

    if (-not $normalizedText.Contains("## Pending Validation Matrix")) {
        if ($normalizedText.Contains("## Pending combinations")) {
            $normalizedText = $normalizedText.Replace("## Pending combinations", "## Pending Validation Matrix")
        }
        else {
            $pendingSection = @(
                "",
                "## Pending Validation Matrix",
                "",
                "| Host | Bitness | Support state | Validation stage | Evidence |",
                "| --- | --- | --- | --- | --- |",
                "| Word | x86 | Planned | probe only | Not yet collected |",
                "| Word | x64 | Supported | formal p0 passed | Current machine validated in existing evidence set |",
                "| WPS | x86 | Experimental | experimental ui passed | Historical UI failure recorded on 2026-05-24; AddinsWl experiment confirmed a real UI entry on 2026-05-26, but P0 remains pending |",
                "| WPS | x64 | Planned | probe only | Not yet collected |"
            ) -join [Environment]::NewLine

            if ($normalizedText.Contains("## Probe Evidence Log")) {
                $probeIndex = $normalizedText.IndexOf("## Probe Evidence Log", [System.StringComparison]::Ordinal)
                $prefix = $normalizedText.Substring(0, $probeIndex).TrimEnd()
                $suffix = $normalizedText.Substring($probeIndex)
                $normalizedText = $prefix + $pendingSection + [Environment]::NewLine + $suffix
            }
            else {
                $normalizedText = $normalizedText.TrimEnd() + $pendingSection + [Environment]::NewLine
            }
        }
    }

    if (-not $normalizedText.Contains($phasedHeader)) {
        $tableText = @(
            "",
            "## Probe Evidence Log",
            "",
            $phasedHeader,
            $phasedSeparator
        ) -join [Environment]::NewLine

        $normalizedText = $normalizedText.TrimEnd() + [Environment]::NewLine + $tableText + [Environment]::NewLine
    }

    return $normalizedText
}

function Get-ProbeEvidenceMarkdownRow {
    param(
        [Parameter(Mandatory = $true)][object]$ProbeResult,
        [Parameter(Mandatory = $true)][string]$ValidationStage
    )

    $label = Format-MarkdownCell $ProbeResult.EvidenceLabel
    $probedAt = Format-MarkdownCell $ProbeResult.ProbedAtUtc
    $validationStage = Format-MarkdownCell $ValidationStage
    $detected = Format-MarkdownCell (($ProbeResult.SupportSummary.DetectedHosts -join ", "))
    $supported = Format-MarkdownCell (($ProbeResult.SupportSummary.SupportedHosts -join ", "))
    $planned = Format-MarkdownCell (($ProbeResult.SupportSummary.PlannedHosts -join ", "))
    $missing = Format-MarkdownCell (($ProbeResult.SupportSummary.MissingExpectedHosts -join ", "))
    $ambiguous = Format-MarkdownCell (($ProbeResult.SupportSummary.AmbiguousHosts -join ", "))
    return "| $label | $probedAt | $validationStage | $detected | $supported | $planned | $missing | $ambiguous |"
}

function Get-LiveResultSummaryText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [bool]$Succeeded,

        [Parameter(Mandatory = $true)]
        [string]$DetailMessage
    )

    if ($Succeeded) {
        return "Shared installer core completed live $Operation successfully.`r`n$DetailMessage"
    }

    return "Shared installer core failed during live $Operation.`r`n$DetailMessage"
}

function Get-DetectedHostDetailsText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $details = @($ProbeResult.Hosts | ForEach-Object {
            $hostLabel = "{0} {1}" -f $_.HostName, $_.HostBitness
            $installState = if ($_.PSObject.Properties.Name -contains "InstallState" -and -not [string]::IsNullOrWhiteSpace([string]$_.InstallState)) {
                [string]$_.InstallState
            }
            else {
                "unknown"
            }
            $versionLine = if ($_.PSObject.Properties.Name -contains "VersionLine" -and -not [string]::IsNullOrWhiteSpace([string]$_.VersionLine)) {
                [string]$_.VersionLine
            }
            else {
                "unknown"
            }
            $validationStage = if ($_.PSObject.Properties.Name -contains "ValidationStage" -and -not [string]::IsNullOrWhiteSpace([string]$_.ValidationStage)) {
                [string]$_.ValidationStage
            }
            else {
                "unknown"
            }
            $diagnosticsBundleId = if ($_.PSObject.Properties.Name -contains "DiagnosticsBundleId" -and -not [string]::IsNullOrWhiteSpace([string]$_.DiagnosticsBundleId)) {
                [string]$_.DiagnosticsBundleId
            }
            else {
                "unknown"
            }

            "{0} [InstallState={1}; VersionLine={2}; ValidationStage={3}; DiagnosticsBundleId={4}]" -f $hostLabel, $installState, $versionLine, $validationStage, $diagnosticsBundleId
        })

    if ($details.Count -eq 0) {
        return "(none)"
    }

    return ($details -join ", ")
}

function Format-MarkdownCell {
    param(
        [AllowNull()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return "(none)"
    }

    return $Value.Replace("|", "\|").Replace("`r", " ").Replace("`n", " ").Trim()
}

function Get-DiagnosticsBundleId {
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,

        [Parameter(Mandatory = $true)]
        [string]$HostBitness,

        [string]$EvidenceLabel
    )

    $label = if ([string]::IsNullOrWhiteSpace($EvidenceLabel)) { "probe" } else { $EvidenceLabel }
    $safeLabel = ($label -replace '[^A-Za-z0-9._-]', '-').Trim('-')

    if ([string]::IsNullOrWhiteSpace($safeLabel)) {
        $safeLabel = "probe"
    }

    return "WordTools-$safeLabel-$HostName-$HostBitness"
}

function Get-PreviewHostRuleSummaries {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Targets
    )

    $summaries = [System.Collections.Generic.List[object]]::new()
    $seenKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)

    foreach ($target in $Targets) {
        if (-not ($target.PSObject.Properties.Name -contains "HandlerPreview")) {
            continue
        }

        $handlerPreview = $target.HandlerPreview
        if ($null -eq $handlerPreview -or -not ($handlerPreview.PSObject.Properties.Name -contains "HostRuleSummary")) {
            continue
        }

        $summary = $handlerPreview.HostRuleSummary
        $summaryKey = "{0}|{1}|{2}|{3}" -f $summary.HostName, $summary.HostBitness, $summary.Operation, $summary.HandlerName
        if ($seenKeys.Add($summaryKey)) {
            $summaries.Add($summary)
        }
    }

    return @($summaries.ToArray())
}

function Get-PreviewOperationManifest {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Targets
    )

    $manifest = [System.Collections.Generic.List[object]]::new()

    foreach ($target in $Targets) {
        if (-not ($target.PSObject.Properties.Name -contains "HandlerPreview")) {
            continue
        }

        $handlerPreview = $target.HandlerPreview
        if ($null -eq $handlerPreview) {
            continue
        }

        $registryTargets = @()
        if ($handlerPreview.PSObject.Properties.Name -contains "HostRuleSummary") {
            $registryTargets = @($handlerPreview.HostRuleSummary.RegistryTargets)
        }
        elseif ($handlerPreview.PSObject.Properties.Name -contains "RegistryTarget" -and -not [string]::IsNullOrWhiteSpace($handlerPreview.RegistryTarget)) {
            $registryTargets = @([string]$handlerPreview.RegistryTarget)
        }

        $manifest.Add([pscustomobject]@{
            HostLabel            = ("{0} {1}" -f $target.HostName, $target.HostBitness)
            HostName             = $target.HostName
            HostBitness          = $target.HostBitness
            Operation            = $target.Operation
            ExecutionMode        = "PreviewOnly"
            DispatchHandler      = $target.DispatchHandler
            RegAsmInvoker        = $handlerPreview.RegAsmInvoker
            RegAsmToolPath       = if ($handlerPreview.PSObject.Properties.Name -contains "RegAsmPreview") { $handlerPreview.RegAsmPreview.ToolPath } else { $null }
            RegistryTargets      = @($registryTargets)
            PlannedActions       = @($target.PlannedActions)
            LiveExecutionAllowed = if ($handlerPreview.PSObject.Properties.Name -contains "HostRuleSummary") { [bool]$handlerPreview.HostRuleSummary.LiveExecutionAllowed } else { $false }
        })
    }

    return @($manifest.ToArray())
}

function Get-InstallerPreviewReport {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$OperationManifest,

        [Parameter(Mandatory = $true)]
        [object]$InstallerHandoffSummary,

        [Parameter(Mandatory = $true)]
        [object]$MigrationChecklist
    )

    $supportedHosts = @($InstallerHandoffSummary.SupportedHosts)
    $experimentalHosts = @($InstallerHandoffSummary.ExperimentalHosts)
    $supportedHostText = if ($supportedHosts.Count -gt 0) { $supportedHosts -join ", " } else { "none" }
    $experimentalHostText = if ($experimentalHosts.Count -gt 0) { $experimentalHosts -join ", " } else { "none" }

    return [pscustomobject]@{
        ExecutionMode                = "PreviewOnly"
        Operation                    = $Operation
        DetectedHostCount            = $ProbeResult.Hosts.Count
        PreviewActionCount           = $OperationManifest.Count
        SupportedHostCount           = $InstallerHandoffSummary.SupportedHostCount
        ExperimentalHostCount        = $InstallerHandoffSummary.ExperimentalHostCount
        UnsupportedHostCount         = $InstallerHandoffSummary.UnsupportedHostCount
        ReadyToRerouteLiveEntrypoints = $MigrationChecklist.ReadyToRerouteLiveEntrypoints
        SummaryText                  = "Detected hosts: $($ProbeResult.Hosts.Count). Supported hosts: $supportedHostText. Experimental hosts: $experimentalHostText. Preview actions: $($OperationManifest.Count)."
    }
}

function Get-InstallerDecisionSummaryText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [object]$PreviewPlan
    )

    $detectedHosts = @($ProbeResult.SupportSummary.DetectedHosts)
    $supportedHosts = @($ProbeResult.SupportSummary.SupportedHosts)
    $experimentalHosts = @($ProbeResult.SupportSummary.ExperimentalHosts)
    $liveCapableTargets = @($PreviewPlan.OperationManifest | Where-Object { $_.LiveExecutionAllowed } | ForEach-Object { $_.HostLabel })
    $unsupportedDetectedTargets = @($PreviewPlan.InstallerHandoffSummary.UnsupportedHosts)
    $pendingTargets = @($ProbeResult.SupportSummary.MissingExpectedHosts)
    $wouldContinue = if ($liveCapableTargets.Count -gt 0) { "Yes" } else { "No" }
    $detectedHostsText = if ($detectedHosts.Count -gt 0) { $detectedHosts -join ", " } else { "(none)" }
    $detectedHostDetailsText = Get-DetectedHostDetailsText -ProbeResult $ProbeResult
    $supportedHostsText = if ($supportedHosts.Count -gt 0) { $supportedHosts -join ", " } else { "(none)" }
    $experimentalHostsText = if ($experimentalHosts.Count -gt 0) { $experimentalHosts -join ", " } else { "(none)" }
    $liveCapableTargetsText = if ($liveCapableTargets.Count -gt 0) { $liveCapableTargets -join ", " } else { "(none)" }
    $unsupportedDetectedTargetsText = if ($unsupportedDetectedTargets.Count -gt 0) { $unsupportedDetectedTargets -join ", " } else { "(none)" }
    $pendingTargetsText = if ($pendingTargets.Count -gt 0) { $pendingTargets -join ", " } else { "(none)" }

    $lines = @(
        ("DetectedHosts: {0}" -f $detectedHostsText),
        ("DetectedHostDetails: {0}" -f $detectedHostDetailsText),
        ("SupportedHosts: {0}" -f $supportedHostsText),
        ("ExperimentalHosts: {0}" -f $experimentalHostsText),
        ("InstallableTargets: {0}" -f $liveCapableTargetsText),
        ("SkippedDetectedTargets: {0}" -f $unsupportedDetectedTargetsText),
        ("PendingValidationTargets: {0}" -f $pendingTargetsText),
        ("WouldContinue: {0}" -f $wouldContinue),
        ("Summary: {0}" -f $PreviewPlan.InstallerHandoffSummary.UserFacingDecision)
    )

    return ($lines -join [Environment]::NewLine) + [Environment]::NewLine
}

function Get-DryRunDecisionSummaryText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult,

        [Parameter(Mandatory = $true)]
        [object]$DryRunPlan
    )

    $detectedHosts = @($ProbeResult.SupportSummary.DetectedHosts)
    $experimentalHosts = @($ProbeResult.SupportSummary.ExperimentalHosts)
    $supportedTargets = @($DryRunPlan.PlanSummary.SupportedTargetLabels)
    $registrableTargets = @(
        $DryRunPlan.Targets |
            Where-Object { $_.WouldRegister } |
            ForEach-Object { "{0} {1}" -f $_.HostName, $_.HostBitness }
    )
    $skippedTargets = @($DryRunPlan.PlanSummary.SkippedTargetLabels)
    $wouldContinue = if ($DryRunPlan.PlanSummary.RegistrableTargetCount -gt 0) { "Yes" } else { "No" }
    $detectedHostsText = if ($detectedHosts.Count -gt 0) { $detectedHosts -join ", " } else { "(none)" }
    $detectedHostDetailsText = Get-DetectedHostDetailsText -ProbeResult $ProbeResult
    $experimentalHostsText = if ($experimentalHosts.Count -gt 0) { $experimentalHosts -join ", " } else { "(none)" }
    $supportedTargetsText = if ($supportedTargets.Count -gt 0) { $supportedTargets -join ", " } else { "(none)" }
    $registrableTargetsText = if ($registrableTargets.Count -gt 0) { $registrableTargets -join ", " } else { "(none)" }
    $skippedTargetsText = if ($skippedTargets.Count -gt 0) { $skippedTargets -join ", " } else { "(none)" }

    $lines = @(
        ("DetectedHosts: {0}" -f $detectedHostsText),
        ("DetectedHostDetails: {0}" -f $detectedHostDetailsText),
        ("ExperimentalHosts: {0}" -f $experimentalHostsText),
        ("SupportedTargets: {0}" -f $supportedTargetsText),
        ("RegistrableTargets: {0}" -f $registrableTargetsText),
        ("SkippedTargets: {0}" -f $skippedTargetsText),
        ("WouldContinue: {0}" -f $wouldContinue),
        ("Summary: {0}" -f $DryRunPlan.PlanSummary.OverallDecision)
    )

    return ($lines -join [Environment]::NewLine) + [Environment]::NewLine
}

function Get-ProbeDecisionSummaryText {
    param(
        [Parameter(Mandatory = $true)]
        [object]$ProbeResult
    )

    $detectedHosts = @($ProbeResult.SupportSummary.DetectedHosts)
    $supportedHosts = @($ProbeResult.SupportSummary.SupportedHosts)
    $experimentalHosts = @($ProbeResult.SupportSummary.ExperimentalHosts)
    $plannedHosts = @($ProbeResult.SupportSummary.PlannedHosts)
    $missingHosts = @($ProbeResult.SupportSummary.MissingExpectedHosts)
    $ambiguousHosts = @($ProbeResult.SupportSummary.AmbiguousHosts)
    $detectedHostsText = if ($detectedHosts.Count -gt 0) { $detectedHosts -join ", " } else { "(none)" }
    $detectedHostDetailsText = Get-DetectedHostDetailsText -ProbeResult $ProbeResult
    $supportedHostsText = if ($supportedHosts.Count -gt 0) { $supportedHosts -join ", " } else { "(none)" }
    $experimentalHostsText = if ($experimentalHosts.Count -gt 0) { $experimentalHosts -join ", " } else { "(none)" }
    $plannedHostsText = if ($plannedHosts.Count -gt 0) { $plannedHosts -join ", " } else { "(none)" }
    $missingHostsText = if ($missingHosts.Count -gt 0) { $missingHosts -join ", " } else { "(none)" }
    $ambiguousHostsText = if ($ambiguousHosts.Count -gt 0) { $ambiguousHosts -join ", " } else { "(none)" }

    $lines = @(
        ("DetectedHosts: {0}" -f $detectedHostsText),
        ("DetectedHostDetails: {0}" -f $detectedHostDetailsText),
        ("SupportedHosts: {0}" -f $supportedHostsText),
        ("ExperimentalHosts: {0}" -f $experimentalHostsText),
        ("PlannedHosts: {0}" -f $plannedHostsText),
        ("MissingExpectedHosts: {0}" -f $missingHostsText),
        ("AmbiguousHosts: {0}" -f $ambiguousHostsText),
        ("Summary: Probe completed. Review host-state details before changing support boundaries.")
    )

    return ($lines -join [Environment]::NewLine) + [Environment]::NewLine
}
