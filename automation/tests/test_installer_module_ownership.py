"""Installer read-only discovery must have one owner and no execution authority."""
from pathlib import Path
import json
import re
import shutil
import subprocess

ROOT = Path(__file__).resolve().parents[2]
DISCOVERY = ROOT / "installer/Discovery/HostDiscovery.ps1"
DECISION = ROOT / "installer/Decision/HostSupportDecision.ps1"
EVIDENCE = ROOT / "installer/Evidence/EvidenceReport.ps1"
DISCOVERY_FUNCTIONS = (
    "Get-RegistryStringValue", "Add-HostCandidate", "Get-InstalledWordCandidates",
    "Get-ExecutableBitness",
    "Get-ExecutableVersionLine",
)


def test_discovery_is_the_only_owner_of_host_facts():
    discovery = DISCOVERY.read_text(encoding="utf-8-sig")
    core = (ROOT / "Installer.Core.ps1").read_text(encoding="utf-8-sig")
    for name in DISCOVERY_FUNCTIONS:
        pattern = rf"(?im)^function\s+{re.escape(name)}\s*\{{"
        assert len(re.findall(pattern, discovery)) == 1, name
        assert not re.search(pattern, core), name
    assert '"installer\\Discovery\\HostDiscovery.ps1"' in core


def test_discovery_cannot_write_or_execute_registration():
    discovery = DISCOVERY.read_text(encoding="utf-8-sig")
    forbidden = (
        r"\bStart-Process\b", r"\bInvoke-WordToolsRegistrationPlan\b",
        r"\bSet-ItemProperty\b", r"\bNew-ItemProperty\b", r"\.SetValue\(",
        r"\bRemove-Item\b", r"\[System\.IO\.File\]::Write",
        r"\bGet-SupportDecision\b",
    )
    for pattern in forbidden:
        assert not re.search(pattern, discovery, re.I), pattern


def test_support_decisions_are_owned_by_a_read_only_policy_module():
    decision = DECISION.read_text(encoding="utf-8-sig")
    core = (ROOT / "Installer.Core.ps1").read_text(encoding="utf-8-sig")
    names = re.findall(r"(?im)^function\s+([\w-]+)\s*\{", decision)
    assert "Get-SupportDecision" in names
    assert "Get-LiveEligibleHosts" in names
    for name in names:
        assert not re.search(rf"(?im)^function\s+{re.escape(name)}\s*\{{", core)
    for pattern in (
        r"\b(Start-Process|Get-Content|Get-ItemProperty|Test-Path|New-Item|Remove-Item|Set-ItemProperty)\b",
        r"\[System\.IO\.File\]::", r"\.SetValue\(",
        r"\bInvoke-WordToolsRegistrationPlan\b",
    ):
        assert not re.search(pattern, decision, re.I), pattern


def test_evidence_projects_decisions_without_classifying_support():
    evidence = EVIDENCE.read_text(encoding="utf-8-sig")
    core = (ROOT / "Installer.Core.ps1").read_text(encoding="utf-8-sig")
    names = re.findall(r"(?im)^function\s+([\w-]+)\s*\{", evidence)
    assert "Get-InstallerPreviewReport" in names
    assert "Format-MarkdownCell" in names
    assert "Get-InitialEvidenceMarkdown" in names
    assert "ConvertTo-EvidenceMarkdown" in names
    assert "Get-ProbeEvidenceMarkdownRow" in names
    for name in names:
        assert not re.search(rf"(?im)^function\s+{re.escape(name)}\s*\{{", core)
    for pattern in (
        r"\b(Get-SupportDecision|Test-LiveExecutionAllowedForHost|Get-LiveEligibleHosts)\b",
        r"SupportStatus\s*-eq", r"SupportState\.targets",
        r"\b(Start-Process|Invoke-WordToolsRegistrationPlan|Set-ItemProperty)\b",
        r"\[System\.IO\.File\]::", r"\bTest-Path\b",
    ):
        assert not re.search(pattern, evidence, re.I), pattern


def test_core_budget_and_canonical_module_loading():
    core = (ROOT / "Installer.Core.ps1").read_text(encoding="utf-8-sig")
    assert len(core.splitlines()) <= 1431
    assert len(DISCOVERY.read_text(encoding="utf-8-sig").splitlines()) <= 160
    assert '"installer\\Decision\\HostSupportDecision.ps1"' in core
    assert '"installer\\Evidence\\EvidenceReport.ps1"' in core
    assert not (ROOT / "Installer.Utils.ps1").exists()
    assert not (ROOT / "Installer.Helpers.ps1").exists()


def test_support_matrix_decision_behavior_for_word_and_unknown_bitness():
    powershell = shutil.which("powershell.exe")
    assert powershell, "This repository's installer contracts require Windows PowerShell"
    policy_path = str(DECISION).replace("'", "''")
    matrix_path = str(ROOT / "Installer.SupportMatrix.json").replace("'", "''")
    script = f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
. '{policy_path}'
$matrix = Get-Content -LiteralPath '{matrix_path}' -Encoding UTF8 -Raw | ConvertFrom-Json
$results = @(foreach ($name in @('Word')) {{
    foreach ($bits in @('x86', 'x64', 'unknown')) {{
        $decision = Get-SupportDecision -SupportMatrix $matrix -HostName $name -HostBitness $bits
        [pscustomobject]@{{ Host=$name; Bitness=$bits; Decision=$decision }}
    }}
}})
$results | ConvertTo-Json -Depth 6
"""
    completed = subprocess.run([powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
                               capture_output=True, text=True, encoding="utf-8")
    assert completed.returncode == 0, completed.stderr
    results = json.loads(completed.stdout)
    matrix = json.loads((ROOT / "Installer.SupportMatrix.json").read_text(encoding="utf-8-sig"))
    targets = {(target["host"], target["bitness"]): target for target in matrix["targets"]}
    assert len(results) == 3
    for result in results:
        decision = result["Decision"]
        bits = result["Bitness"]
        target = targets.get((result["Host"], bits))
        if target:
            assert decision["SupportStatus"] == target["status"]
            assert decision["ValidationStage"] == target["validationStage"]
            assert decision["ActivationRoute"] == target["activationRoute"]
            assert decision["SupportReason"] == target["note"]
            assert decision["AmbiguityReason"] is None
        else:
            assert decision["SupportStatus"] == "unknown"
            assert decision["AmbiguityReason"]
        assert decision["RegistrationView"] == {"x86": "Registry32", "x64": "Registry64"}.get(bits, "Unknown")


def test_evidence_markdown_preserves_history_and_escapes_probe_values():
    powershell = shutil.which("powershell.exe")
    assert powershell
    evidence_path = str(EVIDENCE).replace("'", "''")
    script = f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
. '{evidence_path}'
$initial = Get-InitialEvidenceMarkdown
$legacy = "# Custom history" + [Environment]::NewLine + "## Pending combinations"
$normalized = ConvertTo-EvidenceMarkdown -ExistingText $legacy
$probe = [pscustomobject]@{{
    EvidenceLabel = 'a|b'
    ProbedAtUtc = '2026-10-02'
    SupportSummary = [pscustomobject]@{{
        DetectedHosts = @('Word x64'); SupportedHosts = @('Word x64')
        PlannedHosts = @(); MissingExpectedHosts = @(); AmbiguousHosts = @()
    }}
}}
[pscustomobject]@{{
    Initial = $initial
    Normalized = $normalized
    Row = Get-ProbeEvidenceMarkdownRow -ProbeResult $probe -ValidationStage 'probe only'
}} | ConvertTo-Json
"""
    completed = subprocess.run(
        [powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
        capture_output=True, text=True, encoding="utf-8",
    )
    assert completed.returncode == 0, completed.stderr
    result = json.loads(completed.stdout)
    assert result["Initial"].startswith("# Host Detection Matrix")
    assert result["Normalized"].startswith("# Custom history")
    assert "## Pending combinations" not in result["Normalized"]
    assert "## Pending Validation Matrix" in result["Normalized"]
    assert "| Validation Stage |" in result["Normalized"]
    assert result["Row"] == r"| a\|b | 2026-10-02 | probe only | Word x64 | Word x64 | (none) | (none) | (none) |"
