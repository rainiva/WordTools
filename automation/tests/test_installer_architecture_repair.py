"""Offline regressions for Word-only admission and package candidates."""
import json
import shutil
import subprocess
import os
import pytest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
PS = shutil.which("pwsh") or shutil.which("powershell.exe")


def run(script):
    result = subprocess.run([PS, "-NoProfile", "-NonInteractive", "-Command", script],
                            capture_output=True, text=True, encoding="utf-8")
    assert result.returncode == 0, result.stderr
    return json.loads(result.stdout)


def test_installer_runtime_has_no_wps_probe_or_compatibility_surface():
    paths = [ROOT / 'Installer.Core.ps1', ROOT / 'RegisterPlugin.ps1', ROOT / 'Setup.iss', ROOT / 'Installer.SupportMatrix.json']
    paths.extend((ROOT / 'installer').rglob('*.ps1'))
    for path in paths:
        source = path.read_text(encoding='utf-8-sig')
        assert 'wps' not in source.lower(), path.relative_to(ROOT)
        assert 'kingsoft' not in source.lower(), path.relative_to(ROOT)


def test_evidence_template_parses_and_preserves_markdown_stage_labels():
    result = run(f"""
$source=[IO.File]::ReadAllText('{ROOT}/installer/Evidence/EvidenceReport.ps1',[Text.Encoding]::UTF8)
$tokens=$null; $errors=$null
$null=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
$text=''; if ($errors.Count -eq 0) {{ . ([scriptblock]::Create($source)); $text=Get-InitialEvidenceMarkdown }}
[pscustomobject]@{{Errors=@($errors | ForEach-Object Message);Text=$text}} | ConvertTo-Json
""")
    assert result["Errors"] == []
    assert '`ui failed`' in result['Text']
    assert '`formal p0 passed`' in result['Text']


def test_product_admission_distinguishes_mechanical_preview_and_live():
    result = run(f"""
. '{ROOT}/installer/Registration/Registration.Metadata.ps1'
. '{ROOT}/installer/Registration/Registration.Plan.ps1'
. '{ROOT}/installer/Registration/Registration.Execution.ps1'
$p = New-WordToolsRegistrationPlan -Operation Register -Host Word -Bitness x86 -DllPath 'missing.dll'
$preview = Invoke-WordToolsRegistrationPlan -Plan $p -PreviewOnly
try {{ Invoke-WordToolsRegistrationPlan -Plan $p; $failure = 'accepted' }} catch {{ $failure = $_.Exception.Message }}
[pscustomobject]@{{ Admission=$preview.Admission; Failure=$failure }} | ConvertTo-Json -Depth 8
""")
    assert result["Admission"]["Allowed"] is False
    assert "Product support admission denied" in result["Failure"]




def test_live_wrappers_select_registration_and_cleanup_with_distinct_admission():
    """Execute the actual wrappers/selection policy, replacing every effect with a stub."""
    result = run(f"""
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$source=[IO.File]::ReadAllText('{ROOT}/Installer.Core.ps1',[Text.Encoding]::UTF8)
$tokens=$null; $errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
if ($errors.Count) {{ throw 'Core AST parse failed' }}
foreach ($f in $ast.FindAll({{param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst]}},$false)) {{
    . ([scriptblock]::Create($f.Extent.Text))
}}
. '{ROOT}/installer/Registration/Registration.Metadata.ps1'
. '{ROOT}/installer/Decision/HostSupportDecision.ps1'
$matrix=Get-Content -LiteralPath '{ROOT}/Installer.SupportMatrix.json' -Encoding UTF8 -Raw | ConvertFrom-Json
function Get-SupportMatrix {{ return $matrix }}
function Get-EffectiveDllPath {{ return 'synthetic.dll' }}
function Test-Path {{ return $true }}
function Write-LiveProgress {{}}
function Assert-LiveExecutionAdministrator {{}}
function Save-InstallerState {{}}
function Clear-InstallerState {{}}
function Get-LiveEligibleHostsFromInstallerState {{ throw 'Detected cleanup incorrectly fell back to installer state' }}
function Register-WordHost {{ param($HostTarget,$DllPath,$RunNgen) return $HostTarget.HostBitness }}
function Unregister-WordHost {{ param($HostTarget,$DllPath) return $HostTarget.HostBitness }}
$Architecture='Auto'; $RequestedHost='Word'; $Configuration='Release'; $DllPathOverride=''; $RunNgen=$false
$rows=@(foreach ($bits in @('x86','x64')) {{
    $decision=Get-SupportDecision -SupportMatrix $matrix -HostName Word -HostBitness $bits
    $target=[pscustomobject]@{{HostName='Word';HostBitness=$bits;SupportStatus=$decision.SupportStatus;ValidationStage=$decision.ValidationStage;ActivationRoute=$decision.ActivationRoute}}
    $probe=[pscustomobject]@{{Hosts=@($target)}}
    try {{ $register=Invoke-LiveRegisterExecution -ProbeResult $probe; $registration=@($register.Targets); $failure=$null }} catch {{ $registration=@(); $failure=$_.Exception.Message }}
    $cleanup=Invoke-LiveUnregisterExecution -ProbeResult $probe
    [pscustomobject]@{{Bitness=$bits;Register=$registration;Failure=$failure;Cleanup=@($cleanup.Targets)}}
}})
ConvertTo-Json -InputObject $rows -Depth 5
""")
    assert result[0]['Register'] == []
    assert 'No live-registration-eligible host' in result[0]['Failure']
    assert result[0]['Cleanup'] == ['x86']
    assert result[1]['Register'] == ['x64']
    assert result[1]['Failure'] is None
    assert result[1]['Cleanup'] == ['x64']


def test_packaging_gate_rejects_missing_candidate_before_compiler():
    result = run(f"""
. '{ROOT}/installer/Packaging/CandidateGate.ps1'
try {{ Test-WordToolsPackageCandidate -RepoRoot '{ROOT}' -DllPath '{ROOT}/reports/architecture-audit-20261007/nonexistent-candidate.dll'; 'accepted' | ConvertTo-Json }}
catch {{ $_.Exception.Message | ConvertTo-Json }}
""")
    assert "candidate DLL" in result


@pytest.mark.parametrize("host,bits,allowed", [("Word", "x64", True), ("Word", "x86", False)])
def test_preview_reports_product_admission_and_keeps_legacy_removal(host, bits, allowed):
    result = run(f"""
. '{ROOT}/installer/Registration/Registration.Metadata.ps1'
. '{ROOT}/installer/Registration/Registration.Plan.ps1'
. '{ROOT}/installer/Registration/Registration.Execution.ps1'
$register = New-WordToolsRegistrationPlan -Operation Register -Host '{host}' -Bitness '{bits}' -DllPath 'missing.dll'
$remove = New-WordToolsRegistrationPlan -Operation Unregister -Host '{host}' -Bitness '{bits}' -DllPath 'missing.dll'
[pscustomobject]@{{Register=(Invoke-WordToolsRegistrationPlan -Plan $register -PreviewOnly).Admission.Allowed; Remove=(Invoke-WordToolsRegistrationPlan -Plan $remove -PreviewOnly).Admission.Allowed}} | ConvertTo-Json
""")
    assert result == {"Register": allowed, "Remove": True}


def test_executor_rejects_caller_substituted_registry_before_io():
    result = run(f"""
. '{ROOT}/installer/Registration/Registration.Metadata.ps1'
. '{ROOT}/installer/Registration/Registration.Plan.ps1'
. '{ROOT}/installer/Registration/Registration.Execution.ps1'
$plan = New-WordToolsRegistrationPlan -Operation Register -Host Word -Bitness x64 -DllPath 'missing.dll'
$plan.RegistryPath = 'HKCU:/arbitrary'
try {{ Invoke-WordToolsRegistrationPlan -Plan $plan -PreviewOnly; 'accepted' | ConvertTo-Json }} catch {{ $_.Exception.Message | ConvertTo-Json }}
""")
    assert "Noncanonical" in result


def test_core_legacy_unregistration_preview_is_not_blocked_by_product_support():
    result = run(f"""
$source = [IO.File]::ReadAllText('{ROOT}/Installer.Core.ps1', [Text.Encoding]::UTF8)
$tokens=$null; $errors=$null
$ast=[Management.Automation.Language.Parser]::ParseInput($source,[ref]$tokens,[ref]$errors)
foreach ($f in $ast.FindAll({{param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst]}},$false)) {{ . ([scriptblock]::Create($f.Extent.Text)) }}
. '{ROOT}/installer/Registration/Registration.Metadata.ps1'
. '{ROOT}/installer/Registration/Registration.Plan.ps1'
. '{ROOT}/installer/Registration/Registration.Execution.ps1'
. '{ROOT}/installer/Decision/HostSupportDecision.ps1'
$word=[pscustomobject]@{{HostName='Word';HostBitness='x86';SupportStatus='planned'}}
[pscustomobject]@{{Word=(Unregister-WordHost -HostTarget $word -PreviewOnly).HostRuleSummary.LiveExecutionAllowed}} | ConvertTo-Json
""")
    assert result == {"Word": True}






@pytest.fixture
def candidate_repo(tmp_path):
    """New ASCII fixture sources have explicit bytes; no user source is rewritten."""
    files = {
        "version.json": '{"version":"1.5.0"}',
        "WordTools/Properties/AssemblyInfo.cs": '[assembly: AssemblyVersion("1.5.0.0")]\n[assembly: AssemblyFileVersion("1.5.0.0")]',
        "WordTools/WordTools.csproj": '<ApplicationVersion>1.5.0.0</ApplicationVersion>',
        "Setup.iss": '#define MyAppVersion "1.5.0"',
    }
    for relative, content in files.items():
        path = tmp_path / relative
        assert not path.exists()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content.encode("ascii"))
    return tmp_path


def build_candidate(root, version="1.5.0.0", architecture="x64"):
    source = root / "Candidate.cs"
    assert not source.exists()
    source.write_bytes((f'using System.Reflection; [assembly:AssemblyVersion("{version}")] [assembly:AssemblyFileVersion("{version}")] public class Candidate {{}}').encode("ascii"))
    compiler = Path(os.environ["SystemRoot"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
    result = subprocess.run([str(compiler), "/nologo", "/target:library", f"/platform:{architecture}", f"/out:{root / 'WordTools.dll'}", str(source)], capture_output=True)
    assert result.returncode == 0, result.stdout.decode("ascii", errors="replace")
    return root / "WordTools.dll"


@pytest.mark.parametrize("variant", ["valid", "stale_version", "wrong_architecture", "hash_changed", "projection_changed"])
def test_candidate_gate_checks_actual_binary_and_projections(candidate_repo, variant):
    dll = build_candidate(candidate_repo, version="1.4.0.0" if variant == "stale_version" else "1.5.0.0", architecture="x86" if variant == "wrong_architecture" else "x64")
    if variant == "projection_changed":
        # This is a synthetic ASCII fixture created above, never a repository source.
        (candidate_repo / "Setup.iss").write_bytes(b'#define MyAppVersion "1.4.0"')
    expected = " -ExpectedHash 'bad-hash'" if variant == "hash_changed" else ""
    result = run(f"""
. '{ROOT}/installer/Packaging/CandidateGate.ps1'
try {{ Test-WordToolsPackageCandidate -RepoRoot '{candidate_repo}' -DllPath '{dll}'{expected} | ConvertTo-Json }} catch {{ [pscustomobject]@{{Error=$_.Exception.Message}} | ConvertTo-Json }}
""")
    if variant == "valid":
        assert result["Architecture"] == "x64"
        assert len(result["Sha256"]) == 64
    else:
        assert "Error" in result
        assert {"stale_version": "version or identity", "wrong_architecture": "target x64", "hash_changed": "hash changed", "projection_changed": "projection mismatch"}[variant] in result["Error"]


@pytest.mark.parametrize("override,expected", [("1.5.0", "EXPECTED_PREPROCESS_STOP"), ("9.9.9", "External MyAppVersion disagrees")])
def test_iscc_external_version_cannot_override_projection(candidate_repo, override, expected):
    dll = build_candidate(candidate_repo)
    release = candidate_repo / "WordTools/bin/Release"
    release.mkdir(parents=True)
    shutil.copyfile(dll, release / "WordTools.dll")
    # Explicit UTF-8 bytes preserve the source header. The unconditional error proves the
    # parser reached the end of the gates and prevents any installer compilation/output.
    header = (ROOT / "Setup.iss").read_text(encoding="utf-8-sig").split("[Setup]", 1)[0]
    # The synthetic DLL and version projections must agree even after a product version bump.
    product_version = json.loads((ROOT / "version.json").read_text(encoding="utf-8-sig"))["version"]
    fixture_version = json.loads((candidate_repo / "version.json").read_text(encoding="utf-8-sig"))["version"]
    header = header.replace(f'#define MyAppVersion "{product_version}"', f'#define MyAppVersion "{fixture_version}"')
    fixture = candidate_repo / "HeaderOnly.iss"
    assert not fixture.exists()
    fixture.write_bytes((header + "\n#error EXPECTED_PREPROCESS_STOP\n").encode("utf-8-sig"))
    compiler = Path("D:/Apps/Inno Setup 6/ISCC.exe")
    if not compiler.exists():
        pytest.skip("ISCC unavailable for preprocessor-only negative regression")
    result = subprocess.run([str(compiler), f"/DMyAppVersion={override}", str(fixture)], capture_output=True)
    assert result.returncode != 0
    assert expected.encode("ascii") in result.stderr + result.stdout


@pytest.mark.parametrize('failure', ['none', 'rebuild', 'drift'])
def test_packaging_entry_rebuilds_before_candidate_and_compiler(tmp_path, failure):
    """Run the unchanged entry point in a synthetic root with all tools replaced."""
    entry = tmp_path / 'build-installer.ps1'
    assert not entry.exists()
    entry.write_bytes((ROOT / 'build-installer.ps1').read_bytes())
    module = tmp_path / 'installer/Packaging/CandidateGate.ps1'
    module.parent.mkdir(parents=True)
    assert not module.exists()
    module.write_bytes(b'''function Invoke-WordToolsReleaseRebuild { $global:events.Add('rebuild'); if ($global:failure -eq 'rebuild') { throw 'rebuild blocked' }; return 'before' }
function Get-WordToolsBuildInputFingerprint { if ($global:failure -eq 'drift') { return 'after' }; return 'before' }
function Test-WordToolsPackageCandidate { $global:events.Add('candidate'); return [pscustomobject]@{Version='1.5.0';Sha256='synthetic'} }
''')
    result = run(f"""
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$global:events=[Collections.Generic.List[string]]::new(); $global:failure='{failure}'; $global:setups=@()
function Test-Path {{ return $false }}
function Get-Command {{ return [pscustomobject]@{{Source='Fake-Iscc'}} }}
function Fake-Iscc {{ $global:events.Add('compiler'); $global:setups+=@($args)[-1]; $global:LASTEXITCODE=0 }}
function Write-Host {{}}
Set-Location -LiteralPath '{ROOT}/automation'
try {{ & '{entry}'; $errorText=$null }} catch {{ $errorText=$_.Exception.Message }}
[pscustomobject]@{{Events=@($global:events.ToArray());Error=$errorText;Setups=$global:setups}} | ConvertTo-Json
""")
    if failure == 'none':
        assert result['Events'] == ['rebuild', 'candidate', 'candidate', 'compiler', 'candidate', 'compiler']
        assert result['Error'] is None
        assert result['Setups'] == [str(tmp_path / 'Setup.iss')] * 2
    elif failure == 'rebuild':
        assert result['Events'] == ['rebuild']
        assert 'rebuild blocked' in result['Error']
    else:
        assert result['Events'] == ['rebuild', 'candidate']
        assert 'inputs changed' in result['Error']


@pytest.mark.parametrize('mode', ['success', 'failed', 'drift', 'missing'])
def test_release_rebuild_checks_tool_exit_and_source_drift(candidate_repo, mode):
    source = candidate_repo / 'WordTools/Current.cs'
    assert not source.exists()
    source.write_bytes(b'class Current {}')
    result = run(f"""
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
. '{ROOT}/installer/Packaging/CandidateGate.ps1'
$global:arguments=@(); $global:mode='{mode}'
function Out-Host {{ process {{ $global:buildLog=$_ }} }}
function Find-WordToolsMSBuild {{ if ($global:mode -eq 'missing') {{ throw 'MSBuild unavailable' }}; return 'Fake-MSBuild' }}
function Fake-MSBuild {{
    $global:arguments=@($args)
    'Synthetic build log'
    if ($global:mode -eq 'drift') {{ [IO.File]::WriteAllBytes('{source}',[Text.Encoding]::ASCII.GetBytes('class Changed {{}}')) }}
    $global:LASTEXITCODE=if ($global:mode -eq 'failed') {{ 1 }} else {{ 0 }}
}}
try {{ $receipt=Invoke-WordToolsReleaseRebuild -RepoRoot '{candidate_repo}'; $errorText=$null }} catch {{ $errorText=$_.Exception.Message }}
[pscustomobject]@{{Arguments=$global:arguments;Error=$errorText;ReceiptIsString=($receipt -is [string]);BuildLog=$global:buildLog}} | ConvertTo-Json
""")
    if mode == 'success':
        assert result['Error'] is None
        assert result['ReceiptIsString'] is True
        assert result['BuildLog'] == 'Synthetic build log'
        assert '/t:Rebuild' in result['Arguments']
        assert '/p:Configuration=Release' in result['Arguments']
        assert '/p:RegisterForComInterop=false' in result['Arguments']
    else:
        assert {'failed': 'rebuild failed', 'drift': 'inputs changed', 'missing': 'MSBuild unavailable'}[mode] in result['Error']
