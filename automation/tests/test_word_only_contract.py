from pathlib import Path
import json

from lib.config import validate_matrix_config
from lib.register_core import parse_register_core_result


def test_removed_hosts_are_rejected_even_when_disabled():
    config = {"hosts": {"word": {"enabled": True, "expected_bitness": "64"}, "wps": {"enabled": False}}}
    assert validate_matrix_config(config)


def test_removed_host_requests_are_rejected():
    config = {"hosts": {"word": {"enabled": True, "expected_bitness": "64"}},
              "registration_cases": [{"requested_host": "Both"}]}
    assert validate_matrix_config(config)


def test_preview_summary_cannot_invent_an_admitted_target():
    result = parse_register_core_result({"RegisterPlan": {"RegisterPreviewSummary": {"PreviewableTargetCount": 1}}}, execution_intent="PreviewOnly")
    assert result["pass"] is False
    assert result["word_register_success"] is False


def test_live_requires_registry_and_regasm_success():
    result = parse_register_core_result({"RegisterExecution": {"Targets": [{"HostName": "Word", "RegAsmResult": {"ExitCode": 0}, "RegistryResult": {"ValuesWritten": []}}]}}, execution_intent="Live")
    assert result["pass"] is False


def test_active_automation_has_no_removed_host_probes():
    root = Path(__file__).resolve().parents[1]
    for folder in ("ps", "lib"):
        for path in (root / folder).glob("*"):
            if path.suffix in {".ps1", ".py"}:
                text = path.read_text(encoding="utf-8-sig").lower()
                assert "wps" not in text, str(path)
                assert "kingsoft" not in text, str(path)


def test_current_catalog_and_guides_describe_only_word():
    repo = Path(__file__).resolve().parents[2]
    paths = ['automation/README.md', 'automation/docs/VM-LIVE-RUNBOOK.md',
             'automation/cases/registration_cases.json', 'RegisterPlugin.bat', 'INSTALLATION.md']
    for relative in paths:
        text = (repo / relative).read_text(encoding='utf-8-sig').lower()
        assert 'wps' not in text, relative
        assert 'kingsoft' not in text, relative
    cases = json.loads((repo / 'automation/cases/registration_cases.json').read_text(encoding='utf-8-sig'))['cases']
    word32 = next(case for case in cases if case['case_id'] == 'REG-010')
    assert '拒绝注册' in word32['case_name']
