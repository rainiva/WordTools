from pathlib import Path

import pytest

from lib.ribbon_aux_expectations import evaluate_ac_r01_logging, evaluate_ac_r02_about
from lib.powershell import invoke_matrix_script


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


@pytest.mark.ui_integration
@pytest.mark.standard
def test_ribbon_logging_ac_r01():
    repo_root = _repo_root()
    release_dll = repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"
    if not release_dll.exists():
        pytest.skip("Release build missing; run msbuild WordTools Release first")

    script_path = repo_root / "automation" / "ps" / "Matrix.RibbonAux.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-R01",
        },
    )
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for Ribbon E2E")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_ac_r01_logging(payload)
    assert evaluation["pass"] is True, evaluation


@pytest.mark.ui_integration
@pytest.mark.standard
def test_ribbon_about_ac_r02():
    repo_root = _repo_root()
    release_dll = repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"
    if not release_dll.exists():
        pytest.skip("Release build missing; run msbuild WordTools Release first")

    script_path = repo_root / "automation" / "ps" / "Matrix.RibbonAux.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-R02",
        },
    )
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for Ribbon E2E")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_ac_r02_about(payload)
    assert evaluation["pass"] is True, evaluation
