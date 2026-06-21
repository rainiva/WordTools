from pathlib import Path

import pytest

from lib.ribbon_aux_expectations import evaluate_ac_cfg01_config_echo
from lib.powershell import invoke_matrix_script
from lib.ui_image_fixtures import default_real_image_root, expected_ui_case_count


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _real_image_root() -> Path:
    root = default_real_image_root()
    if not root.is_dir():
        pytest.skip(f"real image root missing: {root}")
    return root


@pytest.mark.ui_integration
@pytest.mark.standard
def test_batch_insert_config_echo_ac_cfg01():
    repo_root = _repo_root()
    image_root = _real_image_root()
    if expected_ui_case_count("AC-CFG-01", image_root) <= 0:
        pytest.skip("need root images for AC-CFG-01")

    script_path = repo_root / "automation" / "ps" / "Matrix.BatchInsertUI.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "ImageRoot": str(image_root),
            "CaseId": "AC-CFG-01",
            "Direct": "true",
        },
    )
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for UI E2E")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_ac_cfg01_config_echo(payload)
    assert evaluation["pass"] is True, evaluation
