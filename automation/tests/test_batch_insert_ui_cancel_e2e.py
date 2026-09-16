from pathlib import Path

import pytest

from lib.e2e_tiers import ui_case_tier_marks
from lib.expectations import evaluate_batch_insert_ui_case
from lib.powershell import invoke_matrix_script
from lib.ui_image_fixtures import count_all_images, default_real_image_root, expected_ui_case_count


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _real_image_root() -> Path:
    root = default_real_image_root()
    if not root.is_dir():
        pytest.skip(f"real image root missing: {root}")
    return root


@pytest.mark.ui_integration
@pytest.mark.standard
def test_batch_insert_ui_cancel_progress():
    root = _real_image_root()
    case_id = "AC-UI-CANCEL"
    required = expected_ui_case_count(case_id, root)
    if count_all_images(root) < required:
        pytest.skip(f"need at least {required} real images for {case_id}")

    repo_root = _repo_root()
    script_path = repo_root / "automation" / "ps" / "Matrix.BatchInsertUI.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "ImageRoot": str(root),
            "CaseId": case_id,
            "Direct": "false",
        },
    )
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for UI E2E")

    assert result["exit_code"] == 0, result
    payload["expected_image_count"] = required
    evaluation = evaluate_batch_insert_ui_case(case_id, payload)
    assert evaluation["pass"] is True, evaluation
