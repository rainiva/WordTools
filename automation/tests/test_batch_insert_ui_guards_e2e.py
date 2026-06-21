from pathlib import Path

import pytest

from lib.e2e_tiers import ui_case_tier_marks
from lib.expectations import evaluate_batch_insert_ui_case
from lib.powershell import invoke_matrix_script
from lib.ui_image_fixtures import default_real_image_root, single_image_path


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _real_image_root() -> Path:
    root = default_real_image_root()
    if not root.is_dir():
        pytest.skip(f"real image root missing: {root}")
    return root


def _run_ui_guard(case_id: str, image_root: Path) -> dict:
    repo_root = _repo_root()
    script_path = repo_root / "automation" / "ps" / "Matrix.BatchInsertUI.ps1"
    return invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "ImageRoot": str(image_root),
            "CaseId": case_id,
            "Direct": "false",
        },
    )


@pytest.mark.ui_integration
@pytest.mark.parametrize(
    "case_id",
    [
        pytest.param(
            case_id,
            marks=ui_case_tier_marks(case_id),
            id=case_id,
        )
        for case_id in ("AC-UI-B01", "AC-UI-B02")
    ],
)
def test_batch_insert_ui_guard_dialog(case_id: str):
    root = _real_image_root()
    try:
        single_image_path(root)
    except ValueError:
        pytest.skip("need at least 1 real image for UI guard case")

    result = _run_ui_guard(case_id, root)
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for UI E2E")

    assert result["exit_code"] == 0, result
    payload["expected_image_count"] = 0
    payload["expect_zero_images"] = True
    evaluation = evaluate_batch_insert_ui_case(case_id, payload)
    assert evaluation["pass"] is True, evaluation
