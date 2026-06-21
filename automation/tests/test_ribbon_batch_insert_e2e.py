from pathlib import Path

import pytest

from lib.ribbon_expectations import evaluate_ribbon_batch_insert_case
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
def test_ribbon_batch_insert_ac_ribbon_b03():
    repo_root = _repo_root()
    image_root = _real_image_root()
    if expected_ui_case_count("AC-UI-B03", image_root) < 4:
        pytest.skip("need at least 4 real images for AC-RIBBON-B03")

    release_dll = repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"
    if not release_dll.exists():
        pytest.skip("Release build missing; run msbuild WordTools.sln /p:Configuration=Release")

    script_path = repo_root / "automation" / "ps" / "Matrix.RibbonBatchInsert.ps1"
    if not script_path.exists():
        pytest.fail("Matrix.RibbonBatchInsert.ps1 missing")

    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-RIBBON-B03",
            "ImageRoot": str(image_root),
        },
    )

    payload = result.get("payload") or {}
    blob = str(payload)

    if result["exit_code"] != 0 and "Word is already running" in blob:
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in blob.lower():
        pytest.skip("WordTools add-in not registered for Ribbon UI E2E")

    assert result["exit_code"] == 0, result
    payload["expected_image_count"] = 4
    evaluation = evaluate_ribbon_batch_insert_case("AC-RIBBON-B03", payload)
    assert evaluation["pass"] is True, evaluation
