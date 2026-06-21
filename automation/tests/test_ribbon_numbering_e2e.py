from pathlib import Path

import pytest

from lib.numbering_expectations import evaluate_ribbon_numbering_refresh_case
from lib.powershell import invoke_matrix_script


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


@pytest.mark.ui_integration
@pytest.mark.standard
def test_ribbon_numbering_refresh_ac_ribbon_n01():
    repo_root = _repo_root()
    release_dll = repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"
    if not release_dll.exists():
        pytest.skip("Release build missing; run msbuild WordTools.sln /p:Configuration=Release")

    script_path = repo_root / "automation" / "ps" / "Matrix.RibbonNumberingRefresh.ps1"
    if not script_path.exists():
        pytest.fail("Matrix.RibbonNumberingRefresh.ps1 missing")

    fixtures_script = repo_root / "automation" / "scripts" / "generate-fixtures.ps1"
    template = repo_root / "automation" / "assets" / "table-template.docx"
    if not template.exists():
        invoke_matrix_script(script_path=fixtures_script, parameters={})

    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-RIBBON-N01",
            "Visible": "true",
        },
    )

    payload = result.get("payload") or {}
    blob = str(payload)

    if result["exit_code"] != 0 and "Word is already running" in blob:
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in blob.lower():
        pytest.skip("WordTools add-in not registered for Ribbon numbering E2E")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_ribbon_numbering_refresh_case("AC-RIBBON-N01", payload)
    assert evaluation["pass"] is True, evaluation
