from pathlib import Path

import pytest

from lib.numbering_expectations import evaluate_com_numbering_refresh_case
from lib.powershell import invoke_matrix_script


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


@pytest.mark.integration
@pytest.mark.standard
def test_numbering_refresh_ac_com_n01_automation():
    repo_root = _repo_root()
    release_dll = repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"
    if not release_dll.exists():
        pytest.skip("Release build missing; run msbuild WordTools.sln /p:Configuration=Release")

    script_path = repo_root / "automation" / "ps" / "Matrix.NumberingRefresh.ps1"
    fixtures_script = repo_root / "automation" / "scripts" / "generate-fixtures.ps1"
    template = repo_root / "automation" / "assets" / "table-template.docx"
    if not template.exists():
        invoke_matrix_script(script_path=fixtures_script, parameters={})

    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-COM-N01",
            "Visible": "true",
        },
    )

    payload = result.get("payload") or {}
    blob = str(payload)

    if result["exit_code"] != 0 and "Word is already running" in blob:
        pytest.skip("Word is running; close Word before integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in blob.lower():
        pytest.skip("WordTools add-in not registered for COM numbering E2E")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_com_numbering_refresh_case("AC-COM-N01", payload)
    assert evaluation["pass"] is True, evaluation
