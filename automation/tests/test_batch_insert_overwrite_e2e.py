from pathlib import Path

import pytest

from lib.expectations import evaluate_batch_insert_case
from lib.powershell import invoke_matrix_script


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _ensure_fixtures(repo_root: Path) -> None:
    fixtures_script = repo_root / "automation" / "scripts" / "generate-fixtures.ps1"
    template = repo_root / "automation" / "assets" / "table-template.docx"
    if not template.exists():
        invoke_matrix_script(script_path=fixtures_script, parameters={})


@pytest.mark.integration
@pytest.mark.standard
def test_batch_insert_ac_f02_overwrite_warning():
    repo_root = _repo_root()
    _ensure_fixtures(repo_root)

    script_path = repo_root / "automation" / "ps" / "Matrix.BatchInsert.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-F02",
            "Visible": "false",
        },
    )

    if result["exit_code"] != 0 and "Word is already running" in str(result.get("payload", {})):
        pytest.skip("Word is running; close Word before integration test")

    assert result["exit_code"] == 0, result
    evaluation = evaluate_batch_insert_case("AC-F02", result["payload"])
    assert evaluation["pass"] is True, evaluation
