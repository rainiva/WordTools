from pathlib import Path

import pytest

from lib.e2e_tiers import numbering_case_tier_marks
from lib.numbering_expectations import evaluate_numbering_refresh_case
from lib.powershell import invoke_matrix_script


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _ensure_fixtures(repo_root: Path) -> None:
    fixtures_script = repo_root / "automation" / "scripts" / "generate-fixtures.ps1"
    template = repo_root / "automation" / "assets" / "table-template.docx"
    if not template.exists():
        invoke_matrix_script(script_path=fixtures_script, parameters={})


@pytest.mark.integration
@pytest.mark.parametrize(
    "case_id",
    [
        pytest.param(
            "AC-N01",
            marks=numbering_case_tier_marks("AC-N01"),
            id="AC-N01",
        )
    ],
)
def test_numbering_refresh_ac_n01_headless(case_id: str):
    repo_root = _repo_root()
    _ensure_fixtures(repo_root)

    script_path = repo_root / "automation" / "ps" / "Matrix.NumberingRefresh.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": "AC-N01",
            "Visible": "false",
        },
    )

    if result["exit_code"] != 0 and "Word is already running" in str(result.get("payload", {})):
        pytest.skip("Word is running; close Word before integration test")

    assert result["exit_code"] == 0, result["stderr"]
    evaluation = evaluate_numbering_refresh_case("AC-N01", result["payload"])
    assert evaluation["pass"] is True, evaluation
