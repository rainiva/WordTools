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
            "AC-N00-LIST-PROBE",
            marks=numbering_case_tier_marks("AC-N00-LIST-PROBE"),
            id="AC-N00-LIST-PROBE",
        ),
        pytest.param(
            "AC-N01",
            marks=numbering_case_tier_marks("AC-N01"),
            id="AC-N01",
        ),
        pytest.param(
            "AC-N03",
            marks=numbering_case_tier_marks("AC-N03"),
            id="AC-N03",
        ),
        pytest.param(
            "AC-N04",
            marks=numbering_case_tier_marks("AC-N04"),
            id="AC-N04",
        ),
    ],
)
def test_numbering_refresh_headless(case_id: str):
    repo_root = _repo_root()
    if case_id != "AC-N00-LIST-PROBE":
        _ensure_fixtures(repo_root)

    script_path = repo_root / "automation" / "ps" / "Matrix.NumberingRefresh.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": case_id,
            "Visible": "false",
        },
    )

    if result["exit_code"] != 0 and "Word is already running" in str(result.get("payload", {})):
        pytest.skip("Word is running; close Word before integration test")

    assert result["exit_code"] == 0, result["stderr"]
    evaluation = evaluate_numbering_refresh_case(case_id, result["payload"])
    assert evaluation["pass"] is True, evaluation
