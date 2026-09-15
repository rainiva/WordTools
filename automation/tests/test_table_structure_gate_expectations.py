"""Expectations for the real-Word table-structure gate summary.

The gate artifact is ``reports/table-structure-gate-summary.json`` written by
``automation/ps/Invoke-TableStructureGate.ps1``. When it is missing, the fixture-driven tests skip
with the command needed to produce it; the synthetic tests always run because they build their own
summary in memory.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from lib.table_structure_gate_expectations import (
    CASE_FIELDS,
    EXIT_CODE_COLUMN_EXPANSION_NOT_VALIDATED,
    EXIT_CODE_CONTINUATION_NOT_VALIDATED,
    REQUIRED_CASE_IDS,
    SUMMARY_FIELDS,
    evaluate_gate_summary,
)

REPO_ROOT = Path(__file__).resolve().parents[2]
REPORTS_DIR = REPO_ROOT / "reports"


def load_fixture(name: str) -> dict:
    """Load a JSON artifact from the repository ``reports/`` directory.

    Follows this repo's pytest idiom (``Path(__file__).resolve().parents[2]`` plus an explicit
    UTF-8 read) and skips with the producing command when the artifact does not exist yet.
    """
    path = REPORTS_DIR / name
    if not path.is_file():
        pytest.skip(
            "missing gate artifact "
            f"{path}; produce it with: automation/ps/Invoke-TableStructureGate.ps1"
        )
    return json.loads(path.read_text(encoding="utf-8"))


def test_gate_requires_all_cases_and_continuation_recovery():
    required = {"TSG-01", "TSG-02", "TSG-03", "TSG-04", "TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09"}
    summary = load_fixture("table-structure-gate-summary.json")
    assert {case["case_id"] for case in summary["cases"]} == required
    assert summary["continuation_recovery_validated"] is True
    assert summary["exit_code"] in {0, 10}
    assert all(case["rollback_verified"] for case in summary["cases"] if case["case_id"] in {"TSG-06", "TSG-07"})
    if summary["auto_column_expansion_validated"]:
        assert summary["exit_code"] == 0
        assert next(case for case in summary["cases"] if case["case_id"] == "TSG-02")["rollback_verified"] is True
    else:
        assert summary["exit_code"] == 10


def _synthetic_summary(**overrides) -> dict:
    """A fully validated gate summary; overrides select the downgrade under test."""
    cases = []
    for case_id in REQUIRED_CASE_IDS:
        cases.append(
            {
                "case_id": case_id,
                "status": "PASS",
                "before": {"row_count": 4},
                "after": {"row_count": 4},
                "rollback_verified": case_id in {"TSG-02", "TSG-06", "TSG-07"},
                "word_version": "16.0",
                "git_commit": "synthetic",
                "error": None,
            }
        )

    summary = {
        "cases": cases,
        "auto_column_expansion_validated": True,
        "continuation_recovery_validated": True,
        "exit_code": 0,
        "report_directory": str(REPORTS_DIR),
        "word_version": "16.0",
        "git_commit": "synthetic",
    }
    summary.update(overrides)
    return summary


def test_continuation_recovery_failure_is_judged_a_blocker():
    summary = _synthetic_summary(
        continuation_recovery_validated=False,
        exit_code=EXIT_CODE_CONTINUATION_NOT_VALIDATED,
    )
    judgement = evaluate_gate_summary(summary)

    assert judgement["blocker"] is True
    assert judgement["continuation_recovery_failure"] is True
    assert judgement["strict_column_match_downgrade"] is False
    assert judgement["exit_code_consistent"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_CONTINUATION_NOT_VALIDATED
    assert any("continuation recovery" in blocker for blocker in judgement["blockers"])


def test_strict_column_match_downgrade_is_not_a_continuation_recovery_failure():
    summary = _synthetic_summary(
        auto_column_expansion_validated=False,
        exit_code=EXIT_CODE_COLUMN_EXPANSION_NOT_VALIDATED,
    )
    judgement = evaluate_gate_summary(summary)

    assert judgement["blocker"] is False
    assert judgement["blockers"] == []
    assert judgement["continuation_recovery_failure"] is False
    assert judgement["strict_column_match_downgrade"] is True
    assert judgement["exit_code_consistent"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_COLUMN_EXPANSION_NOT_VALIDATED
    assert any("strict-column-match" in note for note in judgement["notes"])


def test_exit_code_must_match_the_declared_capabilities():
    inconsistent = _synthetic_summary(
        continuation_recovery_validated=False,
        exit_code=0,
    )
    judgement = evaluate_gate_summary(inconsistent)

    assert judgement["exit_code_consistent"] is False
    assert judgement["blocker"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_CONTINUATION_NOT_VALIDATED


@pytest.mark.parametrize("case_id", ["TSG-02", "TSG-06", "TSG-07"])
def test_missing_rollback_evidence_is_a_blocker(case_id):
    summary = _synthetic_summary()
    for case in summary["cases"]:
        if case["case_id"] == case_id:
            case["rollback_verified"] = False

    judgement = evaluate_gate_summary(summary)

    assert judgement["cases_missing_rollback"] == [case_id]
    assert judgement["blocker"] is True


def test_rollback_requirement_for_tsg_02_only_applies_when_column_expansion_is_validated():
    summary = _synthetic_summary(auto_column_expansion_validated=False, exit_code=10)
    for case in summary["cases"]:
        if case["case_id"] == "TSG-02":
            case["rollback_verified"] = False

    judgement = evaluate_gate_summary(summary)

    # TSG-02 belongs to the not-validated column-expansion group here, so its rollback evidence is
    # not part of the continuation contract; TSG-06/TSG-07 still are.
    assert judgement["cases_missing_rollback"] == []
    assert judgement["blocker"] is False


def test_synthetic_summary_exposes_the_contracted_fields():
    summary = _synthetic_summary()

    assert set(summary) == set(SUMMARY_FIELDS)
    for case in summary["cases"]:
        assert set(case) == set(CASE_FIELDS)


def test_gate_summary_cases_expose_exactly_the_contracted_fields():
    summary = load_fixture("table-structure-gate-summary.json")

    assert set(SUMMARY_FIELDS) <= set(summary)
    assert [case["case_id"] for case in summary["cases"]] == list(REQUIRED_CASE_IDS)
    for case in summary["cases"]:
        assert set(case) == set(CASE_FIELDS)
        assert case["status"] in {"PASS", "FAIL", "BLOCKED"}
        assert case["word_version"]
        assert case["git_commit"]


def test_real_gate_summary_is_consistent_with_its_capabilities():
    summary = load_fixture("table-structure-gate-summary.json")
    judgement = evaluate_gate_summary(summary)

    assert judgement["exit_code_consistent"] is True
    assert judgement["blocker"] is False
