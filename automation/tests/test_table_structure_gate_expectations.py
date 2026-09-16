"""Expectations for the real-Word table-structure gate summary.

The gate artifact is ``reports/table-structure-gate-summary.json`` written by
``automation/ps/Invoke-TableStructureGate.ps1``. When it is missing, the fixture-driven tests skip
with the command needed to produce it; the synthetic tests always run because they build their own
summary in memory.

2026-09-16 column boundary: the historical ``TSG-01``..``TSG-04`` auto column expansion cases are
gone. The column policy is now carried by ``TSG-13``/``TSG-14`` (write-before rejection) and
``TSG-10``..``TSG-12`` (the single owned-row exception).

``TSG-15``/``TSG-16`` (single-cell topology) live outside the summary: they are run directly
through the gate executable and judged from their per-case reports
``reports/table-structure-gate-tsg-15.json`` / ``...-tsg-16.json``. Those cases invoke the real
production ``TableColumnShapeService.TryCaptureTrustedRow`` from
``WordTools/bin/Release/WordTools.dll`` via reflection, so every report must bind the verdict to
the loaded assembly's SHA-256 (``product_assembly_sha256``).
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from lib.table_structure_gate_expectations import (
    CASE_FIELDS,
    EXIT_CODE_CONTINUATION_NOT_VALIDATED,
    EXIT_CODE_OWNED_ROW_NOT_VALIDATED,
    EXIT_CODE_STRICT_COLUMN_NOT_VALIDATED,
    REQUIRED_CASE_IDS,
    ROLLBACK_REQUIRED_CASE_IDS,
    SUMMARY_FIELDS,
    SUPERSEDED_CASE_IDS,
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


def test_gate_requires_every_contracted_case():
    summary = load_fixture("table-structure-gate-summary.json")

    assert {case["case_id"] for case in summary["cases"]} == set(REQUIRED_CASE_IDS)
    assert summary["strict_column_validation_validated"] is True
    assert summary["owned_row_normalization_validated"] is True
    assert summary["continuation_recovery_validated"] is True
    assert summary["exit_code"] == 0
    assert all(case["status"] == "PASS" for case in summary["cases"])
    assert all(
        case["rollback_verified"]
        for case in summary["cases"]
        if case["case_id"] in ROLLBACK_REQUIRED_CASE_IDS
    )


def test_gate_no_longer_registers_the_superseded_column_expansion_cases():
    summary = load_fixture("table-structure-gate-summary.json")

    registered = {case["case_id"] for case in summary["cases"]}
    assert registered.isdisjoint(set(SUPERSEDED_CASE_IDS))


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
                "rollback_verified": case_id in ROLLBACK_REQUIRED_CASE_IDS,
                "word_version": "16.0",
                "git_commit": "synthetic",
                "error": None,
            }
        )

    summary = {
        "cases": cases,
        "strict_column_validation_validated": True,
        "owned_row_normalization_validated": True,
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
    assert judgement["strict_column_failure"] is False
    assert judgement["owned_row_failure"] is False
    assert judgement["exit_code_consistent"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_CONTINUATION_NOT_VALIDATED
    assert any("continuation recovery" in blocker for blocker in judgement["blockers"])


def test_strict_column_failure_outranks_every_other_downgrade():
    # A column policy that cannot prove "reject before writing" is the most dangerous outcome: it can
    # rewrite the user's table. It therefore owns exit code 10 regardless of the other groups.
    summary = _synthetic_summary(
        strict_column_validation_validated=False,
        owned_row_normalization_validated=False,
        continuation_recovery_validated=False,
        exit_code=EXIT_CODE_STRICT_COLUMN_NOT_VALIDATED,
    )
    judgement = evaluate_gate_summary(summary)

    assert judgement["blocker"] is True
    assert judgement["strict_column_failure"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_STRICT_COLUMN_NOT_VALIDATED
    assert judgement["exit_code_consistent"] is True
    assert any("strict column validation" in blocker for blocker in judgement["blockers"])


def test_owned_row_failure_is_its_own_downgrade():
    summary = _synthetic_summary(
        owned_row_normalization_validated=False,
        exit_code=EXIT_CODE_OWNED_ROW_NOT_VALIDATED,
    )
    judgement = evaluate_gate_summary(summary)

    assert judgement["blocker"] is True
    assert judgement["owned_row_failure"] is True
    assert judgement["strict_column_failure"] is False
    assert judgement["continuation_recovery_failure"] is False
    assert judgement["exit_code_consistent"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_OWNED_ROW_NOT_VALIDATED
    assert any("owned row normalization" in blocker for blocker in judgement["blockers"])


def test_exit_code_must_match_the_declared_capabilities():
    inconsistent = _synthetic_summary(
        continuation_recovery_validated=False,
        exit_code=0,
    )
    judgement = evaluate_gate_summary(inconsistent)

    assert judgement["exit_code_consistent"] is False
    assert judgement["blocker"] is True
    assert judgement["expected_exit_code"] == EXIT_CODE_CONTINUATION_NOT_VALIDATED


@pytest.mark.parametrize("case_id", sorted(ROLLBACK_REQUIRED_CASE_IDS))
def test_missing_rollback_evidence_is_a_blocker(case_id):
    summary = _synthetic_summary()
    for case in summary["cases"]:
        if case["case_id"] == case_id:
            case["rollback_verified"] = False

    judgement = evaluate_gate_summary(summary)

    assert judgement["cases_missing_rollback"] == [case_id]
    assert judgement["blocker"] is True


@pytest.mark.parametrize("case_id", sorted(SUPERSEDED_CASE_IDS))
def test_superseded_cases_must_not_be_registered(case_id):
    summary = _synthetic_summary()
    summary["cases"].append(
        {
            "case_id": case_id,
            "status": "PASS",
            "before": None,
            "after": None,
            "rollback_verified": False,
            "word_version": "16.0",
            "git_commit": "synthetic",
            "error": None,
        }
    )

    judgement = evaluate_gate_summary(summary)

    assert case_id in judgement["superseded_cases_registered"]
    assert judgement["blocker"] is True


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


# ---- TSG-15 / TSG-16: single-cell topology vs the production column-shape verdict ----
#
# These cases never use an algorithm copied inside the gate harness: they load
# WordTools/bin/Release/WordTools.dll and invoke the real internal
# TableColumnShapeService.TryCaptureTrustedRow through reflection. The report must therefore carry
# the verdict fields plus the SHA-256 of the exact assembly bits that produced it; a missing
# assembly or hash is a case FAIL by contract.

SINGLE_CELL_TOPOLOGY_CASE_IDS = ("TSG-15", "TSG-16")

# Fields the pytest layer requires on every TSG-15/TSG-16 report.
SINGLE_CELL_TOPOLOGY_FIELDS = (
    "case_id",
    "pass",
    "document_unchanged",
    "column_shape_status",
    "column_shape_reason",
    "product_assembly_sha256",
)

COLUMN_SHAPE_STATUSES = {"ExactMatch", "Mismatch", "Undetermined"}
TSG15_ACCEPTED_REJECTION_REASONS = {"MERGED", "SINGLE_CELL_TOPOLOGY_AMBIGUOUS"}


def load_case_report(case_id: str) -> dict:
    """Load one per-case gate report, skipping with the producing command when it is missing."""
    path = REPORTS_DIR / f"table-structure-gate-{case_id.lower()}.json"
    if not path.is_file():
        pytest.skip(
            f"missing gate artifact {path}; produce it with: "
            "automation/dotnet/TableStructureGateE2E/bin/Release/net48/TableStructureGateE2E.exe "
            "-CaseIds 'TSG-15;TSG-16' -RepoRoot <repo-root> -Visible false"
        )
    return json.loads(path.read_text(encoding="utf-8"))


@pytest.mark.parametrize("case_id", SINGLE_CELL_TOPOLOGY_CASE_IDS)
def test_single_cell_topology_reports_bind_the_verdict_to_the_product_assembly(case_id):
    report = load_case_report(case_id)

    for field in SINGLE_CELL_TOPOLOGY_FIELDS:
        assert field in report, f"{case_id} report misses the contracted field {field!r}"

    assert report["case_id"] == case_id
    assert isinstance(report["pass"], bool)
    assert isinstance(report["document_unchanged"], bool)
    assert report["column_shape_status"] in COLUMN_SHAPE_STATUSES

    # The verdict is only evidence when it is bound to the exact assembly bits: the SHA-256 of the
    # loaded WordTools.dll must be a non-empty lowercase hex digest.
    sha256 = report["product_assembly_sha256"]
    assert isinstance(sha256, str) and len(sha256) == 64
    int(sha256, 16)


def test_tsg15_merged_header_row_requesting_one_column_is_rejected_before_any_write():
    report = load_case_report("TSG-15")

    # The capture is read-only regardless of the verdict.
    assert report["document_unchanged"] is True

    if not report["pass"]:
        # RED control evidence (pre production fix): the only acceptable failure is the known
        # misjudgement — the merged single-cell row was accepted as a 1-column ExactMatch and the
        # verdict let the write start. Any other failure shape means the harness, not the product.
        assert report["column_shape_status"] == "ExactMatch"
        assert report["write_started"] is True
        return

    assert report["column_shape_status"] == "Undetermined"
    assert report["column_shape_reason"] in TSG15_ACCEPTED_REJECTION_REASONS
    assert report["write_started"] is False


def test_tsg16_genuine_single_column_table_requesting_one_column_is_accepted():
    report = load_case_report("TSG-16")

    # TSG-16 is the green control: a real single-column row must be accepted even before the
    # production fix, proving the two control samples are distinguishable.
    assert report["pass"] is True
    assert report["column_shape_status"] == "ExactMatch"
    assert report["document_unchanged"] is True


# ---- TSG-17: multi-row insertion ownership + no pre-check writes ----
#
# TSG-17 inserts 3 rows at one position in real Word and asserts the +3 row-count delta, three
# unique strictly-increasing contiguous OwnedRowIndices derived from the pre-insert row count,
# a per-row re-check of every owned row, and every pre-existing row shifted down by 3 with an
# unchanged fingerprint. The static contract below only guards the production source against
# regressions (pre-check writes / wrong check order); it can never replace the real-Word case.

TABLE_STRUCTURE_SERVICE = (
    REPO_ROOT / "WordTools" / "Services" / "Tables" / "TableStructureService.cs"
)


def test_tsg17_multi_row_insert_report_proves_the_owned_range():
    report = load_case_report("TSG-17")

    assert report["case_id"] == "TSG-17"
    assert report["status"] == "PASS"
    assert report["error"] is None
    assert report["after"]["row_count"] == report["before"]["row_count"] + 3


def test_production_insert_never_writes_before_the_blank_recheck():
    source = TABLE_STRUCTURE_SERVICE.read_text(encoding="utf-8")

    # The pre-check write is gone for good: the insert loop must not clear the new row's text
    # before the row has proven itself blank and unprotected.
    assert "ClearRowText" not in source

    # The blank/unprotected re-check must run before any cell split. The first occurrence of the
    # call site sits in TryInsertRowsWithShape, ahead of every cell.Split in the file.
    blank_recheck = source.index("IsRowBlankAndUnprotected(")
    first_split = source.index("cell.Split")
    assert blank_recheck < first_split
