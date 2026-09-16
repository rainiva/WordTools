"""Expectations for the independent real-Word table-structure gate summary.

The gate (``automation/ps/Invoke-TableStructureGate.ps1``) writes
``reports/table-structure-gate-summary.json`` with a contracted exit code:

* ``0``  strict column validation AND owned row normalization AND continuation recovery validated
* ``10`` strict column validation NOT validated (write-before rejection unproven)
* ``20`` continuation recovery NOT validated
* ``30`` owned row normalization NOT validated

2026-09-16 column boundary: historical ``TSG-01``..``TSG-04`` validated automatic column expansion,
which has been removed. They are no longer registered, so they can never influence this verdict; the
column policy is now carried by the strict-column and owned-row groups.

The downgrades must not be conflated:

* exit ``10`` means the program might accept a table whose column shape it cannot judge, which is the
  most dangerous outcome because it can rewrite the user's table.
* exit ``20`` means the continuation feature itself (TSG-05..TSG-09) is unproven.
* exit ``30`` means the single structural exception (TSG-10..TSG-12) is unproven, so new rows may not
  be normalized and such shapes must stay rejected.
"""

from __future__ import annotations

from typing import Any

REQUIRED_CASE_IDS = (
    "TSG-05",
    "TSG-06",
    "TSG-07",
    "TSG-08",
    "TSG-09",
    "TSG-10",
    "TSG-11",
    "TSG-12",
    "TSG-13",
    "TSG-14",
)

STRICT_COLUMN_CASE_IDS = ("TSG-13", "TSG-14")
OWNED_ROW_CASE_IDS = ("TSG-10", "TSG-11", "TSG-12")
CONTINUATION_RECOVERY_CASE_IDS = ("TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09")

# Cases whose whole point is that a single Undo restored the pre-change fingerprint.
ROLLBACK_REQUIRED_CASE_IDS = ("TSG-06", "TSG-07", "TSG-12")

# Historical cases that must no longer be registered in the current matrix.
SUPERSEDED_CASE_IDS = ("TSG-01", "TSG-02", "TSG-03", "TSG-04")

# Exactly the fields every case object must expose.
CASE_FIELDS = (
    "case_id",
    "status",
    "before",
    "after",
    "rollback_verified",
    "word_version",
    "git_commit",
    "error",
)

# Contracted summary fields (an implementation may add a note on top of these).
SUMMARY_FIELDS = (
    "cases",
    "strict_column_validation_validated",
    "owned_row_normalization_validated",
    "continuation_recovery_validated",
    "exit_code",
    "report_directory",
    "word_version",
    "git_commit",
)

EXIT_CODE_ALL_VALIDATED = 0
EXIT_CODE_STRICT_COLUMN_NOT_VALIDATED = 10
EXIT_CODE_CONTINUATION_NOT_VALIDATED = 20
EXIT_CODE_OWNED_ROW_NOT_VALIDATED = 30


def expected_exit_code(
    strict_column_validated: bool,
    continuation_validated: bool,
    owned_row_validated: bool,
) -> int:
    """The contracted exit code for a triple of capability verdicts (severity ordered)."""
    if not strict_column_validated:
        return EXIT_CODE_STRICT_COLUMN_NOT_VALIDATED
    if not continuation_validated:
        return EXIT_CODE_CONTINUATION_NOT_VALIDATED
    if not owned_row_validated:
        return EXIT_CODE_OWNED_ROW_NOT_VALIDATED
    return EXIT_CODE_ALL_VALIDATED


def evaluate_gate_summary(summary: dict[str, Any]) -> dict[str, Any]:
    """Judge a gate summary.

    Returns a dict with:

    ``blocker``
        True when any contracted group is not validated. Every downgrade here blocks release: the
        column policy, the continuation feature and the owned-row exception are all release gates.
    ``blockers`` / ``notes``
        Human-readable reasons.
    ``strict_column_failure`` / ``continuation_recovery_failure`` / ``owned_row_failure``
        The three downgrades, kept separate so they cannot be conflated.
    ``expected_exit_code`` / ``exit_code_consistent``
        Cross-check of the reported exit code against the declared capabilities.
    ``cases_missing_rollback``
        Cases that must report ``rollback_verified`` but do not.
    ``superseded_cases_registered``
        Historical cases that are still registered and must not be.
    """
    cases = list(summary.get("cases") or [])
    statuses = {str(case.get("case_id")): str(case.get("status")) for case in cases}

    strict_column_validated = bool(summary.get("strict_column_validation_validated"))
    continuation_validated = bool(summary.get("continuation_recovery_validated"))
    owned_row_validated = bool(summary.get("owned_row_normalization_validated"))
    exit_code = summary.get("exit_code")
    expected = expected_exit_code(strict_column_validated, continuation_validated, owned_row_validated)

    blockers: list[str] = []
    notes: list[str] = []

    if not strict_column_validated:
        blockers.append(
            "strict column validation is not validated (TSG-13, TSG-14 must both PASS): exit code 10"
        )
    if not continuation_validated:
        blockers.append(
            "continuation recovery is not validated (TSG-05..TSG-09 must all PASS): exit code 20"
        )
    if not owned_row_validated:
        blockers.append(
            "owned row normalization is not validated (TSG-10..TSG-12 must all PASS): exit code 30; "
            "merged-row shapes must stay rejected"
        )

    for case_id in STRICT_COLUMN_CASE_IDS:
        if statuses.get(case_id) != "PASS":
            notes.append(f"{case_id} status is {statuses.get(case_id)!r} (strict column group)")

    for case_id in OWNED_ROW_CASE_IDS:
        if statuses.get(case_id) != "PASS":
            notes.append(f"{case_id} status is {statuses.get(case_id)!r} (owned row group)")

    for case_id in CONTINUATION_RECOVERY_CASE_IDS:
        if statuses.get(case_id) != "PASS":
            notes.append(f"{case_id} status is {statuses.get(case_id)!r} (continuation recovery group)")

    cases_missing_rollback: list[str] = []
    for case_id in ROLLBACK_REQUIRED_CASE_IDS:
        for case in cases:
            if str(case.get("case_id")) == case_id and case.get("rollback_verified") is not True:
                cases_missing_rollback.append(case_id)

    if cases_missing_rollback:
        blockers.append(
            "rollback was not verified for " + ", ".join(sorted(cases_missing_rollback))
        )

    superseded_registered = sorted(
        case_id for case_id in SUPERSEDED_CASE_IDS if case_id in statuses
    )
    if superseded_registered:
        blockers.append(
            "superseded column-expansion cases are still registered: "
            + ", ".join(superseded_registered)
        )

    return {
        "blocker": bool(blockers),
        "blockers": blockers,
        "notes": notes,
        "strict_column_failure": not strict_column_validated,
        "continuation_recovery_failure": not continuation_validated,
        "owned_row_failure": not owned_row_validated,
        "expected_exit_code": expected,
        "exit_code_consistent": exit_code == expected,
        "cases_missing_rollback": cases_missing_rollback,
        "superseded_cases_registered": superseded_registered,
    }
