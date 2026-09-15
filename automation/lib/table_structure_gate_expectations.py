"""Expectations for the independent real-Word table-structure gate summary.

The gate (``automation/ps/Invoke-TableStructureGate.ps1``) writes
``reports/table-structure-gate-summary.json`` with a contracted exit code:

* ``0``  auto column expansion AND continuation recovery validated
* ``10`` auto column expansion NOT validated, continuation recovery validated
* ``20`` continuation recovery NOT validated

The two downgrades must not be conflated:

* exit ``20`` means the continuation feature itself (TSG-05..TSG-09) is unproven, which is a
  blocker for the batch-insert continuation work.
* exit ``10`` is the documented strict-column-match downgrade: continuation recovery is still
  validated, only the optional auto column expansion (TSG-01..TSG-04) is not.
"""

from __future__ import annotations

from typing import Any

REQUIRED_CASE_IDS = (
    "TSG-01",
    "TSG-02",
    "TSG-03",
    "TSG-04",
    "TSG-05",
    "TSG-06",
    "TSG-07",
    "TSG-08",
    "TSG-09",
)

COLUMN_EXPANSION_CASE_IDS = ("TSG-01", "TSG-02", "TSG-03", "TSG-04")
CONTINUATION_RECOVERY_CASE_IDS = ("TSG-05", "TSG-06", "TSG-07", "TSG-08", "TSG-09")

# Cases whose whole point is that a single Undo restored the pre-change fingerprint.
ROLLBACK_REQUIRED_CASE_IDS = ("TSG-06", "TSG-07")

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
    "auto_column_expansion_validated",
    "continuation_recovery_validated",
    "exit_code",
    "report_directory",
    "word_version",
    "git_commit",
)

EXIT_CODE_BOTH_VALIDATED = 0
EXIT_CODE_COLUMN_EXPANSION_NOT_VALIDATED = 10
EXIT_CODE_CONTINUATION_NOT_VALIDATED = 20


def expected_exit_code(
    auto_column_expansion_validated: bool,
    continuation_recovery_validated: bool,
) -> int:
    """The contracted exit code for a pair of capability verdicts."""
    if not continuation_recovery_validated:
        return EXIT_CODE_CONTINUATION_NOT_VALIDATED
    if not auto_column_expansion_validated:
        return EXIT_CODE_COLUMN_EXPANSION_NOT_VALIDATED
    return EXIT_CODE_BOTH_VALIDATED


def evaluate_gate_summary(summary: dict[str, Any]) -> dict[str, Any]:
    """Judge a gate summary.

    Returns a dict with:

    ``blocker``
        True only when continuation recovery is not validated (exit code 20). The exit-10
        strict-column-match downgrade is a releasable, documented state, not a blocker.
    ``blockers`` / ``notes``
        Human-readable reasons.
    ``continuation_recovery_failure`` / ``strict_column_match_downgrade``
        The two downgrades, kept separate so they cannot be conflated.
    ``expected_exit_code`` / ``exit_code_consistent``
        Cross-check of the reported exit code against the declared capabilities.
    ``cases_missing_rollback``
        Cases that must report ``rollback_verified`` but do not.
    """
    cases = list(summary.get("cases") or [])
    statuses = {str(case.get("case_id")): str(case.get("status")) for case in cases}

    column_validated = bool(summary.get("auto_column_expansion_validated"))
    continuation_validated = bool(summary.get("continuation_recovery_validated"))
    exit_code = summary.get("exit_code")
    expected = expected_exit_code(column_validated, continuation_validated)

    blockers: list[str] = []
    notes: list[str] = []

    if not continuation_validated:
        blockers.append(
            "continuation recovery is not validated (TSG-05..TSG-09 must all PASS): exit code 20"
        )
    elif not column_validated:
        notes.append(
            "auto column expansion is not validated; this is the strict-column-match downgrade "
            "(exit code 10), not a continuation-recovery failure"
        )

    for case_id in COLUMN_EXPANSION_CASE_IDS:
        if statuses.get(case_id) != "PASS":
            notes.append(f"{case_id} status is {statuses.get(case_id)!r} (auto column expansion group)")

    for case_id in CONTINUATION_RECOVERY_CASE_IDS:
        if statuses.get(case_id) != "PASS":
            notes.append(f"{case_id} status is {statuses.get(case_id)!r} (continuation recovery group)")

    cases_missing_rollback: list[str] = []
    if continuation_validated:
        rollback_required = set(ROLLBACK_REQUIRED_CASE_IDS)
        if column_validated:
            rollback_required.add("TSG-02")
        for case in cases:
            if str(case.get("case_id")) in rollback_required and case.get("rollback_verified") is not True:
                cases_missing_rollback.append(str(case.get("case_id")))

    if cases_missing_rollback:
        blockers.append(
            "rollback was not verified for " + ", ".join(sorted(cases_missing_rollback))
        )

    return {
        "blocker": bool(blockers),
        "blockers": blockers,
        "notes": notes,
        "continuation_recovery_failure": not continuation_validated,
        "strict_column_match_downgrade": continuation_validated and not column_validated,
        "expected_exit_code": expected,
        "exit_code_consistent": exit_code == expected,
        "cases_missing_rollback": cases_missing_rollback,
    }
