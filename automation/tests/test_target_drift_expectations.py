"""AC-TARGET-DRIFT（Task 1.2 Step 5）期望层单元测试：不启动 Word。"""

import pytest

from lib.expectations import evaluate_batch_insert_case

CASE_ID = "AC-TARGET-DRIFT"


def _payload(**overrides):
    payload = {
        "case_id": CASE_ID,
        "pass": True,
        "inline_shape_count": 4,
        "drift_table_count_before": 2,
        "drift_target_resolved": True,
        "drift_target_error": "",
        "drift_selection_in_second_table": True,
        "drift_second_table_before": "drift-second-11|drift-second-12#drift-second-21|drift-second-22",
        "drift_second_table_after": "drift-second-11|drift-second-12#drift-second-21|drift-second-22",
        "drift_second_table_untouched": True,
        "drift_first_table_images": 4,
        "drift_negative_target_resolved": True,
        "drift_negative_images_before": 4,
        "drift_negative_images_after": 4,
        "target_revalidation_rejected": True,
        "target_validation": "Revalidated",
        "target_row": 1,
        "target_column": 1,
    }
    payload.update(overrides)
    return payload


def test_complete_drift_evidence_passes():
    evaluation = evaluate_batch_insert_case(CASE_ID, _payload())
    assert evaluation["pass"] is True, evaluation
    assert evaluation["details"] == []


def test_host_reported_failure_short_circuits():
    payload = _payload()
    payload["pass"] = False
    evaluation = evaluate_batch_insert_case(CASE_ID, payload)
    assert evaluation["pass"] is False
    assert "host reported pass=false" in evaluation["details"]


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("drift_target_resolved", False),
        ("drift_selection_in_second_table", False),
        ("drift_table_count_before", 1),
        ("drift_second_table_before", ""),
        ("drift_second_table_untouched", False),
        ("drift_second_table_after", "drift-second-11|drift-second-12"),
        ("drift_first_table_images", 8),
        ("inline_shape_count", 8),
        ("target_validation", "Failed"),
        ("target_row", 2),
        ("target_column", 2),
        ("drift_negative_target_resolved", False),
        ("target_revalidation_rejected", False),
        ("drift_negative_images_after", 8),
    ],
)
def test_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_case(CASE_ID, _payload(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation
