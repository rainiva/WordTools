"""AC-CONT-NUM（Task 2.3 接续起始编号）期望层单元测试：不启动 Word。"""

import pytest

from lib.expectations import evaluate_batch_insert_case

CASE_ID = "AC-CONT-NUM"


def _payload(**overrides):
    payload = {
        "case_id": CASE_ID,
        "pass": True,
        "inline_shape_count": 3,
        "success_count": 2,
        "cont_ok": True,
        "cont_first_cell_has_image": True,
        "cont_na_count": 0,
        "cont_pre_existing_shapes": 1,
        "cont_downstream_preserved": True,
        "cont_risk_confirmation_asked": True,
        "cont_rejected": False,
        "cont_cancelled": False,
        "cont_num_existing_description": "7. 已有描述",
        "cont_num_same_row_cell": "8. 01",
        "cont_num_new_row_cell": "9. 02",
    }
    payload.update(overrides)
    return payload


def test_complete_continuation_numbering_evidence_passes():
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
        # 起始编号必须接上前置描述格的 7，任何一格编号错位都必须判失败。
        ("cont_num_same_row_cell", "9. 01"),
        ("cont_num_new_row_cell", "8. 02"),
        ("cont_num_same_row_cell", "1. 01"),
        ("cont_num_existing_description", "7. 被改写"),
        ("cont_num_existing_description", ""),
        ("success_count", 3),
        ("inline_shape_count", 1),
        ("cont_ok", False),
        ("cont_first_cell_has_image", False),
        ("cont_na_count", 1),
        ("cont_downstream_preserved", False),
        ("cont_risk_confirmation_asked", False),
    ],
)
def test_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_case(CASE_ID, _payload(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation
