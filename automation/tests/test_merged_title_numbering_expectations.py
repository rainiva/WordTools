"""AC-NUM-MERGED（Task 2.4 标题合并行）期望层单元测试：不启动 Word。"""

import pytest

from lib.expectations import evaluate_batch_insert_case

CASE_ID = "AC-NUM-MERGED"


def _payload(**overrides):
    payload = {
        "case_id": CASE_ID,
        "pass": True,
        "num_ok": True,
        "num_columns": 2,
        "num_rows": 20,
        "num_image_count": 5,
        "num_title_rows": [1, 6],
        "num_merged_title_rows_unchanged": True,
        "num_merged_title_rows_unnumbered": True,
        "num_merged_sequences": [1, 2, 3, 4, 5, 6],
        "num_merged_sequential": True,
        "num_merged_every_image_numbered": True,
        "num_merged_spare_number_cells": 1,
        "num_merged_corrupted_repaired": True,
        "num_merged_refresh_ok": True,
        "num_refresh_attempted": 1,
        "num_refresh_failure_count": 0,
    }
    payload.update(overrides)
    return payload


def test_complete_merged_title_evidence_passes():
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
        ("num_ok", False),
        # 标题行被改写 / 被编号都必须判失败。
        ("num_merged_title_rows_unchanged", False),
        ("num_merged_title_rows_unnumbered", False),
        # 编号不连续、漏号、破坏值没修回都判失败。
        ("num_merged_sequential", False),
        ("num_merged_every_image_numbered", False),
        ("num_merged_corrupted_repaired", False),
        ("num_refresh_attempted", 0),
        ("num_refresh_failure_count", 1),
    ],
)
def test_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_case(CASE_ID, _payload(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation


def test_spare_number_cells_from_legacy_insert_do_not_fail_the_gate():
    # 普通模式历史行为会给没有图片的备用描述格也写编号：这属于既有行为，
    # 只要每个图片都有编号且序列连续，就不应判失败。
    payload = _payload(num_merged_sequences=[1, 2, 3, 4, 5, 6, 7], num_merged_spare_number_cells=2)
    evaluation = evaluate_batch_insert_case(CASE_ID, payload)
    assert evaluation["pass"] is True, evaluation
