"""AC-UI-CONT-2 高风险确认倒计时门禁的期望层单元测试（不启动 Word）。"""

import pytest

from lib.expectations import evaluate_batch_insert_ui_case

CASE_ID = "AC-UI-CONT-2"


def _evidence(**overrides):
    payload = {
        "case_id": CASE_ID,
        "pass": True,
        "execution_mode": "flaui",
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
        "completion_seen": True,
        "risk_dialog_seen": True,
        "risk_confirm_initial_observed_ms": 120,
        "risk_confirm_initial_text": "请阅读以上说明（3）",
        "risk_confirm_text_source": "win32",
        "risk_confirm_enabled_before_3s": False,
        "risk_confirm_uia_initial_available": True,
        "risk_confirm_uia_enabled_before_3s": False,
        "risk_confirm_secondary_text": "返回检查",
        "risk_confirm_secondary_enabled": True,
        "risk_desktop_available": True,
        "risk_confirm_premature_attempted": True,
        "risk_confirm_premature_attempted_ms": 480,
        "risk_confirm_premature_blocked": True,
        "risk_confirm_premature_enabled": False,
        "risk_confirm_premature_text": "请阅读以上说明（3）",
        "risk_confirm_blur_ms": 5020,
        "risk_confirm_blur_confirmed": True,
        "risk_confirm_foreground_while_blurred": True,
        "risk_confirm_enabled_while_blurred": False,
        "risk_confirm_text_while_blurred": "请阅读以上说明（3）",
        "risk_confirm_refocus_confirmed": True,
        "risk_confirm_enabled_after_wait": True,
        "risk_confirm_wait_polls": 24,
        "risk_confirm_elapsed_ms": 8120,
        "risk_confirm_final_text": "确认并开始",
        "risk_confirm_uia_final_available": True,
        "risk_confirm_uia_enabled_after_wait": True,
        "risk_confirm_clicked": True,
        "risk_dialog_dismissed": True,
        "peek_images_per_row": "2",
        "peek_continue_from_cursor": True,
        "inline_shape_count": 3,
        "table_row_count_before": 12,
        "table_row_count": 13,
    }
    payload.update(overrides)
    return payload


def test_complete_flaui_evidence_passes():
    evaluation = evaluate_batch_insert_ui_case(CASE_ID, _evidence())
    assert evaluation["pass"] is True, evaluation
    assert evaluation["details"] == []


def test_host_reported_failure_short_circuits_with_pass_false():
    payload = _evidence()
    payload["pass"] = False
    evaluation = evaluate_batch_insert_ui_case(CASE_ID, payload)
    assert evaluation["pass"] is False
    assert "host reported pass=false" in evaluation["details"]


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("execution_mode", "direct"),
        ("risk_dialog_seen", False),
        ("risk_confirm_error", "risk dialog not found within 60s"),
        ("risk_confirm_watchdog_fired", True),
        ("risk_confirm_initial_observed_ms", 4200),
        ("risk_confirm_enabled_before_3s", True),
        ("risk_confirm_uia_enabled_before_3s", True),
        ("risk_confirm_premature_attempted", False),
        ("risk_confirm_premature_attempted_ms", 3200),
        ("risk_desktop_available", False),
        ("risk_confirm_premature_blocked", False),
        ("risk_confirm_premature_enabled", True),
        ("risk_confirm_blur_ms", 900),
        ("risk_confirm_blur_confirmed", False),
        ("risk_confirm_foreground_while_blurred", False),
        ("risk_confirm_enabled_while_blurred", True),
        ("risk_confirm_text_while_blurred", "确认并开始"),
        ("risk_confirm_refocus_confirmed", False),
        ("risk_confirm_enabled_after_wait", False),
        ("risk_confirm_wait_polls", 1),
        ("risk_confirm_elapsed_ms", 3200),
        ("risk_confirm_elapsed_ms", 120000),
        ("risk_confirm_final_text", "请阅读以上说明（1）"),
        ("risk_confirm_uia_enabled_after_wait", False),
        ("risk_confirm_secondary_text", "取消"),
        ("risk_confirm_secondary_enabled", False),
        ("risk_confirm_clicked", False),
        ("risk_dialog_dismissed", False),
        ("peek_images_per_row", "4"),
        ("peek_continue_from_cursor", False),
        ("inline_shape_count", 2),
        ("table_row_count", 12),
    ],
)
def test_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_ui_case(CASE_ID, _evidence(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation


def test_optional_uia_probe_absence_does_not_fail_by_itself():
    payload = _evidence()
    payload.pop("risk_confirm_uia_initial_available")
    payload.pop("risk_confirm_uia_final_available")
    evaluation = evaluate_batch_insert_ui_case(CASE_ID, payload)
    assert evaluation["pass"] is True, evaluation


# --- Task 3.2 Step 5：AC-UI-COLUMN-EXPAND 真实 FlaUI 扩列门禁 ---

EXPANSION_CASE_ID = "AC-UI-COLUMN-EXPAND"


def _expansion_evidence(**overrides):
    payload = {
        "case_id": EXPANSION_CASE_ID,
        "pass": True,
        "execution_mode": "flaui",
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
        "completion_seen": True,
        "risk_dialog_seen": True,
        "risk_confirm_initial_observed_ms": 130,
        "risk_confirm_initial_text": "请阅读以上说明（3）",
        "risk_confirm_enabled_before_3s": False,
        "risk_confirm_premature_attempted": True,
        "risk_confirm_premature_blocked": True,
        "risk_confirm_foreground_before_wait": True,
        "risk_confirm_enabled_after_wait": True,
        "risk_confirm_wait_polls": 22,
        "risk_confirm_final_text": "确认并开始",
        "risk_confirm_clicked": True,
        "risk_dialog_dismissed": True,
        "risk_desktop_available": True,
        "risk_dialog_body_text": (
            "这次操作会调整表格 | 将从第 1 行、第 1 格开始插入 4 张图片。 | "
            "插件将新增 0 个图片行和 0 个描述行。 | 表格将从 2 列增加到 4 列。 | 请阅读以上说明（3）"
        ),
        "table_column_count_before": 2,
        "table_column_count_after": 4,
        "inline_shape_count": 4,
    }
    payload.update(overrides)
    return payload


def test_expansion_flaui_evidence_passes():
    evaluation = evaluate_batch_insert_ui_case(EXPANSION_CASE_ID, _expansion_evidence())
    assert evaluation["pass"] is True, evaluation
    assert evaluation["details"] == []


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("execution_mode", "direct"),
        ("risk_dialog_seen", False),
        ("risk_confirm_error", "risk dialog not found within 60s"),
        ("risk_confirm_watchdog_fired", True),
        ("risk_desktop_available", False),
        # 3 秒门禁被绕过。
        ("risk_confirm_initial_observed_ms", 4100),
        ("risk_confirm_enabled_before_3s", True),
        ("risk_confirm_premature_attempted", False),
        ("risk_confirm_premature_blocked", False),
        # 不是状态等待，或从未点击/关闭。
        ("risk_confirm_foreground_before_wait", False),
        ("risk_confirm_enabled_after_wait", False),
        ("risk_confirm_wait_polls", 1),
        ("risk_confirm_clicked", False),
        ("risk_dialog_dismissed", False),
        # 正文没有给出真实列数。
        ("risk_dialog_body_text", "表格将从 2 列增加到 3 列。"),
        ("risk_dialog_body_text", ""),
        # 扩列没有真的发生，或图片数不对。
        ("table_column_count_before", 4),
        ("table_column_count_after", 2),
        ("inline_shape_count", 3),
    ],
)
def test_expansion_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_ui_case(EXPANSION_CASE_ID, _expansion_evidence(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation
