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


# --- 2026-09-16 列数边界变更 ---


def test_removed_expansion_ui_case_is_never_reported_as_passing():
    """AC-UI-COLUMN-EXPAND 随「自动扩列」删除，不再注册进当前矩阵。

    它必须被判失败而不是静默通过，否则历史用例会被误当成当前 PASS 计入总数。
    替代覆盖：AC-UI-COLUMN-MISMATCH（列数不匹配的 UI 终止提示）已在 Task 6 建立。
    """
    evaluation = evaluate_batch_insert_ui_case("AC-UI-COLUMN-EXPAND", {"pass": True})

    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation


# --- Task 6：AC-UI-COLUMN-MISMATCH（列数不匹配的 UI 终止提示）---

MISMATCH_CASE_ID = "AC-UI-COLUMN-MISMATCH"

# 生产 DescribeColumnAction 的真实文案（2 列目标行 + 每行 4 张）：
# 注意「每行图片数」带引号，因此「每行图片数」与「设置为 4」分开断言。
MISMATCH_PROMPT_TEXT = (
    "当前图片行有 2 列，但“每行图片数”设置为 4。程序不会自动修改表格列数。"
    "请先调整表格或修改“每行图片数”，然后重试。文档未被修改。"
)


def _mismatch_evidence(**overrides):
    payload = {
        "case_id": MISMATCH_CASE_ID,
        "pass": True,
        "execution_mode": "flaui",
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
        "completion_seen": False,
        "expected_image_count": 0,
        "expect_zero_images": True,
        "expect_column_mismatch_prompt": True,
        "mismatch_prompt_seen": True,
        "mismatch_prompt_wait_ms": 640,
        "mismatch_prompt_text": MISMATCH_PROMPT_TEXT,
        "mismatch_prompt_button_names": ["确定", "关闭"],
        "mismatch_prompt_action_button_names": ["确定"],
        "mismatch_single_ok_button": True,
        "mismatch_reason_seen": True,
        "mismatch_next_step_seen": True,
        "mismatch_risk_dialog_seen": False,
        "risk_dialog_seen": False,
        "document_fingerprint_before": "fingerprint-abc",
        "document_fingerprint_after": "fingerprint-abc",
        "document_unchanged": True,
        "inline_shape_count": 0,
        "table_row_count_before": 12,
        "table_row_count": 12,
        "table_column_count_before": 2,
        "table_column_count_after": 2,
        "peek_images_per_row": "4",
        "peek_continue_from_cursor": False,
    }
    payload.update(overrides)
    return payload


def test_column_mismatch_complete_flaui_evidence_passes():
    evaluation = evaluate_batch_insert_ui_case(MISMATCH_CASE_ID, _mismatch_evidence())
    assert evaluation["pass"] is True, evaluation
    assert evaluation["details"] == []


def test_column_mismatch_host_reported_failure_short_circuits():
    evaluation = evaluate_batch_insert_ui_case(
        MISMATCH_CASE_ID, _mismatch_evidence(**{"pass": False}))
    assert evaluation["pass"] is False
    assert "host reported pass=false" in evaluation["details"]


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("execution_mode", "direct"),
        ("form_clicked", False),
        ("mismatch_prompt_seen", False),
        # 提示正文缺任何一段都必须失败：发生了什么 / 设置为 4 / 不改列 / 文档未动 / 下一步。
        ("mismatch_prompt_text", "当前图片行有 2 列。程序不会自动修改表格列数。文档未被修改。"),
        ("mismatch_prompt_text", MISMATCH_PROMPT_TEXT.replace("当前图片行有 2 列", "当前图片行有 3 列")),
        ("mismatch_prompt_text", MISMATCH_PROMPT_TEXT.replace("文档未被修改。", "")),
        ("mismatch_prompt_action_button_names", ["确定", "继续"]),
        ("mismatch_prompt_action_button_names", []),
        ("mismatch_single_ok_button", False),
        # 出现高风险确认框 = 存在绕过入口，必须失败。
        ("mismatch_risk_dialog_seen", True),
        ("risk_dialog_seen", True),
        ("document_unchanged", False),
        ("document_fingerprint_after", "fingerprint-different"),
        ("inline_shape_count", 1),
        ("table_row_count", 13),
        ("table_column_count_after", 4),
        # 出现耗时证据必须真的被采集（墙钟本身不设界限：它量的是 COM 往返）。
        ("mismatch_prompt_wait_ms", -1),
        ("peek_images_per_row", "2"),
        ("peek_continue_from_cursor", True),
    ],
)
def test_column_mismatch_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_ui_case(MISMATCH_CASE_ID, _mismatch_evidence(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation


def test_column_mismatch_titlebar_close_button_is_not_a_continue_entry():
    """UIA 会把标题栏「关闭」(X) 报成 Button；它只是窗口铬件，不得因此误判失败。"""
    evaluation = evaluate_batch_insert_ui_case(MISMATCH_CASE_ID, _mismatch_evidence())
    assert evaluation["pass"] is True, evaluation


# --- Task 6：AC-UI-NEW-ROW-AFTER-MERGED（合并尾行后的新增行风险确认）---

NEW_ROW_CASE_ID = "AC-UI-NEW-ROW-AFTER-MERGED"


def _new_row_evidence(**overrides):
    payload = {
        "case_id": NEW_ROW_CASE_ID,
        "pass": True,
        "execution_mode": "flaui",
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
        "completion_seen": True,
        "risk_dialog_seen": True,
        "risk_dialog_body_text": (
            "将从第 1 行、第 2 格开始插入 5 张图片。 | 为了继续放下剩余图片，"
            "程序需要在当前表格中新增图片行。新增行会按当前普通图片行的列数和宽度创建；"
            "如果无法安全创建，将停止并恢复文档。请先保存文档。 | "
            "原有内容不会被覆盖。执行失败或中途取消时，会撤销本次接续。"
            "如果无法保证安全撤销，插件不会开始操作。"
        ),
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
        "peek_images_per_row": "4",
        "peek_continue_from_cursor": True,
        "inline_shape_count": 6,
        "table_row_count_before": 2,
        "table_row_count": 5,
        "table_column_count_after": 4,
        "new_row_cell_counts": [4, 4, 4],
        "new_row_shapes_ok": True,
        "merged_row_preserved": True,
        "template_row_preserved": True,
    }
    payload.update(overrides)
    return payload


def test_new_row_after_merged_complete_flaui_evidence_passes():
    evaluation = evaluate_batch_insert_ui_case(NEW_ROW_CASE_ID, _new_row_evidence())
    assert evaluation["pass"] is True, evaluation
    assert evaluation["details"] == []


def test_new_row_after_merged_host_reported_failure_short_circuits():
    evaluation = evaluate_batch_insert_ui_case(
        NEW_ROW_CASE_ID, _new_row_evidence(**{"pass": False}))
    assert evaluation["pass"] is False
    assert "host reported pass=false" in evaluation["details"]


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("execution_mode", "direct"),
        ("risk_dialog_seen", False),
        ("risk_confirm_enabled_before_3s", True),
        ("risk_confirm_premature_blocked", False),
        ("risk_confirm_blur_ms", 900),
        ("risk_confirm_enabled_while_blurred", True),
        ("risk_confirm_refocus_confirmed", False),
        ("risk_confirm_enabled_after_wait", False),
        ("risk_confirm_final_text", "请阅读以上说明（1）"),
        ("risk_confirm_clicked", False),
        ("risk_dialog_dismissed", False),
        # 风险正文必须明确说明：新增图片行、按普通图片行列数和宽度创建、失败会恢复。
        ("risk_dialog_body_text", "将从第 1 行、第 2 格开始插入 5 张图片。"),
        ("risk_dialog_body_text", None),
        ("peek_images_per_row", "2"),
        ("peek_continue_from_cursor", False),
        ("inline_shape_count", 5),
        ("table_row_count_before", 12),
        ("table_row_count", 4),
        ("table_column_count_after", 2),
        ("new_row_cell_counts", [4, 4]),
        ("new_row_cell_counts", [4, 1, 4]),
        ("merged_row_preserved", False),
        ("template_row_preserved", False),
    ],
)
def test_new_row_after_merged_any_missing_evidence_fails_the_gate(field, value):
    evaluation = evaluate_batch_insert_ui_case(NEW_ROW_CASE_ID, _new_row_evidence(**{field: value}))
    assert evaluation["pass"] is False, evaluation
    assert evaluation["details"], evaluation
