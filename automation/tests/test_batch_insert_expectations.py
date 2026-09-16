import pytest

from lib.expectations import (
    COLUMN_POLICY_VALUES,
    REQUIRED_BATCH_RESULT_AUDIT_FIELDS,
    assert_column_audit_is_consistent,
    evaluate_batch_insert_case,
    missing_audit_fields,
)


def test_audit_fields_are_detected_when_missing():
    # Task 3.2 Step 1：结果必须携带可审计字段，否则收据无法区分
    # 「严格列匹配降级」与「自动加列已启用」，也无法核对 N/A 语义。
    complete = {field: 0 for field in REQUIRED_BATCH_RESULT_AUDIT_FIELDS}
    assert missing_audit_fields(complete) == []

    incomplete = dict(complete)
    incomplete.pop("column_policy")
    incomplete.pop("replaced_na_count")
    assert sorted(missing_audit_fields(incomplete)) == ["column_policy", "replaced_na_count"]


def test_audit_field_list_covers_ncol_and_continuation_contract():
    for field in (
        "images_per_row",
        "continue_from_cursor",
        "target_row",
        "target_column",
        "target_validation",
        "inserted_na_count",
        "replaced_na_count",
        "inserted_row_count",
        "column_policy",
        "execution_mode",
        "risk_confirmation_required",
        # Task 3.1 的审计字段。
        "structure_changed",
        "risk_confirmation_accepted",
        "rollback_required",
        "rollback_attempted",
        "rollback_succeeded",
        "write_started",
    ):
        assert field in REQUIRED_BATCH_RESULT_AUDIT_FIELDS


def test_evaluate_ac_b03_selected_four_passes():
    result = evaluate_batch_insert_case(
        "AC-B03",
        {
            "pass": True,
            "inline_shape_count": 4,
            "success_count": 4,
            "fail_count": 0,
            "has_numbered_description": True,
        },
    )
    assert result["pass"] is True
    assert result["case_id"] == "AC-B03"


def test_evaluate_ac_b03_fails_when_shape_count_wrong():
    result = evaluate_batch_insert_case(
        "AC-B03",
        {
            "pass": True,
            "inline_shape_count": 3,
            "success_count": 4,
            "fail_count": 0,
            "has_numbered_description": True,
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_b05_single_image_na_passes():
    result = evaluate_batch_insert_case(
        "AC-B05",
        {
            "pass": True,
            "inline_shape_count": 1,
            "success_count": 1,
            "fail_count": 0,
            "last_image_row_col2_text": "N/A",
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b01_warning_only_passes():
    result = evaluate_batch_insert_case(
        "AC-B01",
        {
            "pass": True,
            "inline_shape_count": 0,
            "warnings": ["请先选中一个表格！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b06_cancel_passes():
    result = evaluate_batch_insert_case(
        "AC-B06",
        {
            "pass": True,
            "cancelled": True,
            "success_count": 2,
            "warnings": ["操作已取消"],
        },
    )
    assert result["pass"] is True


def test_evaluate_preflight_empty_requires_unchanged_snapshot():
    result = evaluate_batch_insert_case(
        "AC-PREFLIGHT-EMPTY",
        {
            "pass": True,
            "before_snapshot_sha256": "abc",
            "after_snapshot_sha256": "abc",
            "document_unchanged": True,
            "cancelled_before_mutation": True,
            "warnings": ["未找到任何图片文件！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_preflight_decline_requires_question_and_unchanged_snapshot():
    result = evaluate_batch_insert_case(
        "AC-PREFLIGHT-DECLINE",
        {
            "pass": True,
            "before_snapshot_sha256": "abc",
            "after_snapshot_sha256": "abc",
            "document_unchanged": True,
            "question_seen": True,
            "cancelled_before_mutation": True,
        },
    )
    assert result["pass"] is True


def test_evaluate_preflight_fails_when_snapshot_hashes_differ():
    result = evaluate_batch_insert_case(
        "AC-PREFLIGHT-EMPTY",
        {
            "pass": True,
            "before_snapshot_sha256": "abc",
            "after_snapshot_sha256": "def",
            "document_unchanged": False,
            "cancelled_before_mutation": False,
            "warnings": ["未找到任何图片文件！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_b07_folder_root_only_passes():
    result = evaluate_batch_insert_case(
        "AC-B07",
        {
            "pass": True,
            "inline_shape_count": 3,
            "success_count": 3,
            "has_subfolder_title": False,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b08_folder_sub_only_passes():
    result = evaluate_batch_insert_case(
        "AC-B08",
        {
            "pass": True,
            "inline_shape_count": 2,
            "success_count": 2,
            "has_subfolder_title": True,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b09_no_description_passes():
    result = evaluate_batch_insert_case(
        "AC-B09",
        {
            "pass": True,
            "inline_shape_count": 4,
            "success_count": 4,
            "has_numbered_description": False,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b10_number_after_center_passes():
    result = evaluate_batch_insert_case(
        "AC-B10",
        {
            "pass": True,
            "inline_shape_count": 4,
            "success_count": 4,
            "has_number_after_description": True,
            "has_center_aligned_numbered_description": True,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b11_folder_name_description_passes():
    result = evaluate_batch_insert_case(
        "AC-B11",
        {
            "pass": True,
            "inline_shape_count": 5,
            "success_count": 5,
            "has_folder_name_description": True,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_b12_manual_description_numbered_passes():
    result = evaluate_batch_insert_case(
        "AC-B12",
        {
            "pass": True,
            "inline_shape_count": 4,
            "success_count": 4,
            "has_numbered_description": True,
            "has_manual_description_rows": True,
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_f01_partial_failure_passes():
    result = evaluate_batch_insert_case(
        "AC-F01",
        {
            "pass": True,
            "inline_shape_count": 3,
            "success_count": 3,
            "fail_count": 1,
            "failed_file_names": ["bad-image.jpg"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_f01_fails_without_failed_file_name():
    result = evaluate_batch_insert_case(
        "AC-F01",
        {
            "pass": True,
            "inline_shape_count": 3,
            "success_count": 3,
            "fail_count": 1,
            "failed_file_names": [],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_f02_overwrite_warning_passes():
    result = evaluate_batch_insert_case(
        "AC-F02",
        {
            "pass": True,
            "inline_shape_count": 1,
            "success_count": 2,
            "fail_count": 0,
            "overwrite_warnings": ["第1行第1列已有图片，已覆盖插入新图片"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_f02_fails_without_overwrite_warning():
    result = evaluate_batch_insert_case(
        "AC-F02",
        {
            "pass": True,
            "inline_shape_count": 1,
            "success_count": 2,
            "fail_count": 0,
            "overwrite_warnings": [],
        },
    )
    assert result["pass"] is False


# --- 发布阻断修复计划 Task 0.1 Step 4：列策略负向用例的期望层断言 ---


def _column_guard_payload(case_id, **overrides):
    is_delete = case_id == "AC-COLUMN-DELETE-GUARD"
    is_expand_decline = case_id == "AC-COLUMN-EXPAND-DECLINE"
    payload = {
        "case_id": case_id,
        "pass": True,
        "guard_ok": True,
        "column_policy": (
            "reject-no-delete"
            if is_delete
            else ("expand-declined" if is_expand_decline else "reject-strict-mismatch")
        ),
        "guard_expected_columns": 4 if is_delete else 2,
        "columns_before": 4 if is_delete else 2,
        "columns_after": 4 if is_delete else 2,
        "document_unchanged": True,
        "write_started": False,
        "structure_changed": False,
        "risk_confirmation_required": is_expand_decline,
        "risk_confirmation_asked": is_expand_decline,
        "risk_confirmation_accepted": False,
        "rollback_required": False,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "production_expansion_default": is_expand_decline,
        "expansion_wiring_matches_production": is_expand_decline,
        "guard_warning_seen": is_delete,
    }
    payload.update(overrides)
    return payload


# --- 发布阻断修复计划 Task 2.1 Step 1：候选扫描无副作用 ---


def _scan_readonly_payload(**overrides):
    payload = {
        "case_id": "AC-SCAN-READONLY",
        "pass": True,
        "scan_readonly_ok": True,
        "non_target_cell_write_count": 0,
        "scan_document_unchanged": True,
        "scan_negative_control_write_ok": True,
        "scan_numbered_cell_state": "OverwriteText",
        "scan_first_candidate_before": "1. 已有编号#0#1",
        "scan_first_candidate_after": "1. 已有编号#0#1",
    }
    payload.update(overrides)
    return payload


def test_scan_readonly_case_passes():
    result = evaluate_batch_insert_case("AC-SCAN-READONLY", _scan_readonly_payload())
    assert result["pass"] is True, result


# --- 发布阻断修复计划 Task 3.1：审计字段自洽性 ---


def test_column_policy_enum_is_fixed():
    assert COLUMN_POLICY_VALUES == {
        "exact-match",
        "expand-with-confirmation",
        "expand-declined",
        "reject-no-delete",
        "reject-strict-mismatch",
    }


def _audit_payload(**overrides):
    payload = {
        "column_policy": "expand-with-confirmation",
        "structure_changed": True,
        "risk_confirmation_required": True,
        "risk_confirmation_accepted": True,
        "rollback_required": True,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "write_started": True,
    }
    payload.update(overrides)
    return payload


def test_expand_with_confirmation_audit_is_consistent():
    assert_column_audit_is_consistent(_audit_payload())


def test_exact_match_audit_is_consistent():
    assert_column_audit_is_consistent(
        _audit_payload(
            column_policy="exact-match",
            structure_changed=False,
            risk_confirmation_required=False,
            risk_confirmation_accepted=None,
            rollback_required=False,
        )
    )


def test_successful_rollback_audit_is_consistent():
    assert_column_audit_is_consistent(
        _audit_payload(structure_changed=False, rollback_attempted=True, rollback_succeeded=True)
    )


@pytest.mark.parametrize(
    ("overrides"),
    [
        # 未知策略：不允许由用例名或自由文本冒充。
        {"column_policy": "whatever"},
        # 声称扩列但从未确认。
        {"risk_confirmation_required": False},
        {"risk_confirmation_accepted": False},
        # 声称扩列却不处于恢复边界内。
        {"rollback_required": False},
        # 拒绝路径却改了结构或已经写入。
        {"column_policy": "reject-no-delete", "structure_changed": True, "write_started": False},
        {"column_policy": "reject-no-delete", "structure_changed": False, "write_started": True},
        # 拒绝路径却触发回滚。
        {"column_policy": "reject-strict-mismatch", "structure_changed": False, "write_started": False, "rollback_attempted": True},
        # 回滚结论自相矛盾。
        {"rollback_attempted": True, "rollback_succeeded": False},
        {"rollback_attempted": True, "rollback_required": False},
        {"rollback_attempted": False, "rollback_succeeded": True},
        # 确认拒绝却改了结构。
        {
            "column_policy": "expand-declined",
            "risk_confirmation_required": True,
            "risk_confirmation_accepted": False,
            "structure_changed": True,
        },
    ],
)
def test_column_audit_negative_controls(overrides):
    with pytest.raises(AssertionError):
        assert_column_audit_is_consistent(_audit_payload(**overrides))


def test_expansion_accept_case_passes():
    payload = {
        "pass": True,
        "expansion_ok": True,
        "column_policy": "expand-with-confirmation",
        "columns_before": 2,
        "columns_after": 4,
        "risk_confirmation_required": True,
        "risk_confirmation_accepted": True,
        "risk_confirmation_asked": True,
        "rollback_required": True,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "structure_changed": True,
        "expansion_shapes": 4,
    }
    result = evaluate_batch_insert_case("AC-COLUMN-EXPAND-ACCEPT", payload)
    assert result["pass"] is True, result


def test_expansion_fail_case_passes():
    payload = {
        "pass": True,
        "expansion_ok": True,
        "column_policy": "expand-with-confirmation",
        "columns_before": 2,
        "columns_after": 2,
        "risk_confirmation_required": True,
        "risk_confirmation_accepted": True,
        "risk_confirmation_asked": True,
        "rollback_required": True,
        "rollback_attempted": True,
        "rollback_succeeded": True,
        "structure_changed": False,
        "expansion_shapes": 0,
        "expansion_document_unchanged": True,
    }
    result = evaluate_batch_insert_case("AC-COLUMN-EXPAND-FAIL", payload)
    assert result["pass"] is True, result


@pytest.mark.parametrize(
    ("field", "value"),
    [
        # 列数没有真的变化。
        ("columns_after", 2),
        ("columns_before", 4),
        # 确认链路没有被走通。
        ("risk_confirmation_asked", False),
        ("risk_confirmation_accepted", False),
        # 没有处于恢复边界内。
        ("rollback_required", False),
        # 结构变化被伪造。
        ("structure_changed", False),
        ("expansion_shapes", 3),
        # 宿主自身判定必须为真。
        ("expansion_ok", False),
    ],
)
def test_expansion_accept_negative_controls(field, value):
    payload = {
        "pass": True,
        "expansion_ok": True,
        "column_policy": "expand-with-confirmation",
        "columns_before": 2,
        "columns_after": 4,
        "risk_confirmation_required": True,
        "risk_confirmation_accepted": True,
        "risk_confirmation_asked": True,
        "rollback_required": True,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "structure_changed": True,
        "expansion_shapes": 4,
        field: value,
    }
    result = evaluate_batch_insert_case("AC-COLUMN-EXPAND-ACCEPT", payload)
    assert result["pass"] is False, result
    assert result["details"], result


@pytest.mark.parametrize(
    ("field", "value"),
    [
        # 没有真的回滚。
        ("rollback_attempted", False),
        ("rollback_succeeded", False),
        # 回滚后文档或结构没有恢复。
        ("columns_after", 4),
        ("structure_changed", True),
        ("expansion_document_unchanged", False),
        ("expansion_shapes", 4),
        # 宿主自身判定必须为真。
        ("expansion_ok", False),
    ],
)
def test_expansion_fail_negative_controls(field, value):
    payload = {
        "pass": True,
        "expansion_ok": True,
        "column_policy": "expand-with-confirmation",
        "columns_before": 2,
        "columns_after": 2,
        "risk_confirmation_required": True,
        "risk_confirmation_accepted": True,
        "risk_confirmation_asked": True,
        "rollback_required": True,
        "rollback_attempted": True,
        "rollback_succeeded": True,
        "structure_changed": False,
        "expansion_shapes": 0,
        "expansion_document_unchanged": True,
        field: value,
    }
    result = evaluate_batch_insert_case("AC-COLUMN-EXPAND-FAIL", payload)
    assert result["pass"] is False, result
    assert result["details"], result


@pytest.mark.parametrize(
    ("field", "value"),
    [
        # 扫描期间改写了候选格。
        ("non_target_cell_write_count", 1),
        ("scan_first_candidate_after", "1. 已有编号#0#0"),
        ("scan_document_unchanged", False),
        ("scan_readonly_ok", False),
        # 含编号的格子不得在查询期间变成 Available。
        ("scan_numbered_cell_state", "Available"),
        # 负向控制不成立时，「无副作用」可能只是空实现。
        ("scan_negative_control_write_ok", False),
    ],
)
def test_scan_readonly_negative_controls(field, value):
    result = evaluate_batch_insert_case("AC-SCAN-READONLY", _scan_readonly_payload(**{field: value}))
    assert result["pass"] is False, result
    assert result["details"], result


def test_column_delete_guard_rejects_without_change():
    result = evaluate_batch_insert_case("AC-COLUMN-DELETE-GUARD", _column_guard_payload("AC-COLUMN-DELETE-GUARD"))
    assert result["pass"] is True, result


def test_strict_column_guard_is_noop():
    result = evaluate_batch_insert_case("AC-COLUMN-STRICT-GUARD", _column_guard_payload("AC-COLUMN-STRICT-GUARD"))
    assert result["pass"] is True, result


def test_expand_decline_is_confirmed_then_noop():
    # Task 1.3 Step 5：能力开启时 2→4 必须先弹扩列确认；用户拒绝后列数与完整指纹不变。
    result = evaluate_batch_insert_case(
        "AC-COLUMN-EXPAND-DECLINE", _column_guard_payload("AC-COLUMN-EXPAND-DECLINE")
    )
    assert result["pass"] is True, result


@pytest.mark.parametrize(
    ("case_id", "field", "value"),
    [
        # 列被删/被加：必须判失败。
        ("AC-COLUMN-DELETE-GUARD", "columns_after", 2),
        ("AC-COLUMN-STRICT-GUARD", "columns_after", 4),
        ("AC-COLUMN-EXPAND-DECLINE", "columns_after", 4),
        # 文档被修改或已开始写入。
        ("AC-COLUMN-DELETE-GUARD", "document_unchanged", False),
        ("AC-COLUMN-DELETE-GUARD", "write_started", True),
        ("AC-COLUMN-STRICT-GUARD", "write_started", True),
        ("AC-COLUMN-EXPAND-DECLINE", "document_unchanged", False),
        ("AC-COLUMN-EXPAND-DECLINE", "write_started", True),
        # 策略字段被伪造。
        ("AC-COLUMN-DELETE-GUARD", "column_policy", "strict-match"),
        ("AC-COLUMN-STRICT-GUARD", "column_policy", "exact-match"),
        ("AC-COLUMN-EXPAND-DECLINE", "column_policy", "reject-strict-mismatch"),
        # 不该出现扩列确认。
        ("AC-COLUMN-STRICT-GUARD", "risk_confirmation_required", True),
        ("AC-COLUMN-STRICT-GUARD", "risk_confirmation_asked", True),
        # 扩列确认链路必须真的被走通：没问过、被接受、或结构变了都判失败。
        ("AC-COLUMN-EXPAND-DECLINE", "risk_confirmation_required", False),
        ("AC-COLUMN-EXPAND-DECLINE", "risk_confirmation_asked", False),
        ("AC-COLUMN-EXPAND-DECLINE", "risk_confirmation_accepted", True),
        ("AC-COLUMN-EXPAND-DECLINE", "structure_changed", True),
        # 生产装配必须真的把扩列默认打开，否则注入路径通过不算数。
        ("AC-COLUMN-EXPAND-DECLINE", "production_expansion_default", False),
        ("AC-COLUMN-EXPAND-DECLINE", "expansion_wiring_matches_production", False),
        # 4→2 必须给出可执行提示。
        ("AC-COLUMN-DELETE-GUARD", "guard_warning_seen", False),
        # 宿主的自身判定也必须为真。
        ("AC-COLUMN-DELETE-GUARD", "guard_ok", False),
        ("AC-COLUMN-EXPAND-DECLINE", "guard_ok", False),
    ],
)
def test_column_guard_negative_controls(case_id, field, value):
    result = evaluate_batch_insert_case(case_id, _column_guard_payload(case_id, **{field: value}))
    assert result["pass"] is False, result
    assert result["details"], result

