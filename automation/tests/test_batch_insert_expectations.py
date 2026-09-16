import pytest

from lib.expectations import (
    COLUMN_POLICY_VALUES,
    NEW_ROW_SHAPE_VALUES,
    REQUIRED_BATCH_RESULT_AUDIT_FIELDS,
    assert_column_audit_is_consistent,
    assert_new_row_shape_is_consistent,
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
    payload = {
        "case_id": case_id,
        "pass": True,
        "guard_ok": True,
        # 2026-09-16 列数边界变更：两个方向都是同一种「不匹配」拒绝。
        "column_policy": "reject-mismatch",
        "guard_expected_columns": 4 if is_delete else 2,
        "columns_before": 4 if is_delete else 2,
        "columns_after": 4 if is_delete else 2,
        "document_unchanged": True,
        "write_started": False,
        "structure_changed": False,
        "risk_confirmation_required": False,
        "risk_confirmation_asked": False,
        "risk_confirmation_accepted": False,
        "rollback_required": False,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "production_column_capability_switch_absent": True,
        "guard_warning_seen": True,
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


def test_new_row_shape_enum_is_fixed():
    assert NEW_ROW_SHAPE_VALUES == {
        "not-needed",
        "inherited-match",
        "normalized-owned-row",
        "rejected",
        "rolled-back",
    }


@pytest.mark.parametrize(
    "shape",
    ["not-needed", "inherited-match", "normalized-owned-row", "rejected", "rolled-back"],
)
def test_new_row_shape_accepts_only_consistent_combinations(shape):
    payload = {
        "new_row_shape": shape,
        "write_started": shape in ("inherited-match", "normalized-owned-row"),
        "structure_changed": False,
        "rollback_required": shape in ("inherited-match", "normalized-owned-row", "rolled-back"),
        "rollback_attempted": shape == "rolled-back",
        "rollback_succeeded": True if shape == "rolled-back" else None,
    }

    assert_new_row_shape_is_consistent(payload)


@pytest.mark.parametrize(
    ("overrides"),
    [
        # 未知取值不得被接受。
        {"new_row_shape": "whatever"},
        # 历史取值不得复活。
        {"new_row_shape": "expanded"},
        # 没有新增行却报告已经回滚。
        {"new_row_shape": "not-needed", "rollback_attempted": True, "rollback_succeeded": True},
        # 插过行却没有恢复边界，「操作自有」无法成立。
        {"new_row_shape": "normalized-owned-row", "rollback_required": False},
        # 列形恢复不该改变整表列数。
        {"new_row_shape": "normalized-owned-row", "rollback_required": True, "structure_changed": True},
        # 声称回滚过却没有回滚证据。
        {"new_row_shape": "rolled-back", "rollback_attempted": False},
        {"new_row_shape": "rolled-back", "rollback_attempted": True, "rollback_succeeded": False},
        # 恢复被拒绝却已经写入且从未回滚：会留下半成品。
        {
            "new_row_shape": "rejected",
            "write_started": True,
            "rollback_required": True,
            "rollback_attempted": False,
        },
    ],
)
def test_new_row_shape_negative_controls(overrides):
    payload = {
        "new_row_shape": "not-needed",
        "write_started": False,
        "structure_changed": False,
        "rollback_required": False,
        "rollback_attempted": False,
        "rollback_succeeded": None,
    }
    payload.update(overrides)

    with pytest.raises(AssertionError):
        assert_new_row_shape_is_consistent(payload)


def test_new_row_shape_failure_cannot_claim_an_untouched_document():
    # 恢复失败（rejected）却声称已写入且从未回滚：这正是「半成品被当成未改动」的伪造形态。
    payload = {
        "new_row_shape": "rejected",
        "write_started": True,
        "rollback_required": True,
        "rollback_attempted": False,
        "rollback_succeeded": None,
    }

    with pytest.raises(AssertionError):
        assert_new_row_shape_is_consistent(payload)


def test_column_policy_enum_is_fixed():
    assert COLUMN_POLICY_VALUES == {
        "exact-match",
        "reject-mismatch",
        "reject-undetermined",
    }


def _audit_payload(**overrides):
    payload = {
        "column_policy": "exact-match",
        "structure_changed": False,
        "risk_confirmation_required": False,
        "risk_confirmation_accepted": None,
        "rollback_required": False,
        "rollback_attempted": False,
        "rollback_succeeded": None,
        "write_started": True,
    }
    payload.update(overrides)
    return payload


def test_exact_match_audit_is_consistent():
    assert_column_audit_is_consistent(_audit_payload())


def test_reject_mismatch_audit_is_consistent():
    assert_column_audit_is_consistent(
        _audit_payload(column_policy="reject-mismatch", write_started=False)
    )


def test_reject_undetermined_audit_is_consistent():
    assert_column_audit_is_consistent(
        _audit_payload(column_policy="reject-undetermined", write_started=False)
    )


def test_successful_rollback_audit_is_consistent():
    assert_column_audit_is_consistent(
        _audit_payload(
            structure_changed=False,
            rollback_required=True,
            rollback_attempted=True,
            rollback_succeeded=True,
        )
    )


@pytest.mark.parametrize(
    ("overrides"),
    [
        # 未知策略：不允许由用例名或自由文本冒充。
        {"column_policy": "whatever"},
        # 历史取值不得复活。
        {"column_policy": "expand-with-confirmation"},
        {"column_policy": "reject-no-delete"},
        # 拒绝路径却改了结构或已经写入。
        {"column_policy": "reject-mismatch", "structure_changed": True, "write_started": False},
        {"column_policy": "reject-mismatch", "structure_changed": False, "write_started": True},
        {"column_policy": "reject-undetermined", "structure_changed": False, "write_started": True},
        # 拒绝路径却触发回滚，或借用风险确认绕过校验。
        {
            "column_policy": "reject-mismatch",
            "structure_changed": False,
            "write_started": False,
            "rollback_attempted": True,
        },
        {
            "column_policy": "reject-undetermined",
            "structure_changed": False,
            "write_started": False,
            "risk_confirmation_required": True,
        },
        # 回滚结论自相矛盾。
        {"rollback_attempted": True, "rollback_succeeded": False},
        {"rollback_attempted": True, "rollback_required": False},
        {"rollback_attempted": False, "rollback_succeeded": True},
        # 精确匹配却声称改了结构。
        {"column_policy": "exact-match", "structure_changed": True},
    ],
)
def test_column_audit_negative_controls(overrides):
    with pytest.raises(AssertionError):
        assert_column_audit_is_consistent(_audit_payload(**overrides))


def test_expansion_cases_are_removed():
    # 2026-09-16 列数边界变更：自动扩列已删除，这三个用例不得再被当作当前 PASS。
    for case_id in ("AC-COLUMN-EXPAND-ACCEPT", "AC-COLUMN-EXPAND-FAIL", "AC-COLUMN-EXPAND-DECLINE"):
        result = evaluate_batch_insert_case(case_id, {"pass": True})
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
    # Task 1.3 Step 5 的用例已随自动扩列能力删除（2026-09-16 列数边界变更）。
    result = evaluate_batch_insert_case(
        "AC-COLUMN-EXPAND-DECLINE", _column_guard_payload("AC-COLUMN-EXPAND-DECLINE")
    )
    assert result["pass"] is False, result


@pytest.mark.parametrize(
    ("case_id", "field", "value"),
    [
        # 列被删/被加：必须判失败。
        ("AC-COLUMN-DELETE-GUARD", "columns_after", 2),
        ("AC-COLUMN-STRICT-GUARD", "columns_after", 4),
        # 文档被修改或已开始写入。
        ("AC-COLUMN-DELETE-GUARD", "document_unchanged", False),
        ("AC-COLUMN-DELETE-GUARD", "write_started", True),
        ("AC-COLUMN-STRICT-GUARD", "write_started", True),
        ("AC-COLUMN-STRICT-GUARD", "document_unchanged", False),
        # 策略字段被伪造（含历史取值）。
        ("AC-COLUMN-DELETE-GUARD", "column_policy", "reject-no-delete"),
        ("AC-COLUMN-STRICT-GUARD", "column_policy", "exact-match"),
        ("AC-COLUMN-STRICT-GUARD", "column_policy", "reject-undetermined"),
        # 列数不匹配不得借用风险确认绕过校验。
        ("AC-COLUMN-STRICT-GUARD", "risk_confirmation_required", True),
        ("AC-COLUMN-STRICT-GUARD", "risk_confirmation_asked", True),
        # 生产装配里不得重新出现扩列能力开关。
        ("AC-COLUMN-DELETE-GUARD", "production_column_capability_switch_absent", False),
        # 终止提示必须告诉用户程序不会改表。
        ("AC-COLUMN-DELETE-GUARD", "guard_warning_seen", False),
        ("AC-COLUMN-STRICT-GUARD", "guard_warning_seen", False),
        # 宿主的自身判定也必须为真。
        ("AC-COLUMN-DELETE-GUARD", "guard_ok", False),
        ("AC-COLUMN-STRICT-GUARD", "guard_ok", False),
    ],
)
def test_column_guard_negative_controls(case_id, field, value):
    result = evaluate_batch_insert_case(case_id, _column_guard_payload(case_id, **{field: value}))
    assert result["pass"] is False, result
    assert result["details"], result

