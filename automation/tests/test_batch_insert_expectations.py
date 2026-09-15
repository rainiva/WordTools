from lib.expectations import (
    REQUIRED_BATCH_RESULT_AUDIT_FIELDS,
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
