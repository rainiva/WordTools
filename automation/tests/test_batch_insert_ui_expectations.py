from lib.expectations import evaluate_batch_insert_ui_case


def _ui_payload(**overrides):
    base = {
        "pass": True,
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
    }
    base.update(overrides)
    return base


def test_evaluate_ac_ui_b03_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B03",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_numbered_description=True,
            table_row_count=12,
            min_table_row_count=8,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b05_no_numbering_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B05",
        _ui_payload(
            inline_shape_count=1,
            expected_image_count=1,
            has_numbered_description=False,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b07_root_only_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B07",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_subfolder_title=False,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b08_subfolder_title_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B08",
        _ui_payload(
            inline_shape_count=25,
            expected_image_count=25,
            has_subfolder_title=True,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b09_no_description_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B09",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_numbered_description=False,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b10_number_after_center_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B10",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_number_after_description=True,
            has_center_aligned_numbered_description=True,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b11_folder_name_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B11",
        _ui_payload(
            inline_shape_count=25,
            expected_image_count=25,
            has_folder_name_description=True,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b12_manual_description_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B12",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_numbered_description=True,
            has_manual_description_rows=True,
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b14_number_before_left_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B14",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            has_numbered_description=True,
            has_left_aligned_numbered_description=True,
        ),
    )
    assert result["pass"] is True


def _guard_payload(**overrides):
    base = {
        "pass": True,
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": False,
        "inline_shape_count": 0,
        "expected_image_count": 0,
        "expect_zero_images": True,
    }
    base.update(overrides)
    return base


def test_evaluate_ac_ui_b01_guard_not_in_table_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B01",
        _guard_payload(warnings=["请先选中一个表格！"]),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b02_guard_not_first_column_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B02",
        _guard_payload(warnings=["请将光标置于表格左侧单元格！"]),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_b01_guard_fails_without_warning():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-B01",
        _guard_payload(warnings=[]),
    )
    assert result["pass"] is False


def test_evaluate_ac_ui_cancel_passes():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-CANCEL",
        _ui_payload(
            inline_shape_count=2,
            expected_image_count=4,
            progress_seen=True,
            cancelled=True,
            success_count=2,
            warnings=["操作已取消。已插入 2 张图片"],
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_cancel_fails_when_not_cancelled():
    result = evaluate_batch_insert_ui_case(
        "AC-UI-CANCEL",
        _ui_payload(
            inline_shape_count=4,
            expected_image_count=4,
            cancelled=False,
            success_count=4,
        ),
    )
    assert result["pass"] is False


def test_evaluate_ac_ui_cancel_accepts_a_partial_batch():
    # 24 张的批次：取消后写入任意「未完成」数量都算通过（不再固定 1..3）。
    result = evaluate_batch_insert_ui_case(
        "AC-UI-CANCEL",
        _ui_payload(
            inline_shape_count=9,
            expected_image_count=24,
            progress_seen=True,
            cancelled=True,
            success_count=9,
            warnings=["操作已取消。已插入 9 张图片"],
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_cancel_accepts_cancelling_before_the_first_image():
    # direct 路径的取消注入点可能早于第一张图片完成：0 张也算合法取消
    # （PreserveCompleted 语义下没有已完成项需要保留）。
    result = evaluate_batch_insert_ui_case(
        "AC-UI-CANCEL",
        _ui_payload(
            inline_shape_count=0,
            expected_image_count=24,
            progress_seen=True,
            cancelled=True,
            success_count=0,
            warnings=["操作已取消。已插入 0 张图片"],
        ),
    )
    assert result["pass"] is True


def test_evaluate_ac_ui_cancel_fails_when_the_batch_completed():
    # 声称取消、但成功数等于计划总数 ⇒ 实际跑完了，必须判失败。
    result = evaluate_batch_insert_ui_case(
        "AC-UI-CANCEL",
        _ui_payload(
            inline_shape_count=24,
            expected_image_count=24,
            progress_seen=True,
            cancelled=True,
            success_count=24,
            warnings=["操作已取消。已插入 24 张图片"],
        ),
    )
    assert result["pass"] is False
