from lib.numbering_expectations import evaluate_numbering_refresh_case


def test_evaluate_ac_n01_refresh_restores_sequence_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N01",
        {
            "case_id": "AC-N01",
            "pass": True,
            "inline_shape_count": 4,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n01_fails_when_sequence_still_broken():
    result = evaluate_numbering_refresh_case(
        "AC-N01",
        {
            "case_id": "AC-N01",
            "pass": True,
            "inline_shape_count": 4,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "has_sequential_numbered_descriptions": False,
            "refresh_success_seen": True,
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n01_fails_without_refresh_success_message():
    result = evaluate_numbering_refresh_case(
        "AC-N01",
        {
            "case_id": "AC-N01",
            "pass": True,
            "inline_shape_count": 4,
            "corrupted": True,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": False,
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n01a_nodoc_guard_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N01a-NODOC",
        {
            "case_id": "AC-N01a-NODOC",
            "pass": True,
            "inline_shape_count": 0,
            "inline_shape_count_before": 0,
            "refresh_success_seen": False,
            "warnings": ["请先打开一个 Word 文档"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n01a_outside_table_guard_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N01a-NOTABLE",
        {
            "case_id": "AC-N01a-NOTABLE",
            "pass": True,
            "inline_shape_count": 0,
            "inline_shape_count_before": 0,
            "refresh_success_seen": False,
            "warnings": ["请先将光标放在需要刷新编号的表格中"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n01a_fails_when_success_message_shown():
    result = evaluate_numbering_refresh_case(
        "AC-N01a-NODOC",
        {
            "case_id": "AC-N01a-NODOC",
            "pass": True,
            "inline_shape_count": 0,
            "inline_shape_count_before": 0,
            "refresh_success_seen": True,
            "warnings": ["请先打开一个 Word 文档"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n01b_partial_refresh_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N01b",
        {
            "case_id": "AC-N01b",
            "pass": True,
            "inline_shape_count": 4,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "refresh_from_row": 5,
            "first_number_before_refresh": 1,
            "first_number_after_refresh": 1,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n01b_fails_when_first_number_changes():
    result = evaluate_numbering_refresh_case(
        "AC-N01b",
        {
            "case_id": "AC-N01b",
            "pass": True,
            "inline_shape_count": 4,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "first_number_before_refresh": 1,
            "first_number_after_refresh": 2,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n02_clear_and_refresh_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N02",
        {
            "case_id": "AC-N02",
            "pass": True,
            "inline_shape_count": 4,
            "cleared_second_number": True,
            "had_gap_before_refresh": True,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n02_fails_without_cleared_flag():
    result = evaluate_numbering_refresh_case(
        "AC-N02",
        {
            "case_id": "AC-N02",
            "pass": True,
            "inline_shape_count": 4,
            "cleared_second_number": False,
            "had_gap_before_refresh": True,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n03_native_numbering_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N03",
        {
            "case_id": "AC-N03",
            "pass": True,
            "inline_shape_count": 4,
            "has_native_list_numbering": True,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "warnings": [],
            "errors": [],
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n03_fails_without_native_list():
    result = evaluate_numbering_refresh_case(
        "AC-N03",
        {
            "case_id": "AC-N03",
            "pass": True,
            "inline_shape_count": 4,
            "has_native_list_numbering": False,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n03_fails_when_refresh_numbers_are_not_exact():
    result = evaluate_numbering_refresh_case(
        "AC-N03",
        {
            "case_id": "AC-N03",
            "pass": True,
            "inline_shape_count": 4,
            "has_native_list_numbering": True,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "leading_numbers_after_refresh": [1, 2, 4, 5],
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "warnings": [],
            "errors": [],
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n03_fails_when_host_reports_warning_or_error():
    result = evaluate_numbering_refresh_case(
        "AC-N03",
        {
            "case_id": "AC-N03",
            "pass": True,
            "inline_shape_count": 4,
            "has_native_list_numbering": True,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "has_sequential_numbered_descriptions": True,
            "refresh_success_seen": True,
            "warnings": ["unexpected warning"],
            "errors": [],
            "informations": ["表格编号已刷新完成！"],
        },
    )
    assert result["pass"] is False


def test_evaluate_ac_n04_undo_redo_passes():
    result = evaluate_numbering_refresh_case(
        "AC-N04",
        {
            "case_id": "AC-N04",
            "pass": True,
            "has_native_list_numbering": True,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "state_changed_before_undo": True,
            "restored_after_one_undo": True,
            "restored_after_redo": True,
            "has_sequential_numbered_descriptions": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "refresh_success_seen": True,
            "warnings": [],
            "errors": [],
        },
    )
    assert result["pass"] is True


def test_evaluate_ac_n04_fails_when_undo_does_not_restore_snapshot():
    result = evaluate_numbering_refresh_case(
        "AC-N04",
        {
            "case_id": "AC-N04",
            "pass": True,
            "has_native_list_numbering": True,
            "corrupted": True,
            "had_gap_before_refresh": True,
            "state_changed_before_undo": True,
            "restored_after_one_undo": False,
            "restored_after_redo": True,
            "has_sequential_numbered_descriptions": True,
            "leading_numbers_after_refresh": [1, 2, 3, 4],
            "refresh_success_seen": True,
            "warnings": [],
            "errors": [],
        },
    )
    assert result["pass"] is False
