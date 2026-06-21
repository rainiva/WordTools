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
