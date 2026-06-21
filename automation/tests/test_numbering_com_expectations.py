from lib.numbering_expectations import evaluate_com_numbering_refresh_case


def _com_n01_payload(*, execution_path: str, com_refresh_invoked: bool, sequential: bool = True) -> dict:
    return {
        "case_id": "AC-COM-N01",
        "pass": com_refresh_invoked and sequential,
        "execution_path": execution_path,
        "com_refresh_invoked": com_refresh_invoked,
        "inline_shape_count": 4,
        "corrupted": True,
        "had_gap_before_refresh": True,
        "has_sequential_numbered_descriptions": sequential,
        "refresh_success_seen": True,
        "informations": ["表格编号已刷新完成！"],
    }


def test_evaluate_com_numbering_ac_com_n01_passes():
    payload = _com_n01_payload(
        execution_path="com_automation_refresh",
        com_refresh_invoked=True,
    )

    outcome = evaluate_com_numbering_refresh_case("AC-COM-N01", payload)

    assert outcome["pass"] is True
    assert outcome["execution_path"] == "com_automation_refresh"
    assert outcome["com_refresh_invoked"] is True


def test_evaluate_com_numbering_fails_without_com_invoke():
    payload = _com_n01_payload(
        execution_path="com_automation_refresh",
        com_refresh_invoked=False,
    )

    outcome = evaluate_com_numbering_refresh_case("AC-COM-N01", payload)

    assert outcome["pass"] is False
    assert any("com_refresh_invoked" in detail for detail in outcome["details"])


def test_evaluate_com_numbering_fails_with_wrong_execution_path():
    payload = _com_n01_payload(
        execution_path="headless",
        com_refresh_invoked=True,
    )

    outcome = evaluate_com_numbering_refresh_case("AC-COM-N01", payload)

    assert outcome["pass"] is False
    assert any("execution_path" in detail for detail in outcome["details"])
