from lib.numbering_expectations import evaluate_ribbon_numbering_refresh_case


def _ribbon_n01_payload(*, ribbon_refresh_clicked: bool, execution_mode: str, sequential: bool = True) -> dict:
    return {
        "case_id": "AC-RIBBON-N01",
        "pass": ribbon_refresh_clicked and sequential,
        "execution_mode": execution_mode,
        "ribbon_refresh_clicked": ribbon_refresh_clicked,
        "inline_shape_count": 4,
        "corrupted": True,
        "had_gap_before_refresh": True,
        "has_sequential_numbered_descriptions": sequential,
        "refresh_success_seen": True,
        "informations": ["表格编号已刷新完成！"],
    }


def test_evaluate_ribbon_numbering_ac_ribbon_n01_passes():
    payload = _ribbon_n01_payload(ribbon_refresh_clicked=True, execution_mode="ribbon_flaui")

    outcome = evaluate_ribbon_numbering_refresh_case("AC-RIBBON-N01", payload)

    assert outcome["pass"] is True
    assert outcome["ribbon_refresh_clicked"] is True
    assert outcome["execution_mode"] == "ribbon_flaui"


def test_evaluate_ribbon_numbering_fails_without_ribbon_click():
    payload = _ribbon_n01_payload(ribbon_refresh_clicked=False, execution_mode="ribbon_flaui")

    outcome = evaluate_ribbon_numbering_refresh_case("AC-RIBBON-N01", payload)

    assert outcome["pass"] is False
    assert any("ribbon_refresh_clicked" in detail for detail in outcome["details"])


def test_evaluate_ribbon_numbering_fails_with_wrong_execution_mode():
    payload = _ribbon_n01_payload(ribbon_refresh_clicked=True, execution_mode="headless")

    outcome = evaluate_ribbon_numbering_refresh_case("AC-RIBBON-N01", payload)

    assert outcome["pass"] is False
    assert any("execution_mode" in detail for detail in outcome["details"])
