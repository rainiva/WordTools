from lib.expectations import evaluate_batch_insert_ui_case
from lib.ribbon_expectations import evaluate_ribbon_batch_insert_case


def _ribbon_b03_payload(*, ribbon_clicked: bool, execution_mode: str, inline_shape_count: int = 4) -> dict:
    return {
        "case_id": "AC-RIBBON-B03",
        "pass": ribbon_clicked and inline_shape_count == 4,
        "ribbon_clicked": ribbon_clicked,
        "execution_mode": execution_mode,
        "ui_flow_started": True,
        "form_clicked": True,
        "progress_seen": True,
        "completion_seen": True,
        "inline_shape_count": inline_shape_count,
        "expected_image_count": 4,
        "has_numbered_description": True,
        "table_row_count": 8,
        "min_table_row_count": 8,
    }


def test_evaluate_ribbon_batch_insert_ac_ribbon_b03_passes():
    payload = _ribbon_b03_payload(ribbon_clicked=True, execution_mode="ribbon_flaui")
    ui_eval = evaluate_batch_insert_ui_case("AC-UI-B03", payload)
    assert ui_eval["pass"] is True

    outcome = evaluate_ribbon_batch_insert_case("AC-RIBBON-B03", payload)

    assert outcome["pass"] is True
    assert outcome["ribbon_clicked"] is True
    assert outcome["execution_mode"] == "ribbon_flaui"


def test_evaluate_ribbon_batch_insert_fails_without_ribbon_click():
    payload = _ribbon_b03_payload(ribbon_clicked=False, execution_mode="ribbon_flaui")

    outcome = evaluate_ribbon_batch_insert_case("AC-RIBBON-B03", payload)

    assert outcome["pass"] is False
    assert any("ribbon_clicked" in detail for detail in outcome["details"])


def test_evaluate_ribbon_batch_insert_fails_with_wrong_execution_mode():
    payload = _ribbon_b03_payload(ribbon_clicked=True, execution_mode="flaui")

    outcome = evaluate_ribbon_batch_insert_case("AC-RIBBON-B03", payload)

    assert outcome["pass"] is False
    assert any("execution_mode" in detail for detail in outcome["details"])
