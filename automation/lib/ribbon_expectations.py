from typing import Any

from lib.expectations import evaluate_batch_insert_ui_case


def evaluate_ribbon_batch_insert_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate Ribbon FlaUI batch-insert E2E payload."""
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
        "ribbon_clicked": bool(result.get("ribbon_clicked", False)),
        "execution_mode": str(result.get("execution_mode", "")),
    }

    if case_id != "AC-RIBBON-B03":
        base["details"].append(f"unknown case_id: {case_id}")
        return base

    if not base["ribbon_clicked"]:
        base["details"].append("ribbon_clicked=false")
        return base

    if base["execution_mode"] != "ribbon_flaui":
        base["details"].append("expected execution_mode=ribbon_flaui")
        return base

    ui_payload = dict(result)
    ui_payload["case_id"] = "AC-UI-B03"
    ui_eval = evaluate_batch_insert_ui_case("AC-UI-B03", ui_payload)
    base["pass"] = ui_eval["pass"]
    if not ui_eval["pass"]:
        base["details"] = list(ui_eval.get("details") or [])
    return base
