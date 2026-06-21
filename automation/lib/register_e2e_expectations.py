from typing import Any


def _find_layer(report: dict[str, Any], name: str) -> dict[str, Any]:
    for layer in report.get("layers", []):
        if layer.get("name") == name:
            return layer.get("payload") or {}
    return {}


def evaluate_register_e2e(case_id: str, report: dict[str, Any]) -> dict[str, Any]:
    """Evaluate matrix runner report for registration E2E cases."""
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
        "word_register_success": False,
        "addin_loaded": False,
        "execution_intent": "",
    }

    if case_id != "AC-REG-E2E-01":
        base["details"].append(f"unknown case_id: {case_id}")
        return base

    registration = _find_layer(report, "registration")
    if not registration.get("pass", False):
        base["details"].append("registration layer missing or failed")
        return base

    cases = registration.get("cases") or []
    if not cases:
        base["details"].append("no registration cases in report")
        return base

    reg_case = cases[0]
    execution_intent = str(reg_case.get("execution_intent", ""))
    word_register_success = bool(reg_case.get("word_register_success", False))
    base["execution_intent"] = execution_intent
    base["word_register_success"] = word_register_success

    if execution_intent != "Live":
        base["details"].append("expected Live registration execution_intent")
        return base

    if not word_register_success:
        base["details"].append("word_register_success=false")
        return base

    verify = _find_layer(report, "verify_registration")
    if verify and not verify.get("word_registry_ok", False):
        base["details"].append("word_registry_ok=false")
        return base

    smoke = _find_layer(report, "smoke")
    if not smoke:
        base["details"].append("smoke layer missing")
        return base

    word_smoke = smoke.get("word") or {}
    addin_loaded = bool(word_smoke.get("addin_loaded", False))
    base["addin_loaded"] = addin_loaded

    if smoke.get("mode") != "com_load":
        base["details"].append("expected smoke mode=com_load")
        return base

    if not addin_loaded:
        base["details"].append("word.addin_loaded=false")
        return base

    if not smoke.get("pass", False):
        base["details"].append("smoke layer failed")
        return base

    base["pass"] = True
    return base
