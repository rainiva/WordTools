from typing import Any


def _evaluate_ac_n01_document_state(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-N01",
        "pass": False,
        "details": [],
    }

    if int(result.get("inline_shape_count", 0)) != 4:
        base["details"].append("expected 4 inline shapes after setup insert")
        return base

    if not bool(result.get("corrupted")):
        base["details"].append("expected corrupted=true after stripping a number")
        return base

    if not bool(result.get("had_gap_before_refresh")):
        base["details"].append("expected wrong number before refresh (sequence gap)")
        return base

    if not bool(result.get("has_sequential_numbered_descriptions")):
        base["details"].append("expected sequential numbered descriptions after refresh")
        return base

    if not bool(result.get("refresh_success_seen")):
        base["details"].append("expected refresh success notification")
        return base

    informations = result.get("informations") or []
    if not any("表格编号已刷新完成" in str(item) for item in informations):
        base["details"].append("expected 表格编号已刷新完成 in informations")
        return base

    base["pass"] = True
    base["details"].append("insert 4 images, corrupt 2nd number, refresh restores 1-4 sequence")
    return base


def evaluate_numbering_refresh_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate headless numbering refresh E2E payload (AC-N01)."""
    case_id = case_id.upper()
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
    }

    if case_id != "AC-N01":
        base["details"].append(f"unsupported case: {case_id}")
        return base

    if not bool(result.get("pass")):
        base["details"].append("runner reported pass=false")
        if result.get("error"):
            base["details"].append(str(result["error"]))
        return base

    return _evaluate_ac_n01_document_state(result)


def evaluate_ribbon_numbering_refresh_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate Ribbon FlaUI numbering refresh E2E payload (AC-RIBBON-N01)."""
    case_id = case_id.upper()
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
        "ribbon_refresh_clicked": bool(result.get("ribbon_refresh_clicked", False)),
        "execution_mode": str(result.get("execution_mode", "")),
    }

    if case_id != "AC-RIBBON-N01":
        base["details"].append(f"unsupported case: {case_id}")
        return base

    if not base["ribbon_refresh_clicked"]:
        base["details"].append("ribbon_refresh_clicked=false")
        return base

    if base["execution_mode"] != "ribbon_flaui":
        base["details"].append("expected execution_mode=ribbon_flaui")
        return base

    if not bool(result.get("pass")):
        base["details"].append("runner reported pass=false")
        if result.get("error"):
            base["details"].append(str(result["error"]))
        return base

    state = _evaluate_ac_n01_document_state(result)
    base["pass"] = state["pass"]
    if not state["pass"]:
        base["details"] = list(state.get("details") or [])
    return base
