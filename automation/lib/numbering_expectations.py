from typing import Any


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
