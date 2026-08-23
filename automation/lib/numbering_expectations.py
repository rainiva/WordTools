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

    if not bool(result.get("corrupted")) and not bool(result.get("cleared_second_number")):
        base["details"].append("expected corrupted=true or cleared_second_number=true before refresh")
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


def _evaluate_ac_n01a_guard(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
    }

    expected_warning = {
        "AC-N01A-NODOC": "请先打开一个 Word 文档",
        "AC-N01A-NOTABLE": "请先将光标放在需要刷新编号的表格中",
    }.get(case_id.upper())

    if expected_warning is None:
        base["details"].append(f"unsupported guard case: {case_id}")
        return base

    if bool(result.get("refresh_success_seen")):
        base["details"].append("expected no refresh success notification for guard case")
        return base

    warnings = [str(item) for item in (result.get("warnings") or [])]
    if not any(expected_warning in warning for warning in warnings):
        base["details"].append(f"expected warning containing: {expected_warning}")
        return base

    before = int(result.get("inline_shape_count_before", -1))
    after = int(result.get("inline_shape_count", -1))
    if before < 0 or after != before:
        base["details"].append("expected inline_shape_count unchanged after guard refresh")
        return base

    base["pass"] = True
    base["details"].append("guard warning shown; document unchanged")
    return base


def _evaluate_ac_n03_native_numbering(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-N03",
        "pass": False,
        "details": [],
    }

    if int(result.get("inline_shape_count", 0)) != 4:
        base["details"].append("expected 4 inline shapes after native insert")
        return base

    if not bool(result.get("has_native_list_numbering")):
        base["details"].append("expected has_native_list_numbering=true after insert")
        return base

    if result.get("had_gap_before_refresh") is not True:
        base["details"].append("expected had_gap_before_refresh=true")
        return base

    if result.get("leading_numbers_after_refresh") != [1, 2, 3, 4]:
        base["details"].append("expected leading_numbers_after_refresh=[1, 2, 3, 4]")
        return base

    if result.get("refresh_success_seen") is not True:
        base["details"].append("expected refresh_success_seen=true")
        return base

    if result.get("warnings") != []:
        base["details"].append("expected warnings=[]")
        return base

    if result.get("errors") != []:
        base["details"].append("expected errors=[]")
        return base

    state = _evaluate_ac_n01_document_state(result)
    if not state["pass"]:
        base["details"] = list(state.get("details") or [])
        return base

    base["pass"] = True
    base["details"].append("native insert + refresh restores sequential numbering")
    return base


def _evaluate_ac_n04_undo_redo(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-N04",
        "pass": False,
        "details": [],
    }

    required_true = (
        "has_native_list_numbering",
        "corrupted",
        "had_gap_before_refresh",
        "state_changed_before_undo",
        "restored_after_one_undo",
        "restored_after_redo",
        "has_sequential_numbered_descriptions",
        "refresh_success_seen",
    )
    missing = [name for name in required_true if result.get(name) is not True]
    if missing:
        base["details"].append("expected true fields: " + ", ".join(missing))
        return base

    if result.get("warnings") != [] or result.get("errors") != []:
        base["details"].append("expected no warning/error during undo/redo refresh")
        return base

    if result.get("leading_numbers_after_refresh") != [1, 2, 3, 4]:
        base["details"].append("expected redo state leading_numbers_after_refresh=[1, 2, 3, 4]")
        return base

    base["pass"] = True
    base["details"].append("one custom undo restores the corrupted state and redo restores refreshed numbering")
    return base


def _evaluate_ac_n00_list_probe(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-N00-LIST-PROBE",
        "pass": False,
        "details": [],
    }

    if not bool(result.get("pass")):
        base["details"].append("runner reported pass=false")
        if result.get("error"):
            base["details"].append(str(result["error"]))
        return base

    expected_first = [7, 8, 9, 10]
    expected_second = [1, 2]
    if result.get("first_list_values") != expected_first:
        base["details"].append(f"expected first_list_values={expected_first!r}")
        return base

    if result.get("first_list_values_after_second_list") != expected_first:
        base["details"].append(
            "expected first_list_values_after_second_list to remain "
            f"{expected_first!r}"
        )
        return base

    if result.get("second_list_values") != expected_second:
        base["details"].append(f"expected second_list_values={expected_second!r}")
        return base

    if result.get("content_preserved") is not True:
        base["details"].append("expected content_preserved=true")
        return base

    if result.get("alignment_preserved") is not True:
        base["details"].append("expected alignment_preserved=true")
        return base

    base["pass"] = True
    base["details"].append("fresh ListTemplate numbering is isolated and preserves cell content/alignment")
    return base


def evaluate_numbering_refresh_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate headless numbering refresh E2E payload (AC-N01 / AC-N01a)."""
    case_id = case_id.upper()
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
    }

    if case_id == "AC-N00-LIST-PROBE":
        return _evaluate_ac_n00_list_probe(result)

    if case_id.upper() in {"AC-N01A-NODOC", "AC-N01A-NOTABLE"}:
        if not bool(result.get("pass")):
            base["details"].append("runner reported pass=false")
            if result.get("error"):
                base["details"].append(str(result["error"]))
            return base
        return _evaluate_ac_n01a_guard(case_id, result)

    if case_id == "AC-N01B":
        if not bool(result.get("pass")):
            base["details"].append("runner reported pass=false")
            if result.get("error"):
                base["details"].append(str(result["error"]))
            return base

        before = int(result.get("first_number_before_refresh", -1))
        after = int(result.get("first_number_after_refresh", -1))
        if before < 0 or after != before:
            base["details"].append("expected first numbered row unchanged after partial refresh")
            return base

        state = _evaluate_ac_n01_document_state(result)
        base["pass"] = state["pass"]
        if not state["pass"]:
            base["details"] = list(state.get("details") or [])
        return base

    if case_id == "AC-N02":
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

    if case_id == "AC-N03":
        if not bool(result.get("pass")):
            base["details"].append("runner reported pass=false")
            if result.get("error"):
                base["details"].append(str(result["error"]))
            return base

        return _evaluate_ac_n03_native_numbering(result)

    if case_id == "AC-N04":
        if not bool(result.get("pass")):
            base["details"].append("runner reported pass=false")
            if result.get("error"):
                base["details"].append(str(result["error"]))
            return base

        return _evaluate_ac_n04_undo_redo(result)

    if case_id != "AC-N01":
        base["details"].append(f"unsupported case: {case_id}")
        return base

    if not bool(result.get("pass")):
        base["details"].append("runner reported pass=false")
        if result.get("error"):
            base["details"].append(str(result["error"]))
        return base

    return _evaluate_ac_n01_document_state(result)


def evaluate_com_numbering_refresh_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate registered add-in COM numbering refresh E2E payload (AC-COM-N01)."""
    case_id = case_id.upper()
    base: dict[str, Any] = {
        "case_id": case_id,
        "pass": False,
        "details": [],
        "execution_path": str(result.get("execution_path", "")),
        "com_refresh_invoked": bool(result.get("com_refresh_invoked", False)),
    }

    if case_id != "AC-COM-N01":
        base["details"].append(f"unsupported case: {case_id}")
        return base

    if not base["com_refresh_invoked"]:
        base["details"].append("com_refresh_invoked=false")
        return base

    if base["execution_path"] != "com_automation_refresh":
        base["details"].append("expected execution_path=com_automation_refresh")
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
