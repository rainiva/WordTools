from typing import Any


def evaluate_ac_r01_logging(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-R01",
        "pass": False,
        "details": [],
    }

    if not result.get("pass", False):
        base["details"].append("host reported pass=false")
        return base

    steps = result.get("toggle_steps") or []
    if len(steps) != 4:
        base["details"].append(f"expected 4 toggle steps, got {len(steps)}")
        return base

    for index, step in enumerate(steps, start=1):
        if not step.get("pass", False):
            base["details"].append(f"toggle step {index} failed")
            return base
        if step.get("registry_detailed") != step.get("requested_detailed"):
            base["details"].append(f"step {index} detailed logging registry mismatch")
            return base
        if step.get("registry_benchmark") != step.get("requested_benchmark"):
            base["details"].append(f"step {index} benchmark logging registry mismatch")
            return base

    base["pass"] = True
    base["details"].append("logging toggles persisted to HKCU\\Software\\WordTools")
    return base


def evaluate_ac_r02_about(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-R02",
        "pass": False,
        "details": [],
    }

    expected_version = str(result.get("expected_version", "")).strip()
    about_text = str(result.get("about_dialog_text", "")).strip()
    if not expected_version:
        base["details"].append("expected_version missing")
        return base

    version_tag = f"v{expected_version}"
    if version_tag not in about_text and expected_version not in about_text:
        base["details"].append(f"about text missing version {expected_version}")
        return base

    base["pass"] = bool(result.get("pass", False))
    if not base["pass"]:
        base["details"].append("host reported pass=false")
        return base

    base["details"].append("about dialog shows version.json version")
    return base


def evaluate_ac_cfg01_config_echo(result: dict[str, Any]) -> dict[str, Any]:
    base: dict[str, Any] = {
        "case_id": "AC-CFG-01",
        "pass": False,
        "details": [],
    }

    if not result.get("pass", False):
        base["details"].append("host reported pass=false")
        return base

    saved = str(result.get("saved_folder_path", "")).strip().rstrip("\\")
    peek = str(result.get("peek_folder_path", "")).strip().rstrip("\\")
    if not saved or saved.lower() != peek.lower():
        base["details"].append("peek folder path does not match saved folder path")
        return base

    if not bool(result.get("peek_include_root_images")):
        base["details"].append("expected include_root_images=true on reopen")
        return base

    if bool(result.get("peek_include_subfolder_images")):
        base["details"].append("expected include_subfolder_images=false on reopen")
        return base

    if not bool(result.get("form_reopened")):
        base["details"].append("expected form reopen after first insert")
        return base

    base["pass"] = True
    base["details"].append("insert form echoes saved folder/options for same document")
    return base
