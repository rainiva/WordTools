from pathlib import Path

import pytest

from lib.register_e2e_expectations import evaluate_register_e2e
from lib.runner import MatrixTestRunner


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _release_dll(repo_root: Path) -> Path:
    return repo_root / "WordTools" / "bin" / "Release" / "WordTools.dll"


def _needs_admin(report: dict) -> bool:
    needles = (
        "elevated administrator",
        "Live register requires",
    )
    for layer in report.get("layers", []):
        payload = layer.get("payload") or {}
        blob = " ".join(
            str(payload.get(key, ""))
            for key in ("stderr", "stdout_excerpt", "error", "note")
        )
        if any(needle.lower() in blob.lower() for needle in needles):
            return True
        for case in payload.get("cases") or []:
            case_blob = str(case.get("stderr", ""))
            if any(needle.lower() in case_blob.lower() for needle in needles):
                return True
    return False


def _word_running(report: dict) -> bool:
    for layer in report.get("layers", []):
        payload = layer.get("payload") or {}
        stderr = str(payload.get("stderr", ""))
        if "Word is already running" in stderr:
            return True
        error = str(payload.get("error", ""))
        if "Word is already running" in error:
            return True
    return False


@pytest.mark.integration
@pytest.mark.standard
def test_register_e2e_word64_live_loads_addin():
    repo_root = _repo_root()
    core_path = repo_root / "Installer.Core.ps1"
    if not core_path.exists():
        pytest.skip("Installer.Core.ps1 not present")

    if not _release_dll(repo_root).exists():
        pytest.skip("Release build missing; run msbuild WordTools.sln /p:Configuration=Release")

    config_path = repo_root / "automation" / "configs" / "word64_register_e2e.json"
    if not config_path.exists():
        pytest.fail("word64_register_e2e.json missing")

    runner = MatrixTestRunner(repo_root=repo_root, config_path=config_path)
    report = runner.run()

    if _word_running(report):
        pytest.skip("Word is running; close Word before integration test")

    if _needs_admin(report):
        pytest.skip("Live register requires elevated administrator PowerShell")

    evaluation = evaluate_register_e2e("AC-REG-E2E-01", report)
    assert evaluation["pass"] is True, evaluation
