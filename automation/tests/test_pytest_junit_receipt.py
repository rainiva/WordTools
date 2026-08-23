import json
import shutil
import subprocess
from pathlib import Path

import pytest


def _powershell() -> str:
    executable = shutil.which("powershell.exe")
    if executable is None:
        pytest.skip("Windows PowerShell is required for JUnit receipt tests")
    return executable


def _run_receipt(tmp_path: Path, xml: str | None, child_exit_code: int = 0):
    path = tmp_path / "result.xml"
    if xml is not None:
        path.write_text(xml, encoding="utf-8")

    script = Path(__file__).resolve().parents[1] / "ps" / "Test-PytestJUnitReceipt.ps1"
    return subprocess.run(
        [
            _powershell(),
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script),
            "-Path",
            str(path),
            "-ChildExitCode",
            str(child_exit_code),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )


def _suite(tests: int = 2, skipped: int = 0, failures: int = 0, errors: int = 0) -> str:
    return (
        f'<testsuite name="word" tests="{tests}" skipped="{skipped}" '
        f'failures="{failures}" errors="{errors}"></testsuite>'
    )


def test_green_receipt_passes_and_reports_counts(tmp_path: Path):
    result = _run_receipt(tmp_path, f"<testsuites>{_suite()}</testsuites>")
    assert result.returncode == 0, result.stderr or result.stdout
    payload = json.loads(result.stdout)
    assert payload["pass"] is True
    assert payload["tests"] == 2
    assert payload["skipped"] == 0
    assert payload["failures"] == 0
    assert payload["errors"] == 0


@pytest.mark.parametrize(
    ("xml", "child_exit_code"),
    [
        (f"<testsuites>{_suite()}</testsuites>", 1),
        (f"<testsuites>{_suite(tests=0)}</testsuites>", 0),
        (f"<testsuites>{_suite(skipped=1)}</testsuites>", 0),
        (f"<testsuites>{_suite(failures=1)}</testsuites>", 0),
        (f"<testsuites>{_suite(errors=1)}</testsuites>", 0),
    ],
)
def test_receipt_fails_closed_for_bad_outcomes(tmp_path: Path, xml: str, child_exit_code: int):
    result = _run_receipt(tmp_path, xml, child_exit_code)
    assert result.returncode == 1
    assert json.loads(result.stdout)["pass"] is False


def test_missing_xml_fails_closed(tmp_path: Path):
    result = _run_receipt(tmp_path, None)
    assert result.returncode == 1
    assert json.loads(result.stdout)["pass"] is False


def test_corrupt_xml_fails_closed(tmp_path: Path):
    result = _run_receipt(tmp_path, "<testsuites>")
    assert result.returncode == 1
    assert json.loads(result.stdout)["pass"] is False


def test_missing_count_attribute_fails_closed(tmp_path: Path):
    result = _run_receipt(tmp_path, '<testsuites><testsuite name="word" tests="1"></testsuite></testsuites>')
    assert result.returncode == 1
    assert json.loads(result.stdout)["pass"] is False
