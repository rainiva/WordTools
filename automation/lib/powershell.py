import json
import subprocess
from pathlib import Path
from typing import Any


def parse_json_stdout(stdout: str) -> dict[str, Any]:
    text = stdout.strip()
    if not text:
        raise ValueError("No JSON object found in stdout")

    if text.startswith("{"):
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            pass

    lines = [line.strip() for line in stdout.splitlines() if line.strip()]
    for line in reversed(lines):
        if line.startswith("{") and line.endswith("}"):
            return json.loads(line)
    raise ValueError("No JSON object found in stdout")


def invoke_matrix_script(script_path: Path, parameters: dict[str, str] | None = None) -> dict[str, Any]:
    args = [
        "powershell.exe",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script_path),
    ]

    for key, value in (parameters or {}).items():
        args.extend([f"-{key}", value])

    completed = subprocess.run(
        args,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )

    payload: dict[str, Any] = {}
    if completed.stdout.strip():
        try:
            payload = parse_json_stdout(completed.stdout)
        except ValueError:
            payload = {
                "pass": False,
                "error": "no_json_in_stdout",
                "stdout_excerpt": completed.stdout[-2000:],
            }

    if completed.returncode != 0 and not payload.get("pass", False):
        payload.setdefault("pass", False)
        if completed.stderr.strip():
            payload.setdefault("stderr", completed.stderr)

    return {
        "exit_code": completed.returncode,
        "stdout": completed.stdout,
        "stderr": completed.stderr,
        "payload": payload,
    }
