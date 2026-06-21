from pathlib import Path


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def test_smoke_script_runs_numbering_refresh_leg():
    script_path = _repo_root() / "automation" / "ps" / "Run-BatchInsertE2E-Smoke.ps1"
    text = script_path.read_text(encoding="utf-8")

    assert "test_numbering_refresh_e2e.py" in text
    assert "integration and smoke" in text
    assert "Numbering smoke" in text or "numbering smoke" in text.lower()
