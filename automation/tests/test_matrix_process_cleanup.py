import json
import os
import shutil
import subprocess
from pathlib import Path

import pytest


def _powershell() -> str:
    executable = shutil.which("powershell.exe")
    if executable is None:
        pytest.skip("Windows PowerShell is required for matrix helper tests")
    return executable


def _run_common_helper(
    common_path: Path,
    case_root: Path,
    body: str,
    extra_environment: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[str]:
    environment = os.environ.copy()
    environment["MATRIX_COMMON_PATH"] = str(common_path)
    environment["MATRIX_CASE_ROOT"] = str(case_root)
    if extra_environment:
        environment.update(extra_environment)
    command = "\n".join(
        [
            '$ErrorActionPreference = "Stop"',
            '. $env:MATRIX_COMMON_PATH',
            body,
        ]
    )
    return subprocess.run(
        [_powershell(), "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        env=environment,
    )


def test_build_plan_requires_rebuild_when_source_is_newer(tmp_path: Path):
    source_root = tmp_path / "source"
    source_root.mkdir()
    source_file = source_root / "current.cs"
    artifact = tmp_path / "WordTools.dll"
    source_file.write_text("source", encoding="utf-8")
    artifact.write_bytes(b"artifact")

    result = _run_common_helper(
        Path(__file__).resolve().parents[1] / "ps" / "Matrix.Common.ps1",
        tmp_path,
        """
$sourceFile = Join-Path (Join-Path $env:MATRIX_CASE_ROOT 'source') 'current.cs'
$artifact = Join-Path $env:MATRIX_CASE_ROOT 'WordTools.dll'
(Get-Item -LiteralPath $artifact).LastWriteTimeUtc = [DateTime]::UtcNow.AddMinutes(-5)
(Get-Item -LiteralPath $sourceFile).LastWriteTimeUtc = [DateTime]::UtcNow
$plan = Get-MatrixBuildPlan -SourceRoot (Join-Path $env:MATRIX_CASE_ROOT 'source') -ArtifactPath $artifact
$plan | ConvertTo-Json -Compress
""",
    )

    assert result.returncode == 0, result.stderr or result.stdout
    payload = json.loads(result.stdout.strip())
    assert payload["build_required"] is True
    assert payload["source_newer_than_artifact"] is True


def test_process_cleanup_pid_diff_never_contains_existing_processes(tmp_path: Path):
    result = _run_common_helper(
        Path(__file__).resolve().parents[1] / "ps" / "Matrix.Common.ps1",
        tmp_path,
        """
$before = @(101, 102)
$after = @(101, 102, 103)
$owned = @(Get-MatrixProcessIdsToStop -Before $before -After $after)
ConvertTo-Json -InputObject ([pscustomobject]@{ values = [int[]]$owned }) -Compress
""",
    )

    assert result.returncode == 0, result.stderr or result.stdout
    assert json.loads(result.stdout.strip())["values"] == [103]


def test_artifact_credentials_include_hashes_and_git_state(tmp_path: Path):
    dll = tmp_path / "WordTools.dll"
    exe = tmp_path / "NumberingRefreshE2E.exe"
    dll.write_bytes(b"dll-content")
    exe.write_bytes(b"e2e-content")

    result = _run_common_helper(
        Path(__file__).resolve().parents[1] / "ps" / "Matrix.Common.ps1",
        tmp_path,
        """
$credentials = Get-MatrixArtifactCredentials `
    -WordToolsDll (Join-Path $env:MATRIX_CASE_ROOT 'WordTools.dll') `
    -E2EExecutable (Join-Path $env:MATRIX_CASE_ROOT 'NumberingRefreshE2E.exe') `
    -Configuration 'Release' `
    -RepoRoot (Get-Location)
$credentials | ConvertTo-Json -Compress
""",
    )

    assert result.returncode == 0, result.stderr or result.stdout
    payload = json.loads(result.stdout.strip())
    assert payload["wordtools_dll_sha256"] == "3ad6bf9805b79706fff2f0575f49cc4213756fb16963529dc8981e811c7e0723"
    assert payload["e2e_exe_sha256"] == "383def558a7911c418267657204b8af9d87e048ec394a20d471b0b30c43c1405"
    assert payload["configuration"] == "Release"
    assert "git_commit" in payload
    assert "git_status_clean" in payload


def test_e2e_build_helper_preserves_nonzero_exit_code(tmp_path: Path):
    fake_dotnet = tmp_path / "dotnet.cmd"
    fake_dotnet.write_text("@echo off\r\nexit /b 7\r\n", encoding="utf-8")
    result = _run_common_helper(
        Path(__file__).resolve().parents[1] / "ps" / "Matrix.Common.ps1",
        tmp_path,
        """
$build = Invoke-MatrixE2ERebuild -ProjectPath 'missing.csproj' -Configuration 'Release'
$build | ConvertTo-Json -Compress
""",
        extra_environment={"PATH": str(tmp_path) + os.pathsep + os.environ["PATH"]},
    )

    assert result.returncode == 0, result.stderr or result.stdout
    assert json.loads(result.stdout.strip())["exit_code"] == 7
