"""benchmark CSV owned-row 计数列的 schema 契约（发布阻断修复 Task 7）。

锁定三件事：

1. 产品写出端（BenchmarkLogService.cs）与脚本读取端（BenchmarkCsv.ps1）都包含
   ``inserted_owned_row_count`` / ``normalized_owned_row_count``，且相对顺序固定
   （``skipped_clear_numbering`` 之后、``error_message`` 之前，inserted 在 normalized 前）。
2. 三个性能场景只能显式命名（``PERF-NCOL-2`` / ``PERF-NCOL-4`` /
   ``PERF-CONT-MERGED-NEW-ROW``），脚本不得再靠 ``run_mode + total_files`` 反推。
3. 旧格式日志缺新列时，读取脚本必须给出明确的 schema mismatch，
   不能静默把缺失当 0；compare-benchmark.ps1 的自测必须覆盖这条。
"""

import re
import shutil
import subprocess
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[2]
LOG_SERVICE = REPO_ROOT / "WordTools" / "Services" / "BenchmarkLogService.cs"
BENCHMARK_CSV = REPO_ROOT / "scripts" / "lib" / "BenchmarkCsv.ps1"
CAPTURE_SCRIPT = REPO_ROOT / "scripts" / "capture-benchmark-baseline.ps1"
COMPARE_SCRIPT = REPO_ROOT / "scripts" / "compare-benchmark.ps1"

NEW_COLUMNS = ("inserted_owned_row_count", "normalized_owned_row_count")
SCENARIO_IDS = ("PERF-NCOL-2", "PERF-NCOL-4", "PERF-CONT-MERGED-NEW-ROW")


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _product_header_columns() -> list[str]:
    text = _read(LOG_SERVICE)
    match = re.search(r'private const string Header =\s*"([^"]+)"', text)
    assert match, "BenchmarkLogService.cs 缺少 Header 常量"
    return match.group(1).split(",")


def _ps_header_block() -> str:
    text = _read(BENCHMARK_CSV)
    match = re.search(r"\$script:BenchmarkCsvHeader = @\((.*?)\)", text, re.S)
    assert match, "BenchmarkCsv.ps1 缺少 BenchmarkCsvHeader"
    return match.group(1)


def _assert_counter_column_order(columns: list[str]) -> None:
    assert NEW_COLUMNS[0] in columns, "缺少 inserted_owned_row_count"
    assert NEW_COLUMNS[1] in columns, "缺少 normalized_owned_row_count"
    inserted = columns.index(NEW_COLUMNS[0])
    normalized = columns.index(NEW_COLUMNS[1])
    assert normalized == inserted + 1, "两个计数列必须相邻且 inserted 在前"
    assert columns[inserted - 1] == "skipped_clear_numbering", "计数列必须紧跟 skipped_clear_numbering"
    assert columns[normalized + 1] == "error_message", "计数列之后必须是 error_message"


def test_product_header_has_counter_columns_in_fixed_order():
    _assert_counter_column_order(_product_header_columns())


def test_powershell_header_matches_product_order():
    block = _ps_header_block()
    columns = re.findall(r"'([a-z0-9_]+)'", block)
    _assert_counter_column_order(columns)


def test_scenarios_are_explicitly_named_not_guessed():
    text = _read(BENCHMARK_CSV)
    for scenario in SCENARIO_IDS:
        assert scenario in text, f"BenchmarkCsv.ps1 缺少场景 {scenario}"

    map_match = re.search(r"\$script:BenchmarkScenarioMap = @\{(.*?)\n\}", text, re.S)
    assert map_match, "缺少 BenchmarkScenarioMap"
    map_block = map_match.group(1)
    for scenario in SCENARIO_IDS:
        entry = re.search(rf"'{scenario}' = @\{{([^}}]*)\}}", map_block)
        assert entry, f"场景 {scenario} 未注册进 ScenarioMap"
        # 新场景禁止携带 run_mode/total_files 回退：只能显式 scenario_id 匹配。
        assert "ExplicitOnly" in entry.group(1), f"{scenario} 必须标记 ExplicitOnly，禁止靠 run_mode+total_files 猜场景"
        assert "RunMode" not in entry.group(1), f"{scenario} 不得配置 RunMode 回退"


def test_old_logs_fail_with_explicit_schema_mismatch_never_silent_zero():
    lib_text = _read(BENCHMARK_CSV)
    assert "Assert-BenchmarkCsvSchema" in lib_text, "BenchmarkCsv.ps1 缺少显式 schema 校验函数"
    assert "schema mismatch" in lib_text, "schema 校验必须抛出明确的 schema mismatch"

    compare_text = _read(COMPARE_SCRIPT)
    assert "Assert-BenchmarkCsvSchema" in compare_text, "compare-benchmark.ps1 必须对缺列给出 schema mismatch"
    for column in NEW_COLUMNS:
        assert column in compare_text, f"compare-benchmark.ps1 未引用 {column}"

    capture_text = _read(CAPTURE_SCRIPT)
    for scenario in SCENARIO_IDS:
        assert scenario in capture_text, f"capture-benchmark-baseline.ps1 缺少场景 {scenario}"


def test_compare_self_test_covers_schema_mismatch_and_counter_gates():
    text = _read(COMPARE_SCRIPT)
    self_test = re.search(r"function Invoke-CompareBenchmarkSelfTest \{(.*?)\n\}", text, re.S)
    assert self_test, "缺少 Invoke-CompareBenchmarkSelfTest"
    body = self_test.group(1)
    assert "schema mismatch" in body, "自测必须覆盖旧日志缺列的 schema mismatch 分支"
    for column in NEW_COLUMNS:
        assert column in body, f"自测未覆盖 {column} 门禁"


def test_compare_self_test_exit_zero():
    pwsh = shutil.which("pwsh")
    if pwsh is None:
        pytest.skip("pwsh (PowerShell 7) 不可用；仓库脚本为 UTF-8 no-BOM，禁止用 powershell 5.1 代替")

    completed = subprocess.run(
        [pwsh, "-NoProfile", "-File", str(COMPARE_SCRIPT), "-SelfTest"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    assert completed.returncode == 0, (
        f"compare-benchmark.ps1 -SelfTest 退出码 {completed.returncode}\n"
        f"stdout: {completed.stdout[-2000:]}\nstderr: {completed.stderr[-2000:]}"
    )
