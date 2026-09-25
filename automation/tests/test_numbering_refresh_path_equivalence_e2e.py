"""编号刷新唯一计划路径等价性特征集（真 Word，integration 档）。

Task 6 取证时生产侧有三条互斥路径（planner / regex 快路径 / InlineShapes 慢路径），
不等价组合以 xfail(strict=True) 登记为 committed-RED。Task 7 删除三分支、只保留
Reader → Planner → Executor 唯一路径后，本模块翻正为全 GREEN，并锁定三件事：

- 投影：反射调用 WordNumberingSnapshotReader.ReadRows + NumberingRefreshPlanner.CreatePlan
  （纯读、无副作用）导出逐操作 Operations 序列；
- 实跑：反射调用 TableNumberingService.RefreshTableNumberingWithResult，逐格 before/after
  差分实际效果，并把执行计数（attempted/succeeded/failures）与「投影 ∩ scanStart 过滤」对齐；
- 派发：progress 文案只允许出现唯一路径标志；regex/slow 文案一旦出现即为第二语义路径复活
  （回归哨兵，见 PathEquivalenceRunner.DetectPath）。

断言口径：投影 ∩ scanStart 过滤 == 真实效果。光标之前的行（row < scanStart）执行侧按契约
跳过（Clear 除外），因此这些格子必须保持原样——投影里被过滤掉的写操作不得产生任何落笔。
"""

from pathlib import Path

import pytest

from lib.e2e_tiers import numbering_case_tier_marks
from lib.powershell import invoke_matrix_script

pytestmark = pytest.mark.integration


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


# planner 投影快照（锁定语义；来自 2026-09-25 真 Word 证据批次，双光标位案例两个变体共用
# 同一投影——planner 与光标无关）。元素：(kind, row, col, number)。
EXPECTED_PROJECTIONS: dict[str, list[tuple[str, int, int, int | None]]] = {
    "AC-EQ-STRAY": [
        ("Skip", 2, 1, 1),
        ("Skip", 2, 2, 2),
        ("Clear", 2, 3, None),
    ],
    "AC-EQ-SLOW-MISSING": [
        ("WriteText", 2, 1, 1),
        ("Clear", 2, 2, None),
    ],
    "AC-EQ-SEQ": [
        ("Skip", 2, 1, 1),
        ("WriteText", 2, 2, 2),
        ("WriteText", 4, 1, 3),
        ("Clear", 4, 3, None),
    ],
    "AC-EQ-CURSOR-BASE": [
        ("Skip", 2, 1, 1),
        ("Skip", 2, 2, 2),
        ("Skip", 4, 1, 3),
        ("WriteText", 4, 2, 4),
        ("Clear", 4, 3, None),
    ],
    "AC-EQ-MERGED": [
        ("Skip", 2, 1, 1),
        ("WriteText", 2, 2, 2),
        ("Failure", 2, 3, 3),
    ],
    "AC-EQ-NATIVE": [
        ("WriteNative", 2, 1, 1),
        ("WriteNative", 2, 2, 2),
    ],
}

# 每个 (case, cursor_row) 期望落入的派发路径。Task 7 后唯一合法值是 "planner"；
# regex/slow 一旦出现在这里就是第二语义路径复活的直接证据。
EXPECTED_DISPATCH = {
    case_id: dict.fromkeys(cursor_rows, "planner")
    for case_id, cursor_rows in {
        "AC-EQ-STRAY": [1],
        "AC-EQ-SLOW-MISSING": [1],
        "AC-EQ-SEQ": [1, 5],
        "AC-EQ-CURSOR-BASE": [4],
        "AC-EQ-MERGED": [1],
        "AC-EQ-NATIVE": [1],
    }.items()
}

# 真 Word 写入期才会失败的格子（合并/缺列不可读）：投影为 Failure，执行侧真实尝试落笔并由
# COM 异常记账。其余案例所有已执行操作都必须成功。
EXPECTED_FAILURE_COUNTS: dict[str, int] = {
    "AC-EQ-MERGED": 1,
}


def _run_matrix_case(case_id: str) -> dict:
    repo_root = _repo_root()
    script_path = repo_root / "automation" / "ps" / "Matrix.NumberingRefresh.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "CaseId": case_id,
            "Visible": "false",
        },
    )
    payload = result["payload"]
    if result["exit_code"] != 0 and "Word is already running" in str(payload) + result["stdout"]:
        pytest.skip("Word is running; close Word before equivalence E2E")
    assert result["exit_code"] == 0, f"harness run failed: {payload.get('error', result['stderr'])}"
    assert payload.get("pass") is True, payload
    assert payload.get("case_id") == case_id
    return payload


def _projection_of(variant: dict) -> list[tuple[str, int, int, int | None]]:
    return [
        (op["kind"], op["row"], op["col"], op["number"])
        for op in variant["planner"]["operations"]
    ]


def _executed_ops(variant: dict) -> list[tuple[str, int, int, int | None]]:
    """执行侧真正会消费的投影子集（WordNumberingPlanExecutor 的过滤契约）。

    - Skip 永不记账；
    - 行号 < scanStart（光标之前）的写类操作跳过；
    - Clear（孤立编号清理）不受光标位置限制，任何 scanStart 下都执行。
    """
    scan_start = variant["scan_start"]
    return [
        op for op in _projection_of(variant)
        if op[0] == "Clear" or (op[0] != "Skip" and op[1] >= scan_start)
    ]


def _projection_mismatches(variant: dict) -> list[str]:
    """把「投影 ∩ scanStart 过滤」逐操作映射到真实 after 快照，返回所有不等价点。

    投影语义（Task 6 锁定、Task 7 翻正）：
    - Skip: row,col → 文本必须一字不变；
    - WriteText n: 文本以 'n.' 开头且解析编号为 n；
    - WriteNative n: 原生列表在位且 ListValue == n；
    - Clear: 前导编号被移除（number 为 None）；
    - Failure: 该格预期写入失败（以 failures 计数核对；中文失败文案跨 PowerShell
      管道编码不稳，不断言字面子串）。
    被 scanStart 过滤掉的操作不落笔，其格子由「投影外改动」一并按不变处理。
    未被任何已执行的非 Skip 操作触达的格子不允许发生变化（投影外的写 = 不等价）。
    """
    before = {(c["row"], c["col"]): c for c in variant["before"]}
    after = {(c["row"], c["col"]): c for c in variant["after"]}
    ops = _projection_of(variant)
    executed = _executed_ops(variant)
    touched = {(row, col) for kind, row, col, _ in executed}
    mismatches: list[str] = []

    for kind, row, col, number in ops:
        key = (row, col)
        cell = after.get(key)
        old = before.get(key)
        if kind == "Skip":
            if cell is None or old is None or cell["text"] != old["text"]:
                mismatches.append(
                    f"Skip({row},{col}) 被实际覆写：{old and old['text']!r} -> {cell and cell['text']!r}"
                )
            continue
        if (kind, row, col, number) not in executed:
            # 光标之前的写操作：不执行即不得有任何落笔，交给投影外改动检查。
            continue
        if kind == "WriteText":
            if cell is None or cell["number"] != number or not str(cell["text"] or "").startswith(f"{number}."):
                mismatches.append(f"WriteText({row},{col},{number}) 未达成：after={cell and cell['text']!r}")
        elif kind == "WriteNative":
            if cell is None or not cell["native"] or cell["list_value"] != number:
                mismatches.append(
                    f"WriteNative({row},{col},{number}) 未达成：native={cell and cell['native']} "
                    f"list_value={cell and cell['list_value']} text={cell and cell['text']!r}"
                )
        elif kind == "Clear":
            if cell is None or cell["number"] is not None:
                mismatches.append(f"Clear({row},{col}) 未达成：after={cell and cell['text']!r}")
        # Failure：见下方 failures 计数核对。

    for effect in variant["observed_effects"]:
        if (effect["row"], effect["col"]) not in touched:
            mismatches.append(
                f"投影外格子被改动：({effect['row']},{effect['col']}) "
                f"{effect['before_text']!r} -> {effect['after_text']!r}"
            )

    expected_failures = sum(1 for kind, *_ in executed if kind == "Failure")
    actual_failures = len(variant["result"]["failures"])
    if expected_failures != actual_failures:
        mismatches.append(f"失败计数不等价：投影 {expected_failures} vs 实跑 {actual_failures}")

    return mismatches


@pytest.mark.parametrize(
    "case_id",
    [
        pytest.param(case_id, marks=numbering_case_tier_marks(case_id), id=case_id)
        for case_id in sorted(EXPECTED_PROJECTIONS)
    ],
)
def test_numbering_refresh_path_equivalence(case_id: str):
    payload = _run_matrix_case(case_id)
    expected_projection = EXPECTED_PROJECTIONS[case_id]

    variants = payload["variants"]
    assert len(variants) == len(EXPECTED_DISPATCH[case_id])

    all_mismatches: list[str] = []
    for variant in variants:
        cursor_row = variant["cursor_row"]
        # 1) planner 投影锁定（纯函数侧语义；Task 7 之后仍须逐字成立）。
        assert _projection_of(variant) == expected_projection, (
            f"{case_id} cursor={cursor_row} 投影漂移：{variant['planner']['operations']}"
        )
        # 2) 唯一路径锁定：派发文案只允许 planner（regex/slow = 第二语义路径复活）。
        assert variant["dispatch_path"] == EXPECTED_DISPATCH[case_id][cursor_row], (
            f"{case_id} cursor={cursor_row} 派发漂移：{variant['dispatch_path']} "
            f"progress={variant['progress']}"
        )
        # 3) 执行计数锁定：attempted == 已执行投影数，failures == 该案例已知不可写格数。
        result = variant["result"]
        expected_attempted = len(_executed_ops(variant))
        expected_failures = EXPECTED_FAILURE_COUNTS.get(case_id, 0)
        assert result["attempted"] == expected_attempted, (
            f"{case_id} cursor={cursor_row} attempted 漂移：实跑 {result['attempted']} "
            f"vs 投影 {expected_attempted}（{variant['planner']['operations']}）"
        )
        assert len(result["failures"]) == expected_failures, (
            f"{case_id} cursor={cursor_row} 失败计数漂移：{result['failures']}"
        )
        assert result["succeeded"] == result["attempted"] - len(result["failures"]), (
            f"{case_id} cursor={cursor_row} 记账不闭合：{result}"
        )
        # 4) 等价性：投影 ∩ scanStart ↔ 真实效果（必须为空）。
        all_mismatches.extend(f"cursor={cursor_row}: {m}" for m in _projection_mismatches(variant))

    assert not all_mismatches, "; ".join(all_mismatches)
