"""Task 6：编号刷新三路径等价性特征集（真 Word，integration 档）。

取证方式（brief 裁定 1/2）：三条路径由内容与光标自动派发、互斥执行，无法在同一文档上
并列运行。因此每个 AC-EQ-* 案例在真 Word 上产出逐操作 JSON：
- planner 投影：反射调用 TryCreateRefreshPlan（纯读、无副作用）导出 Operations；
- 旧路径实跑：反射调用 RefreshTableNumberingWithResult，逐格 before/after 差分实际效果；
- 派发路径由 progress 文案识别（planner / regex / slow）。

本模块断言「planner 投影 == 真实效果」。已知不等价组合以 xfail(strict=True) 保留为
committed-RED（Task 7 统一计划后由 XPASS 强制翻正）；等价组合为 GREEN 快照桩。
每条 xfail 的 reason 均对应 2026-09-25 真 Word 证据批次（NumberingRefreshE2E.exe
AC-EQ-* 输出 JSON，exe SHA 见 payload 内 e2e_exe_sha256）。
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

# 每个 (case, cursor_row) 期望落入的派发路径（内容+光标决定的分派事实，也做锁定）。
EXPECTED_DISPATCH: dict[str, dict[int, str]] = {
    "AC-EQ-STRAY": {1: "regex"},
    "AC-EQ-SLOW-MISSING": {1: "slow"},
    "AC-EQ-SEQ": {1: "regex", 5: "slow"},
    "AC-EQ-CURSOR-BASE": {4: "regex"},
    "AC-EQ-MERGED": {1: "planner"},
    "AC-EQ-NATIVE": {1: "planner"},
}

# 计划路径接管的两个案例另锁定执行计数（attempted, succeeded, failures 数）。
EXPECTED_PLAN_COUNTS: dict[str, tuple[int, int, int]] = {
    "AC-EQ-MERGED": (2, 1, 1),
    "AC-EQ-NATIVE": (2, 2, 0),
}

# committed-RED 的分歧说明（含 pipeline 行号证据；行号以 934 行冻结版为准）。
RED_REASON_STRAY = (
    "regex 快路径（NumberingRefreshPipeline.cs:219-375）把孤立编号格当普通编号格续排"
    "（实测 '7. gamma'→'3. gamma'），而 planner 投影要求 Clear（去号保留文本）"
    "（证据 AC-EQ-STRAY 2026-09-25 真 Word JSON）"
)
RED_REASON_SLOW_MISSING = (
    "InlineShapes 慢路径对『现有编号无法被 ExtractNumberFromCell 识别』的描述行整体空操作"
    "（numbersByRowCol 仅收录取到编号的行 :414-437，重排循环只遍历 numbersByRow :488-563，"
    "实测 attempted=0、零效果），planner 投影要求 WriteText(2,1,1)+Clear(2,2)"
    "（证据 AC-EQ-SLOW-MISSING 2026-09-25）"
)
RED_REASON_SEQ = (
    "SEQ 域结果不带点（本机 Word 实测 { SEQ x \\f \".\" } 报『错误!未定义书签』，普通 SEQ 结果为 '1'），"
    "ExtractSeqFieldNumber（NumberingScanService.cs:245-261）要求 'N.' 恒取不到 → planner 看不见 SEQ 编号；"
    "regex 变体把无图列 (2,3) 从空写成 '3.'（编号行全列重排 :290-331），"
    "slow 变体占位覆写 '0.'（:694-704）连正确编号 (2,1) 与 SEQ 格一起打碎，"
    "planner 投影要求 Skip(2,1)+WriteText(2,2,2)+WriteText(4,1,3)+Clear(4,3)"
    "（证据 AC-EQ-SEQ 双变体 2026-09-25）"
)
RED_REASON_CURSOR_BASE = (
    "regex 快路径 baseNumber 只回看 scanStart-1 行的最后一列（:265-280），且 currentNum 从 "
    "baseNumber+firstBadIdx*colCount 起排（:309 off-by-N）：光标 row4/scanStart=3 时第 4 行整行"
    "被重排成 1,2,3（含孤立编号 '9. stray'→'3. stray'），planner 投影要求 "
    "Skip(4,1,3)+WriteText(4,2,4)+Clear(4,3)（证据 AC-EQ-CURSOR-BASE 2026-09-25）"
)

XFAIL_REASONS: dict[str, str] = {
    "AC-EQ-STRAY": RED_REASON_STRAY,
    "AC-EQ-SLOW-MISSING": RED_REASON_SLOW_MISSING,
    "AC-EQ-SEQ": RED_REASON_SEQ,
    "AC-EQ-CURSOR-BASE": RED_REASON_CURSOR_BASE,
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


def _projection_mismatches(variant: dict) -> list[str]:
    """把 planner 投影逐操作映射到真实 after 快照，返回所有不等价点。

    投影语义（Task 6 锁定）：
    - Skip: row,col → 文本必须一字不变；
    - WriteText n: 文本以 'n.' 开头且解析编号为 n；
    - WriteNative n: 原生列表在位且 ListValue == n；
    - Clear: 前导编号被移除（number 为 None）；
    - Failure: 该格预期写入失败（以 failures 计数核对；中文失败文案跨 PowerShell
      管道编码不稳，不断言字面子串）。
    未被任何非 Skip 操作触达的格子不允许发生变化（投影外的写 = 不等价）。
    """
    before = {(c["row"], c["col"]): c for c in variant["before"]}
    after = {(c["row"], c["col"]): c for c in variant["after"]}
    ops = _projection_of(variant)
    touched = {(row, col) for kind, row, col, _ in ops if kind != "Skip"}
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
        elif kind == "WriteText":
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

    expected_failures = sum(1 for kind, *_ in ops if kind == "Failure")
    actual_failures = len(variant["result"]["failures"])
    if expected_failures != actual_failures:
        mismatches.append(f"失败计数不等价：投影 {expected_failures} vs 实跑 {actual_failures}")

    return mismatches


@pytest.mark.parametrize(
    "case_id",
    [
        pytest.param(
            case_id,
            marks=[
                *numbering_case_tier_marks(case_id),
                *(
                    [pytest.mark.xfail(strict=True, reason=XFAIL_REASONS[case_id])]
                    if case_id in XFAIL_REASONS
                    else []
                ),
            ],
            id=case_id,
        )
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
        # 2) 派发路径锁定（内容+光标决定的分派事实）。
        assert variant["dispatch_path"] == EXPECTED_DISPATCH[case_id][cursor_row], (
            f"{case_id} cursor={cursor_row} 派发漂移：{variant['dispatch_path']} "
            f"progress={variant['progress']}"
        )
        # 3) 计划路径接管案例：执行计数锁定（attempted/succeeded/failures）。
        counts = EXPECTED_PLAN_COUNTS.get(case_id)
        if counts is not None:
            result = variant["result"]
            assert (result["attempted"], result["succeeded"], len(result["failures"])) == counts, (
                f"{case_id} cursor={cursor_row} 执行计数漂移：{result}"
            )
        # 4) 等价性：投影 ↔ 真实效果（GREEN 案例必须为空；RED 案例的失败明细）。
        all_mismatches.extend(f"cursor={cursor_row}: {m}" for m in _projection_mismatches(variant))

    assert not all_mismatches, "; ".join(all_mismatches)
