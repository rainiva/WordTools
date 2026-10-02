from typing import Any


# N 列矩阵（AC-NCOL-*）的期望值。
# 每行图片数、图片总数、末行未使用尾部格数量必须与规格一致：
#   - 每行 1 张时不存在尾部格，因此不写 N/A；
#   - 每行 N 张时只填满所在分组末行的未使用尾部格。
NCOL_IMAGES_PER_ROW: dict[str, int] = {
    "AC-NCOL-1": 1,
    "AC-NCOL-2": 2,
    "AC-NCOL-3": 3,
    "AC-NCOL-4": 4,
    "AC-NCOL-3-TAIL": 3,
    "AC-NCOL-4-TAIL": 4,
}

NCOL_EXPECTED_IMAGES: dict[str, int] = {
    "AC-NCOL-1": 4,
    "AC-NCOL-2": 4,
    "AC-NCOL-3": 4,
    "AC-NCOL-4": 4,
    "AC-NCOL-3-TAIL": 2,
    "AC-NCOL-4-TAIL": 3,
}

NCOL_EXPECTED_NA: dict[str, int] = {
    "AC-NCOL-1": 0,
    "AC-NCOL-2": 0,
    "AC-NCOL-3": 2,
    "AC-NCOL-4": 0,
    "AC-NCOL-3-TAIL": 1,
    "AC-NCOL-4-TAIL": 1,
}

# 接续矩阵（AC-CONT-*）的期望新增图片数；拒绝用例为 0。
CONTINUATION_EXPECTED_NEW_IMAGES: dict[str, int] = {
    "AC-CONT-2": 2,
    "AC-CONT-NA": 1,
    "AC-CONT-REJECT-TEXT": 0,
    "AC-CONT-CANCEL": 3,
    "AC-CONT-DESC": 2,
    "AC-CONT-NUM": 2,
    "AC-CONT-DESC-DEFAULT": 1,
    "AC-CONT-DESC-DEFAULT-ROLLBACK": 0,
}

# 需要中间插行的接续用例：必须真的走到高风险二次确认。
CONTINUATION_INSERTS_ROWS = frozenset(
    {"AC-CONT-2", "AC-CONT-CANCEL", "AC-CONT-DESC", "AC-CONT-NUM", "AC-CONT-DESC-DEFAULT", "AC-CONT-DESC-DEFAULT-ROLLBACK"}
)

# 2026-09-16 列数边界变更：由生产自报的列策略字段的完整取值集合。
# 自动扩列已整体删除，历史 expand-* 取值只允许出现在带日期的历史证据里。
COLUMN_POLICY_VALUES = frozenset(
    {
        "exact-match",
        "reject-mismatch",
        "reject-undetermined",
    }
)

# 2026-09-16：新增行列形处置的完整取值集合（发布阻断修复计划 Task 8.1 Step 1）。
# 与 column_policy 分开：后者描述「既有表格列数是否被接受」，
# 这里描述唯一允许的结构例外「本次新增行的列形是怎么来的」。
NEW_ROW_SHAPE_VALUES = frozenset(
    {
        "not-needed",
        "inherited-match",
        "normalized-owned-row",
        "rejected",
        "rolled-back",
    }
)

# 发布阻断修复计划 Task 5：四个生产 DLL headless 用例。
# 三个接续/准备拒绝用例的期望列策略与「人话提示」片段（原因 + 下一步），
# 片段同时由宿主断言与期望层独立核对，避免单侧伪造。
STRICT_COLUMN_REJECT_EXPECTATIONS: dict[str, tuple[str, tuple[str, ...], tuple[str, ...]]] = {
    # case_id: (column_policy, 原因片段, 下一步片段)
    "AC-COLUMN-MISMATCH-LOW-CONT": (
        "reject-mismatch",
        ("当前图片行有 3 列", "不会自动修改表格列数"),
        ("请先调整表格或修改", "然后重试", "文档未被修改"),
    ),
    "AC-COLUMN-UNDETERMINED-CONT": (
        "reject-undetermined",
        ("无法安全确认当前图片行有几列",),
        ("请把光标放到普通、未合并的图片行后重试",),
    ),
    "AC-NEW-ROW-NO-TEMPLATE": (
        "reject-undetermined",
        ("无法安全确认当前图片行有几列",),
        ("请把光标放到普通、未合并的图片行后重试",),
    ),
}

# AC-NEW-ROW-AFTER-MERGED：普通 4 列模板行（首行余 3 格）+ 5 张图片 + 需要描述行
# → 生产接续必须新增 1 个默认描述行 + 1 个图片行 + 1 个描述行。
NEW_ROW_AFTER_MERGED_EXPECTED_INSERTED_ROWS = 3
NEW_ROW_AFTER_MERGED_EXPECTED_NEW_IMAGES = 5
NEW_ROW_AFTER_MERGED_EXPECTED_ROW_CELLS = 4


def assert_new_row_shape_is_consistent(result: dict[str, Any]) -> None:
    """核对新增行列形处置与其余审计字段是否自洽。"""
    shape = result.get("new_row_shape")
    assert shape in NEW_ROW_SHAPE_VALUES, f"unknown new_row_shape: {shape!r}"

    if shape == "not-needed":
        # 没有新增行就不该出现列形恢复或以其为由的回滚。
        assert result.get("rollback_attempted") is not True, "not-needed 不得伴随回滚"
    elif shape in ("inherited-match", "normalized-owned-row"):
        # 只要插过行，就必须处于操作级恢复边界内。
        assert result.get("rollback_required") is True, f"{shape} 必须处于恢复边界内"
        if shape == "normalized-owned-row":
            assert result.get("structure_changed") is False, "列形恢复只改新行列形，不得改变整表列数"
    elif shape == "rejected":
        # 恢复被拒绝：要么还没写（模板缺失等写前拒绝），要么一旦写过就必须回滚。
        if result.get("write_started") is True:
            assert result.get("rollback_required") is True, "rejected 且已写入必须有恢复边界"
            assert result.get("rollback_attempted") is True, "rejected 且已写入必须回滚，不得留下半成品"
    else:
        # rolled-back：确实恢复过、又确实回滚成功。
        assert result.get("rollback_attempted") is True, "rolled-back 必须真的执行过回滚"
        assert result.get("rollback_succeeded") is True, "rolled-back 必须回滚成功"


# Task 3.1 Step 2：列策略与回滚结论必须自洽。
def assert_column_audit_is_consistent(result: dict[str, Any]) -> None:
    """核对生产自报的列策略、结构变化与回滚结论是否自洽。

    与「用例名推断策略」相反：这里只检查同一份运行结果内部的矛盾，
    任何伪造的 column_policy 或缺失的回滚字段都会让调用方失败。
    """
    policy = result.get("column_policy")
    assert policy in COLUMN_POLICY_VALUES, f"unknown column_policy: {policy!r}"

    if policy == "exact-match":
        assert result.get("structure_changed") is False, "exact-match 不得改变表格结构"
        # 注意：exact-match **可以**要求操作级恢复边界——列数匹配不代表不插行，
        # 接续与普通模式的「需要新增图片行」都必须落在同一个 Required 会话里。
        assert result.get("risk_confirmation_accepted") in (None, False, True)
    else:
        # reject-mismatch / reject-undetermined：都是写前终止。
        assert result.get("structure_changed") is False, "拒绝路径不得改变结构"
        assert result.get("write_started") is False, "拒绝路径不得开始写入"
        assert result.get("rollback_attempted") is False, "拒绝路径不得触发回滚"
        assert result.get("risk_confirmation_required") is not True, "列数校验是终止提示，不得借用风险确认"

    if result.get("rollback_attempted") is True:
        assert result.get("rollback_required") is True, "执行过回滚就必须有恢复边界"
        assert result.get("rollback_succeeded") is True, "执行过回滚就必须成功"
    else:
        assert result.get("rollback_succeeded") in (None, False), "未回滚不得声称回滚成功"

    # 新增行列形处置与列策略同属审计结论，必须一起自洽。
    if result.get("new_row_shape") is not None:
        assert_new_row_shape_is_consistent(result)


def _audit_is_consistent(result: dict[str, Any], base: dict[str, Any]) -> bool:
    """把自洽性断言转换成布尔结果，并保留具体原因。"""
    try:
        assert_column_audit_is_consistent(result)
        return True
    except AssertionError as error:
        base["details"].append("column audit is inconsistent: " + str(error))
        return False

# Task 3.2 Step 1 要求的可审计字段：每份 headless 结果都必须携带。
# 这些字段让收据能区分「严格列匹配降级」与「自动加列已启用」，并核对 N/A 插入/替换语义。
REQUIRED_BATCH_RESULT_AUDIT_FIELDS = (
    "images_per_row",
    "continue_from_cursor",
    "target_row",
    "target_column",
    "target_validation",
    "inserted_na_count",
    "replaced_na_count",
    "inserted_row_count",
    "column_policy",
    "execution_mode",
    "risk_confirmation_required",
    # Task 3.1：列策略、结构变化与回滚结论必须由生产自报，且每份结果都要携带。
    "structure_changed",
    "risk_confirmation_accepted",
    "rollback_required",
    "rollback_attempted",
    "rollback_succeeded",
    "write_started",
)


def missing_audit_fields(result: dict[str, Any]) -> list[str]:
    """返回结果中缺失的审计字段名（空列表表示齐全）。"""
    return [field for field in REQUIRED_BATCH_RESULT_AUDIT_FIELDS if field not in result]


def evaluate_host_probe(probe: dict[str, Any], expected_hosts: dict[str, Any]) -> dict[str, Any]:
    word = probe.get("word", {})
    wps = probe.get("wps", {})

    word_expected = expected_hosts.get("word", {})
    wps_expected = expected_hosts.get("wps", {})

    word_detected = bool(word.get("installed"))
    wps_detected = bool(wps.get("installed"))

    word_bitness_ok = _bitness_ok(word, word_expected, word_detected)
    wps_bitness_ok = _bitness_ok(wps, wps_expected, wps_detected)

    word_required = bool(word_expected.get("enabled", False))
    wps_required = bool(wps_expected.get("enabled", False))

    pass_result = True
    if word_required and not word_detected:
        pass_result = False
    if wps_required and not wps_detected:
        pass_result = False
    if word_required and word_detected and not word_bitness_ok:
        pass_result = False
    if wps_required and wps_detected and not wps_bitness_ok:
        pass_result = False

    return {
        "pass": pass_result,
        "word_detected": word_detected,
        "wps_detected": wps_detected,
        "word_bitness_ok": word_bitness_ok,
        "wps_bitness_ok": wps_bitness_ok,
    }


def _bitness_ok(host: dict[str, Any], expected: dict[str, Any], detected: bool) -> bool:
    if not expected.get("enabled", False):
        return True
    if not detected:
        return False
    expected_bitness = str(expected.get("expected_bitness", ""))
    actual_bitness = str(host.get("bitness", ""))
    return expected_bitness == actual_bitness


def evaluate_registration_case(
    *,
    case_id: str,
    case_name: str,
    word_detected: bool,
    wps_detected: bool,
    word_register_success: bool,
    wps_register_success: bool,
    word_registry_ok: bool,
    wps_registry_ok: bool,
    dll_bitness_match: bool,
) -> dict[str, Any]:
    pass_result = (
        word_register_success
        and wps_register_success
        and word_registry_ok
        and wps_registry_ok
        and dll_bitness_match
    )

    return {
        "case_id": case_id,
        "case_name": case_name,
        "word_detected": word_detected,
        "wps_detected": wps_detected,
        "word_register_success": word_register_success,
        "wps_register_success": wps_register_success,
        "word_registry_ok": word_registry_ok,
        "wps_registry_ok": wps_registry_ok,
        "dll_bitness_match": dll_bitness_match,
        "pass": pass_result,
    }


def evaluate_cleanup_case(
    *,
    case_id: str,
    case_name: str,
    word_clean: bool,
    wps_clean: bool,
) -> dict[str, Any]:
    pass_result = word_clean and wps_clean
    return {
        "case_id": case_id,
        "case_name": case_name,
        "word_clean": word_clean,
        "wps_clean": wps_clean,
        "pass": pass_result,
    }


def evaluate_smoke_case(
    *,
    word: dict[str, Any],
    wps: dict[str, Any],
    hosts: dict[str, Any],
    mode: str = "discovery",
    host_target: str = "Both",
) -> dict[str, Any]:
    word_required = bool(hosts.get("word", {}).get("enabled", False)) and host_target in {"Word", "Both"}
    wps_required = bool(hosts.get("wps", {}).get("enabled", False)) and host_target in {"WPS", "Both"}

    word_smoke_ok = _host_smoke_ok(word, word_required, mode)
    wps_smoke_ok = _host_smoke_ok(wps, wps_required, mode)

    pass_result = True
    if word_required and not word_smoke_ok:
        pass_result = False
    if wps_required and not wps_smoke_ok:
        pass_result = False

    return {
        "pass": pass_result,
        "word_smoke_ok": word_smoke_ok,
        "wps_smoke_ok": wps_smoke_ok,
    }


def _host_smoke_ok(host_result: dict[str, Any], required: bool, mode: str) -> bool:
    if not required:
        return True

    if mode == "discovery":
        return bool(host_result.get("launched"))

    if mode == "com_load":
        return bool(host_result.get("addin_loaded"))

    return bool(host_result.get("addin_loaded")) and bool(host_result.get("image_persisted"))


def evaluate_batch_insert_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    """Evaluate a single batch-insert E2E case payload from BatchInsertE2E / Matrix.BatchInsert.ps1."""
    base = {
        "case_id": case_id,
        "pass": False,
        "details": [],
    }

    if not result.get("pass", False):
        base["details"].append("host reported pass=false")
        return base

    warnings = [str(item) for item in result.get("warnings", [])]
    inline_shape_count = int(result.get("inline_shape_count", -1))
    success_count = int(result.get("success_count", -1))
    fail_count = int(result.get("fail_count", 0))

    if case_id in {"AC-PREFLIGHT-EMPTY", "AC-PREFLIGHT-DECLINE"}:
        before_hash = str(result.get("before_snapshot_sha256", ""))
        after_hash = str(result.get("after_snapshot_sha256", ""))
        unchanged = result.get("document_unchanged") is True
        cancelled_before_mutation = result.get("cancelled_before_mutation") is True
        if not before_hash or not after_hash or before_hash != after_hash or not unchanged:
            base["details"].append("preflight snapshot changed or is missing")
            return base
        if not cancelled_before_mutation:
            base["details"].append("operation was not blocked before the first Word mutation")
            return base

        if case_id == "AC-PREFLIGHT-EMPTY":
            ok = any("未找到任何图片文件" in warning for warning in warnings)
            if not ok:
                base["details"].append("expected empty-folder warning")
        else:
            ok = result.get("question_seen") is True
            if not ok:
                base["details"].append("expected large-batch confirmation question")
        base["pass"] = ok
        return base

    if case_id in {"AC-COLUMN-DELETE-GUARD", "AC-COLUMN-STRICT-GUARD"}:
        # 2026-09-16 列数边界变更：列数与「每行图片数」不一致时，
        # 两个方向都必须在写前拒绝（程序既不删列也不加列），
        # 文档完整语义指纹不变、没有开始写入，并且不弹结构风险确认。
        expected_columns = 4 if case_id == "AC-COLUMN-DELETE-GUARD" else 2
        expected_policy = "reject-mismatch"
        guard_ok = (
            result.get("guard_ok") is True
            and result.get("column_policy") == expected_policy
            and result.get("guard_expected_columns") == expected_columns
            and result.get("columns_before") == expected_columns
            and result.get("columns_after") == expected_columns
            and result.get("document_unchanged") is True
            and result.get("write_started") is False
            and result.get("risk_confirmation_required") is False
            and result.get("risk_confirmation_asked") is False
            # 生产装配里不得再出现任何「自动扩列」能力开关。
            and result.get("production_column_capability_switch_absent") is True
            # 终止提示必须告诉用户程序不会改表。
            and result.get("guard_warning_seen") is True
        )
        guard_ok = guard_ok and _audit_is_consistent(result, base)
        base["pass"] = guard_ok
        if not guard_ok:
            base["details"].append(
                "expected a write-before column mismatch rejection for {0}: policy={1} columns={2}->{3} "
                "unchanged={4} writeStarted={5} warningSeen={6} asked={7} switchAbsent={8}".format(
                    case_id,
                    result.get("column_policy"),
                    result.get("columns_before"),
                    result.get("columns_after"),
                    result.get("document_unchanged"),
                    result.get("write_started"),
                    result.get("guard_warning_seen"),
                    result.get("risk_confirmation_asked"),
                    result.get("production_column_capability_switch_absent")))
        return base

    if case_id in STRICT_COLUMN_REJECT_EXPECTATIONS:
        # 发布阻断修复计划 Task 5 Step 2/4：接续（或无可信模板）的写前拒绝。
        # 拒绝必须发生在任何写入之前：零写入、无风险确认、图片/行/列与完整指纹不变，
        # 且提示同时含原因与下一步（宿主断言 + 期望层独立扫原文双保险）。
        expected_policy, reason_fragments, next_step_fragments = STRICT_COLUMN_REJECT_EXPECTATIONS[case_id]
        strict_warnings = result.get("strict_warnings")
        if strict_warnings is None:
            strict_warnings = result.get("warnings") or []
        strict_warnings = [str(item) for item in strict_warnings]
        reason_in_warnings = all(
            any(fragment in warning for warning in strict_warnings) for fragment in reason_fragments
        )
        next_step_in_warnings = all(
            any(fragment in warning for warning in strict_warnings) for fragment in next_step_fragments
        )
        reject_ok = (
            result.get("strict_ok") is True
            and result.get("column_policy") == expected_policy
            and result.get("write_started") is False
            and result.get("risk_confirmation_required") is False
            and result.get("risk_confirmation_asked") is False
            and result.get("document_unchanged") is True
            and result.get("strict_rows_before") == result.get("strict_rows_after")
            and bool(result.get("strict_row_cells_before"))
            and result.get("strict_row_cells_before") == result.get("strict_row_cells_after")
            and result.get("strict_shapes_before") == result.get("strict_shapes_after")
            and int(result.get("success_count", -1)) == 0
            and result.get("strict_reason_seen") is True
            and result.get("strict_next_step_seen") is True
            and reason_in_warnings
            and next_step_in_warnings
        )
        reject_ok = reject_ok and _audit_is_consistent(result, base)
        base["pass"] = reject_ok
        if not reject_ok:
            base["details"].append(
                "expected a write-before continuation rejection for {0}: policy={1} writeStarted={2} "
                "unchanged={3} rows={4}->{5} shapes={6}->{7} asked={8} reasonSeen={9} nextStepSeen={10}".format(
                    case_id,
                    result.get("column_policy"),
                    result.get("write_started"),
                    result.get("document_unchanged"),
                    result.get("strict_rows_before"),
                    result.get("strict_rows_after"),
                    result.get("strict_shapes_before"),
                    result.get("strict_shapes_after"),
                    result.get("risk_confirmation_asked"),
                    result.get("strict_reason_seen") and reason_in_warnings,
                    result.get("strict_next_step_seen") and next_step_in_warnings))
        return base

    if case_id == "AC-NEW-ROW-AFTER-MERGED":
        # 发布阻断修复计划 Task 5 Step 3：普通 4 列模板行 + 横向合并尾行。
        # 生产接续必须新增 ≥2 行，且每个新增图片/描述行按模板列形恢复（4 格、宽度容差内），
        # 既有行不变，风险确认确实被要求并真正询问过（3 秒门禁本体由真实 FlaUI 用例覆盖），
        # 审计 new_row_shape 与新增行计数与事实一致。
        new_row_cell_counts = [int(c) for c in (result.get("strict_new_row_cell_counts") or [])]
        width_violations = [str(v) for v in (result.get("strict_new_row_width_violations") or []) if str(v)]
        merged_ok = (
            result.get("strict_ok") is True
            and result.get("column_policy") == "exact-match"
            and result.get("write_started") is True
            and result.get("document_unchanged") is False
            and result.get("risk_confirmation_required") is True
            and result.get("risk_confirmation_asked") is True
            and result.get("risk_confirmation_accepted") is True
            and result.get("new_row_shape") in ("inherited-match", "normalized-owned-row")
            and int(result.get("inserted_row_count", -1)) == NEW_ROW_AFTER_MERGED_EXPECTED_INSERTED_ROWS
            and int(result.get("strict_rows_before", -1)) + NEW_ROW_AFTER_MERGED_EXPECTED_INSERTED_ROWS
                == int(result.get("strict_rows_after", -2))
            and int(result.get("success_count", -1)) == NEW_ROW_AFTER_MERGED_EXPECTED_NEW_IMAGES
            and int(result.get("strict_shapes_before", -1)) + NEW_ROW_AFTER_MERGED_EXPECTED_NEW_IMAGES
                == int(result.get("strict_shapes_after", -2))
            and len(new_row_cell_counts) == NEW_ROW_AFTER_MERGED_EXPECTED_INSERTED_ROWS
            and all(count == NEW_ROW_AFTER_MERGED_EXPECTED_ROW_CELLS for count in new_row_cell_counts)
            and not width_violations
            and result.get("strict_new_rows_ok") is True
            and result.get("strict_preexisting_preserved") is True
        )
        merged_ok = merged_ok and _audit_is_consistent(result, base)
        base["pass"] = merged_ok
        if not merged_ok:
            base["details"].append(
                "expected production new-row shape recovery after a merged row: policy={0} "
                "newRowShape={1} insertedRows={2} rows={3}->{4} success={5} cellCounts={6} "
                "violations={7} preexisting={8} riskAsked={9}".format(
                    result.get("column_policy"),
                    result.get("new_row_shape"),
                    result.get("inserted_row_count"),
                    result.get("strict_rows_before"),
                    result.get("strict_rows_after"),
                    result.get("success_count"),
                    new_row_cell_counts,
                    width_violations,
                    result.get("strict_preexisting_preserved"),
                    result.get("risk_confirmation_asked")))
        return base

    if case_id == "AC-SCAN-READONLY":
        # Task 2.1 Step 1：候选扫描必须无副作用。
        # 未被选中的编号候选行在扫描前后逐格一致，且生产只读判定给出稳定状态；
        # 负向控制要求清理入口真的能改写文档，避免「无副作用」由空实现冒充。
        scan_ok = (
            result.get("scan_readonly_ok") is True
            and result.get("non_target_cell_write_count") == 0
            and result.get("scan_document_unchanged") is True
            and result.get("scan_negative_control_write_ok") is True
            and result.get("scan_numbered_cell_state") == "OverwriteText"
            and result.get("scan_first_candidate_before") == result.get("scan_first_candidate_after")
        )
        base["pass"] = scan_ok
        if not scan_ok:
            base["details"].append(
                "expected a side-effect free candidate scan: writes={0} unchanged={1} state={2} "
                "negativeControl={3}".format(
                    result.get("non_target_cell_write_count"),
                    result.get("scan_document_unchanged"),
                    result.get("scan_numbered_cell_state"),
                    result.get("scan_negative_control_write_ok")))
        return base

    if case_id in {"AC-COLUMN-EXPAND-ACCEPT", "AC-COLUMN-EXPAND-FAIL", "AC-COLUMN-EXPAND-DECLINE"}:
        # 2026-09-16 列数边界变更：这三个用例随「自动扩列」能力整体删除，
        # 不再注册进当前矩阵。这里保留显式拒绝，避免它们被误当成当前 PASS 计入。
        base["pass"] = False
        base["details"].append(
            "case removed: automatic column expansion no longer exists; use the mismatch cases instead")
        return base

    if case_id.startswith("AC-NUM-"):
        # 编号刷新兼容（Task 2.4）：由 E2E 用生产链路生成表后调用生产刷新管线。
        # 期望层只复核关键字段，避免两套判定漂移。
        if case_id == "AC-NUM-MERGED":
            # 标题合并行（文件夹模式）：标题行不得被编号或改写，编号必须从 1 连续，
            # 每张图片都要有编号，被破坏的 9 必须修回。
            merged_ok = (
                result.get("num_ok") is True
                and result.get("num_merged_title_rows_unchanged") is True
                and result.get("num_merged_title_rows_unnumbered") is True
                and result.get("num_merged_sequential") is True
                and result.get("num_merged_every_image_numbered") is True
                and result.get("num_merged_corrupted_repaired") is True
                and int(result.get("num_refresh_attempted", 0)) > 0
                and int(result.get("num_refresh_failure_count", 0)) == 0
            )
            base["pass"] = merged_ok
            if not merged_ok:
                base["details"].append(
                    "expected merged-title-row numbering refresh to skip titles and renumber sequentially; "
                    "titlesUnchanged={0} titlesUnnumbered={1} sequences={2} images={3}".format(
                        result.get("num_merged_title_rows_unchanged"),
                        result.get("num_merged_title_rows_unnumbered"),
                        result.get("num_merged_sequences"),
                        result.get("num_image_count")))
            return base

        ok = (
            result.get("num_ok") is True
            and result.get("num_columns") == 4
            and result.get("num_repaired_first_row") is True
            and result.get("num_description_preserved") is True
        )
        if case_id == "AC-NUM-PARTIAL":
            # 部分描述行（编号从第 3 列开始）：无图片的格子不得有编号，
            # 有图片的格子编号必须连续，且必须真的执行了写入。
            partial_ok = (
                result.get("num_partial_no_number_without_image") is True
                and result.get("num_partial_numbers_sequential") is True
                and result.get("num_partial_texts_preserved") is True
                and len(result.get("num_partial_unnumbered_image_columns") or []) == 0
                and int(result.get("num_refresh_attempted", 0)) > 0
                and int(result.get("num_refresh_failure_count", 0)) == 0
            )
            ok = ok and partial_ok
        base["pass"] = ok
        if not ok:
            base["details"].append(
                "expected 4-column numbering refresh to repair a corrupted number; columns={0} after={1} partial={2}".format(
                    result.get("num_columns"),
                    result.get("num_description_row_after"),
                    result.get("num_partial_number_sequences")))
        return base

    if case_id.startswith("AC-STRUCT-"):
        # 生产路径结构复验（Task 1.5 Step 7）：由 E2E 直接调用生产结构服务与恢复适配器，
        # 期望层只复核 struct_ok 与关键字段，避免两套判定漂移。
        # 2026-09-16 列数边界变更后只剩「插行」与「恢复」两类结构用例：
        # 加列相关用例（AC-STRUCT-COLUMNS / REJECT-DELETE / REJECT-STRICT）已随能力删除。
        ok = result.get("struct_ok") is True
        if case_id == "AC-STRUCT-ROLLBACK":
            ok = ok and result.get("struct_restored") is True and result.get("struct_rollback_ok") is True

        base["pass"] = ok
        if not ok:
            base["details"].append(
                "expected production structure verification for {0}; got struct_ok={1}".format(
                    case_id, result.get("struct_ok")))
        return base

    if case_id == "AC-TARGET-DRIFT":
        return _evaluate_target_drift_case(result)

    if case_id == "AC-B01":
        ok = inline_shape_count == 0 and any("请先选中一个表格" in w for w in warnings)
        base["pass"] = ok
        if not ok:
            base["details"].append("expected no shapes and table-selection warning")
        return base

    if case_id == "AC-B02":
        ok = inline_shape_count == 0 and any("请将光标置于表格左侧单元格" in w for w in warnings)
        base["pass"] = ok
        if not ok:
            base["details"].append("expected no shapes and first-column warning")
        return base

    if case_id == "AC-B03":
        ok = (
            inline_shape_count == 4
            and success_count == 4
            and fail_count == 0
            and bool(result.get("has_numbered_description"))
            and bool(result.get("restored_after_one_undo"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append(
                "expected 4 shapes, success=4, numbered descriptions, and full restoration after one undo"
            )
        return base

    if case_id == "AC-B04":
        ok = (
            inline_shape_count == 5
            and success_count == 5
            and bool(result.get("has_subfolder_title"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 5 shapes, subfolder title row")
        return base

    if case_id == "AC-B05":
        ok = (
            inline_shape_count == 1
            and success_count == 1
            and str(result.get("last_image_row_col2_text", "")).strip() == "N/A"
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 1 shape and col2 N/A")
        return base

    if case_id.startswith("AC-NCOL-"):
        # N 列矩阵：图片数、成功数、末行每列文本与 N/A 数量都由 E2E 端断言，
        # 期望层只复核这些字段是否存在且为真，避免两套独立算法漂移。
        expected_images_per_row = NCOL_IMAGES_PER_ROW.get(case_id)
        expected_images = NCOL_EXPECTED_IMAGES.get(case_id)
        ok = (
            result.get("ncol_ok") is True
            and result.get("images_per_row") == expected_images_per_row
            and result.get("ncol_expected_images") == expected_images
            and inline_shape_count == expected_images
            and success_count == expected_images
            and fail_count == 0
            and len(result.get("last_image_row_cells") or []) == expected_images_per_row
            and result.get("ncol_actual_na") == NCOL_EXPECTED_NA.get(case_id)
        )
        base["pass"] = ok
        if not ok:
            base["details"].append(
                "expected ncol_ok with images_per_row={0}, images={1}, na={2}; got {3}".format(
                    expected_images_per_row,
                    expected_images,
                    NCOL_EXPECTED_NA.get(case_id),
                    result.get("last_image_row_cells"),
                )
            )
        return base

    if case_id.startswith("AC-CONT-"):
        # 接续矩阵：新增图片数、前置列不被改动、下游整体下移且内容一致、不写新 N/A。
        # 高风险（需要插行）时必须真的走到二次确认；仅填当前行的用例不应触发确认。
        expected_new = CONTINUATION_EXPECTED_NEW_IMAGES.get(case_id)
        pre_existing = result.get("cont_pre_existing_shapes")
        rejected = result.get("cont_rejected") is True
        cancelled = result.get("cont_cancelled") is True
        failed_rollback = result.get("cont_failed_rollback") is True

        ok = (
            result.get("cont_ok") is True
            and result.get("cont_first_cell_has_image") is True
            and result.get("cont_na_count") == 0
        )

        if rejected:
            ok = ok and success_count == 0 and inline_shape_count == pre_existing
        elif cancelled or failed_rollback:
            # 取消或执行期失败后必须整次恢复：形状数、行数、下游内容都不变，且确实提示了回滚。
            ok = (
                ok
                and success_count == 0
                and inline_shape_count == pre_existing
                and result.get("cont_rollback_verified") is True
                and result.get("cont_rollback_notified") is True
            )
        else:
            ok = (
                ok
                and success_count == expected_new
                and inline_shape_count == pre_existing + expected_new
                and result.get("cont_downstream_preserved") is True
            )

        if case_id in CONTINUATION_INSERTS_ROWS:
            ok = ok and result.get("cont_risk_confirmation_asked") is True
        elif not rejected:
            ok = ok and result.get("cont_risk_confirmation_asked") is False

        if case_id == "AC-CONT-DESC-DEFAULT":
            # Task 2.2 Step 5：缺少描述行时必须新建默认描述行（文件名、居中、自动行高），
            # 且原下游普通文字整体下移一行保持不变。
            default_ok = result.get("cont_default_description_ok") is True
            ok = ok and default_ok
            if not default_ok:
                base["details"].append(
                    "expected a default continuation description row: text={0!r} centered={1} autoHeight={2} "
                    "downstream={3!r}".format(
                        result.get("cont_default_description_text"),
                        result.get("cont_default_description_centered"),
                        result.get("cont_default_description_auto_height"),
                        result.get("cont_default_description_downstream_text"),
                    )
                )

        if case_id == "AC-CONT-NUM":
            # 接续起始编号必须接上同一图片行前置描述格里已有的编号（7 → 8、9），
            # 且既有描述格与前置列不得被改写。
            numbering_ok = (
                str(result.get("cont_num_existing_description") or "") == "7. 已有描述"
                and str(result.get("cont_num_same_row_cell") or "") == "8. 01"
                and str(result.get("cont_num_new_row_cell") or "") == "9. 02"
            )
            ok = ok and numbering_ok
            if not numbering_ok:
                base["details"].append(
                    "expected continuation numbering to continue from the preceding description cell "
                    "(existing='7. 已有描述', row2col2='8. 01', new description row='9. 02'), got "
                    f"{result.get('cont_num_existing_description')!r}/"
                    f"{result.get('cont_num_same_row_cell')!r}/"
                    f"{result.get('cont_num_new_row_cell')!r}"
                )

        base["pass"] = ok
        if not ok:
            base["details"].append(
                "expected continuation result for {0}: shapes={1}, success={2}, rejected={3}, confirmation_asked={4}".format(
                    case_id,
                    inline_shape_count,
                    success_count,
                    rejected,
                    result.get("cont_risk_confirmation_asked"),
                )
            )
        return base

    if case_id == "AC-B06":
        ok = bool(result.get("cancelled")) and any("操作已取消" in w for w in warnings)
        base["pass"] = ok
        if not ok:
            base["details"].append("expected cancelled with cancel notification")
        return base

    if case_id == "AC-B07":
        ok = (
            inline_shape_count == 3
            and success_count == 3
            and not bool(result.get("has_subfolder_title"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 3 root-only folder images without subfolder title")
        return base

    if case_id == "AC-B08":
        ok = (
            inline_shape_count == 2
            and success_count == 2
            and bool(result.get("has_subfolder_title"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 2 subfolder-only images with subfolder title")
        return base

    if case_id == "AC-B09":
        ok = (
            inline_shape_count == 4
            and success_count == 4
            and not bool(result.get("has_numbered_description"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 4 shapes without numbered descriptions")
        return base

    if case_id == "AC-B10":
        ok = (
            inline_shape_count == 4
            and success_count == 4
            and bool(result.get("has_number_after_description"))
            and bool(result.get("has_center_aligned_numbered_description"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected numbered descriptions after text with center alignment")
        return base

    if case_id == "AC-B11":
        ok = (
            inline_shape_count == 5
            and success_count == 5
            and bool(result.get("has_folder_name_description"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected folder-name descriptions in subfolder rows")
        return base

    if case_id == "AC-B12":
        ok = (
            inline_shape_count == 4
            and success_count == 4
            and bool(result.get("has_numbered_description"))
            and bool(result.get("has_manual_description_rows"))
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected manual description rows with numbering")
        return base

    if case_id == "AC-F01":
        failed_names = [str(name) for name in (result.get("failed_file_names") or [])]
        ok = (
            inline_shape_count == 3
            and success_count == 3
            and fail_count == 1
            and any("bad-image.jpg" in name for name in failed_names)
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 3 successes, 1 failure, bad-image.jpg in failed_file_names")
        return base

    if case_id == "AC-F02":
        overwrite_warnings = [str(item) for item in (result.get("overwrite_warnings") or [])]
        ok = (
            inline_shape_count == 1
            and success_count == 2
            and fail_count == 0
            and any("覆盖" in warning for warning in overwrite_warnings)
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 2 inserts into same cell with overwrite warning summary")
        return base

    base["details"].append(f"unknown case_id: {case_id}")
    return base


def _evaluate_target_drift_case(result: dict[str, Any]) -> dict[str, Any]:
    """Task 1.2 Step 5：捕获目标后 Selection 漂移到第二张表，执行仍按已捕获计划写入。"""
    base = {"case_id": "AC-TARGET-DRIFT", "pass": False, "details": []}

    def require(condition: bool, message: str) -> None:
        if not condition:
            base["details"].append(message)

    require(result.get("drift_target_resolved") is True, "captured target could not be resolved")
    require(
        result.get("drift_selection_in_second_table") is True,
        "the global selection did not drift into the second table before execution",
    )
    require(
        str(result.get("drift_second_table_before") or "") != "",
        "second table fingerprint was not captured before execution",
    )
    # 期望层独立比对指纹，不只信任宿主自报的 drift_second_table_untouched。
    require(
        str(result.get("drift_second_table_before") or "")
        == str(result.get("drift_second_table_after") or ""),
        "the second table fingerprint changed between capture and comparison",
    )
    require(
        result.get("drift_second_table_untouched") is True,
        "the second table changed during execution (execution followed the drifted selection)",
    )
    require(
        int(result.get("drift_first_table_images", -1)) == 4,
        f"expected 4 images in the captured target table, got {result.get('drift_first_table_images')}",
    )
    require(
        int(result.get("inline_shape_count", -1)) == 4,
        f"expected 4 inline shapes in the document, got {result.get('inline_shape_count')}",
    )
    require(
        str(result.get("target_validation") or "") == "Revalidated",
        f"target_validation must be observed as Revalidated, got {result.get('target_validation')!r}",
    )
    require(result.get("target_row") == 1, f"target_row must be the captured row, got {result.get('target_row')!r}")
    require(
        result.get("target_column") == 1,
        f"target_column must be the captured column, got {result.get('target_column')!r}",
    )
    require(int(result.get("drift_table_count_before", 0)) == 2, "the document must contain two tables")

    # 负向控制：目标本身失效时必须 fail-closed，否则「Revalidated」只是空话。
    require(
        result.get("drift_negative_target_resolved") is True,
        "the negative-control target could not be captured",
    )
    require(
        result.get("target_revalidation_rejected") is True,
        "a stale target was not rejected: fail-closed revalidation is not proven",
    )
    require(
        int(result.get("drift_negative_images_after", -1))
        == int(result.get("drift_negative_images_before", -2)),
        "the stale-target run still wrote images into the document",
    )

    base["pass"] = not base["details"]
    return base


def evaluate_batch_insert_ui_case(case_id: str, result: dict[str, Any]) -> dict[str, Any]:
    base = {
        "case_id": case_id,
        "pass": False,
        "details": [],
    }

    if not result.get("pass", False):
        base["details"].append("host reported pass=false")
        return base

    expected_count = int(result.get("expected_image_count", 0))
    inline_shape_count = int(result.get("inline_shape_count", 0))
    ui_flow_ok = (
        bool(result.get("ui_flow_started"))
        and bool(result.get("form_clicked"))
    )

    if case_id == "AC-UI-B07" and bool(result.get("expect_zero_images")):
        ok = ui_flow_ok and inline_shape_count == 0
        base["pass"] = ok
        if not ok:
            base["details"].append("expected zero images for root-only scope on ImageRoot")
        return base

    if case_id == "AC-UI-B01":
        ok = _eval_ui_guard(result, ui_flow_ok, inline_shape_count, "请先选中一个表格")
        base["pass"] = ok
        if not ok:
            base["details"].append("expected no shapes and table-selection warning")
        return base

    if case_id == "AC-UI-B02":
        ok = _eval_ui_guard(result, ui_flow_ok, inline_shape_count, "请将光标置于表格左侧单元格")
        base["pass"] = ok
        if not ok:
            base["details"].append("expected no shapes and first-column warning")
        return base

    if case_id == "AC-UI-CANCEL":
        ok = _eval_ui_cancel(result, ui_flow_ok, inline_shape_count)
        base["pass"] = ok
        if not ok:
            base["details"].append("expected cancelled mid-batch with success_count between 1 and 3")
        return base

    ui_flow_ok = ui_flow_ok and bool(result.get("progress_seen"))

    if case_id == "AC-UI-COLUMN-EXPAND":
        # 2026-09-16 列数边界变更：该用例随「确认后自动扩列」一起删除，不再注册进当前矩阵。
        # 这里显式拒绝，避免它被误当成当前 PASS 计入。
        base["pass"] = False
        base["details"].append(
            "case removed: automatic column expansion no longer exists; use the mismatch cases instead")
        return base

    if case_id == "AC-UI-CONT-2":
        # 真实 FlaUI 高风险确认门禁：3 秒前台倒计时、未满 3 秒无法触发、
        # 失焦不计入，且必须走状态等待而不是固定 Sleep。
        failures = _ui_risk_continuation_failures(result)
        base["pass"] = not failures
        base["details"].extend(failures)
        return base

    if case_id == "AC-UI-COLUMN-MISMATCH":
        # Task 6 Step 1：2 列目标行 + 每行 4 张 → 写前终止的人话提示。
        # 必须没有继续按钮、没有风险确认框、没有强制 3 秒等待，且文档完整指纹不变。
        failures = _ui_column_mismatch_failures(result)
        base["pass"] = not failures
        base["details"].extend(failures)
        return base

    if case_id == "AC-UI-NEW-ROW-AFTER-MERGED":
        # Task 6 Step 2：普通 4 列模板行 + 合并尾行，接续触发新增行。
        # 3 秒门禁与 AC-UI-CONT-2 同一把尺；另断言风险正文语义与最终行列形。
        failures = _ui_new_row_after_merged_failures(result)
        base["pass"] = not failures
        base["details"].extend(failures)
        return base

    handlers = {
        "AC-UI-B03": _eval_ui_b03,
        "AC-UI-B04": _eval_ui_count_only,
        "AC-UI-B05": _eval_ui_b05,
        "AC-UI-B07": _eval_ui_b07,
        "AC-UI-B08": _eval_ui_b08,
        "AC-UI-B09": _eval_ui_b09,
        "AC-UI-B10": _eval_ui_b10,
        "AC-UI-B11": _eval_ui_b11,
        "AC-UI-B12": _eval_ui_b12,
        "AC-UI-B14": _eval_ui_b14,
        "AC-UI-B15": _eval_ui_count_only,
    }

    handler = handlers.get(case_id)
    if handler is None:
        base["details"].append(f"unknown ui case_id: {case_id}")
        return base

    if expected_count <= 0 and case_id != "AC-UI-B07":
        base["details"].append("expected_image_count missing or invalid")
        return base

    ok = handler(result, ui_flow_ok, inline_shape_count, expected_count)
    base["pass"] = ok
    if not ok:
        base["details"].append(
            f"expected UI flow + inline_shape_count={expected_count}, got {inline_shape_count}"
        )
    return base


def _eval_ui_cancel(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int) -> bool:
    progress_seen = bool(result.get("progress_seen")) or inline_shape_count > 0
    if not ui_flow_ok or not progress_seen:
        return False
    if not bool(result.get("cancelled")):
        return False

    success_count = result.get("success_count")
    if success_count is None:
        success_count = inline_shape_count
    success_count = int(success_count)

    # 取消语义 = 「未完成」：写入张数必须少于计划总数（允许 0——
    # direct 路径的取消注入点可能早于第一张图片完成，此时没有已完成项需要保留）。
    expected_total = _as_int(result.get("expected_image_count"))
    if success_count < 0:
        return False
    if expected_total <= 0:
        return False
    if success_count >= expected_total:
        return False

    warnings = [str(item) for item in (result.get("warnings") or [])]
    dialog_text = str(result.get("warning_dialog_text", "")).strip()
    if dialog_text:
        warnings.append(dialog_text)
    return any("操作已取消" in warning for warning in warnings)


def _as_int(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return -1


def _ui_risk_gate_failures(result: dict[str, Any]) -> list[str]:
    """真实 FlaUI 高风险确认倒计时门禁的共用断言（AC-UI-CONT-2 / AC-UI-NEW-ROW-AFTER-MERGED）。"""
    failures: list[str] = []

    def require(condition: bool, message: str) -> None:
        if not condition:
            failures.append(message)

    require(
        str(result.get("execution_mode") or "") == "flaui",
        f"execution_mode must be flaui (real user path), got {result.get('execution_mode')!r}",
    )
    require(bool(result.get("risk_dialog_seen")), "risk confirmation dialog was never observed")
    require(
        not result.get("risk_confirm_error"),
        f"risk confirmation flow reported an error: {result.get('risk_confirm_error')!r}",
    )
    require(
        result.get("risk_confirm_watchdog_fired") is not True,
        "risk watchdog fired: the FlaUI flow stalled on the modal dialog",
    )
    require(
        result.get("risk_desktop_available") is not False,
        "interactive desktop was unavailable (workstation locked): the foreground gate could not run",
    )

    # 1) 累计前台时间未满 3 秒：主按钮必须处于禁用状态。
    observed_ms = _as_int(result.get("risk_confirm_initial_observed_ms"))
    require(
        0 <= observed_ms < 3000,
        f"initial observation was not made before 3s of focused time: {observed_ms}ms",
    )
    require(
        result.get("risk_confirm_enabled_before_3s") is False,
        "primary button was already enabled before 3s of focused time",
    )
    if result.get("risk_confirm_uia_initial_available") is True:
        require(
            result.get("risk_confirm_uia_enabled_before_3s") is False,
            "UIA IsEnabled reported the primary button enabled before 3s",
        )

    # 2) 未满 3 秒时尝试继续：必须无法触发执行。
    require(result.get("risk_confirm_premature_attempted") is True, "premature continue was not attempted")
    attempted_ms = _as_int(result.get("risk_confirm_premature_attempted_ms"))
    require(
        0 <= attempted_ms < 3000,
        f"premature continue was attempted only after the 3s threshold: {attempted_ms}ms",
    )
    require(result.get("risk_confirm_premature_blocked") is True, "premature continue was not blocked")
    require(
        result.get("risk_confirm_premature_enabled") is False,
        "primary button became enabled during the premature attempt",
    )

    # 3) 失焦超过 3 秒：倒计时必须暂停，失焦时间不得计入。
    blur_ms = _as_int(result.get("risk_confirm_blur_ms"))
    require(result.get("risk_confirm_blur_confirmed") is True, "could not move the foreground away from the dialog")
    require(
        result.get("risk_confirm_foreground_while_blurred") is True,
        "the test focus sink never owned the foreground during the blur window",
    )
    require(blur_ms >= 3000, f"blur window too short to prove the focus pause: {blur_ms}ms")
    require(
        result.get("risk_confirm_enabled_while_blurred") is False,
        "primary button was already enabled while the dialog was blurred (blur time was counted)",
    )
    require(
        str(result.get("risk_confirm_text_while_blurred") or "") != "确认并开始",
        "primary button text reached the confirm state during the blur window",
    )
    require(result.get("risk_confirm_refocus_confirmed") is True, "could not return the foreground to the dialog")

    # 4) 状态等待而不是固定 Sleep。
    require(result.get("risk_confirm_enabled_after_wait") is True, "primary button never became enabled")
    require(
        _as_int(result.get("risk_confirm_wait_polls")) >= 2,
        "enabled state was not reached through a state wait",
    )
    elapsed_ms = _as_int(result.get("risk_confirm_elapsed_ms"))
    require(
        elapsed_ms >= 3000 + blur_ms - 1000,
        f"elapsed {elapsed_ms}ms does not contain the {blur_ms}ms blur window plus 3 focused seconds",
    )
    require(elapsed_ms <= 60000, f"elapsed {elapsed_ms}ms is implausible for a 3 second countdown")
    require(
        str(result.get("risk_confirm_final_text") or "") == "确认并开始",
        f"final primary button text was {result.get('risk_confirm_final_text')!r}",
    )
    if result.get("risk_confirm_uia_final_available") is True:
        require(
            result.get("risk_confirm_uia_enabled_after_wait") is True,
            "UIA IsEnabled still reported the primary button disabled after the state wait",
        )

    # 5) 次按钮始终可用，主按钮点击后确认框关闭。
    require(
        str(result.get("risk_confirm_secondary_text") or "") == "返回检查",
        f"secondary button text changed: {result.get('risk_confirm_secondary_text')!r}",
    )
    require(result.get("risk_confirm_secondary_enabled") is True, "secondary button was disabled")
    require(result.get("risk_confirm_clicked") is True, "primary button was never clicked")
    require(result.get("risk_dialog_dismissed") is True, "risk dialog did not close after confirmation")
    return failures


def _ui_risk_continuation_failures(result: dict[str, Any]) -> list[str]:
    """AC-UI-CONT-2：共用 3 秒门禁 + 本用例的窗体回读与执行结果。"""
    failures = _ui_risk_gate_failures(result)

    def require(condition: bool, message: str) -> None:
        if not condition:
            failures.append(message)

    # 真实窗体状态回读 + 实际执行结果。
    require(
        str(result.get("peek_images_per_row") or "") == "2",
        f"form state echo did not report images_per_row=2: {result.get('peek_images_per_row')!r}",
    )
    require(
        result.get("peek_continue_from_cursor") is True,
        "form state echo did not report continue_from_cursor=true",
    )
    inline_shape_count = _as_int(result.get("inline_shape_count"))
    require(
        inline_shape_count == 3,
        f"expected 3 inline shapes (1 pre-existing + 2 continued), got {inline_shape_count}",
    )
    rows_before = _as_int(result.get("table_row_count_before"))
    rows_after = _as_int(result.get("table_row_count"))
    require(
        rows_after == rows_before + 1,
        f"expected exactly one inserted image row: {rows_before} -> {rows_after}",
    )
    return failures


# 列数不匹配终止提示必须同时说清：发生了什么、为什么停止、下一步做什么、文档未被修改。
# 生产文案里「每行图片数」带引号（“每行图片数”设置为 4），因此分开断言。
_UI_MISMATCH_REQUIRED_FRAGMENTS = (
    "当前图片行有 2 列",
    "每行图片数",
    "设置为 4",
    "程序不会自动修改表格列数",
    "文档未被修改",
    "请先调整表格或修改",
    "然后重试",
)

# 合并尾行后新增行的风险正文（BuildBodyText 接续分支）必须明确的三件事。
_UI_NEW_ROW_BODY_FRAGMENTS = (
    "需要在当前表格中新增图片行",
    "按当前普通图片行的列数和宽度创建",
    "将停止并恢复文档",
)


def _ui_column_mismatch_failures(result: dict[str, Any]) -> list[str]:
    """AC-UI-COLUMN-MISMATCH：列数不匹配的写前终止提示，逐项断言。"""
    failures: list[str] = []

    def require(condition: bool, message: str) -> None:
        if not condition:
            failures.append(message)

    require(
        str(result.get("execution_mode") or "") == "flaui",
        f"execution_mode must be flaui (real user path), got {result.get('execution_mode')!r}",
    )
    require(bool(result.get("form_clicked")), "insert photos form action button was never clicked")
    require(result.get("mismatch_prompt_seen") is True, "the column-mismatch prompt was never observed")

    # 提示正文：宿主断言之外，期望层独立扫描原文（双保险）。
    text = str(result.get("mismatch_prompt_text") or result.get("warning_dialog_text") or "")
    for fragment in _UI_MISMATCH_REQUIRED_FRAGMENTS:
        require(fragment in text, f"mismatch prompt is missing fragment {fragment!r}: {text!r}")

    # 没有继续入口：正文区的操作按钮只能有一个「确定」。
    # （标题栏的「关闭」(X) 是窗口铬件，由宿主单独归入 mismatch_prompt_button_names 原始清单。）
    action_buttons = [str(name) for name in (result.get("mismatch_prompt_action_button_names") or [])]
    require(
        action_buttons == ["确定"],
        f"mismatch prompt must expose exactly one OK action button and no continue entry, "
        f"got {action_buttons!r}",
    )
    require(
        result.get("mismatch_single_ok_button") is True,
        "host did not confirm the single-OK-button shape of the mismatch prompt",
    )

    # 不得出现高风险确认框（那是唯一可能携带倒计时/继续入口的对话框）。
    require(
        result.get("mismatch_risk_dialog_seen") is not True
        and result.get("risk_dialog_seen") is not True,
        "a risk confirmation dialog appeared for a pure column mismatch (bypass entry)",
    )

    # 「没有强制 3 秒等待」由结构证据证明：唯一出现的对话框是没有倒计时的普通提示。
    # mismatch_prompt_wait_ms 只作记录（它量的是 COM 往返耗时，不是程序设定的延迟），
    # 但证据必须真的被采集过。
    wait_ms = _as_int(result.get("mismatch_prompt_wait_ms"))
    require(wait_ms >= 0, "mismatch prompt wait time was not captured")

    # 文档零修改：行、列、图片数与完整语义指纹都不变。
    require(
        result.get("document_unchanged") is True
        and bool(str(result.get("document_fingerprint_before") or ""))
        and str(result.get("document_fingerprint_before") or "")
        == str(result.get("document_fingerprint_after") or ""),
        "document fingerprint changed or is missing across the rejected run",
    )
    require(
        _as_int(result.get("inline_shape_count")) == 0,
        f"expected zero inline shapes after the rejection, got {result.get('inline_shape_count')!r}",
    )
    require(
        _as_int(result.get("table_row_count")) == _as_int(result.get("table_row_count_before")),
        f"table rows changed: {result.get('table_row_count_before')!r} -> {result.get('table_row_count')!r}",
    )
    require(
        _as_int(result.get("table_column_count_before")) == 2
        and _as_int(result.get("table_column_count_after")) == 2,
        f"table columns changed: {result.get('table_column_count_before')!r} -> "
        f"{result.get('table_column_count_after')!r}",
    )

    # 真实窗体状态回读：每行图片数确实为 4、未勾选接续。
    require(
        str(result.get("peek_images_per_row") or "") == "4",
        f"form state echo did not report images_per_row=4: {result.get('peek_images_per_row')!r}",
    )
    require(
        result.get("peek_continue_from_cursor") is not True,
        "form state echo reported continue_from_cursor=true for a normal-mode mismatch case",
    )
    return failures


def _ui_new_row_after_merged_failures(result: dict[str, Any]) -> list[str]:
    """AC-UI-NEW-ROW-AFTER-MERGED：3 秒门禁 + 新行风险正文 + 最终行列形。"""
    failures = _ui_risk_gate_failures(result)

    def require(condition: bool, message: str) -> None:
        if not condition:
            failures.append(message)

    # 风险正文必须明确说明：新增图片行、按普通图片行列数和宽度创建、失败会恢复。
    body = str(result.get("risk_dialog_body_text") or "")
    for fragment in _UI_NEW_ROW_BODY_FRAGMENTS:
        require(fragment in body, f"risk dialog body is missing fragment {fragment!r}: {body!r}")

    # 真实窗体状态回读：接续 + 每行 4 张。
    require(
        str(result.get("peek_images_per_row") or "") == "4",
        f"form state echo did not report images_per_row=4: {result.get('peek_images_per_row')!r}",
    )
    require(
        result.get("peek_continue_from_cursor") is True,
        "form state echo did not report continue_from_cursor=true",
    )

    # 执行结果：预置 1 张 + 本次 5 张；夹具 2 行 + 新增 3 行。
    inline_shape_count = _as_int(result.get("inline_shape_count"))
    require(
        inline_shape_count == 6,
        f"expected 6 inline shapes (1 pre-existing + 5 continued), got {inline_shape_count}",
    )
    rows_before = _as_int(result.get("table_row_count_before"))
    rows_after = _as_int(result.get("table_row_count"))
    require(rows_before == 2, f"fixture must start with exactly 2 rows, got {rows_before}")
    require(
        rows_after == 5,
        f"expected exactly 3 inserted rows after the merged-row continuation: {rows_before} -> {rows_after}",
    )

    # 最终行列形：3 个新增行各 4 格，合并尾行与模板行原样保留，整表列数不变。
    cell_counts = [int(c) for c in (result.get("new_row_cell_counts") or [])]
    require(
        cell_counts == [4, 4, 4],
        f"every inserted row must be created with the template row's 4 cells, got {cell_counts!r}",
    )
    require(
        result.get("merged_row_preserved") is True,
        "the merged trailing row was not preserved as the last row",
    )
    require(
        result.get("template_row_preserved") is True,
        "the normal template image row was not preserved",
    )
    require(
        _as_int(result.get("table_column_count_after")) == 4,
        f"table column count changed: {result.get('table_column_count_after')!r}",
    )
    return failures


def _eval_ui_guard(
    result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_warning: str
) -> bool:
    warnings = [str(item) for item in (result.get("warnings") or [])]
    dialog_text = str(result.get("warning_dialog_text", "")).strip()
    if dialog_text:
        warnings.append(dialog_text)
    return (
        ui_flow_ok
        and inline_shape_count == 0
        and any(expected_warning in warning for warning in warnings)
    )


def _eval_ui_b03(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    ok = ok and bool(result.get("has_numbered_description"))
    min_rows = int(result.get("min_table_row_count", 8))
    return ok and int(result.get("table_row_count", 0)) >= min_rows


def _eval_ui_count_only(
    result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int
) -> bool:
    return ui_flow_ok and inline_shape_count == expected_count


def _eval_ui_b05(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and not bool(result.get("has_numbered_description"))


def _eval_ui_b07(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and not bool(result.get("has_subfolder_title"))


def _eval_ui_b08(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and bool(result.get("has_subfolder_title"))


def _eval_ui_b09(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and not bool(result.get("has_numbered_description"))


def _eval_ui_b10(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and bool(result.get("has_number_after_description")) and bool(
        result.get("has_center_aligned_numbered_description")
    )


def _eval_ui_b11(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and bool(result.get("has_folder_name_description"))


def _eval_ui_b12(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and bool(result.get("has_numbered_description")) and bool(
        result.get("has_manual_description_rows")
    )


def _eval_ui_b14(result: dict[str, Any], ui_flow_ok: bool, inline_shape_count: int, expected_count: int) -> bool:
    ok = ui_flow_ok and inline_shape_count == expected_count
    return ok and bool(result.get("has_numbered_description")) and bool(
        result.get("has_left_aligned_numbered_description")
    )
