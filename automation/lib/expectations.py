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

# Task 3.1 Step 1：由生产自报的列策略字段的完整取值集合。
COLUMN_POLICY_VALUES = frozenset(
    {
        "exact-match",
        "expand-with-confirmation",
        "expand-declined",
        "reject-no-delete",
        "reject-strict-mismatch",
    }
)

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
        assert result.get("rollback_required") is not True, "exact-match 不应要求操作级回滚"
        assert result.get("risk_confirmation_accepted") in (None, False, True)
    elif policy == "expand-with-confirmation":
        assert result.get("risk_confirmation_required") is True, "扩列必须要求确认"
        assert result.get("risk_confirmation_accepted") is True, "扩列必须被接受"
        assert result.get("rollback_required") is True, "扩列必须处于操作级恢复边界内"
    elif policy == "expand-declined":
        assert result.get("risk_confirmation_required") is True, "拒绝扩列前必须询问过"
        assert result.get("risk_confirmation_accepted") is False, "拒绝扩列不得记为已接受"
        assert result.get("structure_changed") is False, "拒绝扩列后结构不得改变"
        assert result.get("rollback_attempted") is False, "拒绝扩列不得触发回滚"
    else:
        # reject-*
        assert result.get("structure_changed") is False, "拒绝路径不得改变结构"
        assert result.get("write_started") is False, "拒绝路径不得开始写入"
        assert result.get("rollback_attempted") is False, "拒绝路径不得触发回滚"

    if result.get("rollback_attempted") is True:
        assert result.get("rollback_required") is True, "执行过回滚就必须有恢复边界"
        assert result.get("rollback_succeeded") is True, "执行过回滚就必须成功"
    else:
        assert result.get("rollback_succeeded") in (None, False), "未回滚不得声称回滚成功"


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

    if case_id in {"AC-COLUMN-DELETE-GUARD", "AC-COLUMN-STRICT-GUARD", "AC-COLUMN-EXPAND-DECLINE"}:
        # 发布阻断复现（修复计划 Task 0.1/0.2）与扩列确认拒绝（Task 1.3 Step 5）：
        # 列数不一致必须在写前拒绝，且文档完整语义指纹不变、没有开始写入。
        # 区别只在「是否需要弹扩列确认」：只有 AC-COLUMN-EXPAND-DECLINE 会请求确认，
        # 并且用户拒绝后同样必须零修改。
        expected_columns = 4 if case_id == "AC-COLUMN-DELETE-GUARD" else 2
        if case_id == "AC-COLUMN-DELETE-GUARD":
            expected_policy = "reject-no-delete"
        elif case_id == "AC-COLUMN-EXPAND-DECLINE":
            expected_policy = "expand-declined"
        else:
            expected_policy = "reject-strict-mismatch"
        guard_ok = (
            result.get("guard_ok") is True
            and result.get("column_policy") == expected_policy
            and result.get("guard_expected_columns") == expected_columns
            and result.get("columns_before") == expected_columns
            and result.get("columns_after") == expected_columns
            and result.get("document_unchanged") is True
            and result.get("write_started") is False
        )
        if case_id == "AC-COLUMN-EXPAND-DECLINE":
            guard_ok = (
                guard_ok
                and result.get("risk_confirmation_required") is True
                and result.get("risk_confirmation_asked") is True
                and result.get("risk_confirmation_accepted") is False
                and result.get("structure_changed") is False
                # 注入策略与生产默认装配必须一致，否则用例通过不代表生产链路通过。
                and result.get("production_expansion_default") is True
                and result.get("expansion_wiring_matches_production") is True
            )
        else:
            guard_ok = (
                guard_ok
                and result.get("risk_confirmation_required") is False
                and result.get("risk_confirmation_asked") is False
            )
        if case_id == "AC-COLUMN-DELETE-GUARD":
            guard_ok = guard_ok and result.get("guard_warning_seen") is True
        guard_ok = guard_ok and _audit_is_consistent(result, base)
        base["pass"] = guard_ok
        if not guard_ok:
            base["details"].append(
                "expected a write-before column guard rejection for {0}: policy={1} columns={2}->{3} "
                "unchanged={4} writeStarted={5} warningSeen={6} asked={7} accepted={8}".format(
                    case_id,
                    result.get("column_policy"),
                    result.get("columns_before"),
                    result.get("columns_after"),
                    result.get("document_unchanged"),
                    result.get("write_started"),
                    result.get("guard_warning_seen"),
                    result.get("risk_confirmation_asked"),
                    result.get("risk_confirmation_accepted")))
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

    if case_id in {"AC-COLUMN-EXPAND-ACCEPT", "AC-COLUMN-EXPAND-FAIL"}:
        # Task 3.1：确认后扩列完成，以及扩列后注入结构失败并整次回滚。
        # 字段全部来自生产自报的 BatchInsertRunAudit，期望层只做自洽性核对。
        is_fail = case_id == "AC-COLUMN-EXPAND-FAIL"
        expected_columns = 2 if is_fail else 4
        expansion_ok = (
            result.get("expansion_ok") is True
            and result.get("column_policy") == "expand-with-confirmation"
            and result.get("columns_before") == 2
            and result.get("columns_after") == expected_columns
            and result.get("risk_confirmation_required") is True
            and result.get("risk_confirmation_accepted") is True
            and result.get("risk_confirmation_asked") is True
            and result.get("rollback_required") is True
        )
        if is_fail:
            expansion_ok = (
                expansion_ok
                and result.get("rollback_attempted") is True
                and result.get("rollback_succeeded") is True
                and result.get("structure_changed") is False
                and result.get("expansion_document_unchanged") is True
                and int(result.get("expansion_shapes", -1)) == 0
            )
        else:
            expansion_ok = (
                expansion_ok
                and result.get("rollback_attempted") is False
                and result.get("structure_changed") is True
                and int(result.get("expansion_shapes", -1)) == 4
            )
        expansion_ok = expansion_ok and _audit_is_consistent(result, base)
        base["pass"] = expansion_ok
        if not expansion_ok:
            base["details"].append(
                "expected column expansion audit for {0}: policy={1} columns={2}->{3} asked={4} accepted={5} "
                "required={6} attempted={7} succeeded={8} structureChanged={9}".format(
                    case_id,
                    result.get("column_policy"),
                    result.get("columns_before"),
                    result.get("columns_after"),
                    result.get("risk_confirmation_asked"),
                    result.get("risk_confirmation_accepted"),
                    result.get("rollback_required"),
                    result.get("rollback_attempted"),
                    result.get("rollback_succeeded"),
                    result.get("structure_changed")))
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
        # 期望层只复核 struct_ok 与关键拒绝码，避免两套判定漂移。
        expected_codes = {
            "AC-STRUCT-REJECT-DELETE": "COLUMN_DELETE_FORBIDDEN",
            "AC-STRUCT-REJECT-STRICT": "COLUMN_COUNT_MISMATCH",
        }
        ok = result.get("struct_ok") is True
        if case_id in expected_codes:
            ok = ok and result.get("struct_shrink_code" if case_id.endswith("DELETE") else "struct_strict_code") == expected_codes[case_id]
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
        )
        base["pass"] = ok
        if not ok:
            base["details"].append("expected 4 shapes, success=4, numbered descriptions")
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
        # Task 3.2 Step 5：真实 FlaUI 扩列门禁。
        # 3 秒前禁用、未满 3 秒无法触发、状态等待后才可点击、正文列数正确、执行后 2→4。
        failures = _ui_risk_expansion_failures(result)
        base["pass"] = not failures
        base["details"].extend(failures)
        return base

    if case_id == "AC-UI-CONT-2":
        # 真实 FlaUI 高风险确认门禁：3 秒前台倒计时、未满 3 秒无法触发、
        # 失焦不计入，且必须走状态等待而不是固定 Sleep。
        failures = _ui_risk_continuation_failures(result)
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


def _ui_risk_expansion_failures(result: dict[str, Any]) -> list[str]:
    """AC-UI-COLUMN-EXPAND：真实 FlaUI 扩列确认门禁的逐项断言。"""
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

    # 1) 未满 3 秒前台时间：主按钮必须禁用，且此时尝试继续不得触发执行。
    observed_ms = _as_int(result.get("risk_confirm_initial_observed_ms"))
    require(
        0 <= observed_ms < 3000,
        f"initial observation was not made before 3s of focused time: {observed_ms}ms",
    )
    require(
        result.get("risk_confirm_enabled_before_3s") is False,
        "primary button was already enabled before 3s of focused time",
    )
    require(result.get("risk_confirm_premature_attempted") is True, "premature continue was not attempted")
    require(result.get("risk_confirm_premature_blocked") is True, "premature continue was not blocked")

    # 2) 状态等待（不是固定 Sleep）后才允许点击。
    require(
        result.get("risk_confirm_foreground_before_wait") is True,
        "the confirmation dialog was not returned to the foreground before the state wait",
    )
    require(
        result.get("risk_confirm_enabled_after_wait") is True,
        "primary button never became enabled through a state wait",
    )
    require(
        _as_int(result.get("risk_confirm_wait_polls")) >= 2,
        "enabled state was not reached through a state wait",
    )
    require(result.get("risk_confirm_clicked") is True, "the confirm button was never clicked")
    require(result.get("risk_dialog_dismissed") is True, "the risk dialog did not close after confirming")

    # 3) 正文必须说明「表格将从 2 列增加到 4 列」。
    body = str(result.get("risk_dialog_body_text") or "")
    require("表格将从 2 列增加到 4 列" in body, f"dialog body lacked the column expansion text: {body!r}")

    # 4) 执行后列数与图片数。
    require(
        _as_int(result.get("table_column_count_before")) == 2,
        f"expected a 2-column fixture, got {result.get('table_column_count_before')!r}",
    )
    require(
        _as_int(result.get("table_column_count_after")) == 4,
        f"expected 4 columns after confirming expansion, got {result.get('table_column_count_after')!r}",
    )
    require(
        _as_int(result.get("inline_shape_count")) == 4,
        f"expected 4 inserted images, got {result.get('inline_shape_count')!r}",
    )

    return failures


def _ui_risk_continuation_failures(result: dict[str, Any]) -> list[str]:
    """AC-UI-CONT-2：真实 FlaUI 高风险确认倒计时门禁的逐项断言。"""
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

    # 6) 真实窗体状态回读 + 实际执行结果。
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
