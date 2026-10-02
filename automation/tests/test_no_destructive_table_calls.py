"""生产目录的破坏性表格调用门禁（发布阻断修复计划 Task 2.1 Step 4 / Task 6.1 Step 3）。

这些断言保护三条已确认的发布阻断结论：
1. 任何列数减少都必须被拒绝，因此生产源码里不允许出现删除列的调用；
2. 程序不得替用户改表，因此生产源码里同样不允许出现增加列的调用；
3. 候选扫描必须是纯读操作（规格 R9），因此查询路径不允许写文本或解除域。
"""

from pathlib import Path
import re

REPO_ROOT = Path(__file__).resolve().parents[2]
PRODUCTION_ROOT = REPO_ROOT / "WordTools"

# 2026-09-16 列数边界变更：自动扩列能力整体删除后，这些符号不得再出现在生产目录。
REMOVED_CAPABILITY_SYMBOLS = (
    ".Columns.Add",
    "TryEnsureColumns",
    "PlannedTableMutationKind.AddColumns",
    "AutoColumnExpansionEnabled",
    "AutoColumnExpansionValidated",
    "RequiresColumnExpansion",
    "TableStructurePolicy",
)


def _production_sources():
    return sorted(PRODUCTION_ROOT.rglob("*.cs"))


def _read(path: Path) -> str:
    # 仓库源码含中文，统一按 UTF-8（可带 BOM）读取。
    return path.read_text(encoding="utf-8-sig")


def test_production_contains_no_column_delete_calls():
    offenders = []
    for path in _production_sources():
        text = _read(path)
        if ".Columns.Delete" in text:
            offenders.append(f"{path}: .Columns.Delete")
        for match in re.finditer(r"\.Columns\[[^\]]+\]\.Delete\(", text):
            offenders.append(f"{path}: {match.group(0)}")

    assert offenders == [], "生产代码不允许删除表格列：" + "; ".join(offenders)


def test_production_contains_no_column_add_calls():
    """程序只读判定列数：既有表格既不删列也不加列。"""

    offenders = []
    for path in _production_sources():
        text = _read(path)
        if ".Columns.Add" in text:
            offenders.append(f"{path}: .Columns.Add")
        for match in re.finditer(r"\.Columns\[[^\]]+\]\.Add\(", text):
            offenders.append(f"{path}: {match.group(0)}")

    assert offenders == [], "生产代码不允许增加表格列：" + "; ".join(offenders)


def test_production_contains_no_removed_expansion_symbols():
    offenders = []
    for path in _production_sources():
        text = _read(path)
        for symbol in REMOVED_CAPABILITY_SYMBOLS:
            if symbol in text:
                offenders.append(f"{path}: {symbol}")

    assert offenders == [], "自动扩列能力或其残留引用仍然存在：" + "; ".join(offenders)


def test_production_does_not_define_adjust_table_columns():
    offenders = [str(path) for path in _production_sources() if "AdjustTableColumns" in _read(path)]

    assert offenders == [], "危险列调整实现或其残留引用仍然存在：" + "; ".join(offenders)


def test_get_cell_availability_is_read_only():
    source = _read(PRODUCTION_ROOT / "Services" / "Tables" / "TableCellInspector.LegacyAvailability.cs")
    body = _extract_method_body(source, "GetCellAvailability(Cell targetCell, ImageInsertionBatchContext context)")

    assert body, "未能定位 GetCellAvailability(Cell, ImageInsertionBatchContext) 方法体"
    for forbidden in (".Text =", ".Delete(", "Unlink(", "ClearNumberingContent"):
        assert forbidden not in body, f"只读判定方法体内不允许出现 {forbidden}"


def test_prepare_cell_for_replacement_is_the_only_cleanup_entry():
    # 清理必须收敛到唯一入口：只有它允许在已确认的目标格上执行写操作。
    source = _read(PRODUCTION_ROOT / "Services" / "Numbering" / "TableCellReplacementService.cs")
    body = _extract_method_body(source, "PrepareCellForReplacement(")
    assert body, "未能定位 PrepareCellForReplacement 方法体"
    assert "ClearNumberingContent" in body, "清理入口应当复用唯一的清理实现"


def _extract_method_body(source: str, signature_fragment: str) -> str:
    """按大括号配对提取方法体，避免用正则匹配嵌套代码块。"""

    start = source.find(signature_fragment)
    if start < 0:
        return ""

    brace = source.find("{", start)
    if brace < 0:
        return ""

    depth = 0
    for index in range(brace, len(source)):
        char = source[index]
        if char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth == 0:
                return source[brace : index + 1]

    return ""
