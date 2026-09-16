"""Task 3.3 的前置契约：人工无障碍检查所依赖的名称与状态必须真的存在于代码里。

人工检查（DPI / 键盘 / 高对比度 / 屏幕阅读器）由真人执行，但其中「屏幕阅读器应当朗读什么」
和「Esc / Enter 各自对应哪个按钮」这两类期望可以被静态固定下来：
只要这些断言通过，人工步骤就只需要确认阅读器**确实**按这些名称与状态朗读，
而不是在检查时才发现代码里根本没有无障碍名称。

本文件只读生产源码，不启动 Word。
"""

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
FORM_PATH = REPO_ROOT / "WordTools" / "Forms" / "InsertPhotosForm.cs"
DIALOG_PATH = REPO_ROOT / "WordTools" / "Forms" / "BatchInsertRiskConfirmationDialog.cs"
LAYOUT_STATE_PATH = REPO_ROOT / "WordTools" / "Services" / "InsertPhotosLayoutUiState.cs"


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8-sig")


def test_continuation_checkbox_exposes_an_accessible_name_and_state():
    source = _read(FORM_PATH)

    assert 'AccessibleName = "从光标位置接续插图"' in source
    assert 'Text = "从光标位置接续（仅选择文件）"' in source
    # 状态变化必须由真实事件驱动，阅读器才能读到勾选/未勾选。
    assert "chkContinueFromCursor.CheckedChanged += ContinueFromCursor_CheckedChanged" in source


def test_inline_continuation_hint_is_a_labelled_control_not_a_modal():
    source = _read(FORM_PATH)
    layout = _read(LAYOUT_STATE_PATH)

    assert 'AccessibleName = "接续插图说明"' in source
    assert "lblContinueHint.Text = InsertPhotosLayoutUiState.ContinueHintText" in source or \
        "Text = InsertPhotosLayoutUiState.ContinueHintText" in source
    # 行内提示的关键承诺必须与人工检查清单一致。
    for fragment in (
        "请先确认光标位置",
        "最后一个空单元格不会自动填写 N/A",
        "如需保留占位，请先取消接续插图",
        "中途取消会撤销本次接续",
    ):
        assert fragment in layout, f"行内提示缺少关键承诺：{fragment}"


def test_form_esc_maps_to_cancel_and_buttons_keep_their_mnemonics():
    source = _read(FORM_PATH)

    assert "CancelButton = btnCancel" in source
    assert '"取消(&C)"' in source
    assert '"选择文件(&F)"' in source
    assert '"插入文件夹(&I)"' in source


def test_risk_dialog_wires_enter_to_primary_and_esc_to_secondary():
    source = _read(DIALOG_PATH)

    # Enter → 主按钮（倒计时期间禁用 ⇒ Enter 无从触发执行）。
    assert "AcceptButton = _primaryButton" in source
    # Esc → 次按钮（返回检查），因此 Esc 始终可用。
    assert "CancelButton = _secondaryButton" in source
    assert "_primaryButton.Enabled = _state.CanConfirm" in source or "Enabled = " in source


def test_risk_dialog_texts_match_the_screen_reader_checklist():
    dialog = _read(DIALOG_PATH)
    state = _read(REPO_ROOT / "WordTools" / "Services" / "BatchInsertRiskConfirmationState.cs")

    for literal in (
        'Text = "请确认表格调整"',
        'Text = "这次操作会调整表格"',
    ):
        assert literal in dialog, f"确认框缺少人工检查清单承诺的文本：{literal}"

    # 主/次按钮文案来自纯状态机：倒计时文案与就绪文案都必须存在。
    for literal in ('"确认并开始"', '请阅读以上说明（{0}）', '"返回检查"'):
        assert literal in state, f"确认框状态机缺少人工检查清单承诺的文本：{literal}"

    # 正文必须只说明真实会发生的写操作。2026-09-16 列数边界变更后程序不再增删列，
    # 因此人工检查核对的是「新增行按当前普通图片行的列数和宽度创建」这一段。
    assert "需要在当前表格中新增图片行" in dialog
    assert "按当前普通图片行的列数和宽度创建" in dialog
    assert "如果无法安全创建，将停止并恢复文档" in dialog
    # 不得再向用户承诺一件程序永远不会做的事。
    assert "增加表格列数" not in dialog
    assert "列增加到" not in dialog


def test_high_risk_confirmation_only_triggers_for_structure_changes():
    """高对比度/键盘检查依赖「接续需要插行」必然弹确认框。"""
    state = _read(REPO_ROOT / "WordTools" / "Services" / "BatchInsertRiskConfirmationState.cs")
    summary = _read(REPO_ROOT / "WordTools" / "Services" / "BatchInsert" / "BatchInsertRiskSummary.cs")

    # 列数变化已不再是可能的结构动作，因此确认只由「需要新增行」触发。
    assert "insertedRowCount > 0" in state
    assert "addedColumnCount > 0" not in state
    # 摘要只携带插行风险；列数相关字段已删除，扫描门禁（任务 4 Step 4）保证其不再出现。
    assert "insertedRowCount > 0" in summary
