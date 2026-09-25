"""Tests for E2E tier definitions."""

from lib.e2e_tiers import (
    BATCH_FULL,
    BATCH_SMOKE,
    BATCH_STANDARD,
    NUMBERING_SMOKE,
    NUMBERING_STANDARD,
    RIBBON_STANDARD,
    UI_FULL,
    UI_FULL_ONLY,
    UI_SMOKE,
    UI_STANDARD,
)


def test_ui_smoke_is_minimal_and_not_bulk():
    assert "AC-UI-B05" in UI_SMOKE
    assert "AC-UI-B04" not in UI_SMOKE
    assert UI_FULL_ONLY.isdisjoint(UI_SMOKE)


def test_ui_standard_excludes_bulk_folder_cases():
    assert UI_FULL_ONLY.isdisjoint(UI_STANDARD)


def test_ui_full_covers_all_cases():
    assert UI_FULL == UI_STANDARD | UI_FULL_ONLY


def test_batch_smoke_subset_of_standard():
    assert BATCH_SMOKE <= BATCH_STANDARD
    assert BATCH_STANDARD == BATCH_FULL


def test_smoke_ui_case_count_cap():
    # smoke direct: 1 selected + root-only folder = 5 images max on typical test2
    assert len(UI_SMOKE) == 2
    assert "AC-UI-B09" not in UI_SMOKE


def test_batch_smoke_covers_root_only_and_no_description():
    assert "AC-B07" in BATCH_SMOKE
    assert "AC-B09" in BATCH_SMOKE


def test_batch_standard_includes_ac_f01():
    assert "AC-F01" in BATCH_STANDARD


def test_batch_standard_includes_ac_f02():
    assert "AC-F02" in BATCH_STANDARD


def test_ui_standard_includes_guard_cases():
    assert "AC-UI-B01" in UI_STANDARD
    assert "AC-UI-B02" in UI_STANDARD
    assert "AC-UI-CANCEL" in UI_STANDARD
    assert "AC-UI-CANCEL" not in UI_SMOKE


def test_ribbon_standard_includes_ac_ribbon_b03():
    assert RIBBON_STANDARD == frozenset({"AC-RIBBON-B03", "AC-RIBBON-N01", "AC-R01", "AC-CFG-01"})


def test_numbering_smoke_includes_ac_n01():
    assert NUMBERING_SMOKE == frozenset({"AC-N01"})
    assert NUMBERING_SMOKE <= NUMBERING_STANDARD


def test_ribbon_standard_includes_phase4_cases():
    assert "AC-R01" in RIBBON_STANDARD
    assert "AC-CFG-01" in RIBBON_STANDARD


def test_ribbon_standard_excludes_window_showing_about_case():
    # INV-TEST-HEADLESS：AC-R02 点击 Ribbon「关于」会弹原生 MessageBox（真实 Word/插件窗口），
    # 不得进入任何默认档位；其 pytest 用例挂 ui_integration，由显式授权命令执行。
    assert "AC-R02" not in RIBBON_STANDARD


def test_numbering_standard_includes_guard_cases():
    assert {"AC-N01a-NODOC", "AC-N01a-NOTABLE", "AC-N01b", "AC-N02", "AC-COM-N01"} <= NUMBERING_STANDARD
