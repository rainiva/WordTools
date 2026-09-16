"""真实 FlaUI 高风险结构确认门禁（UI_RISK_FLAUI 组）。

验收要求（计划 Task 3.2 Step 3 / Task 4.1 Step 5 / 修复计划 Task 6）：
- 主按钮在累计前台激活未满 3 秒时必须禁用，此时尝试继续不得触发执行；
- 不得用固定 ``Sleep(3000)`` 冒充状态验证，必须等待控件 ``IsEnabled=true``；
- 确认框失焦超过 3 秒后返回，失焦时间不得计入 ``risk_confirm_elapsed_ms``；
- AC-UI-COLUMN-MISMATCH 相反：列数不匹配只弹不可继续的终止提示，
  没有风险确认框、没有继续按钮、没有强制 3 秒等待，文档指纹不变。

该用例必须走 ``-Direct false`` 的真实用户路径，因此单独成组（``UI_RISK_FLAUI``），
不进入 direct tier。
"""

from pathlib import Path

import pytest

from lib.e2e_tiers import UI_RISK_FLAUI
from lib.expectations import evaluate_batch_insert_ui_case
from lib.powershell import invoke_matrix_script
from lib.ui_image_fixtures import default_real_image_root, expected_ui_case_count

# 各用例触发自身流程所需的最少真实图片数（选择文件数）。
_REQUIRED_IMAGES = {
    "AC-UI-CONT-2": 2,
    "AC-UI-COLUMN-MISMATCH": 1,
    "AC-UI-NEW-ROW-AFTER-MERGED": 5,
}


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def _real_image_root() -> Path:
    root = default_real_image_root()
    if not root.is_dir():
        pytest.skip(f"real image root missing: {root}")
    return root


@pytest.mark.ui_integration
@pytest.mark.standard
@pytest.mark.full
@pytest.mark.parametrize("case_id", sorted(UI_RISK_FLAUI))
def test_batch_insert_ui_risk_confirmation_countdown(case_id: str):
    root = _real_image_root()
    required = _REQUIRED_IMAGES.get(case_id, 2)
    if expected_ui_case_count(case_id, root) < required:
        pytest.skip(f"need at least {required} real images for {case_id}")

    repo_root = _repo_root()
    script_path = repo_root / "automation" / "ps" / "Matrix.BatchInsertUI.ps1"
    result = invoke_matrix_script(
        script_path=script_path,
        parameters={
            "RepoRoot": str(repo_root),
            "ImageRoot": str(root),
            "CaseId": case_id,
            "Direct": "false",
        },
    )
    payload = dict(result.get("payload", {}))

    if result["exit_code"] != 0 and "Word is already running" in str(payload):
        pytest.skip("Word is running; close Word before UI integration test")

    if result["exit_code"] != 0 and "add-in not loaded" in str(payload).lower():
        pytest.skip("WordTools add-in not registered for UI E2E")

    if payload.get("risk_desktop_available") is False:
        pytest.skip(
            "no interactive desktop (workstation locked): the 3 second foreground "
            "countdown gate cannot run — " + str(payload.get("risk_confirm_error"))
        )

    assert result["exit_code"] == 0, result
    evaluation = evaluate_batch_insert_ui_case(case_id, payload)
    assert evaluation["pass"] is True, evaluation
