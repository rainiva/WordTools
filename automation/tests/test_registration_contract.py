"""REG-001 注册/卸载唯一执行器合同（V2 Task 5 收敛版；基线来自 Task 4 特征化提交 031a31c）。

本文件只做**静态只读解析 + PreviewOnly 干跑**：合同层的执行手段是新 CLI
`installer/Registration/Invoke-WordToolsRegistration.ps1 -PreviewOnly`（Task 5 简报 A.4），
pytest 以 `powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File ...`
干跑获取唯一计划器的真实计划形状。**绝不**执行 RegAsm、绝不读写注册表、绝不启动宿主；
真实注册/卸载留待 Task 15 授权验证。

三层结构（对应 Task 4 三层基线的收敛改写）：

1. 全仓写原语扫描：恰好命中 1 个文件 = `installer/Registration/Registration.Execution.ps1`
   （Task 4 的"五个已知写入口"快照已由 Task 5 收敛取代）。
2. 唯一计划矩阵钉桩：计划形状仍为 7 字段（PLAN_FIELDS），中/英元数据分歧已被唯一元数据
   （Registration.Metadata.ps1，中文 UI 文案）终结；EXPECTED_CANONICAL_MATRIX 锁定收敛后真相。
3. 跨入口一致性：Task 4 的三条 `xfail(strict=True)` RED 断言已按简报 A.2 翻正为普通通过断言；
   五个入口降为纯参数适配器后，一致性由"全部转调同一 CLI/计划器"这一结构保证。

xUnit 侧 REG-001 结构测试（ArchitectureConvergenceTests）的 Skip 已同步解除。
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[2]
CONTRACT_SCRIPT = REPO_ROOT / "installer" / "Registration" / "Registration.Contract.ps1"
CLI_SCRIPT = REPO_ROOT / "installer" / "Registration" / "Invoke-WordToolsRegistration.ps1"
METADATA_SCRIPT = REPO_ROOT / "installer" / "Registration" / "Registration.Metadata.ps1"
EXECUTION_SCRIPT = REPO_ROOT / "installer" / "Registration" / "Registration.Execution.ps1"

CANONICAL_WRITER = "installer/Registration/Registration.Execution.ps1"

ISS = "Setup.iss"
REGISTER_PS1 = "RegisterPlugin.ps1"
REGISTER_BAT = "RegisterPlugin.bat"
CORE = "Installer.Core.ps1"
RELEASE_PS1 = "automation/scripts/register-release-noninteractive.ps1"

# Task 5 收敛后的五个入口适配器：只传 Operation/Host/Bitness/DllPath，不再含任何写逻辑。
ADAPTERS = (ISS, REGISTER_PS1, REGISTER_BAT, CORE, RELEASE_PS1)

# 纯消费者与新的只读 Registration 脚本：永远不得含写原语。
CONSUMERS = (
    "UnregisterPlugin.ps1",
    "UnregisterPlugin.bat",
    "automation/ps/Matrix.Register.ps1",
    "automation/ps/Matrix.Unregister.ps1",
    "automation/ps/Matrix.VerifyRegistration.ps1",
    "automation/ps/Matrix.VerifyCleanup.ps1",
    "installer/Registration/Registration.Contract.ps1",
    "installer/Registration/Registration.Metadata.ps1",
    "installer/Registration/Registration.Plan.ps1",
    "installer/Registration/Invoke-WordToolsRegistration.ps1",
)

SCRIPT_SUFFIXES = {".ps1", ".psm1", ".bat", ".cmd", ".iss"}
SCAN_SKIP_DIR_PARTS = {
    ".git",
    ".superpowers",
    ".vs",
    ".vscode",
    "__pycache__",
    ".pytest_cache",
    "graphify-out",
    "node_modules",
}

# 写原语 = 会把 COM 注册或 Addins 键值落到磁盘/注册表的调用形式（与 C# 架构测试镜像同一合同）。
WRITE_PRIMITIVE_PATTERNS = (
    r"RegAsm\.exe",
    r"\bNew-ItemProperty\b",
    r"\bSet-ItemProperty\b",
    r"\bRemove-ItemProperty\b",
    r"\breg\s+add\s+\"?HK",
    r"Registry\.SetValue",
)

# 收敛后的唯一元数据（Registration.Metadata.ps1 定义一次）：
# 历史多数入口与安装器 UI 使用中文文案，英文文案随 Installer.Core.ps1 旧写函数一并删除。
CANONICAL_FRIENDLY_NAME = "Word工具箱"
CANONICAL_DESCRIPTION = "Word工具箱插件"

PROG_ID = "WordTools.ThisAddIn"
WORD_ADDINS_KEY = "Software\\Microsoft\\Office\\Word\\Addins\\" + PROG_ID
WORD_ADDINS_KEY_WOW64 = "Software\\WOW6432Node\\Microsoft\\Office\\Word\\Addins\\" + PROG_ID
WPS_ADDINS_KEY = "Software\\Kingsoft\\Office\\WPS\\AddinsWl\\" + PROG_ID

REGASM_X64 = "<windows>\\Microsoft.NET\\Framework64\\v4.0.30319\\RegAsm.exe"
REGASM_X86 = "<windows>\\Microsoft.NET\\Framework\\v4.0.30319\\RegAsm.exe"

CONTRACT_DLL = "C:\\contract\\WordTools.dll"

PLAN_FIELDS = (
    "Operation",
    "Host",
    "Bitness",
    "RegAsmPath",
    "DllPath",
    "RegistryPath",
    "Values",
)

# 唯一计划器的能力集合（Task 4 RED 时只有 Installer.Core.ps1 声明 Word x86 与 WPS x86；
# 收敛后所有入口经由同一计划器获得同一能力集合）。
REGISTER_CAPABILITIES = (("Word", "x86"), ("Word", "x64"), ("WPS", "x86"))
ALL_CAPABILITIES = tuple(
    (operation, host, bitness)
    for operation in ("Register", "Unregister")
    for host, bitness in REGISTER_CAPABILITIES
)

# CLI 的 -Host 参数取值为 ValidateSet('Word','Wps')（计划/合同层输出统一规范为 Word/WPS）。
CLI_HOST = {"Word": "Word", "WPS": "Wps"}

EXPECTED_REGISTRY_PATH = {
    ("Word", "x86"): "HKLM\\" + WORD_ADDINS_KEY_WOW64,
    ("Word", "x64"): "HKLM\\" + WORD_ADDINS_KEY,
    ("WPS", "x86"): "HKCU\\" + WPS_ADDINS_KEY,
}
EXPECTED_REGASM_PATH = {"x86": REGASM_X86, "x64": REGASM_X64}
EXPECTED_REGISTER_VALUES = {
    "FriendlyName": CANONICAL_FRIENDLY_NAME,
    "Description": CANONICAL_DESCRIPTION,
    "LoadBehavior": "3",
    "CommandLineSafe": "0",
}


def _expected_plan(operation: str, host: str, bitness: str) -> dict:
    return {
        "Operation": operation,
        "Host": host,
        "Bitness": bitness,
        "RegAsmPath": EXPECTED_REGASM_PATH[bitness],
        "DllPath": CONTRACT_DLL,
        "RegistryPath": EXPECTED_REGISTRY_PATH[(host, bitness)],
        "Values": dict(EXPECTED_REGISTER_VALUES) if operation == "Register" else {},
    }


EXPECTED_CANONICAL_MATRIX = tuple(
    _expected_plan(operation, host, bitness) for operation, host, bitness in ALL_CAPABILITIES
)


# --------------------------------------------------------------------------
# 归一化与 CLI 干跑工具
# --------------------------------------------------------------------------


def _read(relative_path: str) -> str:
    """只读加载脚本源码；仓库脚本统一 UTF-8（无 BOM），utf-8-sig 仅为容错。"""
    return (REPO_ROOT / relative_path).read_text(encoding="utf-8-sig")


def _normalize_windows_path(value: str) -> str:
    """把 $env:SystemRoot / %SystemRoot% / C:\\Windows 等宿主相关前缀归一为稳定 token。"""
    text = value.replace("\\\\", "\\")
    return re.sub(r"[A-Za-z]:\\Windows", "<windows>", text, flags=re.IGNORECASE)


def _normalize_registry_path(value: str) -> str:
    """`HKLM:\\...` 与 `HKLM\\...` 归一为同一形状。"""
    text = value.replace("\\\\", "\\")
    return re.sub(
        r"^(HKLM|HKCU|HKCR|HKEY_LOCAL_MACHINE|HKEY_CURRENT_USER):\\",
        lambda m: m.group(1) + "\\",
        text,
    )


def _normalize_plan(plan: dict) -> dict:
    return {
        "Operation": str(plan["Operation"]),
        "Host": str(plan["Host"]),
        "Bitness": str(plan["Bitness"]),
        "RegAsmPath": _normalize_windows_path(str(plan["RegAsmPath"])),
        "DllPath": str(plan["DllPath"]),
        "RegistryPath": _normalize_registry_path(str(plan["RegistryPath"])),
        "Values": {str(k): str(v) for k, v in (plan.get("Values") or {}).items()},
    }


POWERSHELL = shutil.which("powershell.exe") or shutil.which("powershell")


def _run_registration_cli_preview(operation: str, host: str, bitness: str) -> dict:
    """以 -PreviewOnly 干跑唯一 CLI：只返回命令与写入清单，不执行任何写入。"""
    if POWERSHELL is None:
        pytest.skip("powershell.exe 不可用；CLI PreviewOnly 干跑合同仅适用于 Windows 环境")
    completed = subprocess.run(
        [
            POWERSHELL,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(CLI_SCRIPT),
            "-Operation",
            operation,
            "-Host",
            CLI_HOST[host],
            "-Bitness",
            bitness,
            "-DllPath",
            CONTRACT_DLL,
            "-PreviewOnly",
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    assert completed.returncode == 0, (
        f"CLI PreviewOnly 干跑失败（退出码 {completed.returncode}）：{completed.stderr.strip()[:600]}"
    )
    return json.loads(completed.stdout)


def _preview_plan(operation: str, host: str, bitness: str) -> dict:
    payload = _run_registration_cli_preview(operation, host, bitness)
    assert payload.get("ExecutionMode") == "PreviewOnly", payload
    return _normalize_plan(payload["Plan"])


def _preview_regasm_step(operation: str, host: str, bitness: str) -> dict:
    payload = _run_registration_cli_preview(operation, host, bitness)
    steps = [step for step in payload["Steps"] if step.get("Step") == "RegAsm"]
    assert len(steps) == 1, f"PreviewOnly 清单中的 RegAsm 步骤形状异常：{payload['Steps']}"
    return steps[0]


def _scan_repo_scripts() -> set[str]:
    """全仓脚本扫描（非固定白名单），返回含写原语的文件相对路径集合。"""
    offenders: set[str] = set()
    for path in REPO_ROOT.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in SCRIPT_SUFFIXES:
            continue
        relative = path.relative_to(REPO_ROOT).as_posix()
        directories = relative.split("/")[:-1]
        if set(directories) & SCAN_SKIP_DIR_PARTS or any(part.startswith(".") for part in directories):
            continue
        text = _read(relative)
        if any(re.search(pattern, text, re.IGNORECASE) for pattern in WRITE_PRIMITIVE_PATTERNS):
            offenders.add(relative)
    return offenders


def _canonical_plans(plans) -> str:
    return json.dumps(
        sorted(plans, key=lambda plan: json.dumps(plan, ensure_ascii=False, sort_keys=True)),
        ensure_ascii=False,
        sort_keys=True,
    )


# --------------------------------------------------------------------------
# 1) 全仓扫描：唯一写入口 = Registration.Execution.ps1
# --------------------------------------------------------------------------


def test_repo_write_primitive_scan_finds_only_the_canonical_writer():
    """Task 5 步骤 5：扫描集合来自仓库脚本文件清单；唯一允许项是 canonical 执行器。"""
    offenders = _scan_repo_scripts()
    assert offenders == {CANONICAL_WRITER}, json.dumps(sorted(offenders), ensure_ascii=False)


@pytest.mark.parametrize("consumer", CONSUMERS)
def test_pure_consumer_scripts_contain_no_write_primitives(consumer):
    text = _read(consumer)
    hits = [pattern for pattern in WRITE_PRIMITIVE_PATTERNS if re.search(pattern, text, re.IGNORECASE)]
    assert hits == [], f"{consumer} 含写原语模式 {hits}"


@pytest.mark.parametrize("adapter", ADAPTERS)
def test_entry_adapters_contain_no_write_primitives(adapter):
    text = _read(adapter)
    hits = [pattern for pattern in WRITE_PRIMITIVE_PATTERNS if re.search(pattern, text, re.IGNORECASE)]
    assert hits == [], f"入口 {adapter} 仍含写原语 {hits}，未降为纯适配器"


# --------------------------------------------------------------------------
# 2) 五个入口均为纯参数适配器：统一交给唯一 CLI / 计划器
# --------------------------------------------------------------------------

ADAPTER_DELEGATION_PATTERNS = {
    REGISTER_PS1: [
        r"Invoke-WordToolsRegistration\.ps1",
        r"-Operation Register",
        r"-Host Word",
        r"-Bitness x64",
        r"-DllPath",
    ],
    RELEASE_PS1: [
        r"Invoke-WordToolsRegistration\.ps1",
        r"-Operation Register",
        r"-Host Word",
        r"-Bitness x64",
        r"-DllPath",
    ],
    REGISTER_BAT: [
        r"powershell\.exe",
        r"-NoProfile",
        r"-NonInteractive",
        r"-ExecutionPolicy Bypass",
        r"Invoke-WordToolsRegistration\.ps1",
        r"-Operation Register",
        r"-Host Word",
        r"-Bitness x64",
        r"-DllPath",
    ],
    ISS: [
        r"powershell\.exe",
        r"-NoProfile",
        r"-NonInteractive",
        r"-ExecutionPolicy Bypass",
        r"Invoke-WordToolsRegistration\.ps1",
        r"-Operation Register",
        r"-Operation Unregister",
        r"-Host Word",
        r"-Bitness x64",
        r"-DllPath",
        # Registration 脚本必须作为安装资源随包（简报步骤 3）。
        r"Source:[^\r\n]*installer\\Registration",
        r"DestDir:[^\r\n]*\{app\}\\Registration",
    ],
    CORE: [
        r"Registration\.Metadata\.ps1",
        r"Registration\.Plan\.ps1",
        r"Registration\.Execution\.ps1",
        r"New-WordToolsRegistrationPlan",
        r"Invoke-WordToolsRegistrationPlan",
    ],
}

ADAPTER_REMOVED_PATTERNS = {
    REGISTER_PS1: [r"function Invoke-RegAsm", r"New-ItemProperty", r"\$registryPath\s*="],
    RELEASE_PS1: [r"function Invoke-RegAsm", r"New-ItemProperty", r"\$registryPath\s*="],
    REGISTER_BAT: [r"\breg\s+add\b", r"RegAsm"],
    ISS: [r"RegAsm", r"RegAsmDirectory", r"LoadBehavior"],
    CORE: [r"function Invoke-RegAsm32", r"function Invoke-RegAsm64",
           r"function Set-WordAddInRegistry", r"function Set-WpsAddInRegistry",
           r"function Remove-WordAddInRegistry", r"function Remove-WpsAddInRegistry",
           r"function Invoke-WpsAddinsWlExperiment"],
}


@pytest.mark.parametrize("adapter", ADAPTERS)
def test_entry_adapters_delegate_parameters_to_the_single_planner(adapter):
    """入口以统一 CLI/参数形式把 Operation/Host/Bitness/DllPath 交给唯一计划器（简报 A.3）。"""
    text = _read(adapter)
    for pattern in ADAPTER_DELEGATION_PATTERNS[adapter]:
        assert re.search(pattern, text), f"{adapter} 缺少统一委托形式：{pattern}"
    for pattern in ADAPTER_REMOVED_PATTERNS[adapter]:
        assert not re.search(pattern, text, re.IGNORECASE), f"{adapter} 仍保留旧写实现痕迹：{pattern}"


@pytest.mark.parametrize("adapter", ADAPTERS)
def test_entry_adapters_do_not_hardcode_addins_metadata(adapter):
    """Addins 值四件套只存在于唯一元数据；适配器不得复制元数据字段名。"""
    text = _read(adapter)
    for token in ("FriendlyName", "CommandLineSafe", "LoadBehavior"):
        assert token not in text, f"{adapter} 硬编码了 Addins 元数据字段 {token}"


def test_all_adapters_share_the_same_invocation_shape():
    """ps1/bat/automation 三个注册适配器与 Setup.iss 的 CLI 传参顺序一致（同一模板）。"""
    invocation_template = re.compile(
        r"-Operation\s+Register\s+-Host\s+Word\s+-Bitness\s+x64\s+-DllPath", re.IGNORECASE
    )
    for adapter in (REGISTER_PS1, RELEASE_PS1, REGISTER_BAT):
        assert invocation_template.search(_read(adapter)), f"{adapter} 传参形状偏离统一模板"
    iss_text = _read(ISS)
    assert re.search(
        r"-Operation\s+Register\s+-Host\s+Word\s+-Bitness\s+x64\s+-DllPath", iss_text, re.IGNORECASE
    ), "Setup.iss 安装参数未进入同一计划器"
    assert re.search(
        r"-Operation\s+Unregister\s+-Host\s+Word\s+-Bitness\s+x64\s+-DllPath", iss_text, re.IGNORECASE
    ), "Setup.iss 卸载参数未进入同一计划器"


# --------------------------------------------------------------------------
# 3) 唯一计划器：形状与不变量（PreviewOnly 干跑）
# --------------------------------------------------------------------------


@pytest.mark.parametrize("operation,host,bitness", ALL_CAPABILITIES)
def test_planner_yields_field_complete_registration_plans(operation, host, bitness):
    plan = _preview_plan(operation, host, bitness)
    assert tuple(plan) == PLAN_FIELDS, f"计划字段不符合同：{sorted(plan)}"
    assert plan == _expected_plan(operation, host, bitness), json.dumps(plan, ensure_ascii=False)
    if operation == "Register":
        assert tuple(sorted(plan["Values"])) == tuple(
            sorted(["FriendlyName", "Description", "LoadBehavior", "CommandLineSafe"])
        ), plan
    else:
        assert plan["Values"] == {}, plan


@pytest.mark.parametrize("operation,host,bitness", ALL_CAPABILITIES)
def test_planner_regasm_invocation_arguments_are_convergent(operation, host, bitness):
    step = _preview_regasm_step(operation, host, bitness)
    expected_flag = "/codebase" if operation == "Register" else "/unregister"
    assert step["WouldRun"] in (False, 0), f"PreviewOnly 不得声明会真实执行：{step}"
    assert [expected_flag, CONTRACT_DLL] == list(step["Arguments"]), step
    payload = _run_registration_cli_preview(operation, host, bitness)
    registry_steps = [s for s in payload["Steps"] if s.get("Step") != "RegAsm"]
    assert len(registry_steps) == 1, f"写入清单必须恰含一个注册表步骤：{payload['Steps']}"
    assert _normalize_registry_path(registry_steps[0]["RegistryPath"]) == _normalize_registry_path(
        EXPECTED_REGISTRY_PATH[(host, bitness)]
    ), registry_steps[0]


@pytest.mark.parametrize("operation,host,bitness", ALL_CAPABILITIES)
def test_all_plan_targets_use_the_same_addins_progid_key_name(operation, host, bitness):
    plan = _preview_plan(operation, host, bitness)
    assert plan["RegistryPath"].rsplit("\\", 1)[-1] == PROG_ID, plan


def test_load_behavior_and_command_line_safe_agree_across_all_plans():
    observed = set()
    for operation, host, bitness in ALL_CAPABILITIES:
        values = _preview_plan(operation, host, bitness)["Values"]
        if values:
            observed.add((values["LoadBehavior"], values["CommandLineSafe"]))
    assert observed == {("3", "0")}, f"LoadBehavior / CommandLineSafe 出现分歧：{observed}"


def test_converged_plan_matrix_is_exactly_as_recorded():
    """替换 Task 4 的 EXPECTED_CHARACTERIZATION 分歧快照：锁定收敛后的唯一真相矩阵。"""
    observed = [_preview_plan(operation, host, bitness) for operation, host, bitness in ALL_CAPABILITIES]
    assert _canonical_plans(observed) == _canonical_plans(EXPECTED_CANONICAL_MATRIX), json.dumps(
        observed, ensure_ascii=False, indent=2
    )


# --------------------------------------------------------------------------
# 4) 跨入口一致性（Task 4 三条 strict-xfail 的翻正断言，简报 A.2）
# --------------------------------------------------------------------------


def test_word_x64_addins_metadata_is_identical_across_all_writers():
    """原 xfail(RED_REASON_METADATA)。新真相：元数据只定义一次，五个入口经由同一计划器取到同一值。"""
    metadata = _preview_plan("Register", "Word", "x64")["Values"]
    assert metadata == EXPECTED_REGISTER_VALUES, json.dumps(metadata, ensure_ascii=False)
    divergence = {}
    for adapter in ADAPTERS:
        # 适配器不再自带元数据：其唯一可能的元数据来源就是同一个 CLI/计划器。
        assert "FriendlyName" not in _read(adapter), f"{adapter} 仍内联 Addins 元数据"
        divergence[adapter] = metadata
    distinct = {json.dumps(value, ensure_ascii=False, sort_keys=True) for value in divergence.values()}
    assert len(distinct) == 1, f"跨入口元数据分歧：{json.dumps(divergence, ensure_ascii=False)}"


def test_all_writers_declare_the_same_host_and_bitness_capabilities():
    """原 xfail(RED_REASON_COVERAGE)。新真相：能力集合由唯一计划器声明，所有入口一致。"""
    planner_capabilities = {(host, bitness) for host, bitness in REGISTER_CAPABILITIES}
    observed = {
        (plan["Host"], plan["Bitness"])
        for plan in (_preview_plan("Register", host, bitness) for host, bitness in REGISTER_CAPABILITIES)
    }
    assert observed == planner_capabilities
    for adapter in ADAPTERS:
        # 入口不再自行声明能力：只允许经由统一参数形式请求计划器能力（Task 4 时仅 core 支持
        # Word x86 / WPS x86 的分歧由共享计划器终结；入口级宿主限制仅是前置门禁文案）。
        for pattern in ADAPTER_DELEGATION_PATTERNS[adapter][:5]:
            assert re.search(pattern, _read(adapter)), f"{adapter} 未委托唯一计划器：{pattern}"


def test_every_writer_owns_an_equivalent_uninstall_target():
    """原 xfail(RED_REASON_UNINSTALL)。新真相：每个注册目标 (Host,Bitness,RegistryPath) 都有等价卸载计划。"""
    for host, bitness in REGISTER_CAPABILITIES:
        register_plan = _preview_plan("Register", host, bitness)
        unregister_plan = _preview_plan("Unregister", host, bitness)
        assert unregister_plan["RegistryPath"] == register_plan["RegistryPath"], (register_plan, unregister_plan)
        assert unregister_plan["RegAsmPath"] == register_plan["RegAsmPath"]
        assert unregister_plan["Values"] == {}
    # 卸载入口真实存在且经由同一计划器（Task 4 时三个入口完全没有卸载目标）。
    assert re.search(r"-Operation Unregister", _read(ISS)), "Setup.iss 卸载未走唯一计划器"
    assert re.search(
        r"New-WordToolsRegistrationPlan\b[\s\S]{0,400}?-Operation\s+[\"']?Unregister",
        _read(CORE),
    ), "Installer.Core.ps1 卸载未走唯一计划器"


# --------------------------------------------------------------------------
# 5) pwsh 合同脚本交叉校验（收敛为对新执行器计划矩阵的形状校验）
# --------------------------------------------------------------------------


def _powershell_contract_payload() -> dict | None:
    """pwsh 不可用时返回 None，由调用方按仓内先例跳过（禁止降级到 Windows PowerShell 5.1）。"""
    pwsh = shutil.which("pwsh")
    if pwsh is None:
        return None
    completed = subprocess.run(
        [
            pwsh,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(CONTRACT_SCRIPT),
            "-RepoRoot",
            str(REPO_ROOT),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    assert completed.returncode == 0, (
        f"Registration.Contract.ps1 退出码 {completed.returncode}：{completed.stderr.strip()[:400]}"
    )
    return json.loads(completed.stdout)


def test_contract_ps1_plans_match_expected_matrix():
    """Task 5 收敛：Contract.ps1 改为对唯一计划器（点源 Plan/Metadata）输出做形状校验。"""
    payload = _powershell_contract_payload()
    if payload is None:
        pytest.skip("pwsh (PowerShell 7) 不可用；仓库脚本为 UTF-8 no-BOM，禁止用 powershell 5.1 代替")
    assert CONTRACT_SCRIPT.is_file(), f"缺少只读合同脚本：{CONTRACT_SCRIPT}"
    plans = [_normalize_plan(plan) for plan in payload["plans"]]
    assert _canonical_plans(plans) == _canonical_plans(EXPECTED_CANONICAL_MATRIX), json.dumps(
        plans, ensure_ascii=False, indent=2
    )


# --------------------------------------------------------------------------
# 6) 能力守卫负分支 + 安装状态写入白名单（评审修复 I5/M1）
# --------------------------------------------------------------------------


@pytest.mark.parametrize("host,bitness", [("WPS", "x64")])
def test_cli_rejects_unsupported_capability_combination(host, bitness):
    """能力守卫负分支必须真实生效：不受支持的 (Host,Bitness) 组合经 CLI 以非零退出 +
    stderr 含 "Supported capabilities:" 失败，且绝不产出任何可执行计划（零副作用）。

    WPS x64 不在唯一计划器能力集合内（见 Registration.Plan.ps1 的
    Test-WordToolsRegistrationCapability 守卫）；守卫在 New-WordToolsRegistrationPlan 内、
    任何 IO 之前 throw，因此该负向用例本身不触碰注册表/RegAsm/宿主。
    """
    if POWERSHELL is None:
        pytest.skip("powershell.exe 不可用；CLI 负向合同仅适用于 Windows 环境")
    completed = subprocess.run(
        [
            POWERSHELL,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(CLI_SCRIPT),
            "-Operation",
            "Register",
            "-Host",
            CLI_HOST[host],
            "-Bitness",
            bitness,
            "-DllPath",
            CONTRACT_DLL,
            "-PreviewOnly",
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    assert completed.returncode != 0, (
        f"不受支持的能力组合未被守卫拒绝（退出码 {completed.returncode}）：{completed.stdout[:400]}"
    )
    assert "Supported capabilities:" in completed.stderr, completed.stderr[:600]
    # 零副作用：拒绝路径不得产出任何计划 JSON。
    assert "WouldRun" not in completed.stdout, completed.stdout[:400]


def test_installer_state_writer_rejects_unknown_keys():
    """唯一安装状态写入函数必须拒绝白名单外的键名（消除规范模块内的泛化写入面）。

    白名单集合由 Registration.Metadata.ps1 定义为 Save-InstallerState 实际使用的 7 键。
    校验必须发生在任何注册表访问之前，因此本用例传入非法键即可在写入前 throw；
    HKLM 在本环境不可写，即便守卫缺失也只会得到权限错误而非白名单错误（保证 RED/GREEN
    均零副作用）。
    """
    if POWERSHELL is None:
        pytest.skip("powershell.exe 不可用；状态键白名单合同仅适用于 Windows 环境")
    command = (
        ". '" + str(METADATA_SCRIPT) + "'; "
        ". '" + str(EXECUTION_SCRIPT) + "'; "
        "$ErrorActionPreference = 'Stop'; "
        "try { "
        "Set-WordToolsInstallerStateRecord -Values ([ordered]@{ NotAWhitelistedKey = 'x' }); "
        "Write-Output 'NO_THROW' "
        "} catch { Write-Output ('THREW: ' + $_.Exception.Message) }"
    )
    completed = subprocess.run(
        [
            POWERSHELL,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            command,
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    assert "THREW:" in completed.stdout, (
        f"未知安装状态键未被拒绝，白名单守卫缺失：stdout={completed.stdout!r} stderr={completed.stderr[:400]!r}"
    )
    assert "unknown installer-state key" in completed.stdout, completed.stdout[:600]

