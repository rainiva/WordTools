"""REG-001 注册/卸载入口无副作用特征合同（V2 Task 4，committed RED）。

本文件只做**静态只读解析**：从仓库真实脚本源码提取纯 ``RegistrationPlan``
（字段固定为 Operation / Host / Bitness / RegAsmPath / DllPath / RegistryPath / Values）
与 RegAsm 调用形状（Operation / Bitness / RegAsmPath / Arguments）。
**绝不**执行 RegAsm、绝不读写注册表、绝不启动宿主。

三层结构：

1. 解析 / 形状（GREEN）：全仓写原语扫描恰好命中五个写入口；每个入口都能解析出字段完备计划；
   纯消费者脚本不含任何写原语（Task 5 全仓扫描的前提守卫）。
2. 分歧快照钉桩（GREEN）：``EXPECTED_CHARACTERIZATION`` 逐字锁定 2026-09-25 实测的
   中/英元数据、x86/WPS 覆盖与卸载目标差异，防止无人察觉的漂移。
3. 跨入口一致性（``xfail(strict=True)`` —— 本任务的 RED）：Task 5 建立唯一注册执行器之前
   这些断言**必须**失败；一旦真正收敛，strict xfail 会以 XPASS 失败的形式强制把它们翻正为通过断言。

xUnit 侧 REG-001 结构测试的 Skip 状态（ArchitectureConvergenceTests）与本文件无关，不得在此解除。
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

ISS = "Setup.iss"
REGISTER_PS1 = "RegisterPlugin.ps1"
REGISTER_BAT = "RegisterPlugin.bat"
CORE = "Installer.Core.ps1"
RELEASE_PS1 = "automation/scripts/register-release-noninteractive.ps1"

WRITERS = (ISS, REGISTER_PS1, REGISTER_BAT, CORE, RELEASE_PS1)

# Task 0 全仓扫描认定为「纯消费者」的脚本：只读或只转发，永远不得含写原语。
CONSUMERS = (
    "UnregisterPlugin.ps1",
    "UnregisterPlugin.bat",
    "automation/ps/Matrix.Register.ps1",
    "automation/ps/Matrix.Unregister.ps1",
    "automation/ps/Matrix.VerifyRegistration.ps1",
    "automation/ps/Matrix.VerifyCleanup.ps1",
    "installer/Registration/Registration.Contract.ps1",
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

# 写原语 = 会把 COM 注册或 Addins 键值落到磁盘/注册表的调用形式。
# 只读探测（如 automation/ps/Matrix.Common.ps1 用 RegistryKey::OpenBaseKey 枚举 AppPaths）
# 与 UI 提权（UnregisterPlugin.ps1 的 runas 动词）都不计入。
WRITE_PRIMITIVE_PATTERNS = (
    r"RegAsm\.exe",
    r"\bNew-ItemProperty\b",
    r"\bSet-ItemProperty\b",
    r"\bRemove-ItemProperty\b",
    r"\breg\s+add\s+\"?HK",
    r"Registry\.SetValue",
)

CHINESE_FRIENDLY_NAME = "Word工具箱"
CHINESE_DESCRIPTION = "Word工具箱插件"
ENGLISH_FRIENDLY_NAME = "WordTools"
ENGLISH_WORD_DESCRIPTION = "WordTools COM Add-in for Microsoft Word"
ENGLISH_WPS_DESCRIPTION = "WordTools COM Add-in for WPS"

PROG_ID = "WordTools.ThisAddIn"
WORD_ADDINS_KEY = "Software\\Microsoft\\Office\\Word\\Addins\\" + PROG_ID
WORD_ADDINS_KEY_WOW64 = "Software\\WOW6432Node\\Microsoft\\Office\\Word\\Addins\\" + PROG_ID
WPS_ADDINS_KEY = "Software\\Kingsoft\\Office\\WPS\\AddinsWl\\" + PROG_ID

REGASM_X64 = "<windows>\\Microsoft.NET\\Framework64\\v4.0.30319\\RegAsm.exe"
REGASM_X86 = "<windows>\\Microsoft.NET\\Framework\\v4.0.30319\\RegAsm.exe"
REPO_DLL = "<repo>\\WordTools\\bin\\<configuration>\\WordTools.dll"
APP_DLL = "<app>\\WordTools.dll"

PLAN_FIELDS = (
    "Operation",
    "Host",
    "Bitness",
    "RegAsmPath",
    "DllPath",
    "RegistryPath",
    "Values",
)
INVOCATION_FIELDS = ("Operation", "Bitness", "RegAsmPath", "Arguments")


# --------------------------------------------------------------------------
# 归一化与通用解析工具
# --------------------------------------------------------------------------


def _read(relative_path: str) -> str:
    """只读加载脚本源码；仓库脚本统一 UTF-8（无 BOM），utf-8-sig 仅为容错。"""
    return (REPO_ROOT / relative_path).read_text(encoding="utf-8-sig")


def _normalize_path(value: str) -> str:
    """把 {win} / %SystemRoot% / $env:SystemRoot / C:\\Windows 等宿主相关变量归一为稳定 token。"""
    text = value.replace("\\\\", "\\")
    text = re.sub(r"\{win\}|%SystemRoot%|\$env:SystemRoot|[A-Za-z]:\\Windows", "<windows>", text)
    text = re.sub(r"\{app\}", "<app>", text)
    text = re.sub(
        r"%~dp0|\$scriptDir\b|\$scriptRoot\b|\$repoRoot\b|\$PSScriptRoot\b",
        lambda _match: "<repo>\\",
        text,
        flags=re.IGNORECASE,
    )
    text = re.sub(
        r"\\bin\\(?:\$RequestedConfiguration|\$Configuration|%CONFIGURATION%|\{#SourceConfiguration\})\\",
        lambda _match: "\\bin\\<configuration>\\",
        text,
        flags=re.IGNORECASE,
    )
    return text


def _normalize_registry_path(value: str) -> str:
    """`HKLM:\\...` 与 `HKLM\\...` 与 Inno `Root: HKLM; Subkey: ...` 归一为同一形状。"""
    text = value.replace("\\\\", "\\")
    return re.sub(
        r"^(HKLM|HKCU|HKCR|HKEY_LOCAL_MACHINE|HKEY_CURRENT_USER):\\",
        lambda m: m.group(1) + "\\",
        text,
    )


def _iss_defines(text: str) -> dict[str, str]:
    defines = dict(re.findall(r"^\s*#define\s+(\w+)\s+\"([^\"]*)\"", text, re.MULTILINE))
    resolved: dict[str, str] = {}
    for key, value in defines.items():
        for other, other_value in defines.items():
            value = value.replace("{#" + other + "}", other_value)
        resolved[key] = value
    return resolved


def _resolve_iss_macros(value: str, defines: dict[str, str]) -> str:
    for key, key_value in defines.items():
        value = value.replace("{#" + key + "}", key_value)
    return value


_ISS_FIELD_RE = re.compile(r"(\w+):\s*(\"(?:[^\"]|\"\")*\"|[^;]*)")


def _iss_entries(text: str, section: str) -> list[tuple[tuple[str, ...], dict[str, str]]]:
    """解析 [Section] 条目，返回 (Inno 预处理条件链, 字段字典) 列表。"""
    defines = _iss_defines(text)
    entries: list[tuple[tuple[str, ...], dict[str, str]]] = []
    conditions: list[str] = []
    in_section = False
    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("[") and line.endswith("]"):
            in_section = line == f"[{section}]"
            conditions = []
            continue
        if not in_section or not line or line.startswith(";"):
            continue
        if line.startswith("#define"):
            continue
        if line.startswith("#if"):
            conditions.append(line[3:].strip() or "#if")
            continue
        if line.startswith("#else"):
            if conditions:
                conditions[-1] = "else:" + conditions[-1]
            continue
        if line.startswith("#endif"):
            if conditions:
                conditions.pop()
            continue
        fields: dict[str, str] = {}
        for name, value in _ISS_FIELD_RE.findall(line):
            stripped = value.strip()
            if stripped.startswith('"') and stripped.endswith('"'):
                stripped = stripped[1:-1].replace('""', '"')
            fields[name] = _resolve_iss_macros(stripped, defines)
        if fields:
            entries.append((tuple(conditions), fields))
    return entries


def _iss_bitness(conditions) -> str:
    joined = " ".join(conditions)
    if "ARCH_X86" in joined:
        return "x86"
    if "ARCH_X64" in joined:
        return "x64"
    return "unconditional"


def _classify_registry_path(path: str) -> tuple[str, str]:
    """Kingsoft 键只在 WPS x86 边界内使用（由共享核心的实执行门控佐证，见 _parse_core）。"""
    if "Kingsoft" in path:
        return "WPS", "x86"
    if "WOW6432Node" in path:
        return "Word", "x86"
    return "Word", "x64"


_NEW_ITEM_PROPERTY_RE = re.compile(
    r"New-ItemProperty[^\n]*?-Name\s+\"(?P<name>[^\"]+)\"\s+-Value\s+\"?(?P<value>[^\"\n]+?)\"?\s+-PropertyType"
)
_BAT_REG_ADD_RE = re.compile(
    r"^\s*reg\s+add\s+\"(?P<path>(?:HKEY_LOCAL_MACHINE|HKLM|HKCU)\\[^\"]+)\"\s+/v\s+(?P<name>\w+)"
    r"\s+/t\s+REG_(?:SZ|DWORD)\s+/d\s+\"?(?P<value>[^\"\r\n]+?)\"?\s+/f",
    re.MULTILINE,
)
_REGASM_PATH_RE = re.compile(
    r"(?P<fw>Framework64|Framework)\\v4\.0\.30319\\RegAsm\.exe",
    re.IGNORECASE,
)


def _values_from_new_item_property(body: str) -> dict[str, str]:
    return {m.group("name"): m.group("value").strip() for m in _NEW_ITEM_PROPERTY_RE.finditer(body)}


def _regasm_path(raw: str) -> str:
    match = _REGASM_PATH_RE.search(raw)
    if match is None:
        return _normalize_path(raw)
    framework = "Framework64" if match.group("fw").lower() == "framework64" else "Framework"
    return f"<windows>\\Microsoft.NET\\{framework}\\v4.0.30319\\RegAsm.exe"


def _bitness_of_regasm(path: str) -> str:
    return "x64" if "Framework64" in path else "x86"


def _plan(operation, host, bitness, regasm, dll, registry, values) -> dict:
    return {
        "Operation": operation,
        "Host": host,
        "Bitness": bitness,
        "RegAsmPath": regasm,
        "DllPath": dll,
        "RegistryPath": registry,
        "Values": values,
    }


def _invocation(operation, bitness, regasm, arguments) -> dict:
    return {"Operation": operation, "Bitness": bitness, "RegAsmPath": regasm, "Arguments": arguments}


def _function_body(text: str, name: str) -> str:
    match = re.search(r"^function\s+" + re.escape(name) + r"\b", text, re.MULTILINE)
    assert match, f"未找到函数 {name}，提取逻辑与脚本结构已脱钩"
    following = re.search(r"^function\s+\w+", text[match.end():], re.MULTILINE)
    end = match.end() + following.start() if following else len(text)
    return text[match.start():end]


# --------------------------------------------------------------------------
# 五个写入口的只读提取
# --------------------------------------------------------------------------


def _parse_iss(text: str) -> tuple[list[dict], list[dict]]:
    grouped: dict[str, dict[str, str]] = {}
    bits_by_path: dict[str, str] = {}
    delete_keys: set[str] = set()
    for conditions, fields in _iss_entries(text, "Registry"):
        root, subkey = fields.get("Root", ""), fields.get("Subkey", "")
        if not root or not subkey:
            continue
        registry_path = _normalize_registry_path(f"{root}\\{subkey}")
        bitness = _iss_bitness(conditions)
        values = grouped.setdefault(registry_path, {})
        if fields.get("ValueName"):
            values[fields["ValueName"]] = fields.get("ValueData", "")
            bits_by_path.setdefault(registry_path, bitness)
        if "uninsdeletekey" in fields.get("Flags", "").lower():
            delete_keys.add(registry_path)

    runs: dict[tuple[str, str], dict[str, str]] = {}
    invocations: list[dict] = []
    for section, operation in (("Run", "Register"), ("UninstallRun", "Unregister")):
        for conditions, fields in _iss_entries(text, section):
            filename = fields.get("Filename", "")
            if "RegAsm" not in filename:
                continue
            parameters = fields.get("Parameters", "")
            arguments = re.findall(r"/[A-Za-z]+", parameters)
            dll_match = re.search(r"([^\s\"]*WordTools\.dll)", parameters)
            dll = _normalize_path(dll_match.group(1)) if dll_match else ""
            path = _regasm_path(filename)
            bitness = _iss_bitness(conditions)
            runs[(operation, bitness)] = {"RegAsmPath": path, "DllPath": dll}
            invocations.append(_invocation(operation, bitness, path, arguments))

    plans: list[dict] = []
    for registry_path, values in grouped.items():
        if "FriendlyName" not in values:
            continue
        host, host_bitness = _classify_registry_path(registry_path)
        bitness = bits_by_path.get(registry_path, "unconditional")
        bitness = host_bitness if bitness == "unconditional" else bitness
        run = runs.get(("Register", bitness)) or runs.get(("Register", "unconditional")) or {}
        plans.append(
            _plan(
                "Register",
                host,
                bitness,
                run.get("RegAsmPath", ""),
                run.get("DllPath", ""),
                registry_path,
                values,
            )
        )
        if registry_path in delete_keys:
            uninstall = runs.get(("Unregister", bitness)) or runs.get(("Unregister", "unconditional")) or {}
            plans.append(
                _plan(
                    "Unregister",
                    host,
                    bitness,
                    uninstall.get("RegAsmPath", ""),
                    uninstall.get("DllPath", ""),
                    registry_path,
                    {},
                )
            )
    return plans, invocations


def _parse_ps1_register_writer(text: str) -> tuple[list[dict], list[dict]]:
    regasm_raw = re.search(
        r"Join-Path\s+\$env:SystemRoot\s+\"(?P<path>Microsoft\.NET\\(?:Framework64|Framework)\\v4\.0\.30319\\RegAsm\.exe)\"",
        text,
    )
    assert regasm_raw, "未能从 PowerShell 写入口解析出 RegAsm 路径"
    regasm_path = _regasm_path(regasm_raw.group("path"))
    bitness = _bitness_of_regasm(regasm_path)

    dll_raw = re.search(
        r"Join-Path\s+\$\w+\s+\"(?P<dll>WordTools\\bin\\(?:\$Configuration|\$RequestedConfiguration)\\WordTools\.dll)\"",
        text,
    )
    assert dll_raw, "未能从 PowerShell 写入口解析出插件 DLL 路径"
    dll_path = "<repo>\\" + _normalize_path(dll_raw.group("dll"))

    prog_id = re.search(r"\$progId\s*=\s*\"(?P<progid>[^\"]+)\"", text)
    registry_raw = re.search(r"\$registryPath\s*=\s*\"(?P<path>[^\"]+)\"", text)
    assert prog_id and registry_raw, "未能解析 ProgID / Addins 注册表路径"
    registry_path = _normalize_registry_path(
        registry_raw.group("path").replace("$progId", prog_id.group("progid"))
    )

    values = _values_from_new_item_property(text)
    plans = [_plan("Register", "Word", bitness, regasm_path, dll_path, registry_path, values)]
    invocations = []
    for operation, flag in (("Register", "/codebase"), ("Unregister", "/unregister")):
        if re.search(r"&\s*\$\w*[Rr]egAsm\w*\s+" + re.escape(flag), text):
            invocations.append(_invocation(operation, bitness, regasm_path, [flag]))
    return plans, invocations


def _parse_bat_register_writer(text: str) -> tuple[list[dict], list[dict]]:
    regasm_raw = re.search(
        r"set\s+\"REGASM_PATH=%SystemRoot%\\(?P<path>Microsoft\.NET\\(?:Framework64|Framework)\\v4\.0\.30319\\RegAsm\.exe)\"",
        text,
        re.IGNORECASE,
    )
    assert regasm_raw, "未能从批处理写入口解析出 RegAsm 路径"
    regasm_path = _regasm_path(regasm_raw.group("path"))
    bitness = _bitness_of_regasm(regasm_path)

    dll_raw = re.search(
        r"set\s+\"DLL_PATH=(?P<dll>%~dp0WordTools\\bin\\%CONFIGURATION%\\WordTools\.dll)\"",
        text,
        re.IGNORECASE,
    )
    assert dll_raw, "未能从批处理写入口解析出插件 DLL 路径"
    dll_path = _normalize_path(dll_raw.group("dll"))

    matches = list(_BAT_REG_ADD_RE.finditer(text))
    assert matches, "未能从批处理写入口解析出 reg add 注册项"
    registry_paths = {_normalize_registry_path(m.group("path")) for m in matches}
    assert len(registry_paths) == 1, f"批处理入口写入互不一致的 Addins 键：{sorted(registry_paths)}"
    values = {m.group("name"): m.group("value").strip() for m in matches}

    plans = [_plan("Register", "Word", bitness, regasm_path, dll_path, sorted(registry_paths)[0], values)]
    invocations = []
    for operation, flag in (("Register", "/codebase"), ("Unregister", "/unregister")):
        if re.search(r'\"%REGASM_PATH%\"\s+' + re.escape(flag), text, re.IGNORECASE):
            invocations.append(_invocation(operation, bitness, regasm_path, [flag]))
    return plans, invocations


def _parse_core(text: str) -> tuple[list[dict], list[dict]]:
    regasm_by_bitness: dict[str, str] = {}
    for bits, path in re.findall(
        r"^function\s+Invoke-RegAsm(?P<bits>32|64)\b[\s\S]*?^\s{4}\$toolPath\s*=\s*\"(?P<path>[^\"]+)\"",
        text,
        re.MULTILINE,
    ):
        key = "x86" if bits == "32" else "x64"
        regasm_by_bitness[key] = _regasm_path(path)
    assert set(regasm_by_bitness) == {"x86", "x64"}, "共享核心未同时提供 x86/x64 RegAsm 执行器"

    registry_body = _function_body(text, "Get-AddInRegistryPath")
    registry_paths: dict[tuple[str, str], str] = {}
    prog_ids: set[str] = set()
    for raw in re.findall(r"\"(HK(?:LM|CU):\\[^\"]+)\"", registry_body):
        normalized = _normalize_registry_path(raw)
        prog_ids.add(normalized.rsplit("\\", 1)[-1])
        host, bitness = _classify_registry_path(normalized)
        registry_paths[(host, bitness)] = normalized
    assert prog_ids == {PROG_ID}, f"共享核心出现多个 ProgID 键名：{sorted(prog_ids)}"

    # WPS 的宿主位宽不写在路径里，因此以实执行门控为证据：核心要求 WPS 仅 x86 可实执行。
    gate_body = _function_body(text, "Test-LiveExecutionAllowedForHost")
    wps_arm = re.search(r"\"WPS\"\s*\{(?P<arm>[\s\S]*?)\n {8}\}", gate_body)
    assert wps_arm and '$HostTarget.HostBitness -eq "x86"' in wps_arm.group("arm"), (
        "共享核心的 WPS 实执行门控不再是「仅 x86」，特征集需同步更新"
    )

    dll_raw = re.search(
        r"Join-Path\s+\$scriptRoot\s+\"(?P<dll>WordTools\\bin\\\$RequestedConfiguration\\WordTools\.dll)\"",
        text,
    )
    assert dll_raw, "未能从共享核心解析出插件 DLL 路径"
    dll_path = "<repo>\\" + _normalize_path(dll_raw.group("dll"))

    values_by_host = {
        "Word": _values_from_new_item_property(_function_body(text, "Set-WordAddInRegistry")),
        "WPS": _values_from_new_item_property(_function_body(text, "Set-WpsAddInRegistry")),
    }
    for host in ("Word", "WPS"):
        assert "FriendlyName" in values_by_host[host], f"共享核心 {host} 写入函数缺少 FriendlyName"

    plans: list[dict] = []
    for (host, bitness), registry_path in sorted(registry_paths.items()):
        regasm_path = regasm_by_bitness[bitness]
        plans.append(
            _plan("Register", host, bitness, regasm_path, dll_path, registry_path, dict(values_by_host[host]))
        )
        plans.append(_plan("Unregister", host, bitness, regasm_path, dll_path, registry_path, {}))

    invocations = []
    for operation, flag in (("Register", "/codebase"), ("Unregister", "/unregister")):
        for bitness, path in sorted(regasm_by_bitness.items()):
            invocations.append(_invocation(operation, bitness, path, [flag]))
    return plans, invocations


def _writer_result(relative_path: str) -> dict:
    text = _read(relative_path)
    if relative_path == ISS:
        plans, invocations = _parse_iss(text)
    elif relative_path == REGISTER_BAT:
        plans, invocations = _parse_bat_register_writer(text)
    elif relative_path == CORE:
        plans, invocations = _parse_core(text)
    else:
        plans, invocations = _parse_ps1_register_writer(text)
    return {"plans": plans, "invocations": invocations}


def extract_registration_contracts() -> dict:
    """纯只读：返回 {writer 相对路径: {plans, invocations}}。"""
    return {path: _writer_result(path) for path in WRITERS}


# --------------------------------------------------------------------------
# 合同脚本（pwsh）交叉校验
# --------------------------------------------------------------------------


def _canonical(payload: dict) -> str:
    def sort_key(item):
        return json.dumps(item, ensure_ascii=False, sort_keys=True)

    writers = {}
    for writer, result in payload["writers"].items():
        writers[writer] = {
            "plans": sorted(result["plans"], key=sort_key),
            "invocations": sorted(result["invocations"], key=sort_key),
        }
    return json.dumps({"writers": writers}, ensure_ascii=False, sort_keys=True)


def _canonical_python() -> str:
    return _canonical({"writers": extract_registration_contracts()})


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
        check=False,
    )
    assert completed.returncode == 0, (
        f"Registration.Contract.ps1 退出码 {completed.returncode}：{completed.stderr.strip()[:400]}"
    )
    return json.loads(completed.stdout)


# --------------------------------------------------------------------------
# 1) 解析 / 形状（GREEN）
# --------------------------------------------------------------------------


def test_repo_write_primitive_scan_finds_exactly_the_five_known_writers():
    """扫描整个仓库的真实脚本输入，而不是固定四文件白名单。"""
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
    assert offenders == set(WRITERS), json.dumps(sorted(offenders), ensure_ascii=False)


@pytest.mark.parametrize("writer", WRITERS)
def test_each_writer_yields_field_complete_registration_plans(writer):
    result = _writer_result(writer)
    assert result["plans"], f"{writer} 未解析出任何注册计划"
    for plan in result["plans"]:
        assert tuple(plan) == PLAN_FIELDS, f"{writer} 计划字段不符合同"
        assert plan["Operation"] in {"Register", "Unregister"}
        assert plan["Host"] in {"Word", "WPS"}
        assert plan["Bitness"] in {"x86", "x64"}
        assert plan["RegistryPath"], plan
        assert plan["RegAsmPath"], plan
        assert plan["DllPath"], plan
        if plan["Operation"] == "Register":
            assert tuple(sorted(plan["Values"])) == tuple(
                sorted(["FriendlyName", "Description", "LoadBehavior", "CommandLineSafe"])
            ), plan
        else:
            assert plan["Values"] == {}, plan
    for invocation in result["invocations"]:
        assert tuple(invocation) == INVOCATION_FIELDS
        assert invocation["Arguments"] in (["/codebase"], ["/unregister"]), invocation


@pytest.mark.parametrize("consumer", CONSUMERS)
def test_pure_consumer_scripts_contain_no_write_primitives(consumer):
    """Task 5 全仓扫描的前提：消费者（含只读合同提取脚本）永远不得含写原语。"""
    text = _read(consumer)
    hits = [pattern for pattern in WRITE_PRIMITIVE_PATTERNS if re.search(pattern, text, re.IGNORECASE)]
    assert hits == [], f"{consumer} 含写原语模式 {hits}"


def test_all_writers_target_the_same_addins_progid_key_name():
    """唯一当前完全一致的寻址维度：五个入口的 Addins 键名都是 WordTools.ThisAddIn。"""
    contracts = extract_registration_contracts()
    for writer, result in contracts.items():
        for plan in result["plans"]:
            assert plan["RegistryPath"].rsplit("\\", 1)[-1] == PROG_ID, f"{writer}: {plan}"


def test_regasm_invocation_arguments_are_already_convergent():
    """注册用 /codebase、卸载用 /unregister，五入口无额外参数——这一维度今天就已一致。"""
    contracts = extract_registration_contracts()
    for writer, result in contracts.items():
        assert result["invocations"], f"{writer} 未解析出 RegAsm 调用形状"
        operations = {invocation["Operation"]: set() for invocation in result["invocations"]}
        for invocation in result["invocations"]:
            operations[invocation["Operation"]].add(tuple(invocation["Arguments"]))
        assert operations.get("Register", {("/codebase",)}) == {("/codebase",)}, f"{writer}: {operations}"
        assert operations.get("Unregister", {("/unregister",)}) == {("/unregister",)}, f"{writer}: {operations}"


def test_load_behavior_and_command_line_safe_agree_across_all_writers():
    contracts = extract_registration_contracts()
    observed = {
        (plan["Values"]["LoadBehavior"], plan["Values"]["CommandLineSafe"])
        for result in contracts.values()
        for plan in result["plans"]
        if plan["Values"]
    }
    assert observed == {("3", "0")}, f"LoadBehavior / CommandLineSafe 出现分歧：{observed}"


def test_contract_ps1_extraction_matches_python_extraction():
    """pwsh 可用时交叉校验只读合同脚本与纯 Python 提取一致；无 pwsh7 则跳过。"""
    payload = _powershell_contract_payload()
    if payload is None:
        pytest.skip("pwsh (PowerShell 7) 不可用；仓库脚本为 UTF-8 no-BOM，禁止用 powershell 5.1 代替")
    assert CONTRACT_SCRIPT.is_file(), f"缺少只读合同提取脚本：{CONTRACT_SCRIPT}"
    assert _canonical(payload) == _canonical_python()


# --------------------------------------------------------------------------
# 2) 当前分歧快照钉桩（GREEN；Task 5 收敛后须删除本桩并翻正第 3 层）
# --------------------------------------------------------------------------


def _snapshot(contracts: dict) -> dict:
    observed: dict[str, dict[str, dict]] = {}
    for writer, result in contracts.items():
        entries: dict[str, dict] = {}
        for plan in result["plans"]:
            key = f"{plan['Operation']}|{plan['Host']}|{plan['Bitness']}"
            entry = {
                "RegistryPath": plan["RegistryPath"],
                "RegAsmPath": plan["RegAsmPath"],
                "DllPath": plan["DllPath"],
            }
            if plan["Values"]:
                entry["FriendlyName"] = plan["Values"]["FriendlyName"]
                entry["Description"] = plan["Values"]["Description"]
            entries.setdefault(key, entry)
        observed[writer] = entries
    return observed


EXPECTED_CHARACTERIZATION: dict[str, dict[str, dict]] = {
    ISS: {
        "Register|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": APP_DLL,
            "FriendlyName": CHINESE_FRIENDLY_NAME,
            "Description": CHINESE_DESCRIPTION,
        },
        "Unregister|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": APP_DLL,
        },
    },
    REGISTER_PS1: {
        "Register|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": REPO_DLL,
            "FriendlyName": CHINESE_FRIENDLY_NAME,
            "Description": CHINESE_DESCRIPTION,
        },
    },
    REGISTER_BAT: {
        "Register|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": REPO_DLL,
            "FriendlyName": CHINESE_FRIENDLY_NAME,
            "Description": CHINESE_DESCRIPTION,
        },
    },
    RELEASE_PS1: {
        "Register|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": REPO_DLL,
            "FriendlyName": CHINESE_FRIENDLY_NAME,
            "Description": CHINESE_DESCRIPTION,
        },
    },
    CORE: {
        "Register|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": REPO_DLL,
            "FriendlyName": ENGLISH_FRIENDLY_NAME,
            "Description": ENGLISH_WORD_DESCRIPTION,
        },
        "Register|Word|x86": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY_WOW64,
            "RegAsmPath": REGASM_X86,
            "DllPath": REPO_DLL,
            "FriendlyName": ENGLISH_FRIENDLY_NAME,
            "Description": ENGLISH_WORD_DESCRIPTION,
        },
        "Register|WPS|x86": {
            "RegistryPath": "HKCU\\" + WPS_ADDINS_KEY,
            "RegAsmPath": REGASM_X86,
            "DllPath": REPO_DLL,
            "FriendlyName": ENGLISH_FRIENDLY_NAME,
            "Description": ENGLISH_WPS_DESCRIPTION,
        },
        "Unregister|Word|x64": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY,
            "RegAsmPath": REGASM_X64,
            "DllPath": REPO_DLL,
        },
        "Unregister|Word|x86": {
            "RegistryPath": "HKLM\\" + WORD_ADDINS_KEY_WOW64,
            "RegAsmPath": REGASM_X86,
            "DllPath": REPO_DLL,
        },
        "Unregister|WPS|x86": {
            "RegistryPath": "HKCU\\" + WPS_ADDINS_KEY,
            "RegAsmPath": REGASM_X86,
            "DllPath": REPO_DLL,
        },
    },
}


def test_current_plan_divergence_snapshot_is_exactly_as_recorded():
    """锁定 2026-09-25 实测的入口分歧；Task 5 收敛后此桩必然失败，须删除并翻正一致性断言。"""
    observed = _snapshot(extract_registration_contracts())
    assert observed == EXPECTED_CHARACTERIZATION, json.dumps(observed, ensure_ascii=False, indent=2)


# --------------------------------------------------------------------------
# 3) 跨入口一致性（xfail strict=True —— 本任务的 RED）
# --------------------------------------------------------------------------

RED_REASON_METADATA = (
    "REG-001 RED：Setup.iss / RegisterPlugin.ps1 / RegisterPlugin.bat / "
    "register-release-noninteractive.ps1 写中文 FriendlyName+Description，Installer.Core.ps1 写英文；"
    "Task 5 收敛为唯一执行器后必须把本 xfail 翻正为通过断言"
)
RED_REASON_COVERAGE = (
    "REG-001 RED：只有 Installer.Core.ps1 声明 Word x86 与 WPS x86 能力，"
    "其余四个入口只覆盖 Word x64；Task 5 收敛后必须把本 xfail 翻正为通过断言"
)
RED_REASON_UNINSTALL = (
    "REG-001 RED：RegisterPlugin.ps1 / RegisterPlugin.bat / register-release-noninteractive.ps1 "
    "完全没有卸载目标（卸载只存在于 Setup.iss 与 Installer.Core.ps1）；"
    "Task 5 收敛后必须把本 xfail 翻正为通过断言"
)


def _register_capabilities(contracts: dict) -> dict[str, set]:
    return {
        writer: {(plan["Host"], plan["Bitness"]) for plan in result["plans"] if plan["Operation"] == "Register"}
        for writer, result in contracts.items()
    }


def _uninstall_targets(contracts: dict) -> dict[str, set]:
    return {
        writer: {
            (plan["Host"], plan["Bitness"], plan["RegistryPath"])
            for plan in result["plans"]
            if plan["Operation"] == "Unregister" and plan["RegistryPath"] and plan["RegAsmPath"]
        }
        for writer, result in contracts.items()
    }


@pytest.mark.xfail(strict=True, reason=RED_REASON_METADATA)
def test_word_x64_addins_metadata_is_identical_across_all_writers():
    contracts = extract_registration_contracts()
    divergence = {}
    for writer, result in contracts.items():
        plan = next(
            (
                candidate
                for candidate in result["plans"]
                if candidate["Operation"] == "Register" and (candidate["Host"], candidate["Bitness"]) == ("Word", "x64")
            ),
            None,
        )
        assert plan is not None, f"{writer} 缺 Word x64 注册计划"
        divergence[writer] = {
            "FriendlyName": plan["Values"]["FriendlyName"],
            "Description": plan["Values"]["Description"],
        }
    distinct = {json.dumps(value, ensure_ascii=False, sort_keys=True) for value in divergence.values()}
    assert len(distinct) == 1, f"跨入口元数据分歧：{json.dumps(divergence, ensure_ascii=False)}"


@pytest.mark.xfail(strict=True, reason=RED_REASON_COVERAGE)
def test_all_writers_declare_the_same_host_and_bitness_capabilities():
    contracts = extract_registration_contracts()
    capabilities = _register_capabilities(contracts)
    union = set().union(*capabilities.values())
    mismatched = {writer: sorted(union - value) for writer, value in capabilities.items() if value != union}
    assert not mismatched, f"各入口声明的能力集合不一致：{json.dumps({w: [list(c) for c in v] for w, v in mismatched.items()})}"


@pytest.mark.xfail(strict=True, reason=RED_REASON_UNINSTALL)
def test_every_writer_owns_an_equivalent_uninstall_target():
    contracts = extract_registration_contracts()
    targets = _uninstall_targets(contracts)
    missing = sorted(writer for writer, value in targets.items() if not value)
    assert not missing, f"以下写入口注册后没有任何卸载目标：{missing}"
