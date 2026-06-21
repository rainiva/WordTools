# Release E2E Checklist

发版前（v1.3.x+）按层级执行；全部通过后再打包安装程序。

## 前置条件

- Word 已关闭
- `WordTools` **Release** 已构建：`MSBuild WordTools\WordTools.csproj /p:Configuration=Release`
- 已注册 add-in（UI / Ribbon 层需要）：`regasm /codebase WordTools\bin\Release\WordTools.dll`
- UI 真实图片目录（可选）：`$env:WORDTOOLS_UI_IMAGE_ROOT = "C:\Users\coxte\Desktop\test2"`

## L0 — 单元测试

```powershell
dotnet test WordTools.Tests\WordTools.Tests.csproj
```

**通过标准：** 0 失败

## L1 — 期望层（无 Word）

```powershell
cd automation
python -m pytest tests/test_batch_insert_expectations.py tests/test_batch_insert_ui_expectations.py tests/test_numbering_refresh_expectations.py tests/test_ribbon_batch_insert_expectations.py tests/test_ribbon_numbering_expectations.py tests/test_ribbon_aux_expectations.py -q
```

**通过标准：** 0 失败

## L2 — Headless integration（standard）

```powershell
cd automation
python -m pytest -m "integration and standard" -q
```

**覆盖：** AC-B01～B12、AC-F01/F02、AC-N01～N02、AC-N01a/b、AC-COM-N01 等

**通过标准：** 0 失败

## L3 — UI integration（standard）

```powershell
cd automation
python -m pytest -m "ui_integration and standard" -q
```

**覆盖：** AC-UI-B* 参数矩阵、AC-UI-B01/B02 门禁、AC-UI-CANCEL、AC-CFG-01、1 条 FlaUI 路径

**通过标准：** 0 失败

## L4 — Ribbon integration（standard）

```powershell
cd automation
python -m pytest tests/test_ribbon_batch_insert_e2e.py tests/test_ribbon_numbering_e2e.py tests/test_ribbon_logging_e2e.py -m ui_integration -q
```

**覆盖：** AC-RIBBON-B03、AC-RIBBON-N01、AC-R01、AC-R02

**通过标准：** 0 失败

## Smoke（日常 / 合并前，≤ 5 min）

```powershell
cd automation
.\ps\Run-BatchInsertE2E-Smoke.ps1
```

**覆盖：** headless smoke + UI smoke + numbering smoke

## Full tier（发版前 / nightly）

```powershell
cd automation
python -m pytest --e2e-tier full -m "integration or ui_integration" -q
```

**额外覆盖：** AC-UI-B04/B08/B11 大批量文件夹

## PERF 基准（涉及热路径变更时）

```powershell
.\scripts\compare-benchmark.ps1 -SelfTest
.\scripts\compare-benchmark.ps1 -BaselineCsv docs\perf\perf-baseline-2026-06-21.csv -CurrentCsv <新跑出的 csv>
```

**通过标准：** exit 0（见 `docs/superpowers/plans/PERF-BASELINE-RUNBOOK.md`）

## 安装包手动点检（3 项）

1. **安装：** 运行 `Setup.exe`，Word 启动后可见「Word工具箱」选项卡
2. **插图：** 打开含表格文档 → 批量插图 → 选 1～4 张图插入成功
3. **卸载：** 控制面板卸载后 COM 加载项消失，Word 可正常启动

## 相关文档

- AC 矩阵：`automation/docs/BATCH-INSERT-ACCEPTANCE.md`
- E2E 分级唯一来源：`automation/lib/e2e_tiers.py`
- 扩展计划：`docs/superpowers/plans/2026-06-21-e2e-coverage-expansion.md`
