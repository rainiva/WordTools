# Batch Insert E2E Acceptance

Phase B covers orchestrated batch insert via `InsertPhotosOrchestrator.Execute` with headless adapters and real Word COM document assertions.

## Release gate（fail-closed）

发布前必须同时保留编译证据、无 Word 期望层证据和真实 Word result JSON；任一层缺失都不能宣称批量插入通过。

### Compile evidence

```powershell
msbuild WordTools\WordTools.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU
dotnet build automation\dotnet\BatchInsertE2E\BatchInsertE2E.csproj -c Release --no-incremental
dotnet build automation\dotnet\BatchInsertUIE2E\BatchInsertUIE2E.csproj -c Release --no-incremental
```

每个命令必须退出码为 0、输出为 0 errors；发布收据必须记录 `WordTools.dll` 与对应 E2E EXE 的 SHA-256/UTC。旧 `bin` 文件存在不能替代当前源码重建。

### Real Word cases

在隔离的 `word-e2e` Windows runner 上运行，执行前确认没有已有 `WINWORD.exe`；Matrix 默认重建，只有明确诊断时才允许传 `-SkipBuild`。

```powershell
.\automation\ps\Matrix.BatchInsert.ps1 -RepoRoot . -CaseId AC-B03 -Visible false
.\automation\ps\Matrix.BatchInsert.ps1 -RepoRoot . -CaseId AC-PREFLIGHT-EMPTY -Visible false
.\automation\ps\Matrix.BatchInsert.ps1 -RepoRoot . -CaseId AC-PREFLIGHT-DECLINE -Visible false
```

- AC-B03：4 张图片插入成功，编号描述正确，result JSON `pass=true`。
- AC-PREFLIGHT-EMPTY：空文件夹在第一次 Word 写入前被阻断；前后 snapshot hash 相同、`document_unchanged=true`，并出现“未找到任何图片文件”警告。
- AC-PREFLIGHT-DECLINE：超过 20 张的批量插入被拒绝；前后 snapshot hash 相同、`document_unchanged=true`、`question_seen=true`。

### Receipt contract

- result JSON 必须存在、可解析、标明 `case_id`、`pass=true`、当前 Release DLL/E2E EXE SHA-256/UTC 和 `git_status_clean=true`。
- Word 缺失、已有 Word 进程、构建失败、payload 缺失/损坏、hash 缺失或与当前构建不符、child exit code 非零、零测试或全部 skipped，均 fail-closed。
- 单元测试、headless expectation 或单一 AC 的通过不能替代完整的真实 Word 矩阵。

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-B01 | Cursor not in table | Yes | Expect warning「请先选中一个表格！」; InlineShapes unchanged |
| AC-B02 | Cursor in column 2 | Yes | Expect warning「请将光标置于表格左侧单元格！」 |
| AC-B03 | Selected 4 files + numbering | Yes | InlineShapes=4; numbered descriptions |
| AC-B04 | Folder root + subfolder | Yes | InlineShapes=5; subfolder title row |
| AC-B05 | Single image | Yes | InlineShapes=1; last row col2=`N/A` |
| AC-B06 | Cancel mid-batch | Yes | HeadlessProgressReporter cancel after 2 updates |
| AC-B07 | Folder root only | Yes | IncludeSubFolder=false; 3 shapes; no sub-a title |
| AC-B08 | Folder sub only | Yes | IncludeRoot=false; 2 shapes; sub-a title |
| AC-B09 | No description | Yes | Selected 4; no filename/folder desc; no numbering |
| AC-B10 | Number after + center | Yes | Selected 4; `desc-N` suffix; center alignment |
| AC-B11 | Folder name description | Yes | Folder mode; UseFolderNameAsDescription |
| AC-B12 | Manual description + numbering | Yes | Empty description rows with `1.` style numbering |
| AC-F01 | Partial failure with bad image | Yes | 4 selected files incl. empty `bad-image.jpg` → `success_count=3`, `fail_count=1`, `failed_file_names` contains `bad-image.jpg` |
| AC-F02 | Overwrite existing cell image | Yes | Insert twice into row 1 col 1 → `success_count=2`, `overwrite_warnings` contains「覆盖」 |

### Parameter coverage matrix (Phase B)

| Parameter | B03 | B04 | B05 | B07 | B08 | B09 | B10 | B11 | B12 |
|-----------|-----|-----|-----|-----|-----|-----|-----|-----|-----|
| Mode SelectedFiles | ✓ | | ✓ | | | ✓ | ✓ | | ✓ |
| Mode Folder | | ✓ | | ✓ | ✓ | | | ✓ | |
| IncludeRoot | | ✓ | | ✓ | | | | ✓ | |
| IncludeSubFolder | | ✓ | | | ✓ | | | ✓ | |
| Filename desc | ✓ | ✓ | ✓ | ✓ | ✓ | | ✓ | | |
| Folder name desc | | | | | | | | ✓ | |
| Manual desc | | | | | | | | | ✓ |
| No description | | | | | | ✓ | | | |
| Auto numbering | ✓ | ✓ | | ✓ | ✓ | | ✓ | ✓ | ✓ |
| Number after desc | | | | | | | ✓ | | |
| Number center | | | | | | | ✓ | | |
| Single image N/A | | | ✓ | | | | | | |

## Run (dev machine)

Prerequisites: Release build, fixtures generated, **Word closed**.

```powershell
msbuild WordTools.sln /p:Configuration=Release
.\automation\scripts\generate-fixtures.ps1   # table-template.docx = 12×2 标准 Word 表格（插入→表格默认样式）

cd automation
pip install -r requirements.txt
python run_matrix_test.py --config configs/word64_batch_insert_e2e.json
python -m pytest tests/test_batch_insert_e2e.py -m integration
# Covers AC-B01 through AC-B12
python -m pytest tests/test_fixtures.py tests/test_batch_insert_expectations.py
```

Report layer: `automation/reports/word64_batch_insert_e2e/matrix-report.json` → `batch_insert`.

## Numbering refresh (AC-N01)

Headless E2E for Ribbon「刷新编号」via `NumberingRefreshService` (same service path as `Automation_RefreshNumbering`).

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-N01 | Refresh fixes wrong sequence | Yes | Insert 4 numbered images, change 2nd label to `9.`, refresh from row 1 → expect `1–4` + success message |
| AC-N01b | Partial refresh from 3rd image row | Yes | Insert 4 numbered images, corrupt 2nd & 3rd labels, refresh from 3rd image row → row 1 unchanged, sequence `1–4` + success message |
| AC-N02 | Clear 2nd number then refresh | Yes | Insert 4 numbered images, clear 2nd label number, refresh from row 1 → expect `1–4` + success message |
| AC-COM-N01 | Registered add-in COM refresh | Yes | Same document setup as AC-N01; invoke `Automation_RefreshNumbering()` on loaded add-in → `execution_path=com_automation_refresh` |
| AC-N01a-NODOC | Refresh with no open document | Yes | Expect warning「请先打开一个 Word 文档」; document unchanged |
| AC-N01a-NOTABLE | Refresh with cursor outside table | Yes | Expect warning「请先将光标放在需要刷新编号的表格中」; `inline_shape_count` unchanged |

```powershell
cd automation
python -m pytest tests/test_numbering_refresh_expectations.py -q
python -m pytest tests/test_numbering_refresh_e2e.py -m integration -q
.\ps\Matrix.NumberingRefresh.ps1 -RepoRoot .. -CaseId AC-N01 -Visible false
```

Prerequisites: Release build, fixtures, **Word closed**. Runner sets `WORDTOOLS_NUMBERING_AUTOMATION=1`.

## Registration E2E (AC-REG-E2E-01)

Live register Word64 → verify registry → COM load smoke → live unregister/cleanup.

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-REG-E2E-01 | Release Live register → Word start → add-in loaded | Yes | Matrix config `word64_register_e2e.json`; `execution_intent=Live`; smoke `com_load` |

```powershell
msbuild WordTools.sln /p:Configuration=Release
cd automation
python -m pytest tests/test_register_e2e_expectations.py -q
python -m pytest tests/test_register_e2e.py -m integration -q
python run_matrix_test.py --config configs/word64_register_e2e.json
```

Prerequisites: **Word closed**, Release build, `Installer.Core.ps1` present. **Live register** requires **elevated administrator PowerShell**; without elevation the integration test skips with a clear message.

## Ribbon batch insert (AC-RIBBON-B03)

FlaUI clicks Ribbon「Word工具箱 → 批量插图」on a registered add-in, then drives InsertPhotosForm with B03 preset (4 files + numbering).

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-RIBBON-B03 | Ribbon click → 4 images + numbering | Yes | `execution_mode=ribbon_flaui`, `ribbon_clicked=true` |

```powershell
msbuild WordTools.sln /p:Configuration=Release
cd automation
python -m pytest tests/test_ribbon_batch_insert_expectations.py -q
python -m pytest tests/test_ribbon_batch_insert_e2e.py -m ui_integration -q
.\ps\Matrix.RibbonBatchInsert.ps1 -RepoRoot .. -CaseId AC-RIBBON-B03 -ImageRoot "C:\Users\coxte\Desktop\test2"
```

Prerequisites: **Word closed**, Release build, **registered add-in**, real ImageRoot (≥4 images).

## Ribbon auxiliary (AC-R01 / AC-R02)

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-R01 | Toggle detailed/benchmark logging → registry | Yes | COM path + `HKCU\Software\WordTools` |
| AC-R02 | About dialog shows `version.json` version | Yes | Ribbon FlaUI; text contains `v{x.y.z}` |

```powershell
cd automation
python -m pytest tests/test_ribbon_aux_expectations.py -q
python -m pytest tests/test_ribbon_logging_e2e.py -m ui_integration -q
```

## Insert form config echo (AC-CFG-01)

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-CFG-01 | Form reload echoes folder/options | Yes | Insert once → read form state via COM |

```powershell
cd automation
python -m pytest tests/test_batch_insert_config_echo_e2e.py -m ui_integration -q
```

## Ribbon numbering refresh (AC-RIBBON-N01)

FlaUI clicks Ribbon「Word工具箱 → 刷新编号」after setup insert + corrupt sequence (same document assertions as AC-N01).

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-RIBBON-N01 | Ribbon refresh fixes wrong sequence | Yes | `execution_mode=ribbon_flaui`, `ribbon_refresh_clicked=true` |

```powershell
cd automation
python -m pytest tests/test_ribbon_numbering_expectations.py -q
python -m pytest tests/test_ribbon_numbering_e2e.py -m ui_integration -q
.\ps\Matrix.RibbonNumberingRefresh.ps1 -RepoRoot .. -CaseId AC-RIBBON-N01 -Visible true
```

Prerequisites: **Word closed**, Release build, **registered add-in**, fixtures generated.

## 图片来源分工

E2E 按**测什么**选用不同图片源，不是全部用 test2 真实图，也不是全部用仓库 fixture。组合起来覆盖用户两条 Ribbon 能力（插图 / 刷新编号）。

| 类别 | 用例 | 图片来源 | 路径 / 变量 | 为何这样分 |
|------|------|----------|-------------|------------|
| **Headless 插图** | AC-B01～B12 | 仓库 fixture | `automation/assets/images/`（如 `selected-4/`） | 小图、确定性高、秒级；测编排与文档断言，不测磁盘上的真实文件夹 |
| **Headless 编号** | AC-N01 | 同上 fixture | `automation/assets/images/selected-4/` | 前置只需「表内 4 张图 + 编号行」；测 `NumberingRefreshService`，与图片来自哪无关 |
| **UI / Ribbon 插图** | AC-UI-B*、**AC-RIBBON-B03** | **真实图片** | `ImageRoot` / `WORDTOOLS_UI_IMAGE_ROOT`（默认 `Desktop\test2`） | 测选文件、文件夹范围、窗体与 Ribbon 真路径；需 ≥4 张（B03 类） |
| **Ribbon 编号** | **AC-RIBBON-N01** | **仓库 fixture**（前置插入） | `selected-4/` + FlaUI 点 Ribbon「刷新编号」 | 本用例断言的是**刷新路径与序号修复**，不是选图；真实选图由 AC-RIBBON-B03 负责 |

**等效用户路径（拆分两条用例，非单会话）：**

```text
真实选图 + Ribbon 插图  →  AC-RIBBON-B03（真实 ImageRoot）
改乱序号 + Ribbon 刷新  →  AC-RIBBON-N01（fixture 前置 + Ribbon 点击）
```

**何时才需要把 AC-RIBBON-N01 改成真实图？** 仅当验收标准要求「test2 + B03 配置下，同文档连续 Ribbon 刷新必须通过」，或线上出现过「只有真实插图后的表格形态才触发编号 bug」。当前 Phase 1 **不改**；若将来做 full tier 一体化长会话，再单独开 task。

## E2E 分级规则

规则定义见 `automation/lib/e2e_tiers.py`（pytest markers: `smoke` / `standard` / `full`）。

| 级别 | 何时跑 | UI 用例 | 最多插入（test2） | Headless |
|------|--------|---------|-------------------|----------|
| **smoke** | 改插图代码后 | B05, B07（COM 直连） | ~5 张 | B01–B03,B05,B07,B09 + **AC-N01** |

**性能：** `--e2e-tier smoke` 时 UI 走 **COM 直连**（无 FlaUI），同层用例单次 Word 会话；目标 **2–3 分钟**。standard 额外跑 1 条 FlaUI（B05）。调试单用例加 `--e2e-per-case`。
| **standard** | 合并前 / 每日 | smoke + B03,B10,B12,B14,B15 | ≤4 张/用例 | B01–B12 全参数 |
| **full** | 发版 / nightly | standard + B04,B08,B11 | ~29 张/用例 | 同 standard |

```powershell
cd automation
# 冒烟（推荐日常）
.\ps\Run-BatchInsertE2E-Smoke.ps1 -ImageRoot "C:\Users\coxte\Desktop\test2"
# 三条 leg：headless 插图 + UI 插图 + AC-N01 编号刷新（fixture）
# 或等价 pytest：
py -m pytest tests/test_batch_insert_e2e.py --e2e-tier smoke -m "integration and smoke" -v
$env:WORDTOOLS_UI_IMAGE_ROOT = "C:\Users\coxte\Desktop\test2"
py -m pytest tests/test_batch_insert_ui_e2e.py --e2e-tier smoke -m "ui_integration and smoke" -v

# 标准（不含全文件夹）
py -m pytest tests/test_batch_insert_ui_e2e.py --e2e-tier standard -m ui_integration -v

# 全量
py -m pytest tests/test_batch_insert_ui_e2e.py --e2e-tier full -m ui_integration -v
```

Phase A (full WinForms UI) uses real images from a local folder (default `C:\Users\coxte\Desktop\test2`, override with `WORDTOOLS_UI_IMAGE_ROOT` or `-ImageRoot`).

### UI 参数覆盖矩阵（真实图片）

| 界面参数 | 用例 | 说明 |
|----------|------|------|
| 选择文件 + 文件名 + 编号 + 居中 | AC-UI-B03 | 4 张 |
| 插入文件夹 + 根+子 + 文件名 + 编号 | AC-UI-B04 | 全部（test2 约 25 张，慢） |
| 选择文件 + 文件名 + 无编号 | AC-UI-B05 | 1 张 |
| 范围：仅根目录 | AC-UI-B07 | 根目录 4 张（不含子目录） |
| 范围：仅子目录 | AC-UI-B08 | 全部子目录图（慢） |
| 描述：无 | AC-UI-B09 | 4 张，无编号 |
| 编号在后 + 居中 | AC-UI-B10 | 4 张 |
| 描述：文件夹名 | AC-UI-B11 | 全部（慢） |
| 描述：手动 + 编号 | AC-UI-B12 | 4 张 |
| 编号在前 + 靠左 | AC-UI-B14 | 4 张 |
| 高度：3cm 固定 | AC-UI-B15 | 4 张（验证插入成功） |

| AC ID | Scenario | Automated | Notes |
|-------|----------|-----------|-------|
| AC-UI-B01 | 光标不在表 → 警告 | Yes | FlaUI 路径；`inline_shape_count=0`；警告含「请先选中一个表格」 |
| AC-UI-B02 | 光标在第 2 列 → 警告 | Yes | FlaUI 路径；`inline_shape_count=0`；警告含「请将光标置于表格左侧单元格」 |
| AC-UI-CANCEL | ProgressForm 点取消 → 部分插入 | Yes | FlaUI standard；`cancelled=true`，`success_count` 1～3 |
| AC-UI-B03 | 选择文件 → 4 张 + 编号 | Yes | 真实 ImageRoot |
| AC-UI-B04 | 插入文件夹 → 全部 | Yes | 大批量，>20 张需确认框 |
| AC-UI-B05 | 单张 + 无编号 | Yes | |
| AC-UI-B07 | 仅根目录 | Yes | 根目录图片数（test2 当前 4 张） |
| AC-UI-B08 | 仅子目录 | Yes | 预期子文件夹标题行 |
| AC-UI-B09 | 无说明 | Yes | 4 张 |
| AC-UI-B10 | 编号在后 + 居中 | Yes | |
| AC-UI-B11 | 文件夹名说明 | Yes | |
| AC-UI-B12 | 手动说明 + 编号 | Yes | |
| AC-UI-B14 | 编号在前 + 靠左 | Yes | |
| AC-UI-B15 | 固定高度 3cm | Yes | |

```powershell
$env:WORDTOOLS_UI_IMAGE_ROOT = "C:\Users\coxte\Desktop\test2"
cd automation
# 日常冒烟（~9 张图，见 E2E 分级规则）：
.\ps\Run-BatchInsertE2E-Smoke.ps1
# 标准参数矩阵（不含 B04/B08/B11 大批量）：
py -m pytest tests/test_batch_insert_ui_e2e.py -m "ui_integration and standard" -v
# 全量（含 ~29 张/用例）：
py -m pytest tests/test_batch_insert_ui_e2e.py -m "ui_integration and full" -v
```

---

## Phase 2 Refactor Gate — PERF 性能基准

插图拆分重构不得降低插入性能。完整操作见 [`docs/superpowers/plans/PERF-BASELINE-RUNBOOK.md`](../../docs/superpowers/plans/PERF-BASELINE-RUNBOOK.md)。

| PERF ID | 场景 | run_mode | 文件数 | 说明 |
|---------|------|----------|--------|------|
| PERF-01 | 选中 4 文件 + 编号 | `SelectedFiles` | 4 | 等价 AC-B03 |
| PERF-02 | 文件夹根+子目录 | `Folder` | 5 | 等价 AC-B04 |
| PERF-03 | 大批量（Phase 4） | `SelectedFiles` | 50 | 可选 |

### 锁定基线（首次，各跑 3 次）

```powershell
# 1. Release 构建 + 注册加载项 + 开启 Ribbon「详细日志」「性能基准 CSV」
# 2. 按 RUNBOOK 手动跑 PERF-01 / PERF-02
# 3. 生成 median 基线：
.\scripts\capture-benchmark-baseline.ps1 `
  -SourceCsv "$env:USERPROFILE\Documents\WordTools\wordtools-benchmark.csv" `
  -OutputCsv "docs\superpowers\plans\perf-baseline-2026-06-21.csv" `
  -RunsPerScenario 3 -Force
```

### 每个涉及热路径的 Task / Phase 后必跑

```powershell
.\scripts\compare-benchmark.ps1 `
  -BaselineCsv "docs\superpowers\plans\perf-baseline-2026-06-21.csv" `
  -CurrentCsv "$env:USERPROFILE\Documents\WordTools\wordtools-benchmark.csv" `
  -ScenarioId All
# exit 0 = 通过；exit 1 = 性能回归
```

### 脚本自测

```powershell
.\scripts\compare-benchmark.ps1 -SelfTest
```
