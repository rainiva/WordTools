# A,E2E 覆盖扩展 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在现有 AC-B / AC-UI / AC-N01 基础上，补齐「真实用户路径」（已注册 COM 加载项 + Ribbon + WinForms）与关键失败/边界场景，形成可分级执行、可发版门禁的端到端验收体系。

**Architecture:** 沿用 `automation/` 三层矩阵（探测 → 注册 → 功能 E2E），新增 **Ribbon 真点击层（FlaUI）** 与 **已注册 add-in COM 层** 作为 P0；编号/失败/配置类场景复用 `NumberingRefreshE2E` / `BatchInsertE2E` 模式扩展 case_id；分级规则仍由 `automation/lib/e2e_tiers.py` 单一维护；CI 保持「无 Word 跑单元+期望」，发版前本地/自托管跑 `integration + ui_integration`。

**Tech Stack:** .NET Framework 4.8 COM 加载项、pytest、PowerShell Matrix 脚本、FlaUI（UI Ribbon/窗体）、BatchInsertE2E / BatchInsertUIE2E / NumberingRefreshE2E（net48 + Word.Interop）

## Global Constraints

- 遵循 `AGENTS.md`：含中文文件仅用 `StrReplace`/`Write` 精确补丁。
- **仅支持 Word 64 位**为 P0；WPS / 32 位 Word 不在本计划 P0 范围。
- **严格 TDD（铁律）：** 无失败测试不得写生产/实现代码；先写实现再补测 → 删实现、从 RED 重来。
- **每批次提交 git：** 1 Task = 1 批次 = 1 commit；RED→GREEN 全绿后再提交；禁止跨 Task 攒 commit。
- 每个 Phase 独立可合并；**禁止**在同一 commit 混合「新 E2E」与「生产行为修复」。
- E2E 默认 **Word 关闭** 后跑；单会话批量用例保持现有 `CaseIds` 模式。
- 发版门禁：`dotnet test` 全绿 + 本计划 **Phase 验收表** 全满足。

---

## 执行约束（已批准）

**审批人附加条件（2026-06-21）：**

- [x] **严格遵循 TDD** — 每个 Task 必须 RED → 验证失败 → GREEN → 验证通过 →（可选 REFACTOR）→ 保持全绿
- [x] **每批次提交 git** — 每个 Task 完成后立即 `git commit`，不 push（除非另行要求）

### TDD 单 Task 工作流（不可跳过）

```
1. RED    — 只写/改测试（pytest expectations 或 integration；或 WordTools.Tests）
2. 验证 RED — 运行对应用例，必须 FAIL，且失败原因符合预期（非编译/环境误报）
3. GREEN  — 写最小实现使该用例通过
4. 验证 GREEN — dotnet test + 本 Task 相关 pytest 全绿
5. REFACTOR（可选）— 小步整理，每步后仍全绿
6. COMMIT — 单 Task 单 commit，message 见下表
```

**禁止：**

- 跳过 RED 验证直接写实现
- 一个 commit 包含多个 Task
- 一个 commit 同时含 E2E 与无关生产重构
- 「先实现后补测」

**若已误写实现：** 删除实现文件/改动，从 Step 1 重来（TDD skill 铁律）。

### 批次与 commit message 规范


| 批次    | Task              | commit message 前缀示例                                       |
| ----- | ----------------- | --------------------------------------------------------- |
| P1-B1 | 1.1 AC-REG-E2E-01 | `test(e2e): add AC-REG-E2E-01 register lifecycle`         |
| P1-B2 | 1.2 AC-RIBBON-B03 | `test(e2e): add AC-RIBBON-B03 ribbon batch insert`        |
| P1-B3 | 1.3 AC-RIBBON-N01 | `test(e2e): add AC-RIBBON-N01 ribbon numbering refresh`   |
| P1-B4 | 1.4 Smoke 整合      | `chore(e2e): add AC-N01 and register to smoke script`     |
| P2-B1 | 2.1 AC-N01a       | `test(e2e): add AC-N01a numbering guard cases`            |
| P2-B2 | 2.2 AC-N01b       | `test(e2e): add AC-N01b partial numbering refresh`        |
| P2-B3 | 2.3 AC-N02        | `test(e2e): add AC-N02 clear-and-refresh numbering`       |
| P2-B4 | 2.4 AC-COM-N01    | `test(e2e): add AC-COM-N01 automation refresh path`       |
| P3-B* | 3.x               | `test(e2e): add AC-F01 …` / `AC-UI-B01 …` 等               |
| P4-B* | 4.x               | `test(e2e): add AC-R01 …` / `docs: release e2e checklist` |


**每批次 commit 前检查：**

```powershell
dotnet test WordTools.Tests/WordTools.Tests.csproj
pytest automation/tests/test_*expectations*.py -q
# 本 Task 新增/修改的 integration 用例（若有 Word 环境）
pytest automation/tests/<本task相关>.py -m integration -q
```

---

## 审批摘要（请决策者确认）


| 项         | 建议                                                    |
| --------- | ----------------------------------------------------- |
| **总工期**   | 约 **8–12 人日**（1 人全职），可分 4 个 Phase 迭代交付                |
| **P0 必做** | Phase 1 + Phase 2（真实 add-in 路径 + 编号 guard/局部刷新）       |
| **P1 建议** | Phase 3（失败/边界 + UI 门禁）                                |
| **P2 可选** | Phase 4（Ribbon 日志/关于 + PERF 门禁入 smoke 脚本）             |
| **不在范围**  | Inno Setup 安装包 E2E、WPS P0、50 张 PERF-03、Phase 2 上帝模块拆分 |


**审批项：**

- [x] 同意 Phase 1–2 为 v1.3.4 发版前必达
- [ ] 同意 Phase 3 纳入下一迭代（默认：是）
- [ ] 同意 Phase 4 / PERF 作为可选增强（默认：是）
- [x] 同意 CI 策略：**保持** hosted runner 不跑 Word；自托管或发版 checklist 跑 integration
- [x] **执行方式：严格 TDD + 每 Task 一批次 git commit**

---

## 现状基线（2026-06-21）

### 已有 E2E（用户可见结果，非纯单元）


| 类别            | 用例                | 执行方式                               | 分级                      |
| ------------- | ----------------- | ---------------------------------- | ----------------------- |
| 批量插图 headless | AC-B01～B12        | `BatchInsertE2E` + 文档断言            | smoke / standard / full |
| 批量插图 UI       | AC-UI-B03～B15     | COM 直连或 FlaUI + 真实图片               | smoke / standard / full |
| 编号刷新          | AC-N01            | `NumberingRefreshE2E` + Service 反射 | standard（未进 smoke 脚本）   |
| 注册/探测         | REG-* / com_smoke | Matrix 脚本 + 解析测试                   | VM / 手动                 |


### 核心缺口（本计划要填）

1. **反射路径 ≠ 用户路径**：多数 headless 不经过已注册 `ThisAddIn` / Ribbon。
2. **Ribbon 真点击覆盖不足**：standard 仅 1 条 FlaUI（AC-UI-B05）。
3. **编号**：仅 AC-N01（改乱序号）；无 guard、无局部刷新、无 AC-N02。
4. **失败路径**：坏图、FailureDetails、合并格/覆盖警告无 E2E。
5. **Ribbon 辅助功能**：日志、关于、配置持久化无 E2E。
6. **发版流程**：PERF 基准、AC-N01 未纳入 `Run-BatchInsertE2E-Smoke.ps1`；CI 不跑 integration。

---

## 目标用例目录（完成后）

### Phase 1 — 真实 add-in 路径（P0）


| AC ID             | 场景                                    | 类型              | 说明                            |
| ----------------- | ------------------------------------- | --------------- | ----------------------------- |
| **AC-REG-E2E-01** | Release 注册 → Word 启动 → add-in 已加载     | Matrix + pytest | 基于 `word64_only.json` Live 注册 |
| **AC-REG-E2E-02** | COM `GetComAddInAutomationService` 可调 | pytest          | 已有单测，扩展为 integration 断言       |
| **AC-RIBBON-B03** | FlaUI 点 Ribbon「批量插图」→ 4 张成功           | ui_integration  | 已注册 add-in，走真实 Ribbon         |
| **AC-RIBBON-N01** | FlaUI 点 Ribbon「刷新编号」→ 成功提示            | ui_integration  | 依赖 AC-N01 前置插入                |


### Phase 2 — 编号扩展（P0）


| AC ID          | 场景                                          | 类型                   |
| -------------- | ------------------------------------------- | -------------------- |
| **AC-N01a**    | 无文档 / 光标不在表 → 警告，文档不变                       | headless integration |
| **AC-N01b**    | 光标在第 3 张图行刷新，仅后续序号修复                        | headless integration |
| **AC-N02**     | 清除中间行编号后刷新 → 恢复连续序号                         | headless integration |
| **AC-COM-N01** | `Automation_RefreshNumbering()` 经已注册 add-in | integration（注册后）     |


### Phase 3 — 失败与 UI 门禁（P1）


| AC ID            | 场景                              | 类型                               |
| ---------------- | ------------------------------- | -------------------------------- |
| **AC-UI-B01**    | UI：光标不在表点确定 → 警告                | ui_integration                   |
| **AC-UI-B02**    | UI：光标在第 2 列 → 警告                | ui_integration                   |
| **AC-F01**       | 4 张中 1 张坏图 → 部分成功 + 失败列表非空      | headless（启用 FailureDetails 捕获）   |
| **AC-F02**       | 覆盖已有图片单元格 → 出现覆盖警告摘要            | headless                         |
| **AC-UI-CANCEL** | FlaUI 在 ProgressForm 点取消 → 部分插入 | ui_integration（FlaUI，仅 standard） |


### Phase 4 — Ribbon 辅助 + 性能门禁（P2，可选）


| AC ID         | 场景                                     | 类型                             |
| ------------- | -------------------------------------- | ------------------------------ |
| **AC-R01**    | 切换详细日志 / 基准 CSV → 注册表值正确               | ui_integration 或 headless 读注册表 |
| **AC-R02**    | 关于对话框显示版本号 = `version.json`            | ui_integration                 |
| **AC-CFG-01** | 插图窗体关闭再开 → 上次文件夹/选项回显                  | ui_integration                 |
| **PERF-GATE** | `compare-benchmark.ps1` 纳入发版 checklist | 手动/脚本，非 pytest                 |


---

## Phase 1：真实 add-in 路径（P0，约 2–3 人日）

### Task 1.1：AC-REG-E2E-01 注册生命周期

**Files:**

- Create: `automation/configs/word64_register_e2e.json`
- Create: `automation/tests/test_register_e2e.py`
- Modify: `automation/lib/runner.py`（若需新 phase 钩子）
- Modify: `automation/lib/expectations.py`（`evaluate_register_e2e`）

**Steps:**

- [ ] **RED：** 只加 `test_register_e2e_word64_live_loads_addin`（`@pytest.mark.integration`）+ expectations 桩
- [ ] **验证 RED：** `pytest automation/tests/test_register_e2e.py -m integration -v` → FAIL（runner/config 未就绪）
- [ ] **GREEN：** `word64_register_e2e.json` + `evaluate_register_e2e` + Matrix 钩子
- [ ] **验证 GREEN：** 同上 pytest → PASS；`dotnet test` 仍全绿
- [ ] 文档：`automation/docs/BATCH-INSERT-ACCEPTANCE.md` 增 REG 节
- [ ] **COMMIT（P1-B1）：** `test(e2e): add AC-REG-E2E-01 register lifecycle`

**验收：**

- 本机 Word 关闭时，`pytest tests/test_register_e2e.py -m integration` 通过
- 失败时 JSON payload 含可读 `error`

### Task 1.2：AC-RIBBON-B03 Ribbon 批量插图

**Files:**

- Create: `automation/dotnet/RibbonE2E/`（或扩展 `BatchInsertUIE2E` 增 `-Mode Ribbon`）
- Create: `automation/ps/Matrix.RibbonBatchInsert.ps1`
- Create: `automation/tests/test_ribbon_batch_insert_e2e.py`
- Modify: `automation/lib/e2e_tiers.py`（`RIBBON_SMOKE = {"AC-RIBBON-B03"}`）

**Steps:**

- [ ] **RED：** `test_ribbon_batch_insert_e2e.py` 断言 `ribbon_clicked=true` 且 `inline_shape_count=4`
- [ ] **验证 RED：** pytest `-m ui_integration` → FAIL
- [ ] **GREEN：** RibbonE2E / FlaUI + `Matrix.RibbonBatchInsert.ps1`
- [ ] **验证 GREEN：** pytest → PASS
- [ ] **COMMIT（P1-B2）：** `test(e2e): add AC-RIBBON-B03 ribbon batch insert`

**验收：**

- 与 AC-UI-B03 文档断言一致，但 **必须** `execution_mode=ribbon_flaui`
- 单次运行 ≤ 90s（4 张 fixture 或 test2）

### Task 1.3：AC-RIBBON-N01 Ribbon 刷新编号

**Files:**

- Modify: `RibbonE2E` / `NumberingRefreshE2E` 增 `-Mode Ribbon`
- Create: `automation/tests/test_ribbon_numbering_e2e.py`

**Steps:**

- [ ] **RED：** `test_ribbon_numbering_e2e.py` 断言改乱后 Ribbon 刷新 → 序列 `[1,2,3,4]`
- [ ] **验证 RED：** pytest → FAIL
- [ ] **GREEN：** NumberingRefreshE2E `-Mode Ribbon` 或 RibbonE2E 刷新步骤
- [ ] **验证 GREEN：** pytest → PASS
- [ ] **COMMIT（P1-B3）：** `test(e2e): add AC-RIBBON-N01 ribbon numbering refresh`

**验收：**

- 与 AC-N01 断言等价，且 `ribbon_refresh_clicked=true`

### Task 1.4：Smoke 脚本整合

**Files:**

- Modify: `automation/ps/Run-BatchInsertE2E-Smoke.ps1`
- Modify: `automation/lib/e2e_tiers.py`

**Steps:**

- [ ] **RED：** 改 smoke 脚本 / tier 测试，期望包含 AC-N01（可先写 `test_e2e_tiers.py` 断言 smoke 含 AC-N01）
- [ ] **验证 RED：** tier 或 smoke dry-run → FAIL
- [ ] **GREEN：** `Run-BatchInsertE2E-Smoke.ps1` + `e2e_tiers.py` 更新
- [ ] **验证 GREEN：** smoke 脚本 exit 0
- [ ] **COMMIT（P1-B4）：** `chore(e2e): add AC-N01 and register to smoke script`

**Phase 1 门禁：**


| 检查项       | 命令                                                               | 通过标准           |
| --------- | ---------------------------------------------------------------- | -------------- |
| 单元        | `dotnet test`                                                    | 全绿             |
| 期望        | `pytest tests/test_*_expectations.py -q`                         | 全绿             |
| 注册 E2E    | `pytest tests/test_register_e2e.py -m integration`               | 1/1            |
| Ribbon 插图 | `pytest tests/test_ribbon_batch_insert_e2e.py -m ui_integration` | 1/1            |
| Smoke 脚本  | `.\ps\Run-BatchInsertE2E-Smoke.ps1`                              | exit 0，≤ 5 min |


---

## Phase 2：编号扩展（P0，约 2 人日）

### Task 2.1：AC-N01a guard

**Files:**

- Modify: `automation/dotnet/NumberingRefreshE2E/Program.cs`
- Modify: `automation/lib/numbering_expectations.py`
- Create: `automation/tests/test_numbering_refresh_e2e.py` 参数化 `AC-N01a`

**Steps:**

- [ ] **RED：** expectations + pytest 参数 `AC-N01a`（无文档 / 表外光标）
- [ ] **验证 RED：** pytest → FAIL
- [ ] **GREEN：** `NumberingRefreshE2E` guard 分支
- [ ] **验证 GREEN：** pytest → PASS
- [ ] **COMMIT（P2-B1）：** `test(e2e): add AC-N01a numbering guard cases`

**验收：**

- 无文档 / 光标表外：`warnings` 含对应中文；`inline_shape_count` 不变

### Task 2.2：AC-N01b 局部刷新

**Files:**

- Modify: `NumberingRefreshE2E/DocumentAnalyzer.cs`
- Modify: `Program.cs`（光标置于第 3 张图行）

**Steps:**

- [ ] **RED：** pytest `AC-N01b` 断言第 1 行序号不变
- [ ] **验证 RED → GREEN → 验证 GREEN**
- [ ] **COMMIT（P2-B2）：** `test(e2e): add AC-N01b partial numbering refresh`

**验收：**

- 改乱第 2、3 个序号；从第 3 行刷新后，第 1 行序号不变、第 2 行起修复

### Task 2.3：AC-N02 清除后刷新

**Files:**

- Extend `NumberingRefreshE2E`：`ClearSecondDescriptionNumber`  helper
- 或调用 `TableNumberingService.ClearTableNumbering` 反射（仅清除部分）

**Steps:**

- [ ] **RED → GREEN → COMMIT（P2-B3）：** `test(e2e): add AC-N02 clear-and-refresh numbering`

**验收：**

- 清除第 2 行编号文本后刷新 → `[1,2,3,4]`

### Task 2.4：AC-COM-N01 已注册 add-in COM 入口

**Files:**

- Modify: `NumberingRefreshE2E` 或新 runner：注册后调 `target.Automation_RefreshNumbering()`
- Modify: `WordTools.Tests/ThisAddInAutomationServiceTests.cs`（已有方法存在性）

**Steps:**

- [ ] **RED → GREEN → COMMIT（P2-B4）：** `test(e2e): add AC-COM-N01 automation refresh path`

**验收：**

- 与 AC-N01 结果一致；`execution_path=com_automation_refresh`

**Phase 2 门禁：**


| 检查项                  | 通过标准                  |
| -------------------- | --------------------- |
| AC-N01～N02、N01a、N01b | pytest integration 全绿 |
| AC-COM-N01           | 注册环境下 1/1 通过          |
| 回归                   | AC-B01～B12 仍全绿        |


---

## Phase 3：失败与 UI 门禁（P1，约 3–4 人日）

### Task 3.1：AC-F01 坏图部分失败

**Files:**

- Create: `automation/assets/images/invalid/`（空文件或非图片）
- Modify: `BatchInsertE2E` 增 case `AC-F01`
- Modify: headless services：`NullFailureDetailsPresenter` → 捕获型 presenter

**Steps:**

- [ ] **RED → GREEN → COMMIT（P3-B1）：** `test(e2e): add AC-F01 partial failure with bad image`

**验收：**

- `success_count=3`，`fail_count=1`，失败列表含文件名

### Task 3.2：AC-F02 覆盖警告

**Files:**

- Modify: `BatchInsertE2E`：同一单元格插两次（或专用 fixture 文档）
- Modify: `expectations.py`

**Steps:**

- [ ] **RED → GREEN → COMMIT（P3-B2）：** `test(e2e): add AC-F02 overwrite warning`

**验收：**

- payload 或 `warnings` 含「覆盖」类摘要

### Task 3.3：AC-UI-B01 / B02

**Files:**

- Extend `BatchInsertUIE2E/UiCasePlan.cs`
- Create: `test_batch_insert_ui_guards_e2e.py`

**Steps:**

- [ ] **RED → GREEN → COMMIT（P3-B3）：** `test(e2e): add AC-UI-B01 and B02 guard dialogs`

**验收：**

- UI 路径出现与 B01/B02 相同警告文案；`inline_shape_count=0`

### Task 3.4：AC-UI-CANCEL

**Files:**

- Extend FlaUI 步骤：ProgressForm 取消按钮
- 仅标记 `@pytest.mark.standard`（不进 smoke）

**Steps:**

- [ ] **RED → GREEN → COMMIT（P3-B4）：** `test(e2e): add AC-UI-CANCEL progress form cancel`

**验收：**

- `cancelled=true`，`success_count` 在 1～3 之间

**Phase 3 门禁：**


| 检查项                  | 通过标准                       |
| -------------------- | -------------------------- |
| AC-F01/F02           | headless integration 通过    |
| AC-UI-B01/B02/CANCEL | ui_integration standard 通过 |
| 无回归                  | Phase 1–2 门禁仍满足            |


---

## Phase 4：Ribbon 辅助 + 发版清单（P2，约 2 人日，可选）

### Task 4.1：AC-R01 日志开关

**Files:**

- Create: `automation/tests/test_ribbon_logging_e2e.py`
- 读 `HKCU\Software\WordTools` 或项目 `ConfigService` 键

**验收：**

- 切换 checkbox 后注册表/配置值与 UI 一致

### Task 4.2：AC-R02 关于对话框

**验收：**

- 关于文本含 `version.json` 版本号

### Task 4.3：AC-CFG-01 配置回显

**验收：**

- 关闭再开 InsertPhotosForm，文件夹路径与选项与上次一致（同文档属性）

### Task 4.4：发版 Checklist 文档

**Files:**

- Create: `docs/superpowers/plans/RELEASE-E2E-CHECKLIST.md`

**内容：**

- smoke / standard / full 命令
- PERF compare 命令
- 安装包手动点检 3 项（安装、插图、卸载）

---

## 全局验收标准（发版 v1.3.x+ 必达）

### A. 自动化分层


| 层级                      | 发版前必跑                                              | 通过标准                                      |
| ----------------------- | -------------------------------------------------- | ----------------------------------------- |
| L0 单元                   | `dotnet test WordTools.Tests`                      | 0 失败                                      |
| L1 期望                   | `pytest tests/*expectations*.py`                   | 0 失败                                      |
| L2 Headless integration | `pytest -m "integration and standard"`             | 0 失败；含 B01–B12 + N01–N02 + F01（Phase 3 后） |
| L3 UI integration       | `pytest -m "ui_integration and standard"`          | 0 失败；含 1 条 FlaUI + COM 直连矩阵               |
| L4 Ribbon（Phase 1 后）    | `pytest tests/test_ribbon_* -m ui_integration`     | 0 失败                                      |
| L5 注册（Phase 1 后）        | `pytest tests/test_register_e2e.py -m integration` | add-in loaded                             |


### B. Smoke 时效


| 脚本                             | 目标耗时    | 包含                                                  |
| ------------------------------ | ------- | --------------------------------------------------- |
| `Run-BatchInsertE2E-Smoke.ps1` | ≤ 5 min | headless smoke + UI smoke + **AC-N01**（Phase 1.4 后） |


### C. 行为不变声明

- 本计划 **仅增测试与自动化**；若实施中发现生产缺陷，**单独 bugfix commit**，不混入 E2E commit。
- Excel 数据填充功能已移除，不在验收范围。

### D. 文档同步

- [ ] `automation/docs/BATCH-INSERT-ACCEPTANCE.md` 含完整 AC 表（REG / RIBBON / N / F / R）
- [ ] `automation/lib/e2e_tiers.py` 为分级唯一来源
- [ ] README 发版节指向 RELEASE-E2E-CHECKLIST

---

## CI / 运行策略（建议，需审批）


| 环境                                  | 跑什么                                 | 说明              |
| ----------------------------------- | ----------------------------------- | --------------- |
| GitHub hosted `ci.yml`              | L0 + L1（现有）                         | 无 Word，保持不变     |
| 自托管 / 开发机                           | L2–L5                               | 合并前人工或 nightly  |
| `integration.yml` workflow_dispatch | `-m integration` 或 `ui_integration` | 已有，文档化必跑 marker |
| 发版日                                 | Smoke + Standard 全量                 | 负责人签字 checklist |


**可选增强（需单独审批）：** 自托管 runner 加入 nightly `integration and standard`。

---

## 风险与缓解


| 风险                      | 影响               | 缓解                                               |
| ----------------------- | ---------------- | ------------------------------------------------ |
| FlaUI 脆（Ribbon 布局/ DPI） | Ribbon E2E flaky | 固定 100% DPI VM；失败附 screenshot；smoke 仅 1 条 Ribbon |
| Word 未关闭                | integration 失败   | 脚本开头 kill WINWORD；pytest skip 明确提示               |
| 反射 vs COM 双路径维护         | 成本               | Phase 2 后 headless 逐步改为 COM 入口；反射保留作快速调试         |
| 编号逻辑 Phase 2 重构         | E2E 回归           | 每 refactor Task 后跑 AC-N* 全量                      |
| 中文编码                    | 文档/脚本损坏          | 严格 AGENTS.md 编辑规则                                |


---

## 交付物清单


| 交付物                               | Phase |
| --------------------------------- | ----- |
| 新 pytest 用例与 expectations         | 1–4   |
| Matrix / E2E exe 扩展               | 1–3   |
| `e2e_tiers.py` 更新                 | 1–3   |
| `Run-BatchInsertE2E-Smoke.ps1` 更新 | 1     |
| `BATCH-INSERT-ACCEPTANCE.md`      | 1–4   |
| `RELEASE-E2E-CHECKLIST.md`        | 4     |


---

## 建议排期


| 周   | 内容                     | 里程碑                   |
| --- | ---------------------- | --------------------- |
| W1  | Phase 1 全部             | 真实 Ribbon 插图 + 注册 E2E |
| W2  | Phase 2 全部             | 编号 AC 集齐 + COM 刷新     |
| W3  | Phase 3                | 失败/门禁 UI              |
| W4  | Phase 4（可选）+ 文档 + 发版演练 | v1.3.4+ 候选            |


---

## 审批记录


| 角色     | 姓名  | 日期         | 决定                                   |
| ------ | --- | ---------- | ------------------------------------ |
| 产品/负责人 | 用户  | 2026-06-21 | ☑ 批准 Phase 1–2；☑ 严格 TDD；☑ 每批次 commit |
| 备注     |     |            | Phase 3/4 与 CI nightly 仍可按默认推进，有异议再改 |


**执行默认（未另指定时采用）：**

1. Ribbon E2E：**会话内 Register 一次**，同会话复用已注册 add-in（不每条 Live 重注册）
2. CI：**不**新增 hosted Word；integration 仍本地/自托管/checklist
3. Phase 4 / PERF：**不绑定**版本号，Phase 1–2 完成后再定 v1.3.4

**仍可选回复：**

1. 是否现在开始 **Phase 1 Task 1.1（P1-B1）**？
2. 每批次 commit 后是否 **push**（默认：仅 commit 不 push）？

---

*Plan version: 1.1 | 2026-06-21 追加 TDD + 批次 commit 约束 | 依赖：AC-N01 已落地（实施前先 commit 或纳入 P1-B4）*