# Microsoft Word 自动化测试

基于 TDD 构建的配置驱动测试框架。产品仅支持 Word 64 位；Word 32 位配置用于探测及注册拒绝验证。

## 测试分层

| 层级 | 脚本 | 占比建议 | 说明 |
|------|------|----------|------|
| 第 1 层 | `ps/Matrix.HostProbe.ps1` | 探测 | 识别 Word 安装路径与位数 |
| 第 2 层 | `ps/Matrix.Register.ps1` 等 | 70% | 一键注册/卸载/验证（优先 `Installer.Core.ps1`） |
| 第 3 层 | `ps/Matrix.SmokeInsertImage.ps1` | 10% | 冒烟（当前为宿主可启动性门禁，UI 插图待扩展） |

## 测试矩阵

| ID | 配置 | Word | 状态 |
|----|------|------|------|
| WORD-32 | `word32.json` | 32 | 仅探测，注册必须拒绝 |
| VM-03 | `word64_only.json` | **64** | **正式支持**，默认注册预览 |

索引文件：`configs/matrix_index.json`

### Word 64 专用配置

| 配置 | 用途 |
|------|------|
| `word64_only.json` | Word 64 主回归：探测→注册预览→COM 冒烟→卸载 |
| `word64_com_smoke.json` | Word64 COM 加载项检查 |
| `word64_live_register.json` | VM 快照 Live 注册/卸载 |

## 运行方式

```powershell
cd automation
pip install -r requirements.txt
python -m pytest tests -v
python run_matrix_test.py --list-envs
python run_matrix_test.py --env VM-03
python run_matrix_test.py --config configs/word64_only.json
```

默认 pytest 配置排除 `integration` 和 `ui_integration`，不会执行真实 Word、UI 或注册流程。矩阵运行器会执行配置中的阶段；涉及 COM 冒烟或 Live 注册的配置须单独授权。

## 输出

- `reports/<env>/matrix-report.json` — 总报告
- `reports/<env>/host-probe.json` — 宿主探测详情

## 与 Installer.Core.ps1 的关系

若仓库根目录存在 `Installer.Core.ps1`，探测/注册/卸载会自动走共享安装核心；否则使用 `Matrix.*.ps1` 回退逻辑。所有入口仅接受 Word，真实注册仅允许 x64。

### 新增配置

| 配置 | 用途 |
|------|------|
| `word64_com_smoke.json` | Word64 COM 加载项冒烟 |
| `word64_live_register.json` | **VM 快照专用**：Live 注册→验证→COM 冒烟→卸载 |

Live 配置会修改注册表，仅在虚拟机快照上运行。

## TDD 约定

1. 先写 `tests/` 中的 pytest 用例
2. 确认 RED（失败原因必须是功能缺失）
3. 写最小实现使 GREEN
4. 重构并保持全绿

## 虚拟机建议

在 VM 快照上运行 Live 注册/卸载；本机默认使用 `PreviewOnly` 避免污染注册表。
