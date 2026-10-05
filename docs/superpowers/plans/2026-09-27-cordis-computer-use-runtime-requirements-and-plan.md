# Cordis 风格多软件 Computer Use 运行时需求规格与执行计划

> **已迁移（2026-09-27）：** OrbiAct 已改为独立项目。本文件仅保留为历史来源，不再是实施真源，也不得从 WordTools 仓库继续执行。唯一有效的 OrbiAct 需求与执行计划位于 `D:\Project\OrbiAct\docs\superpowers\plans\2026-09-27-orbiact-requirements-and-implementation-plan.md`；WordTools 仅作为首个外部应用集成插件，通过版本化 Bridge 协议接入。

> **面向执行 Agent：** 必须使用 `subagent-driven-development`（推荐）或 `executing-plans` 按任务逐项实施；每项任务都要先写失败测试，再做最小实现，再完成独立复审。未经用户单独授权，不得提交、推送、安装依赖、下载模型或修改用户级环境。

**文档状态：** 待用户评审；本文件是需求与计划真源，尚未授权实施。

**目标：** 建设一个受 Cordis 启发、可适配多种 Windows 软件、可替换 Laya/Jev/规则决策器并支持多 Agent 安全协作的本地 Computer Use 运行时；同时保持 WordTools 的业务入口、Word COM 主 STA、设置真源和现有治理计划不被旁路。

**架构：** 外部 Supervisor 采用“微内核 + 作用域 Context + 能力 Service + 可逆 Plugin”的结构。Agent、MCP、UIA、浏览器、Office、Laya 都只是适配器或能力提供者；有副作用的操作统一进入 `OperationService`，共享资源统一经过 `LeaseService`，持久事实统一进入 `OperationStore`。WordTools 只提供窄桥接，所有 Word COM 调用继续在 Word 主 STA 上执行。

**候选技术栈：** Node.js `24.15.0`、TypeScript `5.9.x`、Cordis `4.0.0-rc.10`（仅经隔离适配层使用）、MCP `2025-11-25` 合同、Python `3.11.15`、Laya `0.3.20`、SQLite、C# / .NET Framework 4.8、xUnit、Vitest、pytest、Windows UI Automation、Microsoft Office Interop Word。

## 全局约束

- 方法论权威：`C:\Users\coxte\Desktop\Other\多入口_多真源_上帝模块治理方法论.md`。
- 现有 WordTools 架构治理计划仍由 `docs/superpowers/plans/2026-09-25-architecture-convergence-remediation-v2.md` 负责；本计划不得复制或取代其中的业务所有者。
- 当前工作区存在未提交的 Task 10/10b 改动。新运行时实施必须使用独立原子边界，不能把现有改动混入脚手架、依赖或桥接提交。
- 多物理入口允许存在；所有有副作用的 UI 操作必须收敛到唯一 `OperationService.start()`。
- 每类持久事实只有一个权威源和一个规范写入者；事件、缓存、UI 快照和模型上下文都是投影。
- Cordis 是内核实现细节，不是业务合同。业务插件不得直接向外暴露 Cordis 类型。
- 决策模型只选择候选动作，不持有鼠标、键盘、Word COM、租约或操作状态。
- Word COM 不得从任意后台线程调用；后台 IPC 线程只能写入线程安全队列、取消信号和事件存储。
- 默认测试不得弹出插件窗体、MessageBox、风险确认框或进度窗；真实 UI 验收必须独立标记并明确授权。
- 插件的监听器、Hook、子进程、模型会话、租约和临时资源必须可逆释放。
- 临时兼容层必须登记责任人、到期条件、删除目标和验证方法；不得无声续期。
- 结构验收必须分别提供冻结线、下降门、删除门和行为门证据。

---

# 第一部分：需求规格

## 1. 背景与问题

现有 Kimi Computer Use 可以观察和操作 Windows 界面，但它的公开动作仍是完整按键事件，缺少独立 `keyDown`、`keyUp`、持续按键、后台操作句柄和窗口事件流。WordTools 的批量插图是 Word 主线程上的同步业务，Agent 调用被阻塞后无法同时观察进度或可靠发出物理 Esc。

与此同时，目标已经从“验收 WordTools”扩展为：

1. 操作 Word、Excel、浏览器和普通 Windows 软件；
2. 用本地 Laya 替换或补充 Jev；
3. 允许多个 Agent 共享观察能力，但不能争抢焦点或并发写同一文档；
4. 保持操作可取消、可观测、可审计、可恢复；
5. 不把 Supervisor、事件总线或插件注册中心建设成新的上帝模块或第二真源。

因此，本项目不是“增加一个 Laya 点击器”，而是建立一个可治理的 Computer Use 能力运行时。

## 2. 假设与待确认边界

本规格基于以下假设编写；用户批准本文即表示接受这些假设，任何变更应先更新本节和受影响验收标准。

1. 第一目标平台是 Windows 11 x64；不承诺 macOS、Linux 或移动端。
2. Supervisor 作为独立本地进程运行，不嵌入 WordTools VSTO 进程。
3. 第一批应用适配器为：Mock、Windows UIA、Word、浏览器；Excel 复用 Office 设计但不在首个可用版本内实现写操作。
4. Laya 首期只进入影子模式和低风险候选选择；不会直接授权保存、发送、覆盖、删除或关闭未保存文档。
5. 多 Agent 首期指同一 Windows 用户会话中的多个客户端；不包含跨机器分布式一致性。
6. 现有 KimiCU 可以作为 UIA/输入提供者之一，但不能成为唯一执行器或操作状态真源。
7. 初期持久化使用本机 SQLite；所有模型输入、UIA 文本和截图默认不离开本机。
8. 运行时源码暂定放在本仓库 `supervisor/`，以便与 WordTools 桥接合同共同演进；若用户决定独立仓库，应保持合同和任务边界不变。

## 3. 用户与角色

| 角色 | 权限与责任 |
|---|---|
| 用户 | 发起目标、批准高风险动作、接管控制、撤销或取消任务 |
| Agent Client | 提交操作、读取快照和事件；不直接持有系统输入能力 |
| Controller Agent | 在授权范围内取得写租约、启动或取消操作 |
| Observer Agent | 可读取快照和事件，不可执行有副作用动作 |
| Supervisor | 验证合同、调度能力、维护操作状态、执行策略和审计 |
| Application Plugin | 识别软件、生成观察、声明能力；不得持久化全局操作状态 |
| Decision Provider | 对规范化候选进行选择或评分；不得产生副作用 |
| Action Provider | 执行已授权的原子动作；不得自行制定业务目标 |
| WordTools Bridge | 在 Word 主 STA 调用现有规范用例并公开结构化进度/结果 |

## 4. 范围

### 4.1 必须实现

- Cordis 风格的插件生命周期、Context 作用域、服务依赖和可逆 effect。
- 稳定的内部能力合同，屏蔽 Cordis、Laya、KimiCU 和具体 UIA 库类型。
- MCP/JSON-RPC 网关，供不同 Agent 使用同一套工具合同。
- 异步操作句柄：`start` 立即返回 `operationId`，随后通过 `get`、`wait`、`cancel`、`events` 管理。
- 多 Agent 身份、资源租约、幂等键、操作归属和显式接管。
- UIA/DOM/视觉观察统一为规范化候选模型。
- 规则、Laya、人工三种决策 Provider；Jev 保留为可选兼容 Provider，不作为硬依赖。
- Mock 120 步任务，用于验证异步、取消、事件、租约和恢复，不依赖 Word。
- WordTools IPC 桥接：后台监听、主 STA 命令泵、线程安全取消、结构化事件。
- 默认无界面测试，以及单独授权的真实 UI 验收。

### 4.2 明确不做

- 不在首版训练或微调 Laya。
- 不承诺对所有第三方软件零配置可靠操作。
- 不用截图坐标替代可用的 UIA、DOM 或 Office 业务接口。
- 不让事件总线成为状态存储，不允许监听器任意修改持久事实。
- 不将 WordTools 业务规则复制到 Supervisor。
- 不通过强杀 Word 作为正常取消机制。
- 不在首版实现跨机器租约、云端控制面或远程截图上传。
- 不在首版自动执行不可逆高风险操作。

## 5. 架构不变量

```text
INV-ENTRY-CU-001
所有有副作用的外部请求只能经 OperationService.start() 进入执行链。

INV-SOURCE-CU-001
OperationStore 是操作状态、归属、游标和最终结果的唯一权威源。

INV-WRITER-CU-001
只有 OperationManager 可以迁移操作状态；插件只能返回结果或发布观察事件。

INV-LEASE-CU-001
同一 resourceId 同一时刻最多存在一个有效写租约。

INV-DECISION-CU-001
DecisionProvider 只能返回候选、置信度和理由，不能执行动作或修改状态。

INV-ACTION-CU-001
ActionProvider 只能执行已通过 PolicyService 授权且绑定当前观察版本的动作。

INV-STA-WORD-001
所有 Word COM 读取和写入都在 Word 主 STA；IPC、取消和事件查询不得调用 COM。

INV-SCOPE-CU-001
Agent、Session、Operation 与 Application Context 隔离，禁止跨作用域读取可变状态。

INV-EFFECT-CU-001
每个运行时副作用必须有对应 disposer，卸载后不得遗留 Hook、租约、监听器或进程。

INV-EVIDENCE-CU-001
构建、合同、Mock、真实应用、真实 UI 和物理输入证据必须分层记录，互不替代。
```

## 6. 目标逻辑架构

```text
Codex / Kimi / Other Agents
             │ MCP / JSON-RPC
             ▼
        Gateway Plugin
             │
             ▼
┌───────────────────────────────────────────┐
│ Cordis-compatible Runtime Kernel          │
│ Context │ Service Registry │ Events       │
│ Effects │ Scope Lifecycle  │ Dependency   │
└───────────────────────────────────────────┘
             │ stable capability contracts
   ┌─────────┼──────────┬───────────┐
   ▼         ▼          ▼           ▼
Operation  Lease      Policy     Persistence
Manager    Service    Service    / Audit Store
   │
   ├── Observation Providers
   │   ├── Windows UIA
   │   ├── Browser DOM
   │   ├── Office profile
   │   └── Visual fallback
   ├── Decision Providers
   │   ├── Rules
   │   ├── Laya local service
   │   ├── Jev compatibility
   │   └── Human approval
   └── Action Providers
       ├── Windows input
       ├── Browser actions
       ├── KimiCU adapter
       └── WordTools bridge
```

## 7. Context 与生命周期

```text
RootContext
└── HostContext(hostId)
    ├── SharedContext
    │   ├── PersistenceService
    │   ├── LayaProcessService
    │   └── TelemetryService
    ├── AgentContext(agentId, sessionId)
    │   └── OperationContext(operationId)
    │       └── ApplicationContext(applicationId, resourceId)
    └── AgentContext(...)
```

- `RootContext` 只负责配置和全局生命周期。
- `SharedContext` 可以共享无会话可变状态的昂贵能力，例如单例 Laya 模型进程。
- `AgentContext` 持有身份、权限和会话级预算。
- `OperationContext` 持有操作取消源、事件游标、当前状态和资源租约引用。
- `ApplicationContext` 持有一次操作绑定的窗口、文档指纹和观察版本。
- 子 Context 销毁时按逆序释放 effect；任何释放失败都写入审计，但不得阻止其余资源释放。

## 8. 稳定能力合同

内部合同定义在 `supervisor/packages/contracts`，不得引用 Cordis、具体 SDK、Python 类型或 Office COM 类型。

```typescript
export type OperationState =
  | 'QUEUED' | 'STARTING' | 'RUNNING' | 'CANCELLING'
  | 'CANCELLED' | 'COMPLETED' | 'FAILED' | 'RECOVERY_FAILED';

export interface StartOperationInput {
  agentId: string;
  sessionId: string;
  idempotencyKey: string;
  applicationId: string;
  resourceId: string;
  capability: string;
  parameters: unknown;
  expectedObservationVersion?: string;
}

export interface OperationRecord {
  operationId: string;
  ownerAgentId: string;
  state: OperationState;
  resourceId: string;
  createdAt: string;
  updatedAt: string;
  progress?: { current: number; total?: number; message?: string };
  result?: unknown;
  error?: { code: string; message: string; retryable: boolean };
  lastEventSequence: number;
}

export interface DecisionResult {
  candidateId: string | null;
  confidence: number;
  providerId: string;
  modelVersion?: string;
  disposition: 'SELECTED' | 'ABSTAINED' | 'NEEDS_APPROVAL';
  reasonCode: string;
}
```

对外最小工具面固定为：

```text
observe(applicationId, resourceId?)
listCapabilities(applicationId)
startOperation(input) -> operationId
getOperation(operationId)
waitOperation(operationId, afterSequence, timeoutMs)
cancelOperation(operationId, reason)
listOperationEvents(operationId, afterSequence, limit)
acquireControl(resourceId, idempotencyKey)
releaseControl(leaseId)
```

`cancelOperation` 表示“请求合作式取消”，返回已接收不等于已取消；只有权威状态进入 `CANCELLED` 才证明取消完成。

## 9. 事件语义

| 事件类别 | 分发模式 | 是否能改变权威事实 |
|---|---|---|
| 遥测、窗口变化、进度通知 | `emit` | 否 |
| 多观察器采集 | `parallel` | 否 |
| 请求标注和策略包装 | `waterfall` | 只能返回新请求，不直接写库 |
| 状态迁移副作用 | `serial` | 只有 OperationManager 可提交迁移 |
| 拒绝或人工确认 | `bail` | 只能阻止执行 |
| 点击、输入、保存、取消 | Service 方法 | 由唯一执行路径完成 |

事件必须包含 `eventId`、`operationId`、`sequence`、`type`、`occurredAt`、`producerId` 和结构化 payload。事件顺序只在单个 operation 内保证；跨 operation 不提供全局顺序。

## 10. 权威源与写入者登记

| 概念 | 权威源 | 规范写入者 | 允许投影 | 禁止项 |
|---|---|---|---|---|
| 操作状态与结果 | `OperationStore` | `OperationManager` | MCP 响应、UI 状态、事件流 | 插件自行标记完成 |
| 幂等映射 | `OperationStore` | `OperationManager` | 查询索引 | 网关内存字典成为真源 |
| 写租约 | `LeaseStore` | `LeaseService` | Agent 控制状态 | ActionProvider 私有锁替代租约 |
| Agent 权限 | `AgentRegistry` | `AgentAdministrationService` | Policy 输入 | 插件自行提升权限 |
| 风险决策 | `PolicyService` | 策略配置写入器 | 审批记录 | Laya 置信度直接授权高风险动作 |
| 当前 UI 观察 | 对应 Observer 的版本化快照 | 对应 Observer | Decision 输入 | 跨版本复用候选坐标 |
| 应用能力档案 | `ApplicationProfileStore` | Profile 管理器 | 适配器缓存 | 各插件手写冲突规则 |
| 决策结果 | `DecisionRecordStore` | `DecisionService` | 审计、评估集 | 模型输出覆盖操作结果 |
| Word 文档内容 | Word 文档 | WordTools 规范用例 | UIA/快照/收据 | Supervisor 复制业务状态 |
| WordTools 业务规则 | WordTools 领域/应用服务 | 既有规范 owner | Bridge DTO | Bridge 重写插图或编号规则 |

## 11. 功能需求

### FR-KERNEL：运行时内核

- FR-KERNEL-001：插件通过稳定 key 注册能力，消费者不得导入具体 Provider。
- FR-KERNEL-002：插件声明硬依赖和可选依赖；启动顺序由依赖图决定。
- FR-KERNEL-003：缺失硬依赖时插件保持未激活并返回结构化诊断，不得部分启动。
- FR-KERNEL-004：注册、监听、Hook、子进程和租约都有可重复调用的 disposer。
- FR-KERNEL-005：支持 Root、Host、Agent、Operation、Application 五级作用域。
- FR-KERNEL-006：Cordis 升级不得改变 `contracts` 包公开类型；不兼容升级先经过合同测试。

### FR-OP：操作管理

- FR-OP-001：`startOperation` 在 500 ms 内返回句柄，不等待长任务完成。
- FR-OP-002：同一 `agentId + idempotencyKey` 重试返回同一操作，不重复执行。
- FR-OP-003：状态只允许按规定状态机迁移，终态不可回退。
- FR-OP-004：每次迁移与进度更新都生成递增 sequence。
- FR-OP-005：`waitOperation` 必须有界等待，超时返回当前快照，不永久占用 Agent 调用。
- FR-OP-006：运行时重启后可以恢复终态和审计；未完成操作进入可解释的恢复状态，不伪报成功。

### FR-LEASE：多 Agent 协作

- FR-LEASE-001：同一 `resourceId` 最多一个有效写租约，允许多个只读观察者。
- FR-LEASE-002：写租约包含 owner、版本、TTL、heartbeat 和 fencing token。
- FR-LEASE-003：过期 owner 的旧 fencing token 不能继续执行动作。
- FR-LEASE-004：非 owner 只能请求取消；是否允许由 Policy 决定。
- FR-LEASE-005：强制接管必须有用户授权或明确的租约过期证据。
- FR-LEASE-006：Agent 断开不会立即释放正在恢复的操作租约；由状态机完成清理。

### FR-OBSERVE：多软件观察

- FR-OBSERVE-001：每次观察返回应用、窗口、焦点、候选控件和 observationVersion。
- FR-OBSERVE-002：候选统一包含 role、name、state、bounds、supportedActions、source 和稳定指纹。
- FR-OBSERVE-003：优先级固定为专用业务接口 > DOM > UIA > OCR/视觉 > 坐标回退。
- FR-OBSERVE-004：窗口、焦点或观察版本变化时，旧动作默认失效。
- FR-OBSERVE-005：敏感字段在进入日志或模型前按策略脱敏。
- FR-OBSERVE-006：应用不支持某种观察方式时返回 capability gap，不得伪造空成功。

### FR-DECISION：Laya 与可替换决策

- FR-DECISION-001：DecisionService 接收规范化目标、候选和策略上下文，返回 `DecisionResult`。
- FR-DECISION-002：首期 Provider 优先级为确定性规则、Laya、人工确认；优先级由 Profile 配置。
- FR-DECISION-003：Laya 低置信度、候选冲突或输入截断时必须 `ABSTAINED`。
- FR-DECISION-004：Laya 模型由共享进程加载，Agent 间不共享提示和可变会话状态。
- FR-DECISION-005：影子模式记录 Laya 选择但不执行，用于离线准确率和校准评估。
- FR-DECISION-006：决策记录包含 Provider、模型/规则版本、输入摘要、候选集合散列和结果。
- FR-DECISION-007：Jev 兼容 Provider 如保留，只能实现相同合同，不得产生第二条动作路径。

### FR-ACTION：动作与策略

- FR-ACTION-001：动作执行前重新校验租约、权限、焦点、窗口和 observationVersion。
- FR-ACTION-002：动作分为 READ_ONLY、REVERSIBLE_WRITE、DESTRUCTIVE、EXTERNAL_COMMIT 四级风险。
- FR-ACTION-003：保存、发送、覆盖、删除、关闭未保存内容默认需要人工确认。
- FR-ACTION-004：Windows 输入 Provider 最终需支持 click、type、press、keyDown、keyUp、hold 和 releaseAll。
- FR-ACTION-005：异常或 Context 销毁时必须 best-effort 释放所有按键和鼠标状态。
- FR-ACTION-006：每个动作后重新观察；禁止基于长动作前的坐标序列盲目连续执行。

### FR-WORD：WordTools 桥接

- FR-WORD-001：后台 IPC 接收 `start/status/cancel/events`，不得在监听线程访问 Word COM。
- FR-WORD-002：主 STA 命令泵调用现有 `InsertPhotosOrchestrator`/规范用例，不复制业务逻辑。
- FR-WORD-003：取消请求只更新注入的 `ICancellationSignal` 或后续稳定合同，不模拟成业务成功。
- FR-WORD-004：批量插图进度、窗口生命周期、结果和恢复状态写入结构化事件。
- FR-WORD-005：Word 关闭、文档切换或指纹变化时操作停止并进入明确失败/恢复状态。
- FR-WORD-006：Bridge 卸载时停止接收新命令、取消可取消任务、释放监听资源，不强制关闭用户文档。
- FR-WORD-007：自动化入口仍需通过现有 gate；Supervisor 不能绕过 WordTools 权限、风险确认和恢复逻辑。

### FR-GATEWAY：Agent 接入

- FR-GATEWAY-001：不同 Agent 使用同一工具 schema、错误码和状态语义。
- FR-GATEWAY-002：网关只做身份、schema、限流和结果映射，不持有领域状态。
- FR-GATEWAY-003：所有输入采用严格 schema，未知字段按版本策略拒绝或忽略并记录。
- FR-GATEWAY-004：错误统一为 `code/message/retryable/details`，不得把堆栈或敏感路径暴露给普通 Agent。
- FR-GATEWAY-005：工具合同只做向后兼容的可选字段扩展；破坏性变化必须新版本和迁移期。

## 12. 非功能需求

### 安全与隐私

- 默认仅监听 loopback 或本地命名管道；不得默认暴露局域网端口。
- 每个 Agent 有独立身份和权限；所有写操作记录发起者、授权者和执行者。
- 截图、OCR 文本、文档内容默认不发送外部服务；启用远端 Provider 必须单独授权。
- 插件采用 capability allowlist；未声明能力不能调用系统输入或持久化服务。
- 日志不得记录密钥、完整敏感文档文本或未经脱敏的剪贴板内容。

### 可靠性

- 终态写入、结果与最后事件在同一持久化事务内提交。
- 进程异常退出后不得把 RUNNING 自动改为 COMPLETED。
- 重复取消、重复释放和重复 disposer 必须幂等。
- Provider 超时不导致内核永久阻塞；每个外部调用有截止时间和取消路径。
- 单个插件失败不能破坏其他 Context 的清理。

### 性能

- 无模型的 `observe` P95 目标小于 1 秒；首期作为测量目标，不作为发布硬门。
- 已加载 Laya 后单次候选决策 P95 目标小于 500 ms；冷启动独立记录。
- `getOperation` P95 小于 100 ms；事件页默认最多 200 条。
- UIA 快照必须有大小和深度预算，超出时返回截断标记。

### 可维护性

- 每个插件只拥有一个变化原因；禁止 `Manager`/`Helper` 接收无归属逻辑。
- 新 Provider 不应修改 OperationManager、LeaseService 或 Gateway 核心代码。
- 新应用适配器不得创建新的操作状态真源或策略引擎。
- 公开合同有契约测试、示例和兼容性说明。

## 13. 状态机

```text
QUEUED → STARTING → RUNNING → COMPLETED
                     │
                     ├→ CANCELLING → CANCELLED
                     │                 │
                     │                 └─ 终态
                     ├→ FAILED
                     └→ RECOVERY_FAILED
```

规则：

- `cancel requested` 是事件，不是终态。
- RUNNING 中出现业务错误时，即使同时收到取消，也不得把错误降级为普通 CANCELLED。
- 回滚失败优先级高于原始失败，最终为 RECOVERY_FAILED，并保留两个错误。
- COMPLETED、CANCELLED、FAILED、RECOVERY_FAILED 都是不可逆终态。
- 状态迁移采用 compare-and-swap 版本号；旧 worker 不得覆盖新状态。

## 14. 软件适配等级

| 等级 | 观察/执行方式 | 首版承诺 |
|---|---|---|
| L1 专用业务接口 | WordTools Bridge、应用 API | 最高可靠性，完整合同验收 |
| L2 DOM | 浏览器可访问 DOM | 结构化观察和动作 |
| L3 UIA | 标准 Windows 控件 | 控件级观察和原子动作 |
| L4 视觉 | 自绘、Canvas、远程桌面 | 只做实验性能力，默认需确认 |
| L5 坐标回退 | 仅屏幕坐标 | 不作为无人值守发布能力 |

应用 Profile 必须声明实际等级和 capability gap，不能用 L4/L5 的成功样例冒充 L1/L2 的可靠性。

## 15. 测试策略与证据分层

| 层级 | 证明内容 | 不证明内容 |
|---|---|---|
| 合同单元测试 | 类型、状态机、策略、幂等、租约 | 真实 UI 可操作 |
| 插件生命周期测试 | inject、scope、effect、teardown | 应用业务正确 |
| Mock 120 步集成 | 异步、取消、事件、并发、恢复 | Word COM 或物理按键 |
| UIA/DOM 自动化 | 控件发现、动作绑定、焦点重验 | WordTools 业务规则 |
| 真实 Word 无界面 | Bridge、主 STA、业务用例、结构结果 | 插件界面可用性 |
| 真实 Word UI | 窗口、进度、键盘、用户路径 | 安装器和其他软件 |
| 多 Agent 竞争 | 租约、fencing、接管、幂等 | 跨机器一致性 |
| 人工可访问性 | 屏幕阅读、键盘焦点、文案 | 自动化内部结构 |

默认 CI/本地验证不得弹出插件界面。真实 UI 套件使用独立命令、单进程串行执行并记录 Word 版本、插件版本、commit、窗口可见性和收据路径。

## 16. 完成标准

### 冻结线

- 不新增 WordTools 业务旁路、第二写入者或 Forms 依赖。
- Cordis/Laya 类型不泄漏到 `contracts` 和 WordTools 领域合同。
- 默认测试保持无界面，不读写未授权的真实用户状态。

### 下降门

- Agent 直连 ActionProvider 的路径从任何临时 POC 数量降为 0。
- 多个插件私有操作状态降为统一 OperationStore。
- 多个输入锁降为 LeaseService 单一写租约。

### 删除门

- Mock/POC 的同步长调用入口被异步句柄合同取代并删除。
- Laya 进入执行模式前，旧的硬编码第二决策入口删除或降为同一 Provider 合同。
- Word Bridge 上线时，任何临时 COM 后台线程实现必须物理删除。

### 行为门

- Mock 120 步任务可在第 30–50 步取消，事件严格出现 requested、acknowledged、closed、CANCELLED。
- 两个 Agent 同时争抢同一 resource 时只有一个得到写租约，失效 fencing token 无法执行。
- Laya 影子评估达到批准阈值后才允许低风险执行；未达标可保持规则/人工路径而不阻塞内核交付。
- 真实 Word 批量插图通过 start/status/cancel/events 运行，取消和恢复结果与现有 WordTools 语义一致。
- UIA、浏览器和 Word 至少各有一条真实行为路径，证明架构不是 Word 专用硬编码。

## 17. 边界规则

### 始终执行

- 写代码前重新读取目标文件和工作树状态。
- 先写失败测试，再做最小实现。
- 每个 Provider 通过相同合同测试。
- 每个阶段更新权威登记、迁移清单和证据状态。
- 使用 CodeGraph/调用图确认 WordTools 接入路径。

### 必须先询问

- 安装 Node/Python 包、下载 Laya 模型或修改用户级 Kimi 插件。
- 启动可见 Word/Excel/浏览器或执行真实键盘输入。
- 新增公网监听、远端模型、遥测上传或凭据存储。
- 修改现有公开自动化入口、安装器或 COM 注册。
- 提交、推送、创建分支或发布包。

### 永不执行

- 从后台线程直接调用 Word COM。
- 以强杀用户 Word 进程作为常规取消或清理。
- 让 Laya 输出绕过 Policy、Lease 或 observationVersion 校验。
- 用事件日志、内存缓存或 UI 状态覆盖 OperationStore。
- 为让门禁通过而扩大白名单、放宽结构预算或隐藏失败测试。

## 18. 官方依据

- Cordis 官方仓库说明其目标是“时空可组合性”，同时明确当前 API 仍在活跃开发、尚不稳定，因此必须经本项目适配层隔离：<https://github.com/cordiverse/cordis>
- DeepSeek Harness 的 Cordis 入门定义了插件、Context、`inject`、类型化事件和可逆 effect：<https://deepseek-harness.github.io/deepseek-harness/reference/cordis-primer>
- Cordis 当前核心包候选版本为 `4.0.0-rc.10`：<https://github.com/cordiverse/cordis/blob/main/packages/core/package.json>
- Laya `0.3.20` 要求 Python 3.10+，支持本地服务和 MCP 可选依赖：<https://github.com/NandhaKishorM/laya/blob/main/pyproject.toml>
- Office 对象模型不是线程安全模型，后台调用仍会被主 STA 序列化；桥接必须保留 Word 主 STA 边界：<https://learn.microsoft.com/en-us/visualstudio/vsto/threading-support-in-office>
- MCP Tasks 提供可查询、可取消的长任务方向，但取消是合作式语义；本项目仍以自身 OperationStore 为最终状态权威：<https://modelcontextprotocol.io/specification/2025-11-25/basic/utilities/tasks>

---

# 第二部分：执行计划

## 19. 目标目录与责任

```text
supervisor/
├── package.json                       # 唯一 Node workspace 入口和命令
├── pnpm-lock.yaml                     # Node 依赖锁定真源
├── tsconfig.json                      # TypeScript 编译基线
├── packages/
│   ├── contracts/                     # 稳定 DTO、错误码、状态机类型
│   ├── runtime-core/                  # Cordis 隔离、Context、effect、服务注册
│   ├── operation-manager/             # 操作状态、幂等、事件提交
│   ├── lease-service/                 # 多 Agent 租约和 fencing
│   ├── persistence-sqlite/            # Operation/Lease/Event 唯一存储适配器
│   ├── policy-engine/                 # 风险分级、权限和人工确认裁决
│   ├── gateway-mcp/                   # MCP/JSON-RPC 物理入口
│   ├── observer-windows-uia/          # Windows UIA 观察 Provider
│   ├── observer-browser/              # DOM 观察与浏览器动作 Provider
│   ├── action-windows/                # Windows 输入 Provider
│   ├── decision-rules/                # 确定性规则 Provider
│   ├── decision-laya/                 # Laya HTTP/MCP 客户端 Provider
│   ├── application-word/              # Word Profile 与 Bridge 客户端
│   └── test-host/                     # Mock 120 步应用和合同测试宿主
└── tests/
    ├── contracts/
    ├── integration/
    └── acceptance/

laya-service/
├── pyproject.toml                     # Python 依赖和命令真源
├── src/laya_service/                  # 无状态本地决策服务
└── tests/                             # schema、并发、超时和脱敏测试

WordTools/Services/AutomationBridge/
├── WordAutomationBridgeHost.cs        # 生命周期组合，不含业务规则
├── WordAutomationPipeServer.cs        # 后台 IPC，只处理 DTO
├── WordStaCommandPump.cs              # Word 主 STA 队列调度
├── WordOperationRegistry.cs           # 运行中句柄到取消/事件端口映射
└── WordAutomationContracts.cs         # Bridge 内部 DTO
```

如果任一任务需要单次修改超过 5 个生产文件，必须继续拆分；上图是最终目标，不代表一次性创建全部空文件。

## 20. 依赖图与执行顺序

```text
合同与基线
   ↓
Runtime Core ───────────────┐
   ↓                        │
Operation Store → Lease ────┤
   ↓                        │
Mock 120 步端到端           │
   ↓                        │
MCP Gateway                 │
   ├→ UIA / Windows Input   │
   ├→ Browser               │
   ├→ Laya Shadow           │
   └→ Word Bridge ← Word STA Spike
                 ↓
       多 Agent / 真实软件验收
                 ↓
       删除临时路径与发布判定
```

合同冻结前不能并行实现 Provider。合同冻结后，UIA、浏览器、Laya 影子服务可以并行；Word Bridge 必须等待主 STA spike 和现有 Task 10/10b 原子边界明确。

## 21. Task 0：现场基线、ADR 与 Task Contract

**文件：**

- 新建：`docs/architecture/adr/2026-09-27-cordis-computer-use-runtime.md`
- 新建：`docs/architecture/computer-use-authority-register.md`
- 修改：`docs/architecture/architecture-migration-ledger.md`
- 测试：不修改生产代码。

**产出合同：** 确认运行时位置、Cordis 隔离边界、权威登记、例外租约格式和与 V2 计划的依赖关系。

- [ ] 重新记录分支、HEAD、工作树、CodeGraph 状态和现有 Task 10/10b 未提交范围。
- [ ] 使用 CodeGraph 重算 `ThisAddIn` 自动化入口、`InsertPhotosOrchestrator`、`BatchInsertRunSession`、`ICancellationSignal` 调用链。
- [ ] 在 ADR 中比较“实际使用 Cordis”与“仅复刻语义”两个方案；首选实际 Cordis + 隔离适配层，回退条件为 RC API 无法稳定通过生命周期合同测试。
- [ ] 建立本计划的权威源登记，不复制 WordTools 既有业务权威。
- [ ] 登记 `EX-CU-001`：Cordis RC 依赖；退出条件为稳定版或适配层合同覆盖完成，禁止业务包直接引用 Cordis。
- [ ] 运行 `git diff --check`；确认只新增/修改架构文档。

**验收：** ADR 明确 Go/No-Go，台账区分“计划已批准”和“实施已完成”，现有工作树没有被混入。

## 22. Task 1：冻结公开合同与错误语义

**文件：**

- 新建：`supervisor/packages/contracts/src/index.ts`
- 新建：`supervisor/packages/contracts/src/schemas.ts`
- 新建：`supervisor/packages/contracts/test/contracts.test.ts`
- 新建：`supervisor/package.json`
- 新建：`supervisor/tsconfig.json`

**接口：** 产生第 8 节列出的 Operation、Observation、Decision、Lease、Event DTO 和统一错误结构。

- [ ] 写失败测试：非法状态值、缺失幂等键、空 resourceId、越界 confidence、未知风险等级均拒绝。
- [ ] 写失败测试：序列化再解析保持字段一致，未知可选字段符合版本策略。
- [ ] 实现纯类型与 schema，不依赖 Cordis、SQLite、MCP 或 Laya。
- [ ] 增加 `contractVersion = "1.0"` 和单一错误码表。
- [ ] 运行 `pnpm --dir supervisor test --filter contracts` 和 `pnpm --dir supervisor typecheck`。

**验收：** 合同包零框架依赖；后续任务只依赖这里定义的类型。

## 23. Task 2：实现 Cordis 隔离内核

**文件：**

- 新建：`supervisor/packages/runtime-core/src/runtime.ts`
- 新建：`supervisor/packages/runtime-core/src/context.ts`
- 新建：`supervisor/packages/runtime-core/src/effects.ts`
- 新建：`supervisor/packages/runtime-core/test/lifecycle.test.ts`
- 修改：`supervisor/package.json`

**接口：** `Runtime.mount(plugin)`、`Context.provide(key, service)`、`Context.require(key)`、`Context.effect(register)`、`Context.dispose()`。

- [ ] 先写失败测试：缺少硬依赖不启动、依赖就绪后启动、子 Context 隔离、dispose 逆序且幂等。
- [ ] 先写失败测试：插件启动中途失败时已登记 effect 全部回收。
- [ ] 在唯一适配器文件中包装 Cordis `Context/Service/effect`；对外只返回本项目接口。
- [ ] 加入运行时诊断快照，但诊断不得成为服务状态真源。
- [ ] 运行生命周期测试 100 次，确认无监听器累积。

**No-Go：** 业务测试必须导入 Cordis 类型，或 Cordis RC 不能稳定卸载。触发时保留合同，切换为最小自有内核，不扩散兼容层。

## 24. Task 3：OperationStore 与状态机

**文件：**

- 新建：`supervisor/packages/operation-manager/src/state-machine.ts`
- 新建：`supervisor/packages/operation-manager/src/operation-manager.ts`
- 新建：`supervisor/packages/persistence-sqlite/src/operation-store.ts`
- 新建：`supervisor/packages/operation-manager/test/operation-manager.test.ts`
- 新建：`supervisor/packages/persistence-sqlite/test/recovery.test.ts`

**接口：** `start/get/wait/requestCancel/appendProgress/complete/fail`；只有 `OperationManager` 可调用 store 的状态迁移事务。

- [ ] 写状态迁移表驱动失败测试，覆盖所有非法回退和终态不可逆。
- [ ] 写幂等并发测试：相同 key 只创建一个 operation。
- [ ] 写错误优先级测试：取消+错误、错误+回滚失败、成功+恢复失败。
- [ ] 实现 SQLite 事务：状态、版本、结果和最后事件 sequence 原子提交。
- [ ] 写崩溃恢复测试：RUNNING 重启后进入可解释的 FAILED/恢复待定状态，不得 COMPLETED。

**验收：** OperationStore 是唯一状态真源；事件删除后仍能查询最终状态，状态投影删除后可重建。

## 25. Task 4：租约与多 Agent fencing

**文件：**

- 新建：`supervisor/packages/lease-service/src/lease-service.ts`
- 新建：`supervisor/packages/persistence-sqlite/src/lease-store.ts`
- 新建：`supervisor/packages/lease-service/test/lease-service.test.ts`
- 新建：`supervisor/tests/integration/two-agent-contention.test.ts`

**接口：** `acquire/heartbeat/release/validate/takeover`，返回递增 fencing token。

- [ ] 写两个 Agent 同时 acquire 的竞争测试，断言只有一个成功。
- [ ] 写 TTL 过期后接管测试，断言旧 token 无法执行。
- [ ] 写重复 release、断线、操作恢复期间的幂等测试。
- [ ] 实现 LeaseService，ActionProvider 只消费验证结果，不维护私有锁。
- [ ] 将租约事件写入审计，不把事件流作为租约权威。

**验收：** 同一 resource 单写者；observer 不需写租约；强制接管有授权证据。

## 26. Task 5：Mock 120 步垂直切片

**文件：**

- 新建：`supervisor/packages/test-host/src/mock-operation-provider.ts`
- 新建：`supervisor/packages/test-host/src/mock-observer.ts`
- 新建：`supervisor/tests/integration/mock-120-step.test.ts`
- 修改：`supervisor/packages/operation-manager/src/operation-manager.ts`

**接口：** `MockOperationProvider.start(context)` 每步检查取消信号并发布进度，支持可注入失败和恢复失败。

- [ ] 写第 30–50 步随机取消测试，固定随机种子并断言事件顺序。
- [ ] 写取消请求但 Provider 忽略时的超时测试，状态保持 CANCELLING，不伪报 CANCELLED。
- [ ] 写运行失败、恢复成功和恢复失败测试。
- [ ] 实现最小 Provider，并验证 Context dispose 后后台任务和计时器归零。
- [ ] 连续运行 100 轮，保存成功率、耗时和资源泄漏基线。

**里程碑 M1：** 在接入任何真实软件前，异步、取消、事件、恢复和多 Agent 租约全部可证明。

## 27. Task 6：MCP/JSON-RPC 网关

**文件：**

- 新建：`supervisor/packages/gateway-mcp/src/server.ts`
- 新建：`supervisor/packages/gateway-mcp/src/tool-mappers.ts`
- 新建：`supervisor/packages/gateway-mcp/test/tools.test.ts`
- 新建：`supervisor/tests/integration/mcp-mock-operation.test.ts`

**接口：** 暴露第 8 节工具面；网关调用 Operation/Lease/Observation 服务，不访问 SQLite。

- [ ] 写 schema、身份缺失、未知操作、超时和权限错误映射测试。
- [ ] 写 `start` 立即返回、`wait` 有界、`cancel` 合作式的端到端测试。
- [ ] 实现 stdio 入口；HTTP/网络入口不在首版范围。
- [ ] 证明两个独立 MCP Client 可观察同一 operation，但只有租约 owner 可写。
- [ ] 对 MCP SDK 做适配层封装，禁止合同包引用 SDK 类型。

**验收：** 所有 Agent 共享同一物理协议入口和同一业务操作路径。

## 28. Task 7：Windows UIA 观察与输入安全

**文件：**

- 新建：`supervisor/packages/observer-windows-uia/src/observer.ts`
- 新建：`supervisor/packages/observer-windows-uia/src/normalizer.ts`
- 新建：`supervisor/packages/action-windows/src/action-provider.ts`
- 新建：`supervisor/packages/observer-windows-uia/test/normalizer.test.ts`
- 新建：`supervisor/tests/acceptance/windows-uia-fixture.test.ts`

**接口：** `observe()` 返回带版本候选；`execute()` 要求有效租约、观察版本和焦点断言。

- [ ] 用自有测试窗口写 UIA 归一化测试，不启动 Word。
- [ ] 写窗口切换、焦点变化、控件消失和 stale observation 拒绝测试。
- [ ] 实现 click/type/press；keyDown/keyUp/hold 在具备可靠清理测试前保持 capability gap。
- [ ] 实现 `releaseAll()` 并在 dispose/异常路径测试调用。
- [ ] 默认 acceptance 使用隐藏或最小化 fixture，不弹插件界面。

**验收：** UIA Provider 只执行原子动作，不保存操作状态或选择业务目标。

## 29. Task 8：Laya 本地服务与影子评估

**文件：**

- 新建：`laya-service/pyproject.toml`
- 新建：`laya-service/src/laya_service/server.py`
- 新建：`laya-service/tests/test_contract.py`
- 新建：`supervisor/packages/decision-laya/src/provider.ts`
- 新建：`supervisor/packages/decision-laya/test/provider.test.ts`

**接口：** 无状态 `POST /v1/decide` 或等价本地 IPC，输入候选和目标，输出 `DecisionResult`。

- [ ] 先用 fake Laya 响应写 schema、超时、断路、ABSTAIN 和脱敏测试。
- [ ] 经用户授权后安装 Laya `0.3.20` 并锁定模型 checkpoint、SHA-256 和许可证记录。
- [ ] 实现单例模型进程和并发队列；请求间不保留 Agent 上下文。
- [ ] 从 UIA fixture、浏览器 fixture 和 Word 只读快照建立版本化评估集。
- [ ] 影子运行至少 200 个候选选择样例，报告 top-1、拒答率、危险误选率和按软件分层结果。
- [ ] 在用户批准阈值前保持 `shadowOnly=true`；不得以总体准确率掩盖危险动作误选。

**Go 建议：** 低风险候选 top-1 ≥95%，危险动作误选为 0，低置信度可稳定 ABSTAIN。阈值最终由用户在评估报告中批准。

## 30. Task 9：浏览器第二应用垂直切片

**文件：**

- 新建：`supervisor/packages/observer-browser/src/browser-provider.ts`
- 新建：`supervisor/packages/observer-browser/src/dom-normalizer.ts`
- 新建：`supervisor/packages/observer-browser/test/dom-normalizer.test.ts`
- 新建：`supervisor/tests/acceptance/browser-form.test.ts`

**接口：** 复用 Observation/Decision/Action 合同；DOM Provider 不创建第二套 operation 或 policy。

- [ ] 构建本地静态表单 fixture，覆盖按钮、输入、禁用控件、动态重渲染和确认对话框。
- [ ] 证明 DOM 候选与 UIA 候选映射到相同规范模型。
- [ ] 证明 DOM 版本变化会使旧动作失效。
- [ ] 用规则 Provider 完成一条只读和一条可逆写路径。
- [ ] Laya 仅影子记录同一路径，不影响动作结果。

**里程碑 M2：** Mock、Windows UIA、浏览器三类 Provider 共用合同，证明运行时不是 Word 专用框架。

## 31. Task 10：Word 主 STA 调度 spike

**文件：**

- 新建：`WordTools/Services/AutomationBridge/WordStaCommandPump.cs`
- 新建：`WordTools.Tests/WordStaCommandPumpTests.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** `Post(Func<WordOperationResult>)` 只允许在捕获的 Word 主 STA 消费；测试替身验证线程和顺序，不启动可见 Word。

- [ ] 先写失败测试：后台 enqueue 不执行 COM callback，只有主 STA pump tick 执行。
- [ ] 写 FIFO、单消费者、异常隔离、停止接收和 dispose 测试。
- [ ] 实现基于 Word 主消息循环的最小 command pump；不得引入后台 COM 调用。
- [ ] 在独立授权的隐藏 Word 实验中记录线程 apartment、启动返回时间和退出清理。
- [ ] 若无法稳定证明主 STA，则 No-Go：不进入 Bridge 实现，保留 Mock/Laya/UIA 成果并复审接入方案。

**依赖：** 当前 Task 10/10b 改动已形成独立可回滚边界；不得混合提交。

## 32. Task 11a：WordTools IPC 合同与 Pipe Server

**文件：**

- 新建：`WordTools/Services/AutomationBridge/WordAutomationContracts.cs`
- 新建：`WordTools/Services/AutomationBridge/WordAutomationPipeServer.cs`
- 新建：`WordTools.Tests/WordAutomationBridgeContractTests.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** 本地命名管道 `start/status/cancel/events`；Pipe 线程只操作 DTO、线程安全状态和取消信号。

- [ ] 写畸形消息、重复 start、未知 operation、重复 cancel 和客户端断线测试。
- [ ] 写静态/架构测试，禁止 Pipe Server 引用 `Microsoft.Office.Interop.Word`。
- [ ] 实现最小 server、认证随机 nonce 和消息大小上限。
- [ ] 为生产与测试项目显式登记新增编译输入，测试扫描集合以项目文件为权威。
- [ ] dispose 时停止接收并释放管道；本任务不接触用户文档或 Word 进程。

**验收：** IPC 只是物理入口，不引用 Word COM，不拥有业务状态。

## 33. Task 11b：WordTools Bridge 生命周期组合

**文件：**

- 新建：`WordTools/Services/AutomationBridge/WordAutomationBridgeHost.cs`
- 新建：`WordTools.Tests/WordAutomationBridgeHostTests.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** Bridge Host 只组合 Pipe Server、CommandPump 和既有 `ICancellationSignal`，不实现插图业务规则。

- [ ] 写启动失败回收、重复启动、重复停止和 Word 关闭期间停止的失败测试。
- [ ] 写静态测试，禁止 Bridge Host 创建 `InsertPhotosRequest`、写表格或调用图片 COM API。
- [ ] 实现生命周期组合，停止顺序固定为停止接收、请求取消、排空安全事件、释放 Pipe 和 Pump。
- [ ] 为生产与测试项目显式登记新增编译输入。
- [ ] 验证 dispose 保留用户文档和 Word 进程，任何清理异常进入结构化日志。

**验收：** 物理入口与生命周期集中在 Bridge Host，业务仍汇入 WordTools 现有规范用例。

## 34. Task 12a：Word 运行中操作注册表

**文件：**

- 新建：`WordTools/Services/AutomationBridge/WordOperationRegistry.cs`
- 新建：`WordTools.Tests/WordOperationRegistryTests.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** Registry 只保存本进程正在运行的句柄、取消信号和事件端口；Supervisor 的 OperationStore 仍是跨进程操作状态真源。

- [ ] 写重复 operationId、重复 cancel、终态后 cancel、并发查询和 dispose 测试。
- [ ] 写测试证明 Registry 不能把内存状态报告为跨进程最终状态。
- [ ] 实现线程安全注册、查询、取消请求和释放；不得调用 Word COM。
- [ ] 为生产与测试项目显式登记新增编译输入。
- [ ] 增加结构门禁，禁止 Registry 引用 `Microsoft.Office.Interop.Word`。

**验收：** Registry 是运行时句柄目录，不是第二个 OperationStore，也不决定业务终态。

## 35. Task 12b：Word 批量插图异步操作适配

**文件：**

- 新建：`WordTools/Services/AutomationBridge/BatchInsertOperationAdapter.cs`
- 新建：`WordTools.Tests/BatchInsertOperationAdapterTests.cs`
- 修改：`WordTools/Services/InsertPhotosOrchestrator.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** Adapter 把 Bridge DTO 转成现有规范请求，调用现有 Orchestrator/RunSession，并把进度、取消和结果转换为 Bridge 事件。

- [ ] 写合同测试：Adapter 不 `new` 第二套 InsertPhotosRequest 规则，不直接写表格或图片。
- [ ] 写取消+错误、回滚失败、文档切换和 Word 关闭测试。
- [ ] 复用现有 `ICancellationSignal` 和 BatchInsert 结果语义，不复制状态优先级。
- [ ] 为生产与测试项目显式登记新增编译输入，并加结构门禁：Supervisor 类型不得进入 WordTools 领域层。
- [ ] 使用 Bridge Host 的窄注册接口挂载 Adapter，不让 Host 识别插图请求内部字段。

**验收：** `start` 快速返回，运行中可查询状态和事件；取消被 WordTools 合作式处理；COM 始终在主 STA。

## 36. Task 12c：接入 Word 加载项生命周期

**文件：**

- 修改：`WordTools/ThisAddIn.cs`
- 新建：`WordTools.Tests/ComputerUseArchitectureContractTests.cs`
- 修改：`WordTools/WordTools.csproj`
- 修改：`WordTools.Tests/WordTools.Tests.csproj`

**接口：** `ThisAddIn` 只创建、启动和停止一个 `WordAutomationBridgeHost`；不解析 IPC，不维护操作状态，不构造插图请求。

- [ ] 写失败的架构测试，限定 `ThisAddIn` 只能调用 Bridge Host 的生命周期方法。
- [ ] 写加载、重复加载、卸载和启动失败的生命周期测试。
- [ ] 增加唯一最小启动/停止钩子，不改变现有 Ribbon 和自动化业务入口语义。
- [ ] 从真实项目编译输入确认没有第二个 Bridge Host 组合位置。
- [ ] 运行 WordTools 定向测试和 Release 构建，默认不启动可见 Word。

**验收：** `ThisAddIn` 只承担组合根职责；Bridge 成为新增物理入口，但所有批插业务仍收敛到既有规范用例。

## 37. Task 13：Supervisor Word Plugin

**文件：**

- 新建：`supervisor/packages/application-word/src/profile.ts`
- 新建：`supervisor/packages/application-word/src/bridge-client.ts`
- 新建：`supervisor/packages/application-word/src/operation-provider.ts`
- 新建：`supervisor/packages/application-word/test/bridge-client.test.ts`
- 新建：`supervisor/tests/integration/word-bridge-fake.test.ts`

**接口：** 将通用 Operation 合同映射到 Word Bridge；不读取或复制 WordTools 业务状态。

- [ ] 用 fake pipe server 写断线、重连、重复响应、序列缺口和超时测试。
- [ ] 将 Word 文档指纹映射为 resourceId，并拒绝指纹变化后的旧动作。
- [ ] 将 Bridge 状态映射为 Operation 状态，保留原始错误码和恢复信息。
- [ ] 验证两个 Agent 观察同一文档、仅 owner 执行插图。
- [ ] 删除任何直接通过 UI 点击 Ribbon 来启动同一业务的临时 POC 路径。

**里程碑 M3：** WordTools 专用业务接口成为最高可靠性 Provider，UIA 只用于界面观察和不具备业务 API 的动作。

## 38. Task 14：策略、人工确认与接管

**文件：**

- 新建：`supervisor/packages/policy-engine/src/policy-service.ts`
- 新建：`supervisor/packages/policy-engine/src/risk-classifier.ts`
- 新建：`supervisor/packages/policy-engine/test/policy-service.test.ts`
- 新建：`supervisor/tests/integration/human-approval.test.ts`

**接口：** `authorize(agent, action, observation, lease)` 返回 ALLOW、DENY 或 REQUIRE_APPROVAL。

- [ ] 写保存、发送、覆盖、删除、关闭未保存文档的默认确认测试。
- [ ] 写 Laya 高置信度仍不能越过高风险确认的测试。
- [ ] 写用户拒绝、确认过期、观察版本变化和控制权接管测试。
- [ ] 实现可审计 approval token，绑定 operation、action hash、observationVersion 和过期时间。
- [ ] 保证 Policy 只作裁决，不直接执行动作或迁移操作状态。

## 39. Task 15：结构治理门禁与兼容删除

**文件：**

- 新建：`supervisor/tests/contracts/architecture-ratchet.test.ts`
- 修改：`WordTools.Tests/ComputerUseArchitectureContractTests.cs`
- 修改：`docs/architecture/computer-use-authority-register.md`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**门禁：** 从真实编译输入生成扫描集合，不依赖文件名猜测。

- [ ] 检查公开合同不依赖 Cordis/Laya/MCP/COM 具体类型。
- [ ] 检查只有 OperationManager 写 operation 状态，只有 LeaseService 写 lease。
- [ ] 检查 DecisionProvider 不依赖 ActionProvider，IPC 后台代码不依赖 Word COM。
- [ ] 检查所有插件 effect 有 disposer，并用变异测试证明门禁能变红。
- [ ] 删除同步长调用 POC、直接 UI 启动同一 Word 业务的临时旁路、失效白名单和旧文档。

**验收：** 净变化表显示旧入口、写路径和兼容层下降；不得只通过提高阈值转绿。

## 40. Task 16：分层验收与发布判定

**文件：**

- 新建：`docs/acceptance/computer-use-runtime-checklist.md`
- 新建：`docs/acceptance/computer-use-runtime-report-template.md`
- 新建：`supervisor/tests/acceptance/receipts/.gitkeep`
- 修改：`docs/architecture/architecture-migration-ledger.md`

**执行顺序：**

- [ ] 当前源码重新安装依赖、构建、typecheck、合同测试和全量自动测试。
- [ ] Mock 120 步取消、崩溃恢复、两个 Agent 竞争各运行 100 轮。
- [ ] Windows UIA fixture 与浏览器 fixture 执行无界面或最小可见验收。
- [ ] Laya 影子评估生成按应用和风险分层的报告；未过阈值保持 shadow-only。
- [ ] 经用户授权执行隐藏 Word Bridge 验收，记录 build、Word、插件、模型和 commit 指纹。
- [ ] 经用户授权执行真实 Word UI：进度窗打开/更新/关闭、物理 keyDown/hold/keyUp 取消、焦点变化和用户接管。
- [ ] 对照冻结线、下降门、删除门、行为门分别给出通过/阻塞，不得用一层替代另一层。

**发布 Go 条件：** 合同、Mock、多 Agent、至少 UIA/浏览器/Word 三类适配证据通过；无高危策略绕过；所有迁移例外有效；当前源码可重复构建。

**发布 No-Go 条件：** 需要第二套操作状态、第二写租约、后台 Word COM、Laya 绕过策略、无法释放输入状态、真实 UI 与无界面结果冲突，或只能放宽门禁才能通过。

## 41. 命令基线

依赖未安装前不得声称以下命令已经验证；Task 0/1 应根据最终包管理器锁定后更新实际输出。

```powershell
# Supervisor
pnpm --dir supervisor install --frozen-lockfile
pnpm --dir supervisor typecheck
pnpm --dir supervisor test

# Laya service
uv sync --project laya-service --frozen
uv run --project laya-service pytest -q

# WordTools
dotnet test WordTools.Tests/WordTools.Tests.csproj --no-restore
& 'D:\Apps\Visual Studio\MSBuild\Current\Bin\MSBuild.exe' WordTools.sln /t:Rebuild /p:Configuration=Release /m

# 既有自动化，无界面档
pytest -q automation

# 结构和补丁检查
git diff --check
```

## 42. 里程碑

| 里程碑 | 范围 | 可交付能力 | 不得提前宣称 |
|---|---|---|---|
| M0 规格批准 | 本文、ADR、权威登记 | 范围和合同清楚 | 已实现 |
| M1 内核可信 | Task 1–6 | Mock 上异步、取消、租约、多 Agent | 可操作真实软件 |
| M2 多软件证明 | Task 7–9 | UIA、浏览器、Laya 影子 | Word 业务已接入 |
| M3 Word 接入 | Task 10–13 | 主 STA Bridge、批插操作句柄 | 物理 Esc 已通过 |
| M4 安全闭环 | Task 14–15 | 策略、审批、删除门、结构门 | 可发布 |
| M5 真实验收 | Task 16 | 分层收据与发布判断 | 未覆盖软件均可靠 |

## 43. 风险与缓解

| 风险 | 级别 | 缓解与停止条件 |
|---|---|---|
| Cordis RC API 变化 | 高 | 隔离适配层、精确锁版、合同测试；泄漏到业务包则停止 |
| Supervisor 成为上帝模块 | 高 | 内核只管生命周期；Operation/Lease/Policy/Persistence 分属独立服务 |
| 事件总线成为第二真源 | 高 | 状态只从 store 查询；事件可删除重建投影 |
| 多 Agent 抢焦点 | 高 | 写租约、fencing、动作前焦点复验、用户接管 |
| Word COM 线程错误 | 高 | 先做 STA spike；后台 IPC 静态禁用 COM 引用 |
| Laya 零样本准确率不足 | 高 | shadow-only、分应用评估、规则/人工降级，不阻塞内核 |
| 模型内存与冷启动 | 中 | 单例服务、延迟加载、健康检查、独立冷启动指标 |
| UIA 控件缺失或自绘 | 中 | 明确 capability gap，视觉 Provider 延后且默认确认 |
| 取消不被第三方软件支持 | 中 | 区分 cancel requested/acknowledged；不伪报 CANCELLED |
| 当前 WordTools 工作树混入 | 高 | Task 0 建立独立原子边界；不自动 stash/reset/commit |

## 44. 计划自审

- **需求覆盖：** 已覆盖多软件观察、动作、Laya 替换、多 Agent、长任务取消、Word 主 STA、MCP 接入、权限、隐私、恢复和证据。
- **方法论覆盖：** 已定义唯一业务入口、权威源、规范写入者、责任所有者、依赖方向、结构预算、棘轮、例外租约、删除门和真实 UI 行为门。
- **反上帝模块：** Runtime Core 不拥有操作、租约、策略、持久化或应用业务；插件只实现单一能力。
- **反多真源：** Operation、Lease、Agent 权限、Profile、Word 文档和 WordTools 业务规则分别登记唯一权威。
- **替代闭环：** Cordis、Laya、Jev、KimiCU 均位于可替换适配边界；临时同步入口和直接 UI 业务旁路有删除任务。
- **任务尺寸：** 每项任务原则上不超过 5 个生产/测试文件；若现场发现超限必须先拆任务。
- **验证边界：** 计划明确区分合同、Mock、UIA/DOM、真实 Word 无界面、真实 UI、物理输入和人工可访问性。
- **未验证项：** Cordis `4.0.0-rc.10` 与本机 Node 的组合、Laya 实际模型性能、Word 主 STA command pump、真实 UI 取消均需执行阶段取得证据。

## 45. 批准与变更规则

用户批准本文后只进入 Task 0，不自动安装依赖或实现代码。以下变化必须先修改本文并重新批准：

- 从本仓库迁到独立仓库；
- 从 Cordis 切换为完全自研内核；
- 更换操作状态或租约权威源；
- 允许远端模型或截图上传；
- 允许 Laya 自动执行高风险动作；
- 增加跨机器多 Agent；
- 改变 Word 主 STA 不变量；
- 扩大首版支持软件范围。

---

**计划结论：** 推荐采用“Cordis 风格外部 Supervisor + 稳定能力合同 + 单一 Operation/Lease 权威 + Laya 影子决策 + 多应用 Provider + Word 主 STA Bridge”。实施应先证明内核、取消和多 Agent 协调，再接 UIA/Laya，最后接 Word；不得从 Word 业务代码直接开始搭建新框架。
