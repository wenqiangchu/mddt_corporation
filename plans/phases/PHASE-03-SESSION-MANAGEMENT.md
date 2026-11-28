# Phase 03：工作簿会话与签出生命周期

## 阶段状态

Planned

## 阶段目的与背景

围绕工具工作簿（`.xlsm`）构建完整的协作会话生命周期：目标 MDDT/Sheet/Study 选择（Picker）、`Start Editing` 全有或全无签出、固定 `Base`/`Local` 工作区管理、租期到期提醒与 `Renew`、显式 `Abandon`、`KnownReleased` 保留工作区过渡、Tool Workbook 直接关闭控制，以及始终可点击的 Ribbon 状态展示。

本阶段在 Phase 01（基础/配置）与 Phase 02（Access 锁服务）之上编排用户可见的工作簿状态机，不实现深度逐字符差异分析/导出（Phase 04）与 Remote 写回/三方合并（Phase 05），但通过明确接口为两者预留工作区与基线契约。

## 实现方式

1. **只读目标检查与表头校验 (`WorkbookIO/`)**：
   - `RemoteInspector` 以只读方式打开配置中的 MDDT（操作约定为目标工作簿不在当前 Excel 进程中已由用户手动打开，工具不尝试检测或复用已开实例；目标 MDDT 须预先解除保护密码），枚举工作表并读取第 1 行表头。
   - `SheetSchemaAnalyzer` 按 §3 识别 Study 列（`AMG` 开头，忽略大小写）和 Product 列（非空且不以 `AMG` 开头），提取物理列 `A:H` 复合 Product 锚点（最多 8 列，不包含 AMG 列；A:H 无锚点则拒绝）。
   - **Study 列名唯一性前置校验**：忽略大小写比对目标 Sheet 第 1 行**全部** Study 标题（不只检查本次勾选列），同时检查列名不含 `#`；发现重复标题或非法 `#` 即拒绝整 Sheet 签出，列明重复名称/列位置，不创建任何列锁。
   - `WorkspaceManager` 在内存中准备候选 `Base`/`Local` 数据快照，仅在数据库签出事务明确提交（或 Q-11 读回确认完整命中且 Gate 已删）后，才写入 Tool Workbook 固定的 `Base`/`Local` 工作表对象（绝不删除或替换两表对象，`Base` 保持只读，`Local` 可编辑）。另提供 `ClearRetainedWorkspace` 实现 Q-08 原子清理（失败无副作用）。
2. **会话状态机与内存基线 (`Editing/WorkbookSession`)**：
   - 每个 Tool Workbook 独立持有 `WorkbookSession`，状态涵盖：`Idle`、`Active`、`Busy`、`KnownReleased`（无活动 LeaseBatch 但保留 `Base`/`Local`）、`RecoveryRequired`；严格绑定 `WorkbookContext`，不读取未限定的 `ActiveWorkbook`/`ActiveSheet`。
   - 维护仅存于内存的 `CloseBaseline`：签出成功时初始化为 `Base` 快照；成功 Abandon 释放后更新为当前已确认放弃的 `Local` 状态；Phase 05 成功 Submit 后调用 `UpdateCloseBaselineAfterSubmit` 刷新为提交时的 `Local` 可提交状态；任何基线捕获/比对异常导致结果 `Unknown`。
   - 通过 `ILocalChangeDetector` 接口隔离“是否存在可提交的受支持 Local 改动”判定，本阶段先以测试替身覆盖全部 `Abandon`/关窗分支，Phase 04 完成真实组件比较器后无缝注入。
3. **Start Editing 流程 (`Editing/StartEditingCoordinator`)**：
   - 入口先查活动 Session：存在活动 LeaseBatch 则显示 `Active Session Exists`（Cancel/X/关闭均无副作用，不自动 Submit/Abandon/启动 Picker）；若无活动 LeaseBatch 但处于 `KnownReleased` 保留工作区，提示 `Discard retained workspace?`（Cancel/X 停止并保留两表；Confirm **仅清理 `Local`、保留 `Base`** 后进入配置与 Picker，后续 Picker 取消或签出失败保留旧 `Base` 与空 `Local`，仅新签出成功才替换两表）。
   - 依次执行 `ConfigService` 读取、`Select MDDT`（展示配置名称/路径与 StructureLock 状态；Refresh 重读；单击只选中；Confirm 重读最新 StructureLock，存在/过期/Unknown/不可达均阻止进入 Sheet）、`Select Sheet`、`Select Study`（多选；校验 Study 唯一性；命中有效旧批次时必须展开完整 `BatchColumns` 并由用户确认整批接管范围；不同 Username/损坏/Unknown 拒绝；过期列按单个 `Sheet+Study` 候选）。
   - 租期输入默认 30 分钟、仅接受 5–120 整数，Confirm 后再显示最终 `Start Editing` 确认；此前任一步 Cancel/X 均无副作用退出。
   - 最终确认后调用 `WorkbookGateService.AcquireGate`（Busy 不排队，Unknown/RecoveryRequired 失败关闭）-> Gate 内重读 StructureLock 与目标列批次 -> 只读 Remote 校验表头/锚点并内存准备候选 `Base`/`Local` -> 调用 `LeaseBatchService` 在单事务中写完整批次并删本次 Gate -> 成功（或 Q-11 读回完整命中）则装入工作区、置 `Active`、初始化 `CloseBaseline` 并启动到期提醒；明确回滚则条件释 Gate；Unknown 按 Q-11 处置。
4. **Renew 流程 (`Editing/RenewCoordinator` & `LeaseReminder`)**：
   - 到期提醒严格按原始 `LeaseExpiresAtUtc` 触发，弹窗提供 `Renew`/`Cancel`（Cancel/X 不续约）。主动点击 Ribbon `Renew` 时，无活动 LeaseBatch 报 `No Active Session`；若 `now >= EffectiveExpiryAt` 直接拒绝；否则进入 5–120 分钟租期输入。
   - 租期输入 `Confirm` 即确认续约（无二次确认），`Cancel/X` 不写入 DAO 且不重置五分钟宽限起点（截止时间始终固定为 `LeaseExpiresAtUtc + 5 分钟`）。
   - Confirm 后取得 Gate 重核完整批次与 `now < EffectiveExpiryAt` -> 调用 `LeaseBatchService` 单事务更新到期时间并删 Gate -> 成功更新 Session 与 Ribbon；失败或 Unknown 均报 `Renew failed` 及可确认原因（Q-16 读回新值时刷新展示但仍报告失败），不全局禁用其他 Ribbon 按钮。
5. **Abandon 与直接关闭 (`Editing/AbandonAndCloseCoordinator`)**：
   - **Ribbon Abandon**：无活动 LeaseBatch 且两表无残留 -> 提示 `Nothing to Abandon`；无活动 LeaseBatch 但有残留（含 `KnownReleased`）-> 走 Q-08 本地清理两表，不访问 Access/Gate；有活动 LeaseBatch -> 若 `ILocalChangeDetector` 判定有可同步改动（或异常无法确认）先弹丢弃确认（Cancel/X 无副作用）；确认或无改动 -> 取得 Gate 重核完整批次及 `now < EffectiveExpiryAt` -> 同事务删完整批次与 Gate -> 成功记 `KnownReleased`、重置活动 LeaseBatch、更新内存 `CloseBaseline`、**保留 `Base`/`Local`** 且工作簿保持打开不自动启动 Picker。
   - **直接关闭 Tool Workbook**：Busy 时取消关闭并提示重试；无活动会话且无 `KnownReleased` 工作区直接放行；Active 或 `KnownReleased` 相对内存 `CloseBaseline` 检测 Local 改动：无改动直接放行；有改动弹确认明确不会提交（Stay/Cancel/X 留簿，Close 放行）；检测 Unknown 默认 `Stay`，明确选 `Close Anyway` 才放行。**任何允许关闭的路径仅设 `ThisWorkbook.Saved = True`**（不调用 `Save`/`SaveAs`，不修改 `.xlsm`），且**绝不取得或扫描 Gate、绝不读写或删除列锁**。
6. **UI 窗体与始终可点击 Ribbon (`Presentation/`)**：
   - Ribbon 回调始终可点击（Q-09），点击后按各自前置条件检查并反馈原因；Session 信息区仅在 Ribbon 更新，不写 `Application.StatusBar`。
   - 实现 `ufSelectMddt`、`ufSelectSheet`、`ufSelectStudy`、`ufLeaseInput` 及标准确认/结果提示，确保每个弹窗明确区分 `Confirm`/`Cancel`/`X`。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/vba/WorkbookIO/IWorkbookReader.cls` & `ExcelWorkbookReader.cls` | 只读打开 Remote MDDT、枚举 Sheet、读取第 1 行表头及工作表快照 | 依赖：Excel `Workbooks.Open(ReadOnly:=True)` / 测试 Fake |
| `src/vba/WorkbookIO/SheetSchemaAnalyzer.bas` | Study/Product 列识别、`A:H` 复合锚点提取、Study 大小写重名及 `#` 检查 | 输入：表头与范围；输出：`AppResult<SheetSchema>` |
| `src/vba/WorkbookIO/WorkspaceManager.cls` | 内存准备候选快照、装入固定 `Base`/`Local`、只读保护 `Base` 及 Q-08 清理 | 依赖：`WorkbookContext` |
| `src/vba/Editing/ILocalChangeDetector.cls` | 抽象“判断当前 Local 相对某基线是否有受支持改动”，Phase 04 提供完整实现 | 输入：基线与当前 `Local`；输出：`Changed/Unchanged/Unknown` |
| `src/vba/Editing/WorkbookSession.cls` | 持有当前 Tool Workbook 会话状态、`CloseBaseline` 及 Busy 互斥标志 | 依赖：`WorkbookContext`、`LockModels` |
| `src/vba/Editing/StartEditingCoordinator.cls` | 编排前置检查、KnownReleased 丢弃确认、Picker 流程、Gate 内签出与 Q-11 处理 | 依赖：`ConfigService`、`WorkbookGateService`、`LeaseBatchService`、`WorkspaceManager` |
| `src/vba/Editing/RenewCoordinator.cls` & `LeaseReminder.bas` | 原始到期提醒调度、租期输入验证、Gate 内续约及 Q-16 读回展示 | 依赖：`WorkbookSession`、`LeaseBatchService`、`UtcClock` |
| `src/vba/Editing/AbandonAndCloseCoordinator.cls` | Ribbon Abandon（含 Q-08）、直接关窗基线检测、`Saved=True` 放行与防锁误触 | 依赖：`WorkbookSession`、`ILocalChangeDetector`、`LeaseBatchService` |
| `src/vba/Presentation/RibbonController.bas` & `ufSelect*.frm` | Ribbon 回调、Session 信息刷新、Picker 列表（Refresh/Confirm/Cancel/X）与租期弹窗 | 依赖：各 Coordinator，禁止直接操作 DAO |

## 功能范围与不做事项

### 范围
- Start Editing 全流程（含同进程双 Tool Workbook 上下文隔离、KnownReleased 丢弃过渡、有效整批接管扩展确认、过期单列重获）。
- Renew 主动入口与原始到期提醒、5 分钟固定宽限边界、Q-16 Unknown 刷新语义。
- Abandon 与直接关闭 Tool Workbook 的完整区别与内存 `CloseBaseline` 状态维护。
- Sheet 第 1 行 Study 列大小写重名与 `#` 前置拦截、`A:H` 锚点边界检查。

### 不做
- 逐字符字体/直接填充的完整差异算法与 `View Changes` 导出（Phase 04）。
- Submit 三方合并、冲突确认、`Export Conflicts` 与 Remote `Save()`（Phase 05）。
- Working Group LOCK/UNLOCK 报告与结构维护界面（Phase 06）。

## 测试方案

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-03-*`：
- **表头与锚点校验 (`BC-03-01` ~ `BC-03-05`)**：
  - `A:H` 最多 8 列复合锚点识别；`A:H` 无 Product 列拒绝；Study 列名含 `#` 拒绝；同 Sheet 第 1 行存在 `AMG01` 与 `amg01` 时即使选了 `AMG02` 也整 Sheet 拒绝并指出列位置；不同 Sheet 允许同名 Study。
- **Start Editing 与 KnownReleased (`BC-03-06` ~ `BC-03-16`)**：
  - Active Session 存在时 Cancel/X 无副作用；KnownReleased 状态点击 Start Editing 时 Cancel/X 保留两表，Confirm 仅清 Local 留 Base，之后 Picker 取消/失败保留旧 Base 与空 Local，签出成功才替换两表；
  - Select MDDT/Sheet/Study 每页 Refresh/单击不跳页/未选 Confirm 留页/Cancel/X 取消无副作用；MDDT Confirm 重读发现有效/过期/Unknown StructureLock 阻断；
  - 选中有效旧批次成员强制展开 `BatchColumns` 确认；不同 Username/损坏/Unknown 整批拒绝；过期单列不自动扩展旧批次；租期 4/121/非整数原处提示，5/120/默认 30 确认后再走最终确认；
  - Gate Busy/Unknown、Gate 内重核失败、Remote 不可读/锚点缺失、事务回滚、Q-11 Unknown 读回三分支（完整命中建会话 / 无批次释放 Gate / 部分或不可读转 `RecoveryRequired`）。
- **Renew (`BC-03-17` ~ `BC-03-23`)**：
  - 无活动会话报 `No Active Session`；原始到期时触发提醒（非 1/3 提前提醒）；`now >= EffectiveExpiryAt` 直接拒绝；主动 Renew 与提醒入口的非法输入/Cancel/X 不写入 DAO 且不重置宽限起点；
  - Gate 内发现 Token 改变/成员缺失/已过期均报 `Renew failed`；DAO 成功更新到期时间与 Ribbon；Q-16 Unknown 读回新值刷新展示但仍报告 `Renew failed`。
- **Abandon 与直接关闭 (`BC-03-24` ~ `BC-03-33`)**：
  - Abandon：无会话无残留报 `Nothing to Abandon`；无会话有残留走 Q-08 清理（成功清空/失败无副作用）；有会话有改动 Cancel/X 无副作用，Confirm 释放完整批次与 Gate，记 `KnownReleased`、更新内存关窗基线并保留 `Base`/`Local`；Gate Busy/Token 失效/Unknown 拒绝释放并保留工作区。
  - 直接关窗：无活动且无保留区直接关窗；Busy 拦截关窗；Active 与 `KnownReleased` 相对内存 `CloseBaseline` 判定无改动直接关窗、有改动 Stay/Close、Unknown 默认 Stay/Close Anyway；断言所有允许关窗路径均设 `ThisWorkbook.Saved = True`、不调用 `Save`/`SaveAs`、**零次调用 Gate 与 ColumnLocks 接口**。
- **宿主隔离与 Ribbon 验证**：
  - 在同一 Excel PID 中运行两个测试工作簿，验证会话、Token 与 Ribbon 显示完全隔离；所有按钮始终可点击且不写 `Application.StatusBar`。

## 边界情况与错误恢复

- **工作区写入失败**：候选快照在内存准备好后，若装入固定 `Base`/`Local` 失败（与数据库事务交错前/后），遵循“只在数据库明确提交后才替换用户可见工作表”原则，防止失败签出污染旧快照。
- **直接关窗绝不阻塞在共享存储**：即使用户电脑断网或 Access 数据库已损坏，只要用户选择关闭（或无本地改动），工具工作簿绝不因访问 Access/Gate 卡死关窗，由原有租期自然过期规则兜底。
- **Excel 崩溃或强杀**：已关闭 `ThisWorkbook.EnableAutoRecover = False`；若外部原因仍产生恢复副本，恢复副本中不还原崩溃前内存 Token，点击 Ribbon 按钮按普通工作簿前置校验处理。

## 风险与未决问题

- **Excel `BeforeClose` 事件与模态弹窗交互**：在关闭事件中设置 `Cancel = True` 或调整 `ThisWorkbook.Saved = True` 时，需小心其他工作簿或用户手动点击保存快捷键的交互；必须在真实 Excel 宿主集成测试中验证无二次弹窗。
- **Phase 04 `ILocalChangeDetector` 暂代桩**：本阶段用测试 Fake 覆盖改动/无改动/Unknown 三态，待 Phase 04 实现完整组件比较器后须重跑 Abandon 与直接关闭集成用例。

## 验收标准

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-03-*` 用例 100% 通过并有精确的状态、工作区与数据库调用次数断言。
2. 在真实 Excel 宿主中验证同 PID 双工具工作簿会话隔离、`EnableAutoRecover = False` 局部生效、以及直接关闭不产生原生保存二次弹窗。
3. 所有 Picker、Renew、Abandon、关窗行为严格符合 `ACCESS-USER-FLOW.md` §6.1–§6.3 与 §9.1–§9.5。
