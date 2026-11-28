# Phase 05：三方合并与 Submit

## 阶段状态

Planned

## 阶段目的与背景

实现端到端 `Submit` 工作流：前置状态与改动校验、只读 Remote 预览、组件级（`TextFont`/`Fill`）三方合并、完整 `LeaseBatch` 冲突集合裁决与 `Export Conflicts`、Gate 保护下的最终复核与重算、受安全门禁控制的单次 `Remote Save()`、以及独立 DAO 清理事务和 `RemoteSaveStarted`/`RemoteCommittedCleanupPending`/`RecoveryRequired` 状态持久化。

本阶段把“内存分析与只读导出（Phase 04）”与“Access 持久状态（Phase 02）”通过“跨资源双故障边界协议（Q-01）”串接为完整闭环。由于 Excel Remote `Save()` 与 DAO 事务无法合并为单个跨资源原子操作，本阶段的核心在于严格落实“先持久化阶段、再单次保存、最后独立事务清理、Unknown 绝不重试”的防御性状态机。

## 实现方式

1. **前置校验与只读预览 (`Editing/SubmitCoordinator`, `WorkbookIO/RemoteMergeApplier`)**：
   - 入口校验 `WorkbookSession` 必须持有 Active `LeaseBatch`（处于 `KnownReleased` 或 `Idle` 一律提示 `No Active Session` 并直接返回，零次访问 Remote/Access）；若当前 `Busy` 则拒绝并发点击。
   - 调用 Phase 04 `ChangeSetAnalyzer` 与 `WorkspaceValidator`：无受支持变化提示 `No Changes`；存在公式/结构/不支持值类型/`A:H` 锚点值或行序问题立即拒绝并输出详尽定位（含锚点单元地址及 `Base`/`Local` 值）。
   - 在**不取得 Gate、不打开写句柄**下只读读取 Remote 快照，按 `A:H` Product 锚点纯值映射业务行（忽略格式；Remote 结构或锚点无法一致映射即失败保留编辑区）。
2. **组件级三方合并引擎 (`Editing/ThreeWayMergeEngine`)**：
   - 对每声明 Study 单元格的 `TextFont`（文字+逐字符字体整体）和 `Fill`（直接填充）独立执行四条规则：`Local == Base -> Remote`、`Local != Base & Remote == Base -> Local`、`Local == Remote -> 共同结果`、`三者均异 -> 冲突`。非声明列、未变化组件和被忽略格式一律不动。
   - 冲突汇总为整个 `LeaseBatch` 的唯一集合，弹窗只提供二选一：**保留全部 Remote 冲突值** 或 **对全部冲突组件使用 Local**（两种选择均照常合并非冲突 Local 改动，且保留未修改的 Remote 组件），以及 **Export Conflicts** 和 **Cancel/X**（取消无任何副作用）。
3. **Export Conflicts (`Presentation/ConflictReportExporter`)**：
   - 复用 Phase 04 `SafeExportWriter`，生成 `Downloads\Conflicts_<MDDT文件名>_<SHEET名>_yyyy-MM-dd.xlsx`（本机 Windows 日期）。
   - 单工作表结构：Product 锚点列 + 本批通过核验的每个 Study 列的 `<AMG> (Base)`、`<AMG> (Changeset)`、`<AMG> (Remote)` 三列；仅输出至少含一条冲突组件的行，行内无冲突 AMG 单元格写入保留字面 `<No conflicts>`；三方保留各自值、逐字符字体与直接填充。导出后仍留在冲突确认对话框。
4. **Gate 保护复核、重算与安全门禁 (`Editing/SubmitCoordinator`)**：
   - 用户确认继续提交后才调用 `WorkbookGateService.AcquireGate`（Busy 不排队；Unknown/RecoveryRequired 失败关闭）。
   - Gate 内重核完整 `BatchColumns`、`Username`、`Token`、StructureLock 状态及 **`now < EffectiveExpiryAt`**（若 `now >= EffectiveExpiryAt`，即使数据库 `Token` 尚未改变也直接拒绝提交并条件释放 Gate）。
   - Gate 内重读最新 Remote 并重算三方合并：若合并结果与用户已确认预览不一致，按 `GateToken` 条件释放本次 Gate、刷新预览与冲突集合并要求用户重新确认，绝不在持有 Gate 时等待用户输入。
   - 校验生产门禁开关：Q-01 持久 Gate 本机验证及生产环境 SMB 双客户端验收标志未通过前，阻断实际生产 Remote Save 并保留 Local 与锁（测试环境可通过受控测试门禁注入验证保存状态机）。
5. **单次 Remote Save() 与双阶段清理 (`WorkbookIO/RemoteWorkbookWriter`, `LeaseBatchService`)**：
   - 以 `ReadOnly:=False` 打开 Remote（不带到前台，提示等待）；若打开失败（缺失/不可达/权限不足/他人只读占用），报告可辨认原因并在确认 Save 尚未开始且 `GateToken` 仍匹配时条件释 Gate，保留编辑区与批次。
   - 先持久化 Gate 阶段为 `RemoteSaveStarted`；随后只将确有变化的已确认组件（`TextFont`/`Fill`）写入 Remote 对应锚点行/列，且仅调用一次 `Workbook.Save()`（禁用 `SaveAs`）。
   - **Save 结果分类**：
     - 明确失败且可确认未保存：关闭 Remote 句柄，保留编辑区与批次，条件释放 Gate。
     - Save 结果 Unknown（抛错/断连/不确定）：**严禁重试 Save**，尝试不保存关闭 Remote 句柄；先只读核验 Remote 目标单元格状态——仍无法确认是否保存则保持 Gate（标记 `RecoveryRequired`）和批次并提示人工恢复。
     - 明确保存成功（或 Unknown 核验确认已保存）：持久化 Gate 阶段为 `RemoteCommittedCleanupPending`，禁用重复 Submit；随后调用 `LeaseBatchService` 在单个短 DAO 事务内核验并删除完整 `ColumnLocks` 与本次 `Gate`。
   - **清理结果处理**：DAO 清理明确成功后记录 `KnownReleased`、结束活动 LeaseBatch、调用 `WorkbookSession.UpdateCloseBaselineAfterSubmit` 更新内存 `CloseBaseline`，**原样保留 `Base`/`Local`**，弹出仅有 **Close** 的提示（Close 后回到保留工作区）；若清理失败/Unknown，读回批次与 Gate，未确认前绝不重复 Save，明确报告“Remote 已保存但锁/Gate 清理未确认”并置为 `RecoveryRequired`。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/vba/Editing/ThreeWayMergeEngine.cls` | 按 `TextFont`/`Fill` 独立执行四规则三方比较、应用全批冲突策略并检测预览一致性 | 输入：Base/Local/Remote 快照与策略；输出：`MergePlan` |
| `src/vba/Presentation/ConflictReportExporter.cls` | 渲染三列对比视图并调用 `SafeExportWriter` 输出 `Conflicts_...xlsx` | 依赖：`MergePlan`、`SafeExportWriter` |
| `src/vba/Presentation/ufConflictConfirm.frm` & `ufSubmitPreview.frm` | 汇总批次冲突、全 Remote/全 Local 二选一、导出触发、预览确认及仅 Close 完成提示 | 依赖：`ConflictReportExporter` |
| `src/vba/WorkbookIO/IRemoteWriter.cls` & `ExcelRemoteWriter.cls` | 以可写打开 Remote（后台不前置）、应用增量组件变更、单次 `Save()` 与不保存关闭句柄 | 依赖：Excel COM / 测试 Fake |
| `src/vba/Editing/SubmitCoordinator.cls` | 编排全流程状态机（前置检查 -> 预览 -> Gate 重核重算 -> `RemoteSaveStarted` -> Save -> `RemoteCommittedCleanupPending` -> DAO 清理 -> `KnownReleased`） | 依赖：`WorkbookSession`、`ChangeSetAnalyzer`、`ThreeWayMergeEngine`、`WorkbookGateService`、`LeaseBatchService`、`IRemoteWriter` |

## 功能范围与不做事项

### 范围
- 完整三方合并（`TextFont` 与 `Fill` 独立裁决）、全批冲突二选一与 `Export Conflicts`。
- 预览一致性重算（Remote 变化自动退回刷新，不在 Gate 内等待用户）。
- `now >= EffectiveExpiryAt` 即使 Token 未变也拒绝 Submit。
- `RemoteSaveStarted` / `RemoteCommittedCleanupPending` / `RecoveryRequired` 全故障边界与人工恢复提示。
- 提交成功后更新内存 `CloseBaseline`、`KnownReleased` 状态转换与保留工作区。

### 不做
- 逐单元格/逐组件混合冲突选择界面。
- 使用 `SaveAs` 或修改未签出列/Product 列内容/被忽略属性。
- 自动重试失败/Unknown 的 Remote `Save()`，或基于 TTL 自动清理遗留 Gate。
- 未经用户 SMB 双客户端验收即放开生产环境 Remote Save 写入开关。

## 测试方案

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-05-*`：
- **前置检查与预览分支 (`BC-05-01` ~ `BC-05-06`)**：
  - `Idle`/`KnownReleased` 点击 Submit 报 `No Active Session` 且零次访问 Remote/Access；Busy 拦截；无受支持改动报 `No Changes`；非法公式/结构/锚点拒绝；Remote 不可读或锚点行映射失败停止；预览阶段 Cancel/X 无副作用。
- **三方合并与冲突裁决 (`BC-05-07` ~ `BC-05-12`)**：
  - 4 种三方比较分支独立验证 `TextFont` 与 `Fill`（含同单元格 `TextFont` 冲突而 `Fill` 不冲突）；全批选“保留全部 Remote”与“全部使用 Local”时，验证非冲突 Local 改动依然写入且未修改 Remote 组件保持不动；验证绝对不整列/整表覆盖。
  - `Export Conflicts`：含 `<No conflicts>` 保留占位符、三列值/逐字符字体/直接填充一致性、过滤无冲突行、Downloads 失败保护（复用 `SafeExportWriter`）与导出后留在冲突界面。
- **Gate 内复核、重算与安全门禁 (`BC-05-13` ~ `BC-05-18`)**：
  - 确认后 Gate Busy/Unknown/RecoveryRequired 拒绝；Gate 内发现成员缺失/Token 变更/存在 StructureLock 拒绝且不打开 Remote 写句柄；
  - **`now >= EffectiveExpiryAt` 即使 Token 未变仍拒绝 Submit**；
  - Gate 内重读 Remote 发现自预览后被他人修改 -> 释放本次 Gate、刷新预览并要求重新确认；未满足门禁条件阻断生产 Save。
- **Remote Save 故障边界与 Cleanup (`BC-05-19` ~ `BC-05-26`)**：
  - Remote 只读/无权限/缺失/占用打开失败 -> 确认无 Save 后条件释 Gate；
  - 持久化 `RemoteSaveStarted` 后单次 `Save()`（断言不调 `SaveAs`）：明确失败条件释 Gate；Save Unknown 禁重试先核验 Remote（核验已保存转 `RemoteCommittedCleanupPending`，核验未保存/仍 Unknown 留 Gate 并置 `RecoveryRequired`）；
  - 明确成功进入 `RemoteCommittedCleanupPending` -> DAO 清理成功（记录 `KnownReleased`、更新内存 `CloseBaseline`、保留 `Base`/`Local`、仅 Close 弹窗、再次 Submit 报 `No Active Session`）；清理事务失败/Unknown 读回（不重提 `Save()`，准确报告 Remote 已保存及清理未确认）。

## 边界情况与错误恢复

- **Remote 句柄在 Save 抛错后滞留**：若 `Save()` 抛出不确定异常后尝试不保存关闭 Remote 句柄仍失败，错误消息须明确指出 Remote 文件可能仍被当前 Excel 占用并指示人工先核实共享文件与退出 Excel 再按 SOP 恢复。
- **人工恢复（Q-01）核验顺序**：当 Gate 停留在 `RemoteSaveStarted` 或 `RecoveryRequired` 时，不得由工具自动清除；须按 SOP 确认旧客户端/Excel 已完全停止、核对 Remote 内容与数据库现态后再由管理员清理。
- **提交成功后的保留工作区行为**：Submit 完成后立即更新内存 `CloseBaseline`，因此用户在成功提示后若无继续编辑而直接关闭工具工作簿，直接放行且不弹出“未提交改动”误报；若用户继续修改 `Local` 后关窗，则正常触发未提交确认。

## 风险与未决问题

- **VBA 逐字符写入性能与异常**：写回 Remote 时逐格写回 `Characters` 直接字体属性若遇 Excel 合并单元格或受保护单元格可能抛 COM 错误；前置校验阶段（Phase 04/05）需明确识别不可写保护或非法合并区域，并在进入 `Save()` 前中止写入以减少半写入风险。
- **SMB 并发写互斥尚未实测**：单客户端本地自动化测试无法证明双客户端同时绕过工具或 SMB 文件句柄缓存下 Remote `Save()` 的所有表现，必须严守“SMB 双客户端验收通过前阻断生产 Save”门禁。

## 验收标准

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-05-*` 用例 100% 编写并完成带状态/Remote/DB/工作区断言的测试。
2. 完整验证 `RemoteSaveStarted` -> `RemoteCommittedCleanupPending` -> `KnownReleased` 全状态转换及 `EffectiveExpiryAt` 过期拒绝规则。
3. 生产 Remote Save 门禁开关落实到位，在未完成用户 SMB 双客户端验收前默认处于受控/阻断状态。
