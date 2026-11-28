# Phase 06：工作组扫描与结构维护与全流程集成

## 阶段状态

Planned

## 阶段目的与背景

实现 Working Group 结构维护闭环（只读全量扫描报告、`LOCK` 创建与 `UNLOCK` 显式解除）、始终可点击的 Ribbon 全入口整合、完整 `.xlsm` 工具工作簿打包交付，以及供用户在目标共享环境中执行的 SMB 双客户端验收方案与通过标准。

本阶段在 Phase 02 已交付的 `StructureLockService` 和 `WorkbookGateService` 之上构建用户交互与报告工作簿，不重新实现任何锁或 Gate 状态机；同时串联 Phase 01–05 完成端到端跨阶段回归，确认生产环境 `Remote Save` 仍受 SMB 双客户端验收开关保护。

## 实现方式

1. **Working Group 只读扫描与报告工作簿 (`Presentation/StructureScanExporter`)**：
   - 在 MDDT Picker 中选择配置目标，执行只读扫描（复用 `StructureLockService.ScanInventory`），不取得 Gate、不写入 Access。
   - 在当前 Excel 进程生成**不自动保存**的审阅报告工作簿，至少包含 `Summary` 与 `Column Locks` 两张工作表：
     - 主结论严格按 `RecoveryRequired > Unknown > Not safe > Safe at scan time` 归类，并同时列出全部资源级原因、Gate 当前持有人/操作/阶段（如 `RemoteSaveStarted` / `RecoveryRequired`）及过期列锁信息。
     - 列锁有效性按 `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟` 判断：有效列锁和有效/过期 `StructureLock` 均判 `Not safe`；过期列锁保留在报告但不单独阻止 `Safe at scan time`；损坏或不可读项保留为 `Unknown`；遗留或状态不确定的 Gate 为 `RecoveryRequired`。
2. **Working Group — LOCK UI 与事务编排 (`Presentation/WorkingGroupController`)**：
   - 仅在主结论为 `Safe at scan time` 时显示维护时长输入框：接受正整数分钟（不设默认值、最小值或最大值）；非法输入原处重提示；**若输入值导致到期 UTC 时间无法表示或计算溢出（使用 Phase 01 `UtcClock` 检测），明确报错并拒绝创建 `StructureLock`**；Confirm/Cancel/X 中只有 Confirm 推进，Cancel/X 无副作用。
   - Confirm 后调用 `StructureLockService.AcquireStructureLock`：先取得 `WorkbookGate`（Busy 不排队、Unknown/RecoveryRequired 失败关闭），在短 DAO 事务内重读 `StructureLock` 与全部 `ColumnLocks`，确认安全后插入 `StructureLock`、同事务复扫全部列锁并按 `GateToken` 删除本次 Gate；若复扫不安全或存在阻塞，事务回滚并条件释 Gate、更新报告说明原因；Commit Unknown 按 Q-15 精确读回或转 `RecoveryRequired`。
   - 结构锁创建成功后提示已锁定（即使到期也继续阻止新签出，直到 Owner 显式 `UNLOCK`），不在事务或 Gate 内等待维护操作本身。
3. **Working Group — UNLOCK UI 与权限编排 (`Presentation/WorkingGroupController`)**：
   - 选择 MDDT 后只读当前 `StructureLock`：不存在显示 `No Structure Lock`；损坏/不可读/到期无法判断显示 `Unknown` 并失败关闭；有效或过期均显示 `Owner`、开始时间与到期时间并请求显式 Confirm。
   - Confirm 后调用 `StructureLockService.UnlockStructureLock`：取得 `WorkbookGate`，在短 DAO 事务内重读 `StructureLock` 与 `Owner`；按当前 Windows `Username` 不区分大小写匹配授权（不使用 `Token`、`LockID` 或过期状态替代），匹配则同事务删除精确 `StructureLock` 行与本次 Gate；重读已不存在则同事务删 Gate 提示已清除；`Owner` 不匹配则不删除锁、同事务释放 Gate 报无权；`Unknown` 保留 Gate 报失败；Commit Unknown 按 Q-15 读回核验。绝不递归清理数据库或其它锁。
4. **全工程集成打包与 SMB 双客户端验收交付 (`src/build/`, `test/`)**：
   - 完善 `src/build/Build-ToolWorkbook.ps1` 与交付验证脚本，输出包含完整 Ribbon XML、所有 Phase 01–06 模块与固定空 `Base`/`Local` 工作表的 `.xlsm` 工具工作簿，并校验其与空白 `.accdb` 模板（`assets/templates/mddtlock.accdb`）的配合。
   - 编写面向最终用户的 SMB 双客户端并发验收方案（`test/SMB-ACCEPTANCE.md`），覆盖 UNC 与映射盘路径、双端并发签出/有效整批接管/过期单列重获、Submit 与三方合并冲突、Remote `Save()` Unknown 与 Gate `RecoveryRequired` 人工恢复 SOP、以及 Working Group LOCK 阻断签出与 UNLOCK。未完成用户实际 SMB 签署验收前，生产 Remote Save 门禁保持阻断。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/vba/Presentation/StructureScanExporter.cls` | 渲染不自动保存的 `Summary` + `Column Locks` 审阅报告工作簿 | 依赖：`LockInventory`、`WorkbookContext` |
| `src/vba/Presentation/ufStructureMaintenance.frm` & `ufDurationInput.frm` | Working Group LOCK/UNLOCK 模式选择、Owner/过期时间展示、时长输入与确认对话框 | 依赖：Picker 公共控件 |
| `src/vba/Presentation/WorkingGroupController.cls` | 编排只读扫描、报告刷新、时长溢出校验、LOCK/UNLOCK 流程（不重写底层锁状态机） | 依赖：`StructureLockService`、`StructureScanExporter`、`UtcClock` |
| `src/build/Build-ToolWorkbook.ps1` & `Verify-DeliveryPackage.ps1` | 打包最终 `.xlsm`、注入 Ribbon 回调、验证 `Base`/`Local` 初始为空与全局 AutoRecover 未改 | 输出：`build/` 本地交付产物（不提交二进制） |
| `test/SMB-ACCEPTANCE.md` & `test/e2e/modFullRegressionTests.bas` | 跨阶段端到端回归套件与 SMB 双客户端用户验收手册 | 依赖：Phase 01–06 全模块 |

## 功能范围与不做事项

### 范围
- Working Group LOCK/UNLOCK 全部用户交互、报告工作簿生命周期与权限隔离。
- 时长正整数及 UTC 溢出边界校验、`Safe at scan time` 快照到 Gate 内短事务的衔接。
- 全流程端到端回归（含 Ribbon 全按钮可点击、同 PID 双工具工作簿隔离、KnownReleased 流转）。
- 交付打包脚本、空库模板校验与 SMB 双客户端验收材料。

### 不做
- 重新实现 `ColumnLocks`、`WorkbookGate` 或 `StructureLocks` 的 DAO 事务逻辑（统一复用 Phase 02 服务）。
- 管理员代解他人 StructureLock 或按到期时间自动解锁。
- 由开发机单机测试替代用户在真实 SMB 共享环境执行的双客户端并发验收。

## 测试方案

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-06-*`：
- **扫描报告与主结论归类 (`BC-06-01` ~ `BC-06-05`)**：
  - 全空闲 -> `Safe at scan time`；仅存在过期列锁 -> `Safe at scan time` 且报告列出过期列锁；存在有效列锁或有效/过期 StructureLock -> `Not safe`；存在损坏/不可读项 -> `Unknown`；存在遗留/异常 Gate -> `RecoveryRequired`；
  - 混合状态组合断言主结论严格遵守 `RecoveryRequired > Unknown > Not safe > Safe at scan time`，且 `Summary` 与 `Column Locks` 保留全部资源级详情与 Gate 持有人/操作；关闭/刷新报告工作簿绝不修改工具工作簿或锁状态。
- **Working Group LOCK 流程 (`BC-06-06` ~ `BC-06-11`)**：
  - Picker Refresh/Confirm/Cancel/X；主结论非 `Safe at scan time` 时禁止进入时长输入；
  - 时长 `0`/负数/小数/非数字原处提示；极大正整数导致 UTC 到期溢出明确报错且不创建 StructureLock；Cancel/X 无副作用；
  - Confirm 后 Gate Busy/Unknown；Gate 内发现新 StructureLock/有效列锁/复扫阻塞时回滚并条件释 Gate；LOCK 成功与 Q-15 Commit Unknown 读回三分支。
- **Working Group UNLOCK 流程 (`BC-06-12` ~ `BC-06-17`)**：
  - StructureLock 不存在报 `No Structure Lock`；损坏/不可读/到期无法判断报 `Unknown` 失败关闭；有效与过期均展示 Owner/开始/到期时间；
  - Confirm 后 Gate Busy/Unknown；Gate 内重读发现锁已不存在（同事务删 Gate 报已清除）；重读 Unknown（留 Gate 转 `RecoveryRequired`）；当前 Username 与 Owner 大小写不匹配（拒绝删除、同事务删 Gate 报无权）；大小写不同但同用户名匹配（成功同事务删锁删 Gate）；Commit Unknown 读回分支。
- **跨阶段集成与 SMB 交付 (`BC-06-18` ~ `BC-06-22`)**：
  - 完整端到端闭环回归（Start Editing -> Edit -> View Changes -> Renew -> Submit 冲突/合并 -> KnownReleased -> 二次 Start Editing / Abandon / Close）；Working Group LOCK 生效后并发验证 Start Editing 阻断、已有会话 Submit 在 Gate 内被 StructureLock 拒绝；
  - 在目标 SMB 共享执行用户双客户端并发验收（UNC/映射盘、抢锁、接管、重获、Save Unknown 人工恢复、生产 Remote Save 启用门禁），未由用户实测回报前记为 `Blocked/PendingUserRun`。

## 边界情况与错误恢复

- **报告工作簿生命周期**：扫描报告为独立临时工作簿（不自动保存），用户查看或关闭报告时绝不触发工具工作簿的 `BeforeClose`、不得修改工具工作簿 `Saved` 状态或破坏 `WorkbookContext`。
- **结构维护后的在途编辑会话**：Working Group 创建 `StructureLock` 阻止的是**新的** Start Editing；若维护前已有他人的过期/未释放在途会话且在维护后尝试 Submit，Phase 05 的 Gate 内结构复核会重新检查 `StructureLock` 和 Remote 表头/结构并安全阻断，防止结构变更后旧会话误写入。
- **Owner 不可用 SOP**：本产品明确不提供管理员强制绕过 UNLOCK 的特权入口；当 Owner 永久离职或不可联系时，必须按维护窗口 SOP（全员停用工具后以空数据库模板重置或按管理流程处理）处置并在验收手册注明。

## 风险与未决问题

- **SMB 双客户端并发真实验收**：单机模拟无法覆盖 SMB 客户端缓存（oplocks/lease）、网络瞬断与跨机时钟偏差（虽然时间戳以文件/数据库 UTC 统一，仍需注意多客户端本地时钟漂移对剩余时间展示和宽限判断的影响，并在 SMB 验收清单中列出时钟同步核查项）。

## 验收标准

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-06-*` 单元与跨阶段集成测试 100% 通过并具有结果断言。
2. 完整 `.xlsm` 工具工作簿构建打包与空 `.accdb` 模板校验无误。
3. SMB 双客户端并发验收剧本与人工恢复 SOP 就绪，并在未获用户实地通过回报前保持生产 Remote Save 门禁开启。
