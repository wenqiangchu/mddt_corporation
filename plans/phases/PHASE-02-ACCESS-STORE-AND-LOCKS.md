# Phase 02：Access 存储与协作锁服务

## 阶段状态

Complete（`AccessStore/` 与 `Coordination/` 全部模块、空白模板 `assets/templates/mddtlock.accdb`、`BC-02-01`..`BC-02-32` 自动化测试及 `test/dao/Q03-AccessSmokeTest.ps1` 已全部实现并通过本机 Excel/ACE DAO 验证；平台验收项 `BC-02-33` 保留为 `Blocked/PendingUserRun` 待用户在目标部署环境执行回报）

## 阶段目的与背景

实现每份 MDDT 独立 Access 数据库（`mddtlock.accdb`）的 DAO 访问、固定 Schema 校验、短事务边界，以及三大核心协作状态服务：`WorkbookGate`、`ColumnLocks`（`LeaseBatch`）和 `StructureLocks`。本阶段为上层会话（Phase 03）、提交（Phase 05）与结构维护（Phase 06）提供统一的原子锁与故障安全边界。

将数据库存储与锁状态机集中在本阶段并严格独立于 Excel UI 的原因是：Access DAO 事务边界、Commit 结果 Unknown 读回、持久化 Gate（无 TTL 自动回收）及统一 `EffectiveExpiryAt` 计算属于高风险并发核心，必须先通过内存 Fake/故障注入把所有分支测透，同时交付空白 `.accdb` 的 64 位 ACE DAO 烟测代码给用户在目标环境验证（Q-03）。

## 实现方式

1. **数据库路径与固定 Schema 校验 (`AccessStore/`)**：
   - `AccessDbLocator` 按 `<工作簿目录>\history\mddtlock\<工作簿完整文件名>\mddtlock.accdb` 推导路径，支持 UNC 与盘符映射路径。
   - `DaoSessionFactory` 通过接口包装 `Microsoft Office 16.0 Access database engine Object Library`（64 位 ACE DAO），实现打开连接、关闭句柄和 `BeginTrans`/`CommitTrans`/`Rollback` 事务控制；测试时可注入 `FakeDaoWorkspace` 模拟连接失败、权限不足、记录损坏、CommitTrans 抛错/断连与部分提交。
   - `SchemaValidator` 校验三张固定表及必需字段/索引存在：`ColumnLocks`（`SheetName`, `StudyName`, `Username`, `Token`, `LeaseStartedAtUtc`, `LeaseExpiresAtUtc`, `BatchColumns`）、`WorkbookGate`（`Owner`, `GateToken`, `OperationKind`, `Stage`, `CreatedAtUtc`）和 `StructureLocks`（`Username`, `LeaseStartedAtUtc`, `LeaseExpiresAtUtc`）。数据库缺失、不可达、损坏或 Schema 不匹配时立即失败关闭，绝不自动建库、建表或升级 schema，也绝不解释为“没有锁”。
2. **WorkbookGate 持久互斥协议 (`Coordination/WorkbookGateService`)**：
   - 落实已批准的 **Q-01**：Gate 为持久记录，不设 TTL，不按时间自动过期、接管或删除。
   - `AcquireGate` 在短事务内尝试独占插入 Gate 记录；若已有记录，返回 `Busy` 并携带可读的持有人、操作类型与开始时间（不排队）；若已有记录状态为 `RecoveryRequired` 或损坏/不可读，返回 `RecoveryRequired`/`Unknown` 并阻止操作。
   - `UpdateGateStage` 用于在 Remote Save 前将阶段持久化为 `RemoteSaveStarted`，保存明确成功后更新为 `RemoteCommittedCleanupPending`，异常无法确认时置为 `RecoveryRequired`。
   - `ConditionalReleaseGate` 仅在确认尚未发生外部持久化且当前记录的 `GateToken` 仍精确匹配本次操作时执行删除；若发现 `GateToken` 不符或记录进入 `RecoveryRequired`，绝不删除他人或待恢复的 Gate。
3. **ColumnLocks 与 LeaseBatch 原子服务 (`Coordination/LeaseBatchService`)**：
   - **统一有效到期规则（Q-13 / R-01）**：所有占锁、接管、Renew 与 Submit 资格判定统一使用 `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟`；`now >= EffectiveExpiryAt` 即视为已过期，无论数据库 `Token` 是否已被他人更换。
   - **同事务业务变更与 Gate 释放（R-05）**：在 Gate 保护下，先重读结构锁与全部目标列/完整批次记录，校验资格（空闲列、已过期单列，或同 `Username` 有效完整批次的整批接管；任一目标被不同 `Username` 有效占用、记录损坏/不一致或存在结构锁即整批拒绝）；然后在**同一个 DAO 事务**内写入/原位更新完整 `LeaseBatch`（全有或全无，共同 `Username`、`Token`、`LeaseStartedAtUtc`、`LeaseExpiresAtUtc`、`BatchColumns` 以 `#` 分隔按物理列序排列），并在**同一事务内按 `GateToken` 删除本次 Gate**。
   - **Renew 与 Abandon/Submit 清理**：Renew 在 Gate 内重核完整成员、`Username`、`Token` 及 `now < EffectiveExpiryAt`，于同一 DAO 事务更新全批 `LeaseExpiresAtUtc` 并删除本次 Gate；Abandon 与 Submit 清理同样在 Gate 内重核后于同一 DAO 事务删除完整 `LeaseBatch` 行及本次 Gate（Submit 在 Remote Save 明确成功后执行）。
   - **Commit Unknown 读回（Q-11 / Q-16）**：当 `BeginTrans` 内确认尚未调用 `CommitTrans` 且 `Rollback` 明确成功时判为确定失败，可按 `GateToken` 条件释放 Gate；一旦 `CommitTrans` 抛出错误或连接中断导致结果 Unknown，立即在独立只读上下文读回目标完整批次与 Gate 记录：
     - 签出/接管 Unknown：完整预期批次精确匹配且本次 Gate 已删除 -> 按已成功处理；无目标批次且本次 Gate 仍属本次 -> 判定未提交并条件释放 Gate；部分写入/不匹配/无法读回 -> 置为 `RecoveryRequired`。
     - Renew Unknown：完整批次共同到期时间已更新为请求新值且本次 Gate 已删除 -> 返回真实数据库新值供会话刷新显示（外层仍按 Q-16 报告 `Renew failed`）；仍为旧值且本次 Gate 仍在 -> 判定未续约并条件释放 Gate；其余 -> `RecoveryRequired`。
     - 释放 Unknown：整批已删且 Gate 已删 -> 确认已释放；否则不猜成功、不删他人锁，交 `RecoveryRequired` 人工恢复。
4. **StructureLock 与全局状态扫描 (`Coordination/StructureLockService`)**：
   - **只读全量扫描（Q-02）**：读取全部 `ColumnLocks`、`StructureLock` 与 `WorkbookGate`，汇总各资源详情与 Unknown 原因；按 `RecoveryRequired > Unknown > Not safe > Safe at scan time` 计算 Summary 主结论。其中有效列锁（按 `EffectiveExpiryAt`）与有效/过期 `StructureLock` 均判为 `Not safe`；过期列锁保留展示但不单独阻止 `Safe at scan time`；损坏/不可读为 `Unknown`；遗留/阶段异常 Gate 为 `RecoveryRequired`。
   - **LOCK 短事务（Q-15）**：取得 Gate 后在单一短 DAO 事务内重读 `StructureLock` 与全部 `ColumnLocks` -> 确认无 `StructureLock`/有效 `ColumnLock`/`Unknown`/`RecoveryRequired` -> 插入 `StructureLock` -> 事务内复扫 `ColumnLocks` -> 安全则同一事务按 `GateToken` 删除本次 Gate 并 `CommitTrans`；任一校验或复扫不通过即 `Rollback` 后条件释 Gate；`CommitTrans` Unknown 按精确读回判定或保留 Gate 进入 `RecoveryRequired`。
   - **UNLOCK 短事务（Q-15）**：取得 Gate 后在单一短 DAO 事务内重读 `StructureLock` -> 若不存在则同事务删 Gate 并提示已清除；若 `Unknown` 则回滚并保留 Gate 进入 `RecoveryRequired`；若当前 `Username` 与 `Owner`（不区分大小写）不匹配则回滚并同事务删 Gate 报无权；匹配则同事务删除精确 `StructureLock` 行及本次 Gate；Commit Unknown 同样读回核验。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/vba/AccessStore/AccessDbLocator.cls` | 根据 MDDT 路径推导 `mddtlock.accdb` 路径并结合 `IFileSystemProbe` 校验存在性/可达性 | 输入：MDDT 绝对路径；输出：`AppResult<String>` |
| `src/vba/AccessStore/IDaoSession.cls` & `AceDaoSession.cls` | 抽象 ACE DAO（`DAO.DBEngine.120`）连接、参数化读写、`BeginTrans`/`CommitTrans`/`Rollback` 与句柄释放 | 依赖：64 位 ACE DAO；支持测试注入 `FakeDaoSession` |
| `src/vba/AccessStore/SchemaValidator.cls` | 校验 `ColumnLocks`、`WorkbookGate`、`StructureLocks` 三张表及全部必需列、主键/唯一索引 | 输入：DAO `Database`；输出：`AppResult<Boolean>` |
| `src/build/New-AccessTemplate.ps1` | 构建期生成固定三表与唯一索引、零业务记录的空白交付模板 `assets/templates/mddtlock.accdb` | 仅构建/测试夹具期使用；运行期产品代码严禁建库建表 |
| `src/vba/Coordination/ColumnLockRecord.cls`、`GateRecord.cls`、`StructureLockRecord.cls`、`LockInventory.cls` | 定义协作锁实体与全量扫描盘点结果结构 | 依赖：`Foundation/` |
| `src/vba/Coordination/WorkbookGateService.cls` | 实现 Gate 独占获取、Stage 持久化、按 `GateToken` 条件释放与恢复态判定 | 依赖：`IDaoSession`、`UtcClock`、`TokenGenerator` |
| `src/vba/Coordination/LeaseBatchService.cls` | 完整批次签出/接管/续约/释放同事务协调、5 分钟宽限计算及 Q-11/Q-16 Unknown 读回 | 依赖：`IDaoSession`、`WorkbookGateService`、`UtcClock`、`UserIdentity` |
| `src/vba/Coordination/StructureLockService.cls` | 只读全量扫描、Summary 优先级归类、LOCK/UNLOCK 短事务及 Q-15 Unknown 读回 | 依赖：`IDaoSession`、`WorkbookGateService`、`UtcClock`、`UserIdentity` |
| `test/dao/Q03-AccessSmokeTest.ps1` | Q-03 目标环境空白 `.accdb` 打开、Schema 校验与 Excel VBA + ACE DAO 事务 Commit/Rollback 可重复烟测脚本 | 交付用户在 64 位 Excel/Access 环境执行 |

## 功能范围与不做事项

### 范围
- `<工作簿目录>\history\mddtlock\<工作簿完整文件名>\mddtlock.accdb` 路径映射与固定 schema 校验。
- `WorkbookGate`、`ColumnLocks`（完整 `LeaseBatch`）、`StructureLocks` 的全部原子操作、故障分类和 Unknown 读回状态机。
- 空白 `.accdb` 交付模板结构契约文档与 Q-03 烟测代码。

### 不做
- 自动创建 `.accdb` 文件、自动建表/建索引或任何 schema 迁移升级。
- 从 SMB 历史快照恢复损坏数据库（仅保留维护窗口人工空模板替换规则）。
- Excel Remote MDDT 读写、Picker 窗体、Ribbon UI、ChangeSet/Merge（Phase 03–06）。
- Gate 基于 TTL 的自动接管或自动删除。

## 测试方案

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-02-*`：
- **数据库路径与 Schema 校验 (`BC-02-01` ~ `BC-02-04`)**：
  - 数据库不存在、不可达/无权限、文件损坏、缺失任一张表或关键列/索引、UNC 与盘符路径映射；断言全部明确失败且不自动建库或解释为“无锁”。
- **WorkbookGate 互斥与阶段 (`BC-02-05` ~ `BC-02-09`)**：
  - 空闲取得成功；Busy 时返回持有人/操作且不覆盖 Gate；已有 `RecoveryRequired`/`RemoteSaveStarted` 或损坏 Gate 阻断操作；`GateToken` 匹配时释放成功，不匹配时拒绝删除他人 Gate；阶段合法流转至 `RemoteSaveStarted` / `RemoteCommittedCleanupPending` / `RecoveryRequired`。
- **LeaseBatch 全有或全无与宽限边界 (`BC-02-10` ~ `BC-02-19`)**：
  - 多列新签出成功（同事务建批+删 Gate）；混合占用（其中 1 列被他人持有/记录损坏/存在 StructureLock）整批回滚且无残留列锁；同 `Username` 有效批次接管替换完整批次与新 Token；过期列（`now >= LeaseExpiresAtUtc + 5 分钟`）单列重获与新列合批；宽限窗口边界（`4分59秒` 仍阻止他人且允许原会话 Renew/Submit，`5分00秒` 拒绝原会话 Renew/Submit 并允许他人获取）；Abandon/Submit 清理时成员缺失或 `Token` 变更整批拒绝。
- **DAO 故障注入与 Unknown 读回 (`BC-02-20` ~ `BC-02-24`)**：
  - `BeginTrans` 内失败且 `Rollback` 成功 -> 条件释 Gate；`CommitTrans` 抛错/断连（Q-11 签出完整命中/无批次/部分写入/不可读；Q-16 Renew 新值命中/旧值命中/部分不一致；释放 Unknown 读回）均断言精确状态输出与 Gate 保留/释放结论。
- **StructureLock 扫描与 Q-15 事务 (`BC-02-25` ~ `BC-02-32`)**：
  - 全量扫描四态混合（`RecoveryRequired > Unknown > Not safe > Safe at scan time`）、过期列锁不单独阻断但仍保留报告、过期 StructureLock 仍判 `Not safe`。
  - LOCK 事务内出现新 StructureLock/有效列锁/复扫出现阻塞 -> 回滚且仅条件释 Gate；LOCK 成功 -> 写锁并同事务删 Gate；UNLOCK 不存在/Unknown/Owner 不匹配（大小写不敏感匹配测试）/匹配删除与 Commit Unknown 读回分支。
- **目标环境执行（Q-03）**：
  - 提供独立测试脚本和空 `.accdb` 验证步骤，由用户在真实 64 位 Excel/Access 环境运行并回报 Open/Schema/BeginTrans/CommitTrans/Rollback 实测结果；未回报前该平台项标记为 `Blocked/PendingUserRun`，不冒充通过。

## 边界情况与错误恢复

- **记录字段损坏或格式异常**：`owner`/锁行出现空必填字段、非法 UTC 时间、无效 `BatchColumns`（含 `#` 或与成员不一致）或缺失关联批次成员时，一律判为 `Unknown` 或 `RecoveryRequired`，禁止按空闲或自动修复处理。
- **句柄与 COM 释放**：任何查询/事务异常分支都必须在退出前关闭 `Recordset` 与 `Database` 对象，防止 `.laccdb` 锁文件残留阻塞后续客户端或模板重置维护。
- **数据库损坏维护窗口重置**：明确本阶段锁层不提供运行期“一键重建库”；仅通过测试验证：人工用空模板替换后，所有旧会话持有的 `Token` 在任何操作重核时均被拒绝，且新会话可重新从空库启动。

## 风险与未决问题

- **目标环境 DAO 兼容性（Q-03）**：64 位 ACE DAO 对空 `.accdb` 在并发文件共享及本地 `TEMP` 日志耗尽下的异常表现只能在目标环境确认；本阶段先用 Fake 覆盖全部 Unknown 状态机，同时准备可重复测试交付用户实测。
- **Access 文本大小写不敏感**：Access SQL/索引默认忽略大小写，查询与比对 `Username`、`SheetName`、`StudyName` 时需明确键规范并在 Phase 03/06 前置拒绝同 Sheet 大小写重名 Study 列，避免把唯一索引冲突直接暴露成未分类 DAO 异常。

## 验收标准与实测记录

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-02-01` ~ `BC-02-32` Fake/故障注入用例 100% 编写并通过真实 Excel VBA 运行器结果断言（`src/build/Run-VbaTests.ps1`：`TOTAL=46 PASSED=46 FAILED=0`，覆盖 Phase 01 + Phase 02）。
2. 所有业务变更（LeaseBatch 签出/接管/续约/释放、StructureLock LOCK/UNLOCK）均实现“与按 `GateToken` 删除 Gate 处于同一 DAO 事务”，除确认未提交回滚外不出现拆分释放。
3. Q-03 目标环境 `.accdb` DAO 事务测试包（`test/dao/Q03-AccessSmokeTest.ps1`）及空白模板（`assets/templates/mddtlock.accdb`）已交付，本机 64 位 Excel/ACE 16.0 烟测通过；目标部署环境由用户实测回报前，`BC-02-33` 保持 `Blocked/PendingUserRun`。
