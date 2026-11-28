# 业务分支覆盖矩阵

## 规则
- 每个具体处理逻辑分支至少一条带结果断言的测试；覆盖率目标 100%。
- 分支包括条件正/反、每个状态/枚举、取消/X、早退、异常类别、回滚、未知提交结果、资源清理及重试/不重试。
- Fake/故障注入先覆盖代码可表达的分支；Excel/DAO/SMB 平台语义另行验收。
- 未实现/未运行的需求分支记录为 `Pending`；须用户在目标环境执行的项记为 `Blocked/PendingUserRun`，不得标记 Pass。
- 状态：`Pending`（用例已规划，代码未实现）→ `Planned`（代码已实现，用例编写中）→ `Pass` / `Fail` / `Blocked`。用例与对应 Phase 计划（`plans/phases/PHASE-01~06`）保持同步。

## Phase 01：基础能力与构建骨架（BC-01-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-01-01 | UTF-8 无 BOM / 带 BOM 配置读取 | Unit/Fake | 两种编码均解析成功，内容一致 | Pending |
| BC-01-02 | 空行、键名大小写混合（`version=2`）、键值前后空格/Tab | Unit/Fake | trim 与大小写不敏感键名匹配生效，路径顺序保留 | Pending |
| BC-01-03 | 配置文件缺失 / 不可读 / 无权限 | Unit/Fake | 返回可确认错误；不创建、不改写 `config.ini` | Pending |
| BC-01-04 | 含注释行（`#`/`;`）或未知键 | Unit/Fake | 整份配置判无效并给出错误定位 | Pending |
| BC-01-05 | 缺少 `Version` / 值非 `2` / `Version` 重复出现 | Unit/Fake | 三种情况均拒绝加载 | Pending |
| BC-01-06 | 无 `WorkbookPath` / 空 `WorkbookPath` / 相对路径 / 路径指向目录 | Unit/Fake | 拒绝并给出具体路径错误 | Pending |
| BC-01-07 | 字面重复路径（区分大小写判重） | Unit/Fake | 同字面路径拒绝；UNC 与映射盘不判别名 | Pending |
| BC-01-08 | 绝对路径接受（UNC 与盘符绝对路径均合法，不强制要求 UNC）及相对路径拒绝 | Unit/Fake | 绝对 UNC 与盘符路径均通过语法校验；相对路径拒绝；原顺序不变 | Pending |
| BC-01-09 | `UserIdentity` 用户名获取与大小写不敏感比较 | Unit/Fake | 空/异常返回错误；比较大小写不敏感 | Pending |
| BC-01-10 | `UtcClock` ISO 8601 解析合法/非法字符串 | Unit/Fake | 非法格式返回错误，不生成非法日期 | Pending |
| BC-01-11 | 分钟加法溢出检测 | Unit/Fake | 极大分钟数返回溢出错误（供 LOCK 时长校验复用） | Pending |
| BC-01-12 | `TokenGenerator` 唯一性 | Unit/Fake | 连续生成不重复且不含 PID | Pending |
| BC-01-13 | 工具工作簿 `EnableAutoRecover = False` 局部生效 | Excel | `ThisWorkbook.EnableAutoRecover=False`；全局 `Application.AutoRecover.Enabled` 不变 | Pending |
| BC-01-14 | `AppResult` 错误分级 | Unit/Fake | 各错误类别携带可确认原因，不裸抛 | Pending |
| BC-01-15 | 构建脚本产出测试 `.xlsm` 并注入模块；导入 LF / CRLF / 混合换行 | Build/Excel | 源文件不变；临时导入文件统一 CRLF；三种输入的模块名、代码和执行结果一致 | Pending |
| BC-01-16 | 测试运行器硬超时与进程清理 | Build | 超时强杀后无残留 `EXCEL.EXE`；临时目录清理 | Pending |

## Phase 02：Access 存储与协作锁服务（BC-02-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-02-01 | 数据库不存在 / 不可达 / 无权限 | Unit/Fake | 明确失败关闭；不解释为“没有锁” | Pending |
| BC-02-02 | Schema 缺表 / 缺列 / 缺索引 / 文件损坏 | Unit/Fake | 失败关闭；不自动建库建表 | Pending |
| BC-02-03 | UNC 与盘符路径数据库定位 | Unit/Fake | `mddtlock.accdb` 路径推导正确 | Pending |
| BC-02-04 | Gate 空闲取得成功 | Unit/Fake | 插入记录含 Owner/GateToken/OperationKind/Stage/CreatedAtUtc | Pending |
| BC-02-05 | Gate Busy（已有记录） | Unit/Fake | 返回 Busy+持有人/操作；不排队、不覆盖 | Pending |
| BC-02-06 | Gate 处于 RecoveryRequired / 损坏 | Unit/Fake | 阻断操作并要求人工恢复 | Pending |
| BC-02-07 | GateToken 匹配的条件释放 | Unit/Fake | 匹配删除成功 | Pending |
| BC-02-08 | GateToken 不匹配时拒绝删除 | Unit/Fake | 不删他人/新代次 Gate | Pending |
| BC-02-09 | Gate 阶段流转 | Unit/Fake | `RemoteSaveStarted`→`RemoteCommittedCleanupPending`→`RecoveryRequired` 合法流转 | Pending |
| BC-02-10 | 多列新签出（同事务建批+删 Gate） | Unit/Fake | 全批写入且 Gate 同事务删除 | Pending |
| BC-02-11 | 混合占用（1 列被他人有效持有） | Unit/Fake | 整批回滚，无残留列锁 | Pending |
| BC-02-12 | 成员损坏/不一致或存在 StructureLock | Unit/Fake | 整批拒绝 | Pending |
| BC-02-13 | 同 Username 有效批次整批接管 | Unit/Fake | 批次整体换新 Token/租期 | Pending |
| BC-02-14 | 过期列单列重获并入新批 | Unit/Fake | 原位更新不扩展过期旧批 | Pending |
| BC-02-15 | 宽限边界 `now = LeaseExpiresAtUtc+4m59s` | Unit/Fake | 仍阻止他人获取；原会话可 Renew/Submit | Pending |
| BC-02-16 | 宽限边界 `now >= +5m00s` | Unit/Fake | 视为过期；原会话被拒；他人可获取 | Pending |
| BC-02-17 | Abandon/Submit 清理时成员缺失/Token 变更 | Unit/Fake | 整批拒绝释放 | Pending |
| BC-02-18 | Renew 更新全批共同到期并删 Gate | Unit/Fake | 全批新到期时间一致，Token 不变 | Pending |
| BC-02-19 | `BeginTrans` 失败且 Rollback 明确成功 | Unit/Fake | 判定失败；条件释 Gate | Pending |
| BC-02-20 | CommitTrans Unknown：签出完整命中+Gate 已删 | Unit/Fake | 按成功处理（Q-11） | Pending |
| BC-02-21 | CommitTrans Unknown：无批次+Gate 仍在 | Unit/Fake | 判定失败并条件释 Gate（Q-11） | Pending |
| BC-02-22 | CommitTrans Unknown：部分写入/不可读 | Unit/Fake | `RecoveryRequired`，不自动修补（Q-11） | Pending |
| BC-02-23 | CommitTrans Unknown：Renew 新值命中（Q-16） | Unit/Fake | 返回真实新值供刷新，外层仍报 failed | Pending |
| BC-02-24 | CommitTrans Unknown：Renew 旧值命中（Q-16） | Unit/Fake | 判定未续约；条件释 Gate | Pending |
| BC-02-25 | 释放 Unknown 读回：整批+Gate 已删 | Unit/Fake | 确认已释放 | Pending |
| BC-02-26 | 扫描混合状态主结论归类 | Unit/Fake | 严格遵守 `RecoveryRequired>Unknown>Not safe>Safe` | Pending |
| BC-02-27 | 过期列锁扫描不单独阻断 Safe | Unit/Fake | 报告保留过期列但判 Safe | Pending |
| BC-02-28 | LOCK 事务内发现新 StructureLock/有效列锁 | Unit/Fake | 回滚+条件释 Gate | Pending |
| BC-02-29 | LOCK 成功（插锁+复扫+删 Gate 同事务） | Unit/Fake | StructureLock 存在且 Gate 删除 | Pending |
| BC-02-30 | UNLOCK：锁不存在 / Unknown / Owner 不匹配 | Unit/Fake | 分别报已清除/保留 Gate/拒绝删除 | Pending |
| BC-02-31 | UNLOCK：Owner 大小写不敏感匹配成功 | Unit/Fake | 同事务删锁+删 Gate | Pending |
| BC-02-32 | 空模板重置后旧 Token 失效 | Unit/Fake | 旧会话任何核验均被拒绝 | Pending |
| BC-02-33 | Q-03 目标环境空 `.accdb` DAO 事务烟测 | DAO/用户执行 | Open/Schema/Commit/Rollback 实测回报 | Blocked/PendingUserRun |

## Phase 03：会话与签出生命周期（BC-03-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-03-01 | `A:H` 锚点识别与无锚点拒绝 | Unit/Excel | 最多 8 列复合键；A:H 无 Product 列拒绝 | Pending |
| BC-03-02 | Study 列名含 `#` 拒绝 | Unit/Excel | 拒绝签出 | Pending |
| BC-03-03 | 同 Sheet Study 标题忽略大小写重名（未选中列也检查） | Unit/Excel | 整 Sheet 拒绝并指明列位置 | Pending |
| BC-03-04 | Active Session 存在时点击 Start Editing | Unit/Fake | `Active Session Exists`；Cancel/X 零副作用 | Pending |
| BC-03-05 | KnownReleased 工作区点 Start Editing：Cancel/X | Unit/Fake | 两表原样保留 | Pending |
| BC-03-06 | KnownReleased 工作区点 Start Editing：Confirm | Unit/Fake | 仅清 Local 留 Base，继续流程 | Pending |
| BC-03-07 | Confirm 丢弃后 Picker 取消/签出失败 | Unit/Fake | 旧 Base+空 Local 保留 | Pending |
| BC-03-08 | 各 Picker 页 Refresh/单击/未选 Confirm/Cancel/X | Unit/Fake | 只选中不跳页；Cancel/X 无副作用 | Pending |
| BC-03-09 | MDDT Confirm 重读发现有效/过期/Unknown StructureLock | Unit/Fake | 阻断进入 Sheet 选择 | Pending |
| BC-03-10 | 选中有效旧批次成员强制扩展 `BatchColumns` | Unit/Fake | 展示完整范围并需确认 | Pending |
| BC-03-11 | 过期列不自动扩展旧批 | Unit/Fake | 按单列候选 | Pending |
| BC-03-12 | 租期输入 4/121/非整数/默认 30 | Unit/Fake | 非法原处提示；有效进入最终确认 | Pending |
| BC-03-13 | Gate Busy/Unknown/RecoveryRequired | Unit/Fake | 不排队/失败关闭 | Pending |
| BC-03-14 | Gate 内重核失败/Remote 读取失败/事务回滚 | Unit/Fake | 条件释 Gate；工作区不被覆盖 | Pending |
| BC-03-15 | 签出 Commit Unknown 三分支（Q-11） | Unit/Fake | 建会话/判失败/RecoveryRequired | Pending |
| BC-03-16 | Renew：无活动会话报 `No Active Session` | Unit/Fake | 不访问数据库 | Pending |
| BC-03-17 | 到期提醒按原始到期时间触发 | Unit/Fake | 非提前 1/3 提醒 | Pending |
| BC-03-18 | `now >= EffectiveExpiryAt` 直接拒绝 Renew | Unit/Fake | 即使 Token 未变 | Pending |
| BC-03-19 | Renew Cancel/X 不写入 DAO 且不重置宽限 | Unit/Fake | 截止时间不变 | Pending |
| BC-03-20 | Renew 失败/Unknown 报 `Renew failed` | Unit/Fake | Q-16 读回新值时刷新展示但报 failed | Pending |
| BC-03-21 | Abandon：无会话无残留 `Nothing to Abandon` | Unit/Fake | 无副作用 | Pending |
| BC-03-22 | Abandon：无会话有残留走 Q-08 清理 | Unit/Fake | 成功清空/失败零副作用；不访问 Access | Pending |
| BC-03-23 | Abandon：有改动 Cancel/X | Unit/Fake | 全部保留 | Pending |
| BC-03-24 | Abandon：Confirm 释放整批+Gate | Unit/Fake | KnownReleased；内存关窗基线更新；Base/Local 保留 | Pending |
| BC-03-25 | Abandon：Gate Busy/Token 失效/Unknown | Unit/Fake | 拒绝释放并保留工作区 | Pending |
| BC-03-26 | 关窗：无活动无保留区直接关 | Unit/Excel | `Saved=True`；零次 Access 调用 | Pending |
| BC-03-27 | 关窗：Busy 拦截 | Unit/Excel | 取消关闭；Saved 不改 | Pending |
| BC-03-28 | 关窗：有改动 Stay vs Close | Unit/Excel | Stay 留簿；Close 设 Saved=True 且不动锁 | Pending |
| BC-03-29 | 关窗：检测 Unknown 默认 Stay / Close Anyway | Unit/Excel | 放行时 Saved=True；零 Gate/锁访问 | Pending |
| BC-03-30 | 关窗基线：成功 Submit 后无后续改动不弹提示 | Unit/Excel | 基线已更新 | Pending |
| BC-03-31 | 同 PID 双工具工作簿会话隔离 | Excel | 会话/Token/Ribbon 互不串扰 | Pending |
| BC-03-32 | Ribbon 始终可点击、不写 `Application.StatusBar` | Excel | 状态由操作内前置校验反馈 | Pending |

## Phase 04：变化分析与导出（BC-04-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-04-01 | 仅字符串值变化 | Unit/Excel | `TextFont` 组件进入 ChangeSet | Pending |
| BC-04-02 | 仅逐字符局部字体变化 | Unit/Excel | `TextFont` 判变化 | Pending |
| BC-04-03 | 仅直接填充变化 | Unit/Excel | `Fill` 独立判变化 | Pending |
| BC-04-04 | 同格 TextFont 冲突而 Fill 不冲突 | Unit/Excel | 两组件独立裁决 | Pending |
| BC-04-05 | 仅边框/对齐/数字格式/条件格式变化 | Unit/Excel | 空 ChangeSet；判“无改动” | Pending |
| BC-04-06 | 混合变化（字体+边框） | Unit/Excel | 仅受支持组件进入 ChangeSet | Pending |
| BC-04-07 | 公式新增/删除/表达式改变 | Unit/Excel | 拒绝提交；未变公式不拒 | Pending |
| BC-04-08 | 不支持值类型 | Unit/Excel | 拒绝处理 | Pending |
| BC-04-09 | 行列增删或表头变动 | Unit/Excel | 拒绝并保留编辑区 | Pending |
| BC-04-10 | 锚点仅格式变化 | Unit/Excel | 忽略格式，不拒绝 | Pending |
| BC-04-11 | 锚点值修改 | Unit/Excel | 拒绝；列出地址及 Base/Local 值 | Pending |
| BC-04-12 | 锚点行序变化（排序） | Unit/Excel | 拒绝 | Pending |
| BC-04-13 | View Changes：无受支持改动 | Unit/Fake | `No changes to export`；不建/覆盖文件 | Pending |
| BC-04-14 | 变化行过滤与 `<No changes>` 占位符 | Unit/Excel | 未改格写占位符；无变化行不输出 | Pending |
| BC-04-15 | 本地清空为空白导出真实空白 | Unit/Excel | 不写 `<No changes>` | Pending |
| BC-04-16 | Product 列保留表头和值 | Unit/Excel | 不复制格式 | Pending |
| BC-04-17 | KnownReleased 状态下 View Changes 可用 | Unit/Fake | 零次 Remote/Access 触碰 | Pending |
| BC-04-18 | 同日同名覆盖成功 | Unit/Fake | 临时文件完整保存后替换 | Pending |
| BC-04-19 | Downloads 无写权限/临时保存失败 | Unit/Fake | 英文错误；旧文件完好 | Pending |
| BC-04-20 | 同名目标被占用/只读 | Unit/Fake | 替换失败；原文件无损 | Pending |
| BC-04-21 | 临时文件清理失败 | Unit/Fake | 错误含临时文件完整路径 | Pending |
| BC-04-22 | 接入真实 ChangeSetAnalyzer 后 Phase 03 回归 | Unit/Fake | Abandon/关窗检测三态正确 | Pending |

## Phase 05：三方合并与 Submit（BC-05-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-05-01 | Idle/KnownReleased 点击 Submit | Unit/Fake | `No Active Session`；零次 Remote/Access 访问 | Pending |
| BC-05-02 | Busy 拦截并发 Submit | Unit/Fake | 不并发执行 | Pending |
| BC-05-03 | 无受支持改动 | Unit/Fake | `No Changes`；不访问 Remote/锁 | Pending |
| BC-05-04 | 非法公式/结构/锚点拒绝 | Unit/Fake | 错误定位详尽；保留编辑区 | Pending |
| BC-05-05 | Remote 不可读/锚点映射失败 | Unit/Fake | 停止并保留工作区 | Pending |
| BC-05-06 | 预览/冲突确认 Cancel/X | Unit/Fake | 零副作用返回 | Pending |
| BC-05-07 | 三方规则 4 分支（TextFont 与 Fill 独立） | Unit/Fake | 保留 Remote/应用 Local/一致/冲突判定正确 | Pending |
| BC-05-08 | 全批选“保留全部 Remote” | Unit/Fake | 冲突取 Remote；非冲突 Local 改动仍应用 | Pending |
| BC-05-09 | 全批选“全部使用 Local” | Unit/Fake | 冲突取 Local；未改组件保持 Remote | Pending |
| BC-05-10 | 验证不整列/整表覆盖 | Unit/Fake | 仅变化组件写入 | Pending |
| BC-05-11 | Export Conflicts 内容渲染 | Unit/Excel | 三列+`<No conflicts>`+三方字体/填充 | Pending |
| BC-05-12 | Export Conflicts 失败保护 | Unit/Fake | 复用 SafeExportWriter 语义 | Pending |
| BC-05-13 | 确认后 Gate Busy/Unknown/RecoveryRequired | Unit/Fake | 不排队/失败关闭 | Pending |
| BC-05-14 | Gate 内 Token 变更/成员缺失/StructureLock 存在 | Unit/Fake | 拒绝写入；不开写句柄 | Pending |
| BC-05-15 | `now >= EffectiveExpiryAt` 即使 Token 未变 | Unit/Fake | 拒绝 Submit | Pending |
| BC-05-16 | Gate 内重读 Remote 与预览不一致 | Unit/Fake | 释 Gate、刷新预览重新确认 | Pending |
| BC-05-17 | 生产门禁未通过阻断 Save | Unit/Fake | 保留 Local 与锁 | Pending |
| BC-05-18 | Remote 可写打开失败（缺失/权限/占用） | Unit/Fake | 可辨认原因；确认无 Save 后条件释 Gate | Pending |
| BC-05-19 | 持久化 `RemoteSaveStarted` 后单次 `Save()` | Unit/Fake | 不调 `SaveAs`；仅一次 Save | Pending |
| BC-05-20 | Save 明确失败 | Unit/Fake | 保留批次；条件释 Gate | Pending |
| BC-05-21 | Save Unknown：禁重试先核验 | Unit/Fake | 核验已保存→`RemoteCommittedCleanupPending`；未确认→留 Gate 置 RecoveryRequired | Pending |
| BC-05-22 | 清理事务成功 | Unit/Fake | KnownReleased；关窗基线更新；仅 Close 弹窗 | Pending |
| BC-05-23 | 清理失败/Unknown | Unit/Fake | 不重提 Save；报告 Remote 已保存及清理未确认 | Pending |
| BC-05-24 | 成功后再点 Submit | Unit/Fake | `No Active Session` | Pending |

## Phase 06：Working Group 与集成（BC-06-*）

| Test ID | 分支条件/结果 | Level | 预期断言 | Status |
|---|---|---|---|---|
| BC-06-01 | 扫描全空闲 | Unit/Fake | `Safe at scan time` | Pending |
| BC-06-02 | 仅过期列锁 | Unit/Fake | Safe；报告列出过期列 | Pending |
| BC-06-03 | 有效列锁 / 有效或过期 StructureLock | Unit/Fake | `Not safe` | Pending |
| BC-06-04 | 损坏/不可读项 | Unit/Fake | `Unknown`；详情保留 | Pending |
| BC-06-05 | 遗留/异常 Gate | Unit/Fake | `RecoveryRequired` | Pending |
| BC-06-06 | 非 Safe 阻断进入时长输入 | Unit/Fake | 不显示输入框 | Pending |
| BC-06-07 | 时长 0/负数/小数/非数字 | Unit/Fake | 原处提示 | Pending |
| BC-06-08 | 时长溢出 UTC 到期无法表示 | Unit/Fake | 明确报错；不创建 StructureLock | Pending |
| BC-06-09 | LOCK：Gate 内发现阻塞项 | Unit/Fake | 回滚+条件释 Gate | Pending |
| BC-06-10 | LOCK 成功与 Commit Unknown 三分支 | Unit/Fake | 成功/失败释 Gate/RecoveryRequired | Pending |
| BC-06-11 | LOCK 后结构锁阻断新签出（含过期） | Unit/Fake | Start Editing 被拦截 | Pending |
| BC-06-12 | UNLOCK：锁不存在/Unknown/损坏 | Unit/Fake | No Structure Lock/失败关闭 | Pending |
| BC-06-13 | UNLOCK：Username 与 Owner 大小写不同但同用户 | Unit/Fake | 匹配成功删除 | Pending |
| BC-06-14 | UNLOCK：Username 不匹配 | Unit/Fake | 拒绝删除；释 Gate 报无权 | Pending |
| BC-06-15 | UNLOCK：锁已被他人清除 | Unit/Fake | 报已清除；同事务删 Gate | Pending |
| BC-06-16 | 报告工作簿不自动保存/不影响工具簿 | Excel | 关闭报告不触发工具簿保存 | Pending |
| BC-06-17 | 端到端回归：Start→Edit→View→Renew→Submit→KnownReleased | Excel/Fake | 全链路状态与数据库断言 | Pending |
| BC-06-18 | LOCK 期间在途会话 Submit 被结构复核阻断 | Unit/Fake | Gate 内 StructureLock 拒绝 | Pending |
| BC-06-19 | 最终打包构建与空模板校验 | Build | 交付 `.xlsm` 可用；模板 schema 校验通过 | Pending |
| BC-06-20 | SMB 双客户端并发验收 | SMB/用户执行 | 抢锁/接管/重获/Save Unknown 恢复/LOCK 阻断全通过 | Blocked/PendingUserRun |

## 状态汇总

| Phase | 用例数 | Pass | Fail | Pending | Blocked |
|---|---|---|---|---|---|
| 01 | 16 | 0 | 0 | 15 | 1* |
| 02 | 33 | 0 | 0 | 32 | 1 |
| 03 | 32 | 0 | 0 | 32 | 0 |
| 04 | 22 | 0 | 0 | 22 | 0 |
| 05 | 24 | 0 | 0 | 24 | 0 |
| 06 | 20 | 0 | 0 | 19 | 1 |

*BC-01-16 的进程清理验证随首个 Excel 测试套件一起执行。产品代码尚未开始实现；所有条目按规范保持 Pending，不得标记 Pass。
