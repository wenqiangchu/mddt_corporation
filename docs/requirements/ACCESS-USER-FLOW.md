# Access-backed MDDT Lock：产品行为需求基线

> **状态：已确认需求基线（Phase 00 已通过，进入分阶段开发）。** 本文记录当前明确确认的行为，不依赖任何外部仓库或文件。已批准规则、对应影响、待执行测试及后续实施边界均在本仓库明文记录。
>
> **自包含要求：** 本文件完整说明本产品已确认的用户可见行为、术语、按钮交互、分支和后续验证安排。理解或执行其中的产品规则不需要查阅任何外部仓库、旧项目文件或其它文档；未决行为不得由外部资料补全。

## 1. 产品目的和运行边界

工具服务于共享 Metadata 工作簿（MDDT）的协作编辑。用户选取 MDDT、工作表和一个或多个 Study（列标题以 `AMG` 开头）列，在工具工作簿的 `Local` 编辑，之后通过三方合并将允许的改动写回 Remote MDDT。协作状态保存在每份 MDDT 对应的 Access 数据库中。

当前确认的目标环境为 64 位 Excel/Access。用户工作电脑报告 Excel 与 Access 均为 Version 2610, Build 20527.20194, 64-bit；VBE 中 `Microsoft Office 16.0 Access database engine Object Library` 可勾选。对空白 `.accdb` 的 DAO 打开及事务测试仍未完成。

工具按工具工作簿持有会话，不按 Excel PID 共享令牌。产品约定为每位用户同一时间只打开一个工具工作簿。状态显示在本工具 Ribbon，不使用 `Application.StatusBar`，不依据未限定 Workbook 的 `ActiveWorkbook`/`ActiveSheet` 推导会话归属。

### 配置文件

本产品读取以下用户级配置文件位置和文本格式：`%LOCALAPPDATA%\MDDTLock\config.ini`。文件采用 UTF-8（允许 BOM），格式如下：

```ini
Version=2
WorkbookPath=\\server\share\metadata\MDDT.xlsx
WorkbookPath=Z:\metadata\MDDT-Secondary.xlsx
```

每个非空配置行按第一个 `=` 拆分键和值；键和值两端的 ASCII 空格与 Tab 去除。`Version` 键名不区分大小写，必须恰好出现一次且值为 `2`；必须至少配置一个非空 `WorkbookPath`。允许空行；不支持注释、未知键或相对路径。多个 `WorkbookPath` 按文件原顺序保留；去除两端空白后，路径按区分大小写的字面值判重，不把 UNC 与映射盘路径推导为别名。路径指向目录、路径为空、目标文件不存在/不可达/无权限或配置整体无效时明确失败，不自动创建或改写配置文件。`WorkbookPath` 接受绝对 UNC 和盘符路径（包括映射盘）；生产配置必须指向 UNC 或映射到共享目录的盘符路径，本机绝对路径仅用于受控测试。错误对话框后续行为见 Q-12。租期由 Start Editing 界面输入，默认 30 分钟，范围为 5–120 分钟整数，不作为配置键。

## 2. Ribbon 与工具工作簿

Ribbon 提供：

- **Start Editing**：选择 MDDT、Sheet、一个或多个 Study 列并签出。
- **Submit**：预览、确认并提交 Local 改动。
- **Abandon**：放弃当前编辑并释放完整列批次；没有活动 Session/LeaseBatch 但 Base/Local 残留时，可用于清理工作区（Q-08）。
- **Renew**：主动续约完整列批次；到期时可询问用户是否续约。
- **View Changes**：查看 Base 与 Local 的差异，不修改 Remote 或锁状态。
- **Working Group**：进入 LOCK/UNLOCK 结构维护流程。
- **Session 信息**：显示所选 MDDT、Sheet、Study/列和租期剩余时间；无会话时显示空闲状态。

目标共享 MDDT 在使用前必须已解除工作簿/工作表保护且可编辑；工具不提示、保存或管理保护密码，也不负责切换保护状态。若目标 MDDT 已在当前 Excel 进程中由用户直接打开，用户须先手动关闭；工具不检测、自动关闭或复用该实例。

工具工作簿有固定的 `Base` 和 `Local` 两张工作表；两表对象不删除/替换，新打开时为空。Base 供比较并面向用户只读，Local 是可编辑区。运行期不得调用 `Save`/`SaveAs` 将 Base/Local 数据持久化到工具 `.xlsm`。打开工具工作簿时只关闭该工作簿自身 AutoRecover（`ThisWorkbook.EnableAutoRecover = False`），不得修改 Excel 全局 `Application.AutoRecover.Enabled`，也不得影响同一 Excel 进程中的其它工作簿。若仍出现恢复副本，它不恢复内存中的 Session/Token；按恢复副本 SOP 不用它执行会话/锁定操作，只允许查看并使用 View Changes 导出人工材料；按钮仍保持可点击，误点时仍由普通流程前置检查处理。

`KnownReleased` 表示当前 Tool Workbook 中原 LeaseBatch 已确认释放，不表示仍有活动 LeaseBatch。成功 Submit 后 Base/Local 原样保留，用户仍可查看/编辑；成功 Abandon 释放锁后同样保留 Base/Local。两种成功操作都结束活动 LeaseBatch，进入保留工作区状态；原批次不能再次提交，必须重新 Start Editing 并取得新批次。用户在保留工作区状态下另行点击 Start Editing 时，必须先确认是否丢弃该工作区；确认仅清理 Local、保留 Base，再继续 Picker。Picker 被取消或签出失败时保留旧 Base 与已清空的 Local；只有新签出成功才以新目标替换两表。无活动 LeaseBatch 且 Base/Local 有残留时，Abandon 按 Q-08 清理两表；清理失败不产生任何副作用。

## 3. MDDT 与列识别规则

- Sheet 第 1 行为表头；以 `AMG` 开头（忽略大小写）的表头是 Study 列。
- 本文件中的 Product 列定义为：第 1 行表头非空且不以 `AMG` 开头（忽略大小写）的列；Product 列位于 Study 列之前。
- 行锚点由物理列 A:H 中符合 Product 定义的列按物理顺序组成复合键；不包含 AMG Study 列，最多八列。A:H 内没有 Product 锚点时拒绝签出/映射。
- **Study 列名唯一性（签出前置校验）。** 忽略大小写比较所选 Sheet 中第 1 行的所有 Study 列标题，不只检查已选列。例如，同一 Sheet 同时有 `AMG01` 和 `amg01` 时，即使用户只选了其中一列或选的是其它 Study 列，也必须拒绝该 Sheet 的整次签出，不创建任何列锁，并提示重复列名或对应列位置。不同 Sheet 之间可使用相同 Study 列名。此项由工具在写入列锁前校验，不得以 Access 唯一索引错误代替。
- 本产品明确假定 MDDT 业务数据符合 Product 列语义，Product 复合锚点对每条业务行唯一；工具不新增重复扫描或拒绝逻辑。违反此前提的数据不属于受支持输入，工具不保证行映射/Submit 结果。
- Product 锚点的行映射只比较锚点单元格值，忽略字体、填充等格式。用户约定不得排序；工具额外核验 Base/Local Product 锚点序列。锚点值或行序不符合基线时拒绝 Submit，并列出受影响单元格地址及 Base/Local 值。工具不识别排序命令本身；只改变 Study 值且锚点不动不单独识别。

## 4. 编辑、三方合并与 Submit 数据范围

Remote MDDT 在普通编辑期间不实时修改。Local 改动定义为所选 Sheet/Study 列中相对 Base 变化的受支持组件；ChangeSet 是 `Local - Base` 的变化位置和组件集合，不是整张 Local Sheet 或整列的替换快照。

产品仅同步已签出的 Study（AMG）列中的字符串值、直接字体（含逐字符字体）和直接填充。`TextFont` 将字符串及绑定到字符位置的直接字体作为一个组件整体比较/裁决；`Fill` 是另一个独立组件。边框、对齐、数字格式、显示、条件格式/规则和其它非同步属性忽略，不进入 ChangeSet、不写 Remote，也不单独阻止 Submit；若没有受支持变化，按无改动处理。

### 4.1 三方判断与冲突策略

有受支持 Local 改动后，按每个声明 Study 单元格的每个同步组件分别比较 Base、Local 和最新 Remote：

1. Local 与 Base 相同：本地没有改该组件，保留 Remote。
2. Local 与 Base 不同而 Remote 与 Base 相同：只应用 Local 对该组件的改动。
3. Local 与 Remote 相同：结果已一致，不产生冲突写入。
4. Local、Remote 均偏离 Base 且彼此不同：该组件发生冲突。
5. `TextFont` 与 `Fill` 独立判断；同一单元格可在其中一个组件冲突而另一个不冲突。不得将整张表、整列或未变化组件用 Local 覆盖 Remote。

冲突确认以整个当前 LeaseBatch 的全部冲突组件为一个集合，不逐单元格/逐组件确认。用户必须二选一：**保留全部 Remote 冲突值**，或**对全部冲突组件使用 Local**；没有混合选择。该全局选择只裁决冲突组件；无冲突的 Local 改动仍按上述三方规则应用，Remote 未被 Local 改动的组件/单元格保持 Remote。用户取消则不写 Remote，保留 Local、Base、Session 和完整 LeaseBatch。

冲突界面可导出差异报告，报告只供人工查看，不提交、不改变编辑区或锁。正式格式和失败边界见 §6.4 的 Export Conflicts 规则；导出后仍停留在冲突确认流程，用户仍须选择全 Remote 或全 Local 或取消。

### 4.2 Submit 写入边界

Submit 只将实际变化且经用户合并策略确认的受支持组件写入 Remote。Remote 与已确认预览不一致时刷新预览并要求重新确认。已签出列公式新增、删除或表达式改变、目标 Sheet 结构变化、行身份映射失败、Local Product 锚点值相对 Base 改变或 Product 锚点行序变化均拒绝 Submit 并保留编辑区；锚点值变更时列出受影响单元格地址及 Base/Local 值。锚点映射只比较单元格值，不比较字体、填充等格式。用户不得用本工具新增/删除/移动业务行列或排序。工具不检测是否执行过排序命令，只核验最终结构/锚点序列。成功保存 Remote 后再单独完成 Access 锁/Gate 清理；Access 事务不包含 Excel Remote Save。


## 5. Access 数据库及锁状态

每份 MDDT 独立数据库路径：

```text
<工作簿目录>\history\mddtlock\<工作簿完整文件名>\mddtlock.accdb
```

生产路径支持 UNC 和映射盘。项目交付已经建好表和索引、但不含业务记录的数据库模板；用户将模板复制到每个 MDDT 对应目录。工具不在首次启动时创建数据库、表或索引；数据库不存在、不可访问或 schema 不符合当前固定格式时失败关闭，不假装“没有锁”。不实现 schema 升级。

逻辑记录包括：

1. **ColumnLocks**：每个 Sheet+Study 一行，包含 `SheetName`、`StudyName`、`Username`、`Token`、`LeaseStartedAtUtc`、`LeaseExpiresAtUtc` 和 `BatchColumns`，可加必要键/索引字段。一个 LeaseBatch 全部成员共享 Username、Token、开始/到期时间及完整 `BatchColumns`。`BatchColumns` 按 Sheet 物理列顺序用 `#` 分隔；列名不含 `#`。
2. **WorkbookGate**：每份数据库一个短时互斥状态，使用独立 `GateToken` 和操作身份。Gate 与长期列锁/结构锁不同。
3. **StructureLocks**：每份 MDDT 一条 Working Group 结构维护状态；即使租期过期也必须由 owner 显式 UNLOCK，不由签出自动清除。

所有批次 ColumnLocks 的新增、完整接管、续约和释放须在单个 Access 事务中全有或全无，不能留下部分批次。接管原位更新，不积累操作历史。成功释放时删除完整批次行；Gate 仅在确认属于本次操作时释放。数据库只保存当前协作状态，不保留锁操作审计历史。

**Access 操作事务与 Gate 释放规则（已批准）：** Gate 获取先以短事务持久化；后续业务事务在 Gate 内重读权威状态，并将本次 ColumnLocks/StructureLocks 的业务变更与按本次 `GateToken` 删除 Gate 记录放在同一个 DAO 事务中提交。这样业务变更与 Gate 释放对其它工具客户端同时可见。若能确认业务事务在提交前失败且已回滚，才可另用一个短事务按 `GateToken` 条件释放 Gate；若结果 Unknown，必须读回业务记录和 Gate 状态，不得独立释放 Gate 造成状态拆分。Submit 的 Excel `Save` 不在 DAO 事务内；Remote Save 明确成功后另用一个 DAO 清理事务同时删除完整 LeaseBatch 和本次 Gate。

**WorkbookGate 安全规则（已批准）：** Gate 是持久记录，不设 TTL，不按时间自动过期、接管或删除。工具操作必须取得 Gate 后才可变更共享锁状态；最终 Submit 在 Gate 生命周期内完成批次/结构复核、Remote Save 和 Access 清理，但 Access 事务不得跨越 Excel Remote Save。Gate 记录至少能识别 Owner、GateToken、OperationKind、当前操作阶段和开始时间。Remote Save 前，先把阶段持久化为 `RemoteSaveStarted`；明确保存成功后进入 `RemoteCommittedCleanupPending`，再清理完整批次和本次 Gate。若能确认 Save 尚未开始且 GateToken 仍属于本次操作，可释放 Gate；若 Save 结果 Unknown，禁止重试及自动释放 Gate/批次，置为 `RecoveryRequired`。只有确认旧客户端/Excel 操作已停止、并核对 Remote 与 Access 现态后，才可人工显式恢复。此规则避免按 TTL 误接管，但故障可能留下需人工处理的 Gate；工具不防止绕过工具直接写 Remote。

**列租约有效期计算（用户已确认）：** `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟`。凡产品逻辑需要判断 ColumnLock 是否仍占用/可接管/可续约/可提交，都使用该有效到期时间；不得有的流程使用原始 `LeaseExpiresAtUtc`、有的流程再额外加宽限。租约到期提醒仍以原始租约到期时间触发；五分钟宽限从该原始到期时间开始，不从用户取消或 Renew 报错的时刻重新计时。列锁在 `now < EffectiveExpiryAt` 时仍阻止其他用户取得/接管；原会话可在此窗口内尝试 Renew 或 Submit。`now >= EffectiveExpiryAt` 后按已过期处理。无需为宽限期额外持久化状态或计时器字段。StructureLock 的过期语义不同：有效或过期 StructureLock 都须 Owner 显式 UNLOCK，不因该列租约宽限规则自动解除。

数据库损坏时不从 SMB 快照恢复锁状态；仅在维护窗口、相关工具工作簿/会话全部停止、无 Working Group 维护、数据库句柄关闭且需保留的 Local 已导出/处理后，才可用空模板替换。此操作清空该 MDDT 全部列锁、Gate、结构锁并使旧 Token/会话失效。替换后验证空模板再恢复使用。

## 6. 操作流程

本节把用户动作、弹窗、按钮、状态判断、取消路径和失败结果写成可独立执行的规则。已批准的非 Access 专属旧流程和 Access 专属处理规则均在本文件展开；Q-03 仅代表后续目标环境测试尚未执行。旧项目目录和文件锁实现不属于本产品实现边界。

### 6.1 Start Editing

Start Editing 依次完成会话检查、配置读取、目标选择、租期确认、WorkbookGate 竞争、权威状态复核、Remote 读取、编辑区准备和 LeaseBatch 写入。列表或报告中的快照只用于展示，不能授权后续操作。

1. 如果当前 Tool Workbook 有活动 LeaseBatch/Session，显示 **Active Session Exists**。该提示不启动新的 Picker，也不自动 Submit 或 Abandon；用户点击 **Cancel** 或窗口 **X** 时无任何副作用，保留当前 MDDT、Sheet、Study 列、Base、Local、Session 和锁。若没有活动 LeaseBatch、但工作区处于 `KnownReleased` 保留状态，则显示 **Discard retained workspace?**；Cancel/X 保留 Base/Local 并停止 Start Editing，Confirm 明确丢弃旧编辑区后只清理 Local、保留 Base，再继续配置和 Picker。之后 Picker 取消或新签出失败时保留旧 Base 与空 Local；只有新签出成功才以新目标替换两表。若没有活动 LeaseBatch 且工作区为空，直接继续读取配置。所有 Ribbon 按钮始终可点击。
2. 读取 `%LOCALAPPDATA%\MDDTLock\config.ini` 并验证 Version、键、编码、路径和目标文件。配置缺失、不可读或格式无效时显示可确认原因；不自动创建、修复或改写配置，不进入 Picker，不创建 Access 记录。错误提示关闭后回到空闲状态。
3. 显示 **Select MDDT**。列表直接显示配置中的 MDDT 名称和完整路径，并显示可观察到的 StructureLock 状态、Owner 和到期时间。**Refresh** 重读配置和结构状态；单击行只改变选择；**Confirm** 才重新读取所选 MDDT 的当前结构状态；**Cancel** 或 **X** 取消整个 Start Editing 且无副作用。
4. 如果 MDDT 列表为空、目标不存在、不可达、无权限或结构状态为有效/过期 StructureLock 或 Unknown，则显示具体可确认原因，留在 MDDT 页，允许 **Refresh**、更改选择或 **Cancel**。只有确认结构锁确定不存在时才进入 **Select Sheet**。
5. **Select Sheet** 显示目标工作簿中的 Sheet。**Refresh** 重读 Sheet 列表；单击行只改变选择；无列表或未选择有效 Sheet 时在当前页提示并允许重试；**Confirm** 进入 Study 选择；**Cancel/X** 取消整个流程且不创建锁或编辑区。
6. **Select Study** 显示该 Sheet 的 Study 列及可观察的列锁状态。**Refresh** 重读列锁、Gate 和 StructureLock 的展示状态；用户可以多选列；未选择至少一个有效 Study，或该 Sheet 的全部 Study 标题按 §3 比较后有重名时，**Confirm** 不继续，提示原因并留在当前页。若选择了有效批次的成员，界面必须展开并显示完整 `BatchColumns`，用户确认完整范围后才能继续接管；不同 Username 的有效列、损坏/不一致状态或 Unknown 使整批选择失败。空闲列和过期列可作为候选；过期列按单个 `Sheet+Study` 判断，不自动扩展过期旧批次。**Confirm** 继续，**Cancel/X** 取消且无副作用。
7. 选择确认后显示租期输入。默认值为 30 分钟，只接受 5–120 的整数；非法输入在原处提示并允许重输。输入框的 **Confirm** 只确认输入，之后仍显示最终 **Start Editing** 确认；**Cancel/X** 结束流程且不取得 Gate、不访问共享锁、不准备 Base/Local。
8. 最终 **Confirm** 后竞争目标 MDDT 的 WorkbookGate。Gate Busy 不排队，提示稍后重试；Gate Unknown 或 RecoveryRequired、Access 不可读、schema 不匹配或状态无法确认均失败关闭。取得 Gate 后在 Gate 内重新读取 StructureLock、全部目标列以及待接管的完整 LeaseBatch；任一成员不合格则整批拒绝，不留下部分批次。
9. 权威状态通过后读取 Remote Sheet，检查目标结构、表头（含 §3 的 Study 列名唯一性）、Product 锚点值和行映射，并在内存中准备候选 Base/Local。此时不得覆盖现存 Base；用户确认过丢弃的 Local 已清空。Remote 读取、结构验证或映射失败时不创建 LeaseBatch，释放本次 Gate（在确认无业务变更后按 GateToken 单独释放）；保留旧 Base 和当前 Local 状态。
10. 在一个 Access 事务中全有或全无地写入完整 LeaseBatch，并删除本次 Gate 记录。只有批次写入与 Gate 删除均在该事务中明确成功后，才将候选数据装入固定 Base/Local、建立 Active Session、显示目标和租期并允许编辑。明确回滚不建立 Session；若提交结果 Unknown，按 Q-11 读回完整批次和 Gate，再决定安装候选工作区还是保留安全状态；不得把 VBA/COM 错误直接解释为回滚或成功。

### 6.2 Abandon 与关闭

**Ribbon Abandon：**

1. 有活动 LeaseBatch 且 Local 含受支持的可同步改动时，先显示丢弃确认。**Cancel/X** 不丢弃、不取得 Gate、不读写 Access，保留 Tool Workbook、Base/Local、Session 和完整列锁。只有用户确认丢弃才进入释放流程；只有被忽略的格式变化不构成可提交改动，可直接进入释放流程。
2. 用户确认后取得 WorkbookGate，并重新核验当前 Session 保存的完整 `BatchColumns`、Username、Token、租期和 GateToken。成员缺失、Token 改变、记录损坏/不一致、Gate Busy/Unknown 或状态无法确认时，拒绝本次 Abandon，不触碰其它代次锁，保留 Base/Local 和 Session，并说明可确认原因。
3. 核验通过后，在一个 Access 事务中同时删除完整 LeaseBatch 和本次 Gate 记录；不得释放匹配子集。事务明确成功后，记录批次为 KnownReleased、结束活动 Session，并保留 Base/Local 和工作区内容。为避免重复关窗提示，将当前 Local 状态记录为仅存于内存的关窗比较基线；Abandon 不是 Submit，不更新 Remote。Tool Workbook 保持打开，不自动打开 Picker。
4. 释放事务明确失败且已回滚时，按 GateToken 条件释放仍由本次持有的 Gate；结果 Unknown 时读回完整批次和 Gate。未能确认时保留 Base/Local 和必要恢复状态，不声称已释放、不重试删除或触碰其它代次锁。
5. 没有活动 LeaseBatch 但 Base/Local 有残留（包括 KnownReleased）时，按 Q-08 只在本地尝试清理两张工作表，不访问 Access 或 Gate。清理成功后转为空闲；失败没有任何副作用。此状态下 Submit 和 Renew 都提示 **No Active Session**，不访问 Remote/Access；Abandon 可重试 Q-08 清理。
6. 没有活动 Session 且没有残留时，Abandon 仍可点击，显示 **Nothing to Abandon** 或执行无副作用空操作，不报告锁已释放。

**直接关闭 Tool Workbook：**

1. 关闭判断覆盖活动 Session 和 KnownReleased 保留工作区。首次签出后，以 Base 为关窗比较基线；成功 Submit 且 Remote Save 与完整列锁/Gate 清理均确认成功后，以当时 Local 的受支持组件状态更新仅存于内存的最近成功 Submit 基线。Base/Local 工作表本身不改写。Submit 失败、取消、Unknown 或锁清理未完成时不更新该基线；基线捕获或比较发生异常时结果为 Unknown。
2. 若相对当前关窗基线无可提交的受支持 Local 变化，允许直接关闭；若有变化，显示确认，明确不会提交。Cancel/X 或 Stay 留在工作簿并保留内容；Close/Close Anyway 允许关闭但不 Submit、不取得 Gate、不读取/删除/续约列锁。若 Abandon 已明确确认丢弃当前改动，成功释放后将其当前 Local 记作新的仅内存关窗基线；用户其后再次编辑产生的变化仍会触发提示。
3. Changedetection 为 Unknown/异常时，说明无法确认，默认 **Stay**；用户明确选择 **Close Anyway** 才允许关闭，并说明可能丢失本地变化。Session/工作区操作处于 Busy 时不打断，取消本次关闭并提示完成后重试。
4. 任何允许关闭的路径只将 `ThisWorkbook.Saved = True`，避免 Excel 额外出现针对工具 `.xlsm` 的原生保存提示；不得调用 `Save`/`SaveAs`，不得把运行期 Base/Local 写入工具文件。Stay、Cancel、Busy 或关闭前处理失败时不设置该标记。正常关窗不执行 Abandon、不取得 Gate、不访问或修改列锁；活动租约保持原状态并按有效期规则处理。Excel 崩溃/强制结束不保证执行关窗逻辑。

### 6.3 Renew

用户可主动点击 **Renew**；租期到期时也可显示续约提示。Renew 始终处理完整 LeaseBatch，不允许部分成员续约。

1. 没有活动 LeaseBatch 时，Renew 仍可点击，显示 **No Active Session**，不访问 Access、不改变任何状态。
2. 主动点击 Renew 直接进入租期输入；到期提示提供 **Renew** 和 **Cancel**。到期提示的 **Cancel/X** 不续约。租期输入只接受 5–120 分钟整数；非法输入在原处提示并允许重输。
3. 租期输入框的 **Confirm** 即确认续约，不再增加第二个确认；**Cancel/X** 不续约，也不启动从取消时刻起算的计时器。取消不执行 DAO 写入；该批次的截止时间仍固定为 `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟`。
4. Confirm 后取得 WorkbookGate，在 Gate 内重新核验完整 BatchColumns、Username、Token、GateToken，并判断 `now < EffectiveExpiryAt`。达到或超过 EffectiveExpiryAt 时，即使 Token 尚未被他人更换，也拒绝 Renew；任一成员不匹配、已被重获/接管、缺失或状态 Unknown，同样报告 Renew 失败，不报告部分成功。
5. Renew 在一个 DAO 事务中原子更新全部 LeaseBatch 成员的共同到期时间，并删除本次 Gate 记录；Token 和批次范围保持一致。事务明确成功后更新 Session 显示，用户继续编辑。确认事务回滚后，按 GateToken 条件释放仍属于本次的 Gate。
6. DAO 明确失败或结果 Unknown 均向用户报告 **Renew failed**。尽可能展示可确认原因，例如 Access 数据库损坏、不可达、schema 不匹配、Gate Busy 或原因未知；Unknown 不得被报告为成功。用户可以重试 Renew，也可以继续使用其它按钮，不全局禁用操作。
7. Renew 明确失败或用户取消后，截止时间仍为原始租约到期时间加五分钟；宽限不从错误/取消时刻重新起算，不因重复失败/取消重置，也不存储单独宽限状态。`now < EffectiveExpiryAt` 期间原用户可重试 Renew、Submit 或继续编辑，其他用户不得取得/接管对应列；`now >= EffectiveExpiryAt` 后该批次不再可续约或提交。

### 6.4 Submit

1. **活动状态检查。** Submit 只适用于当前 Tool Workbook 持有的 Active LeaseBatch。若没有活动 LeaseBatch（包括 `KnownReleased` 保留工作区），显示 **No Active Session**，不访问 Remote/Access，不改变 Base/Local。若工作簿当前 Busy，不并发执行并提示稍后重试。
2. **本地变化与校验。** 比较 Base/Local 的受支持组件并生成 `ChangeSet = Local - Base`。无受支持变化时提示 **No Changes**，不访问 Remote、Access 或 Gate，不结束会话。先校验公式、目标结构、行映射、Product 锚点和值类型；Local 锚点值相对 Base 改变时拒绝并列出单元格地址及 Base/Local 值。
3. **预览与冲突。** 在不取得 Gate、不持有 Remote 写句柄的情况下读取 Remote 快照，按 §4 三方规则生成预览。Remote 无法读取或无法映射时说明可确认原因，保留编辑区和 LeaseBatch。冲突界面汇总整个 LeaseBatch 冲突，提供全体保留 Remote 或全体使用 Local 的选择；Export Conflicts 规格见下文。用户取消/X 不写 Remote，保留 Base/Local、Session 和锁。
4. **最终确认与复核。** 用户明确确认后才取得 WorkbookGate；预览、冲突导出和等待用户期间均不持有 Gate 或 Remote 写句柄。Gate Busy 不排队；Unknown/RecoveryRequired 失败关闭。Gate 内重新读取完整 BatchColumns、Username、Token、租期及结构状态。只有所有成员完整、一致且 `now < EffectiveExpiryAt` 才可继续；`now >= EffectiveExpiryAt` 时即使 Token 尚未被接管也拒绝 Submit。成员缺失/Token 改变/Unknown 或结构状态不合格均不写 Remote、不释放他人锁，并保留编辑区。
5. **重读 Remote 和 Save。** Gate 内重新读取最新 Remote 并重新计算合并；与已确认预览不同则刷新预览及冲突集，要求再次确认。只有预览再次确认且 Q-01 的持久 Gate/本机验证允许时，才尝试以可写方式打开 Remote。无法可写打开时说明可辨认原因（如文件不存在、不可达、权限不足或只读）；只在确定 Save 尚未开始、且本次 GateToken 仍匹配时，条件释放 Gate，保留 LeaseBatch 和编辑区。显示等待状态，不把 Remote 带到前台。
6. **一次写回。** 调用 Remote Workbook 的 `Save()` 一次；不调用 `SaveAs`。调用 Save 前先将 Gate 阶段持久化为 `RemoteSaveStarted`。生产环境 Remote Save 仅在用户完成 SMB 双客户端验收并确认通过后启用；本机结果不得冒充 SMB 通过。
7. **Save 结果。** 能确认 Save 未写入时报告失败，保留 Local/Session/LeaseBatch，并按 GateToken 条件清理本次 Gate。Save 结果 Unknown 时禁止重试，先核验 Remote；尚不能确认时保留 Gate 和 LeaseBatch，标记 `RecoveryRequired`，不得让重复 Submit 再次写 Remote。确认 Remote 已保存后，把 Gate 阶段更新为 `RemoteCommittedCleanupPending`。
8. **数据库清理与成功状态。** Remote 已明确保存后，在一个 DAO 事务中核验并删除当前完整 LeaseBatch 及本次 Gate 记录。事务明确成功后记录 `KnownReleased`，结束 Active LeaseBatch/Session，并把当时 Local 的受支持组件状态记为仅存于内存的最近成功 Submit 关窗基线。Base/Local 内容原样保留。显示只有 **Close** 的完成提示；Close 只关闭提示，返回仍可查看/编辑的保留工作区。清理结果 Unknown 时读回批次与 Gate；未确认前不重复 Save，保留安全状态并说明 Remote 已保存但清理尚未确认。部分/不一致记录进入 `RecoveryRequired`。

**Export Conflicts：**

- 导出到当前 Windows 用户 Downloads，文件名为 `Conflicts_<MDDT文件名>_<SHEET名>_yyyy-MM-dd.xlsx`，日期采用本机 Windows 日期。
- 先在 Downloads 写入临时 `.xlsx` 并完整保存，再替换同名目标。创建、保存或替换失败时显示英文错误、保留原目标并清理临时文件；清理失败时报告临时文件位置。
- 使用单张工作表；包含 Product 锚点列，并为本次通过完整 LeaseBatch 核验的每个 Study 列生成 `<AMG> (Base)`、`<AMG> (Changeset)`、`<AMG> (Remote)` 三列。仅输出至少有一个冲突组件的行；这些行中无冲突的 AMG 单元格写入 `<No conflicts>`。
- Base、Changeset、Remote 单元格分别保留其来源字符串、逐字符直接字体和直接填充，以便查看冲突。Product 锚点用于识别行。
- 报告仅供查看，不提交、不改变 Base/Local、Remote、Session 或锁；导出后仍留在冲突确认界面。

**View Changes 与 Export Conflicts 的共同业务前提：** `<No changes>` 和 `<No conflicts>` 都是保留的字面字符串，保证不会作为合法的业务编辑值出现在任一报告所导出的 Study 数据中。`<No changes>` 仅在 View Changes 报告中标记未改动的 Study 单元格；`<No conflicts>` 仅在 Export Conflicts 报告中标记无冲突的 Study 单元格。报告读取方可将这两个标记与真实业务值（包括实际空白）确定地区分。这是业务数据前提，不新增产品输入校验或自动改写。

### 6.5 View Changes 与 Working Group

**View Changes：**

View Changes 不取得 Gate，不读取或修改 Remote，不释放、续约或改变列锁，也不结束 Session。它直接根据 Base/Local 生成只读查看材料，不弹出另存为对话框。

- 导出目标是当前用户 Downloads 文件夹，文件名为 `MDDT文件名_SHEET名_yyyy-MM-dd.xlsx`，日期采用本机 Windows 日期；同名目标仅在新文件完整保存成功后覆盖。
- 导出先写 Downloads 中的临时 `.xlsx`，完整保存后再替换目标。创建、保存或替换失败时显示明确英文错误，保留原同名文件并清理临时文件；临时文件清理失败时报告其位置。
- 文件只包含一张表，包含所有 Product 列和本次选择的全部 AMG 列，默认全部显示。只输出至少有一个已选 Study 单元格发生值、直接字体或直接填充变化的业务行；没有可导出的改动时不创建或覆盖文件，并提示 **No changes to export**。
- Product 列保留表头和值，不要求复制其字体或填充。有改动的 Study 单元格按编辑区原样输出值、逐字符字体和直接填充；本行未改动的 Study 单元格写入 §6.4 定义的保留字面文本 `<No changes>`；如果单元格确实被改为空白，则导出实际空白，不写占位符。成功、失败或无改动后均保留编辑区；活动会话/锁状态保持不变（KnownReleased 工作区仍无活动 Session/LeaseBatch）。

**Working Group — LOCK：**

1. 用户打开 Working Group 操作并选择 **LOCK**，然后在 MDDT Picker 中选择目标。Picker 的 **Refresh**、**Confirm**、**Cancel/X** 行为与 Start Editing 相同；Cancel/X 不加锁、不修改数据库。
2. LOCK 首先只读扫描全部 ColumnLocks、StructureLock 和 WorkbookGate，不取得 Gate、不写数据库。系统在当前 Excel 进程打开不自动保存的报告工作簿，报告至少包含 `Summary` 和 `Column Locks`，保留每条资源、Gate 持有人/操作和 Unknown 原因。
3. Summary 主结论优先级为 `RecoveryRequired` > `Unknown` > `Not safe` > `Safe at scan time`。ColumnLock 是否有效使用 `EffectiveExpiryAt`；有效列锁为 Not safe，过期列锁保留在报告但不单独阻止 LOCK；有效或过期 StructureLock 均为 Not safe；损坏、不可读或无法判断为 Unknown；Gate 遗留或状态不确定为 RecoveryRequired。
4. 只有 Safe at scan time 才显示维护时长输入。时长为正整数分钟，不设默认值、最小值或最大值；若输入值导致到期 UTC 时间无法表示或计算溢出，明确报错并拒绝创建 StructureLock。输入非法时在原处提示并允许重试。输入框提供 **Confirm**、**Cancel** 和 **X**；Cancel/X 不加锁。
5. Confirm 后取得 WorkbookGate。Gate Busy 不排队并提示重试；Gate Unknown/RecoveryRequired 失败关闭。持有 Gate 后在同一个短 DAO 事务中重读 StructureLock、全部 ColumnLocks 和 Gate 状态；任何现存 StructureLock（包括过期）、有效列锁、Unknown 或 RecoveryRequired 都停止创建。条件满足时创建 StructureLock 并复扫全部列锁；确认复扫安全后，在同一事务内按 GateToken 删除本次 Gate 记录并提交。复扫不安全时回滚；确认回滚后才可另行条件释放本次 Gate。事务结果 Unknown 时读回 StructureLock/ColumnLocks/Gate；无法确认则保留 Gate 并进入人工恢复。成功后 StructureLock 保持至 Owner 显式 UNLOCK。
6. 不在事务或 Gate 内等待用户输入或执行整个结构维护。结构锁即使过期也继续阻止新的工具签出，直到 Owner 显式 UNLOCK。

**Working Group — UNLOCK：**

1. 用户选择 **UNLOCK** 并在 MDDT Picker 中选择目标。系统只读当前 StructureLock；不存在时显示 **No Structure Lock**，不修改数据库。存在时显示 Owner、开始时间和到期时间；有效和过期状态都允许进入确认。
2. 记录缺失、损坏、不可读或到期时间无法判断时显示 Unknown 并失败关闭；不按空闲处理，不自动删除。
3. 用户进入确认窗口后点击 **Confirm**，系统取得 WorkbookGate，并在一个短 DAO 事务内重读 StructureLock 和 Owner。当前 Windows Username 与重读 Owner 按不区分大小写匹配时，事务删除精确 StructureLock 行并按 GateToken 删除本次 Gate 后提交；不使用 Token、LockID 或过期状态改变授权。**Cancel/X** 不修改锁。
4. 重读时锁已不存在则报告已由其它操作清除；Unknown 或 Username 不匹配时不删除 StructureLock，事务回滚后按 GateToken 条件释放本次 Gate。事务明确失败且已回滚时同样只释放本次 Gate。事务结果 Unknown 时读回 StructureLock 和 Gate；无法证明结果则保留 Gate并进入人工恢复。不得递归清理数据库或其它锁。

## 7. 已确认决策与后续验证安排

以下规则在本文件内自包含。非 Access 专属的已确认旧流程可直接复用；Access 数据库/DAO/Gate 决策记录原问题、影响和已批准方案。Q-03 是尚待执行的环境验证，不是待决定的产品规则。

**已解决的问题及影响（不是待决项）：**

| ID | 原问题/歧义 | 若不明确的影响 | 已确认规则 |
|---|---|---|---|
| Q-02 | Working Group LOCK/UNLOCK 的扫描时机、报告和复核条件不清楚；旧实现用目录/文件锁。 | 可能根据过期快照开始结构维护、误删别人的锁，或把文件锁写法误当成 Access 事务方案。 | §6.5 明确只读全量扫描、Safe at scan time、Gate 内复核、LOCK 后复扫和 UNLOCK Owner 核验；Access 原子边界按已批准的 Q-15 执行。 |
| Q-04 | 三方比较的冲突单位及用户如何裁决不明确。 | 可能逐单元格出现大量确认，或误用整列/整表 Local 覆盖 Remote。 | §4 明确按同步组件三方比较；冲突作为整个 LeaseBatch 集合，只能全部保留 Remote 或全部使用 Local；非冲突 Local 改动仍按三方规则应用。 |
| Q-05 | View Changes 的保存位置、格式和覆盖/失败行为不明确。 | 用户可能不知道文件生成位置，且失败可能覆盖原文件或影响编辑会话。 | §6.5/§9.6 明确 Downloads `.xlsx`、临时文件后替换、无改动不创建、失败保留旧文件及工作区。 |
| Q-06 | 活动 Session 时再次点击 Start Editing 的后果不明确。 | 可能意外结束会话、清理数据或启动第二个 Picker。 | 只提示已有活动 Session；Cancel/X 无副作用，不自动 Submit、Abandon 或启动 Picker。 |
| Q-07 | Renew 确认层级、取消和 Access 报错对用户的含义不明确。 | 二次确认可能造成误操作；错误可能被误报为数据库已回滚或全局禁用按钮。 | 租期输入 Confirm 即确认 Renew；Cancel/X 不续约；失败/Unknown 报 Renew failed 并尽可能说明原因，允许重试和其它操作。 |
| Q-08 | 无活动 Session 但 Base/Local 有残留时能否退出/清理不明确。 | 用户可能被困在工作簿，或清理失败却丢失内容。 | Abandon 可尝试清理；失败无任何副作用；无 Session 不能 Submit，可直接关闭工作簿退出。 |
| Q-09 | 是否按状态禁用 Ribbon 按钮不明确。 | UI 可能隐藏操作入口，或按钮状态与跨客户端数据库现态不一致。 | 所有 Ribbon 按钮始终可点击；不合法时点击后由操作本身说明原因。 |
| Q-10 | 该工具是否负责工作表结构修改、提交检测边界不明确。 | 用户可能把行列/结构维护误当作可同步内容，造成映射错误。 | 工具不用于结构变更；Submit 检查目标结构、公式、锚点和值类型，非法则保留编辑区并拒绝写入。 |
| Q-12 | 配置格式、路径及 Picker 的刷新/选择/取消规则不明确。 | 不同操作者可能得到不同解析结果，取消也可能意外写锁。 | §1/§6.1 给出配置语法、路径边界及 Picker 选择、Refresh、Confirm、Cancel/X 规则。 |
| Q-13 | Renew 取消/失败后是否另建五分钟计时器及如何让其他用户看到宽限不明确。 | 若另存状态会增加并发写入和状态恢复复杂度；若各操作计算不一致会导致过早接管。 | 使用统一 `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟`；从租约到期起算，不重置、不持久化额外状态。所有 ColumnLock 过期比较都使用该值，见 §5。 |
| Q-14 | Username 来源、Owner 比较和身份变化对 UNLOCK 权限不明确。 | 大小写、Domain 或 Token 误用可能让非 Owner 解锁，或合法 Owner 无法解锁。 | 使用当前 Windows 登录用户名；同一公司 Domain 内唯一，不记录 Domain；比较不区分大小写；UNLOCK 在 Gate 内重读 Owner 后比较，不用 Token/LockID 授权。 |
| R-01 | 五分钟宽限的起点及原租期已过后 Submit 是否仍允许曾有歧义。 | 同一列可能因取消时间或调用入口不同而被判为有效/过期，导致过早接管或过期写回。 | 始终用 `EffectiveExpiryAt = LeaseExpiresAtUtc + 5 分钟`；`now >= EffectiveExpiryAt` 后拒绝 Renew/Submit，即使 Token 尚未改变；取消/失败不重置截止时间。 |
| R-02 | KnownReleased 是否仍为 Active Session、重复 Submit/Abandon 及再次 Start Editing 的衔接未定义。 | Start Editing 可能被 Active Session Exists 永久挡住；Submit/Abandon 可能误访问已释放锁，或残留数据被静默覆盖。 | KnownReleased 是无活动 LeaseBatch 的保留工作区；Submit/Renew 报 No Active Session 且不访问 Remote/Access；Abandon 走 Q-08；Start Editing 先确认丢弃，清 Local、留 Base，只有新签出成功才替换两表。 |
| R-03 | Export Conflicts 只有占位提及、没有可验收报告格式。 | 冲突导出可能不同实现，且覆盖失败可能丢失旧报告或影响会话。 | §6.4 写入 Downloads、命名、临时文件替换、单表/Product 锚点/三列结构、冲突行过滤和 `<No conflicts>` 占位符规则。 |
| R-04 | Gate 持久阶段名和内存恢复状态曾用两个名称表示同一已保存待清理状态。 | 运维/恢复流程可能把同一现态解释为不同状态。 | 统一使用 `RemoteCommittedCleanupPending`；`RemoteSaveStarted` 表示调用 Save 前阶段。 |
| R-05 | Access 业务更新与 Gate 删除的事务关系未明文固定。 | 先删业务锁后释放 Gate 或反之可能暴露中间状态，形成并发窗口。 | Gate 获取单独持久化；后续业务变更与删除本次 Gate 在同一 DAO 事务提交；确定回滚后才允许按 GateToken 单独释放。Remote Save 后以单独清理事务同时删除批次和 Gate。 |
| R-06 | Submit 后 Base/Local 保留，但关窗比较基线及 Excel 原生保存提示处理未定义。 | 已提交改动可能被误判为未提交；运行期数据可能触发工具簿保存提示或写回 `.xlsm`。 | 以 Base 为初始关窗基线；完整成功 Submit 后更新内存基线；Unknown 按 Unknown；允许关闭时只设 `ThisWorkbook.Saved=True`，不调用 Save/SaveAs。 |
| R-07 | MDDT 密码/可写前提、同进程打开目标约定、AutoRecover、配置空值/trim/排序等边界未完整展开。 | 可能复用错误的 Excel 实例、影响其它工作簿，或对同一配置产生不确定解析。 | §1/§2 明确宿主前提、单工作簿 AutoRecover、防写回及配置 trim、空路径/目录拒绝、大小写敏感字面判重和顺序保留。 |
| R-08 | 同 Sheet Study 标题重复以及 Product 锚点仅值比较/错误定位规则未齐。 | 可能选错重复列或将仅格式变化误判为不同业务行；用户无法定位非法锚点改动。 | 重复 Study 标题忽略大小写即拒绝该 Sheet 签出；锚点只比较值、忽略格式；Local 锚点被改时拒绝并列出地址及 Base/Local 值。 |
| R-09 | 导出占位符可能与真实业务值冲突，语义未定义。 | 查看材料无法区分未变化空白、已清空值和无冲突单元格。 | `<No changes>` 标记未改动的 Study 单元格，实际清空仍导出空白；§6.4 统一规定两个占位符不得作为业务编辑值。 |
| R-10 | LOCK 维护时长无业务上限，但到期 UTC 运算可能溢出。 | 非法到期值可能写入不可解析的 StructureLock，导致后续 LOCK/UNLOCK 失败。 | 到期时刻无法表示或计算溢出时明确报错，不创建 StructureLock。 |


**Access 专属问题、影响与已批准方案/后续验证：**

| ID | 问题是什么 / 为什么会出现 | 对用户行为和实现的影响 | 已确认决策 / 后续安排 |
|---|---|---|---|
| Q-01 | **Gate 持有者暂停、崩溃或在 Excel Save 后失联时，何时允许别的客户端接管 Gate？** Access 记录中的 GateToken 只能证明客户端最近一次检查时持有 Gate；Excel `Save` 是独立于 Access 事务的操作，不能由 DAO 事务原子包住。若仅按 TTL 自动回收，旧客户端暂停后恢复，可能在新客户端接管后继续写 Remote。 | 错误回收可能造成两个客户端先后/并发保存 Remote，破坏已确认合并；不自动回收则可能留下 Gate 阻塞，需要人工恢复，牺牲可用性换取不误写。生产 Remote Save 仍须等本机测试和用户 SMB 双客户端验收。 | **已批准：持久化 Gate，不做 TTL 自动接管。** Gate 记录 owner、GateToken、OperationKind、操作阶段和时间；所有工具内共享状态变更先取得同一个 Gate。最终批次/结构复核、Remote Save 和锁清理在同一 Gate 生命周期内完成，但 DAO 事务不跨越 Excel Remote Save。调用 Save 前先持久化 `RemoteSaveStarted`；明确 Save 成功后标记 `RemoteCommittedCleanupPending` 并清理批次/Gate。只有能确认 Save 尚未开始且 GateToken 仍归属本次操作时，才可在失败路径释放。Save 结果 Unknown 时禁止重试、禁止自动释放 Gate/批次，进入 `RecoveryRequired`。人工恢复须先确认旧客户端/Excel 操作已停止，再核对 Remote 实际内容和数据库状态，之后才显式修复 Gate。该方案以可能人工恢复的可用性代价避免 TTL 自动误回收；不能阻止用户绕过工具直接编辑 Remote，仍需协作 SOP 约束。 |
| Q-03 | **目标 Office/ACE/DAO 环境是否支持项目实际使用的空白 `.accdb` 打开和事务操作？** VBE 可勾选 DAO 引用不等同于实际 Open/Commit/Rollback 可用。 | DAO 不兼容会阻断所有 Access 状态读写；未实测前不能宣称环境通过。 | 按用户安排，在后续 Phase 规划中分配对应实现/测试范围；相关代码完成后提供可重复的测试代码和步骤，由用户在目标环境执行并回报结果。当前 Phase 00 不要求提前完成此烟测。 |
| Q-11 | **Start Editing 的 `CommitTrans` 调用报错/连接中断后，批次到底有没有写入？** BeginTrans 内的更新可在明确成功 Rollback 后判为未提交；但 Commit 调用发生后客户端可能收不到确定结果。读回也可能因数据库不可达而暂时失败。在特定的事务日志/连接故障下，CommitTrans 还可能无法给客户端确定的完成结果，甚至无法立即从客户端判断已应用的操作数量。 | 不能把所有异常都简化成“数据库肯定没写入”。若错误发生在 Commit 前且 Rollback 明确成功，可作为确定失败；若 Commit 已开始且未明确返回，必须区分数据库现态：完整批次匹配、没有批次、部分/不匹配、读回不可用。部分/不匹配或无法读回时保留安全资料并阻止后续锁操作。 | **已批准：** 完整预期批次精确匹配且 Gate 已由同一事务删除、候选工作区完整时，按数据库现态建立 Session，并向用户报告签出成功及先前响应异常；确认无批次且本次 Gate 仍在时判定失败，回滚后按 GateToken 条件释放 Gate并按 Q-08 保留/清理工作区；部分/不匹配或无法确定时标记 `RecoveryRequired/Unknown`，保留安全资料，不自动修补或重试。 |
| Q-13 | **Renew 失败后怎样避免别的用户立刻取得列锁？** 若要从失败/取消时刻另开计时器，就需要跨客户端共享并持久化该计时状态。 | 额外字段和事务会增加锁状态复杂度；若没有统一算法，不同操作可能对同一列得出不同的过期结论。 | **已由用户决定：** 不另存宽限状态；所有 ColumnLock 过期判断统一使用 `LeaseExpiresAtUtc + 5 分钟`，见 §5。Q-13 已关闭。 |
| Q-15 | **LOCK/UNLOCK 的扫描、写入和复扫如何避免与列锁操作交错？** 仅在 Gate 外扫描可能在扫描后、建锁前出现新列锁；若写入/复扫分多次提交，中途失败可能留下结构锁或误报安全。 | 可能在存在有效列锁时开始结构维护，或遗留/误删 StructureLock。首次只读扫描不能承担最终授权。 | **已批准方案：** 初扫仅生成报告；Confirm 后取得同一 WorkbookGate，再以一个短 DAO 事务重读全部相关状态。LOCK 在同一事务内确认无 StructureLock/有效 ColumnLock/Unknown/RecoveryRequired 后插入 StructureLock、复扫并删除本次 Gate；任一不满足或复扫不安全时 Rollback。UNLOCK 在同一事务内重读 Owner、核验 Username、删除精确 StructureLock 行并删除本次 Gate。事务提交 Unknown 时按本操作预期的完整记录状态读回核验；无法证明结果则保留 Gate 并转人工恢复。所有产品锁变更须遵守同一 Gate；外部直接改库不在支持范围。该方案依赖 Q-01 持久 Gate 规则。 |
| Q-16 | **Renew 的 CommitTrans 响应不确定时，数据库中的新到期时间是否已写入？** 这与 Q-11 同类：客户端异常不一定能证明事务回滚；即使数据库实际更新，用户仍按已确认的 UI 规则看到 Renew failed。 | 若只按内存里的旧到期时间继续运行，可能错误显示剩余时间；若盲目重试，也可能把租期再次延长或掩盖首次结果。 | **已批准：** 完整批次读回且成员共同到期时间等于本次请求值、Gate 已由同一事务删除时，以该数据库值刷新 Session 展示，但仍向用户报告本次 Renew failed/响应不确定；重试前必须重新读完整批次。读回仍为旧值且完整一致、本次 Gate 仍在时视为未续约；确认事务回滚后按 GateToken 条件释放 Gate，并按 §5 的原到期时间+5分钟规则处理；部分/不一致/不可读时标记 Unknown，不报告续约成功并进入安全恢复处理。 |

因此“API 返回了错误”与“数据库肯定没有写入”不是同一判断；Unknown 专指提交状态无法由调用结果和读回可靠确定的情形。

文件服务器恰在 Access CommitTrans 期间停止不列为必须支持/验收边界；若发生仍按 Unknown 安全分支处理。客户端 TEMP 事务日志是 DAO 内部短期文件，不是要保留的业务历史日志。Access 事务应短小；Unknown 必须核验，不得猜测提交成功/失败。

## 8. 术语表

本表中的英文名称同时是界面/代码中采用的术语。表中含义和用途仅适用于本产品。

| 术语 | 含义 | 用途/边界 |
|---|---|---|
| MDDT | Metadata 工作簿；团队共享的 Excel 工作簿 | 被协作编辑的 Remote 文件，也是数据库模板副本的对应对象。 |
| Remote MDDT / Remote | 位于共享位置的原始 MDDT 工作簿 | 普通编辑期间不实时修改；仅成功 Submit 时按确认的合并结果保存。 |
| Tool Workbook | 本工具打开的 `.xlsm` 工作簿 | 承载 Ribbon、会话及固定的 Base/Local 工作表；每个工具工作簿单独持有会话。 |
| Session | Tool Workbook 当前一次编辑操作的状态 | 记录目标 MDDT、Sheet、Study 列、Token、租期和工作区状态；不按 Excel 进程 ID 共享。 |
| Base | Tool Workbook 中保存签出时 Remote 快照的固定工作表 | 用作比较基线；对用户只读，不能删除或替换。 |
| Local | Tool Workbook 中用户编辑内容的固定工作表 | 用户工作区；提交、放弃或导出流程均以此为输入之一。 |
| Sheet | MDDT 中的 Excel 工作表 | 用户先选择 Sheet，再选择其 Study 列。 |
| Study / AMG column | 表头以 `AMG` 开头（忽略大小写）的列 | 可被签出的协作列；同一签出批次可包含多个 Study 列。 |
| Product column | 第 1 行表头非空且不以 `AMG` 开头（忽略大小写）的列 | 按物理列位置参与行锚点；位于 Study 列之前。 |
| Row anchor / Product anchor | 按物理顺序组合的 A:H 中 Product 列值 | 用于将 Base、Local 和 Remote 的业务行对应起来；不含 AMG 列，最多八列。唯一性由业务语义保证，工具不另行扫描拒绝。 |
| Lease | 一组列锁在限定时间内授予的编辑权 | ColumnLock 的有效到期时间统一为 `LeaseExpiresAtUtc + 5 分钟`；比较占用、接管、Renew 和 Submit 资格时使用该值。 |
| LeaseBatch | 一次签出取得的完整 Study 列锁集合 | 作为整体新增、接管、续约或释放；不得只处理部分成员。 |
| ColumnLock | Access 数据库中针对一个 Sheet+Study 列的当前锁记录 | 一个 LeaseBatch 有一条或多条 ColumnLock；同批记录共享 Username、Token、起止时间及完整列集合信息。 |
| Token / ColumnLock Token | 标识某一代列锁的随机/唯一会话凭据 | 每次核验整批锁时用于防止旧会话误操作后来取得的锁；任一成员 Token 不符即不能代表当前批次。 |
| WorkbookGate / Gate | Access 数据库中的短时互斥协调状态 | 串行化同一 MDDT 上的临界操作；不是长期列锁，也不等同于结构锁。Gate 持久化且不按 TTL 自动过期/接管；Save Unknown 后进入 RecoveryRequired，按 §5 人工恢复。 |
| GateToken | 标识某次 Gate 持有代次的凭据 | 用于验证操作仍持有本次 Gate；不得用旧 Gate 身份释放新 Gate。 |
| StructureLock | Access 数据库中保护 Working Group 长期结构维护的锁状态 | 与 WorkbookGate、ColumnLock 分工不同；即使租期过期，也需 owner 显式 UNLOCK。 |
| Working Group | 负责维护 MDDT 共享结构的用户组/维护流程 | 通过 LOCK/UNLOCK 管理结构锁；用户扫描、确认、报告和 Owner 授权流程见 §6.5，Access 原子边界按 §6.5 已批准的 LOCK/UNLOCK 事务流程执行。 |
| Owner | 当前 StructureLock 记录中有权执行显式 UNLOCK 的维护者身份 | LOCK/UNLOCK 确认时在 Gate 内重读 Owner；当前 Windows Username 按不区分大小写匹配。 |
| Access database template | 项目交付的预建空数据库模板，含固定表和索引、无业务记录 | 用户为每份 MDDT 复制一份；工具不自动创建数据库、表、索引或升级 schema。 |
| Schema | Access 数据库中预先规定的表、字段、键和索引结构 | 工具按固定 schema 读写；缺失或不匹配时失败关闭，不解释成“没有锁”。 |
| ACE / DAO | Access 数据库引擎及其数据访问对象接口 | VBA 通过 DAO 访问 Access 协作状态并执行事务；目标环境烟测对应 Q-03。 |
| Transaction / Commit / Rollback | Access 的原子数据库事务及提交/回滚结果 | 保证单个 LeaseBatch 变更全有或全无；不覆盖 Remote Excel 保存。 |
| Unknown transaction result | CommitTrans 已开始但客户端没有得到确定完成结果，且尚不能证明事务最终状态 | 不是所有错误都属于 Unknown；若明确未调用 Commit 或 Rollback 明确成功，可判定失败。否则读回状态；不能确认时保留安全状态，不猜测成功/失败。 |
| WorkbookGate critical section | 在 Gate 保护下重新核验并执行短时协调操作的区段 | 进入后仍需验证完整批次和对应 Token；Gate 不能替代 Remote Save fencing 设计。 |
| ChangeSet | 由 Base/Local 比较得到的受支持改动集合 | Submit 用于合并；View Changes 用于人工查看。只包含字符串值、直接字体（含逐字符格式）和直接填充变化。 |
| Formula | Excel 单元格中以公式表达的内容 | 已签出 Study 列公式被新增、删除或改变时拒绝 Submit。 |
| Username | 当前 Windows 登录用户名，写入锁状态并供协作提示识别持有人 | 同一公司 Domain 内应唯一；身份比较不区分大小写。真实身份不得写入夹具。 |
| Business row | MDDT 中由 Product 锚点标识、并承载 Study 值的一行 | 用于限制签出/提交范围；其锚点语义由 §3 的唯一性输入假设限定。 |
| Business uniqueness assumption | 本产品对 MDDT 业务数据的明确输入假设：Product 复合锚点唯一。 | 工具不扫描重复；违反此前提时行映射/Submit 结果不在支持保证内。 |
| User-reported environment | 用户报告的 Excel/Access 版本、位数及 VBE 引用可选状态 | 仅记录已知开发环境信息；不等同于 DAO 空数据库事务已通过，后者由 Q-03 烟测。 |
| Unsupported value type | 不属于本文件支持同步的字符串值的单元格值类型 | Submit 遇到时拒绝处理。 |
| Worksheet structure change | 对工作表行列/结构的新增、删除或改变 | 在 Submit 时拒绝并保留编辑区；除本文明列情形外的具体 Excel 结构属性需先明确。 |
| Direct font | 直接应用于单元格/字符的字体格式 | 属于支持同步的格式；逐字符格式也纳入。 |
| Direct fill | 直接应用于单元格的填充格式 | 属于支持同步的格式；条件格式不属于此项。 |
| Three-way merge | 同时比较 Base、Local 与最新 Remote 的合并过程 | 在最终写入前重新读取 Remote 并重算；冲突集合可整体选择全部保留 Remote 或全部采用 Local，非冲突组件照常合并。 |
| Remote Save | 将已确认合并结果写入并保存 Remote MDDT | 与 Access 事务是两个独立故障边界，不存在跨 Excel/Access 的单一原子事务。 |
| Save Unknown | Remote Save 调用后无法确定文件是否已保存的结果 | 禁止自动重试；先核验 Remote，避免重复写入。 |
| RemoteCommittedCleanupPending | Remote 已明确保存，但完整 ColumnLock/Gate 清理尚未确认完成的提交恢复状态 | 禁止重复 Remote Save；读回并完成/恢复 Access 清理，不得把 Remote 已写入误报为未写入。 |
| Confirm / Cancel / X | 对话框的明确确认、取消或关闭操作 | 每个流程必须规定三者副作用；只有明确确认才进入后续有副作用的操作。 |
| Close baseline | 只存在于当前 Tool Workbook 内存的关窗比较基线 | 首次签出以 Base 为基线；完整成功 Submit 后更新为当时 Local 的可提交状态；成功 Abandon 后记录已确认丢弃的当前状态。基线缺失/异常时关窗检测为 Unknown。 |
| RemoteSaveStarted | Gate 持久化的 Submit 操作阶段 | 在调用 Remote `Save()` 前持久化；崩溃后表示 Remote 可能未写入、已写入或结果未知，必须人工核验，不按 TTL 清 Gate。 |
| UNC path | 以 `\\server\share\...` 表示的网络共享路径 | 生产可用的 MDDT/数据库路径类型之一。 |
| Mapped-drive path | 映射到共享目录的盘符绝对路径，如 `Z:\...` | 生产可用路径类型；工具不推断它与 UNC 是否为同一位置。 |
| Controlled local path | 仅供受控测试使用的本机绝对路径 | 不属于生产配置允许的共享目标。 |
| SMB dual-client acceptance | 两个独立客户端并发使用共享 MDDT/Access 数据库的验收 | 用户在产品开发完成后执行；本机模拟不得冒充此项通过。 |
| View Changes export | 从 Base/Local 差异生成的人工查看材料 | 自动导出到 Downloads；不写回 Remote、不更改锁或 Base/Local；格式和失败处理见 §6.5。 |
| KnownReleased / retained workspace | 原 LeaseBatch 已确认释放、当前无活动 LeaseBatch，但 Base/Local 仍保留的工作区状态 | Submit/Renew 报 No Active Session 且不访问 Remote/Access；Abandon 按 Q-08 清理两表；Start Editing 先确认丢弃旧工作区。 |
| Cleanup | 成功操作后释放锁/Gate、清空工作区或关闭资源等收尾动作 | 必须与主操作结果分别报告；清理失败不得伪装成整体成功。 |

## 9. Ribbon 按钮、对话框与用户行为流程

以下图示覆盖 Ribbon 按钮、选择页、对话框、用户操作、状态分支、错误和取消路径。图中 Q 标记用于追踪已确认的决策来源或后续环境验证安排，不表示对应用户流程仍未确定。

### 9.1 Start Editing

```mermaid
flowchart TD
    A([Start Editing]) --> B{有活动 LeaseBatch/Session?}
    B -- 是 --> C[显示 Active Session Exists]
    C --> C1{用户操作}
    C1 -- Cancel 或 X --> Z([无副作用; 保留工作区/Session/锁])
    C1 -- 关闭提示 --> Z
    B -- 否 --> D{KnownReleased 保留工作区有内容?}
    D -- 是 --> D1[确认 Discard retained workspace?]
    D1 --> D2{Confirm/Cancel/X}
    D2 -- Cancel 或 X --> D3([保留 Base/Local; 结束本次 Start Editing])
    D2 -- Confirm --> D4[只清理 Local; 保留 Base]
    D4 --> E[读取并验证 config.ini]
    D -- 否 --> E
    E --> E1{配置可读且有效?}
    E1 -- 否 --> E2[显示可确认的错误; 不改配置]
    E2 --> Z
    E1 -- 是 --> F[显示 Select MDDT]
    F --> F1{用户操作}
    F1 -- Refresh --> F2[重读配置和结构状态]
    F2 --> F
    F1 -- Cancel 或 X --> Z
    F1 -- 选择行 --> F3[仅更新选择; 不自动跳页]
    F3 --> F4{Confirm 且选择有效?}
    F4 -- 否/空列表 --> F5[提示并留在 MDDT 页]
    F5 --> F
    F4 -- 是 --> G[重读所选 MDDT 状态]
    G --> H{目标可达且 StructureLock 确定不存在?}
    H -- 否 --> H1[说明原因; 不进入 Sheet Picker]
    H1 --> F
    H -- 是 --> I[显示 Select Sheet]
    I --> I1{用户操作}
    I1 -- Refresh --> I2[重读 Sheet 列表]
    I2 --> I
    I1 -- Cancel 或 X --> Z
    I1 -- 选择行 --> I3[仅更新选择]
    I3 --> I4{Confirm 且 Sheet 有效?}
    I4 -- 否/空列表 --> I5[提示并留在 Sheet 页]
    I5 --> I
    I4 -- 是 --> J[显示 Select Study]
    J --> J1{用户操作}
    J1 -- Refresh --> J2[重读列锁、Gate 和结构状态]
    J2 --> J
    J1 -- Cancel 或 X --> Z
    J1 -- 选择一个或多个列 --> J3[仅更新选择]
    J3 --> J
    J1 -- Confirm --> J4{至少选了一列有效 Study 且本 Sheet 所有 Study 标题忽略大小写后唯一?}
    J4 -- 否/重复标题 --> J5[提示无效/重复列及列位置; 留在 Study 页]
    J5 --> J
    J4 -- 是 --> K{选择涉及有效旧 LeaseBatch 成员?}
    K -- 是 --> K1[显示完整 BatchColumns 扩展范围]
    K1 --> K2{用户确认完整接管范围?}
    K2 -- 否/Cancel/X --> Z
    K2 -- 是 --> L[显示租期输入; 默认 30 分钟]
    K -- 否 --> L
    L --> L1{5-120 整数有效?}
    L1 -- 否 --> L2[提示并允许重输]
    L2 --> L
    L1 -- Cancel 或 X --> Z
    L1 -- 是 --> L3{输入框 Confirm?}
    L3 -- 否/Cancel/X --> Z
    L3 -- 是 --> M[显示最终 Start Editing 确认]
    M --> M1{用户 Confirm?}
    M1 -- 否/Cancel/X --> Z
    M1 -- 是 --> N[竞争 WorkbookGate]
    N --> O{Gate 状态}
    O -- Busy --> O1[不排队; 提示稍后重试]
    O1 --> Z
    O -- Unknown/RecoveryRequired/Access 错误 --> O2[失败关闭; 报告原因]
    O2 --> Z
    O -- 已取得 --> P[Gate 内重读 StructureLock、完整列批次和 Token]
    P --> Q{所有目标均合格?}
    Q -- 否/Unknown --> Q1[拒绝整批; 不留部分锁]
    Q1 --> Q2[确认未发生业务提交; 按 GateToken 条件释放本次 Gate]
    Q2 --> Q3([报告失败; Base 保留; Local 按此前确认状态])
    Q -- 是 --> R[读取 Remote 并在内存准备候选 Base/Local]
    R --> S{读取、表头及 Study 重名校验、映射和候选工作区准备成功?}
    S -- 否 --> Q2
    S -- 是 --> T[DAO 事务: 写完整 LeaseBatch 并删除本次 Gate]
    T --> U{Commit 结果}
    U -- 明确成功 --> V[安装候选 Base/Local; 建立 Active Session]
    V --> V1[显示目标和租期; 允许编辑 Local]
    U -- 明确回滚 --> Q2
    U -- Unknown --> W[读回完整批次和 Gate]
    W --> X{读回类别}
    X -- 完整批次精确匹配且 Gate 已删除 --> X1[安装候选 Base/Local; 建立 Session并告知响应异常]
    X -- 无批次且 Gate 仍由本次持有 --> X2[确认事务未提交; 判定失败; 条件释放 Gate; 按 Q-08 保留/清理工作区]
    X -- 批次/ Gate 部分、不匹配或无法读回 --> X3([标记 RecoveryRequired; 保留安全资料并人工恢复])
```

### 9.2 Submit

```mermaid
flowchart TD
    A([Submit]) --> B{有活动 LeaseBatch?}
    B -- 否 --> B1[提示 No Active Session; 不访问 Remote/Access]
    B1 --> Z([保留 KnownReleased 工作区])
    B -- 是 --> C{Session Busy?}
    C -- 是 --> C1[提示操作进行中; 不并发执行 Submit]
    C1 --> Z
    C -- 否 --> D[比较 Base/Local 支持组件并校验结构/锚点/公式/值类型]
    D --> E{校验成功?}
    E -- 否 --> E1[报告失败; 锚点错误列地址及 Base/Local 值]
    E1 --> Z
    E -- 是 --> F{存在受支持改动?}
    F -- 否 --> F1[提示 No Changes; 不读取锁/Remote、不释放租约]
    F1 --> Z
    F -- 是 --> G[生成 ChangeSet; 只读读取 Remote 并计算预览]
    G --> H{Remote 可读且可映射?}
    H -- 否 --> H1[报告可确认原因; 保留编辑区与锁]
    H1 --> Z
    H -- 是 --> I[按 Base/Local/Remote 逐组件三方合并]
    I --> J{有冲突?}
    J -- 否 --> N[显示合并预览]
    J -- 是 --> K[显示批次冲突集合与 Export Conflicts]
    K --> K1{用户操作}
    K1 -- 导出报告 --> K2[生成报告; 无冲突的 Study 单元格写保留占位符; 失败时保留旧报告并清理临时文件]
    K2 --> K
    K1 -- Cancel 或 X --> Z
    K1 -- 全部保留 Remote --> L[冲突组件用 Remote; 非冲突 Local 改动仍应用]
    K1 -- 全部使用 Local --> M[冲突组件用 Local; 非冲突组件仍按三方规则]
    L --> N
    M --> N
    N --> O{用户确认继续?}
    O -- 否/Cancel/X --> Z
    O -- 是 --> P[取得 WorkbookGate; 等待期间无 Gate/写句柄]
    P --> Q{Gate Busy/Unknown/RecoveryRequired?}
    Q -- 是 --> Q1[不排队或失败关闭; 报告原因]
    Q1 --> Z
    Q -- 否 --> R[Gate 内重核完整批次/Token/结构及 EffectiveExpiryAt]
    R --> S{批次完整且 now < EffectiveExpiryAt?}
    S -- 否 --> S1[拒绝写入; 即使 Token 未变也不提交]
    S1 --> S2[确认无 Remote Save 后按 GateToken 释放 Gate]
    S2 --> Z
    S -- Unknown --> S3([保留安全状态; 标记 RecoveryRequired])
    S -- 是 --> T[重读 Remote 并重新计算合并]
    T --> U{与已确认预览一致?}
    U -- 否 --> U1[刷新预览/冲突并重新确认]
    U1 --> I
    U -- 是 --> V{持久 Gate 实现及本机验证通过?}
    V -- 否 --> V1([阻断 Remote Save; 保留 Local 与锁])
    V -- 是 --> W{本机验证或用户 SMB 验收已通过的生产环境?}
    W -- 否 --> W1([阻断生产 Remote Save; 保留 Local 与锁])
    W -- 是 --> X[持久化 RemoteSaveStarted; 调用 Workbook.Save() 一次]
    X --> Y{Save 结果}
    Y -- 明确未保存失败 --> Y1[保留 LeaseBatch; 按 GateToken 条件释放 Gate]
    Y1 --> Z
    Y -- Unknown --> Y2[禁止再次 Save; 核验 Remote]
    Y2 --> Y3{Remote 是否确认保存?}
    Y3 -- 未保存/仍 Unknown --> Y4([保留 Gate/LeaseBatch; RecoveryRequired])
    Y3 -- 已保存 --> AA[持久化 RemoteCommittedCleanupPending]
    Y -- 明确成功 --> AA
    AA --> AB[DAO 清理事务: 删除完整 ColumnLocks 与本次 Gate]
    AB --> AC{读回确认完整清理?}
    AC -- 否/Unknown --> AC1([Remote 已保存; 不重试 Save; 保留恢复状态])
    AC -- 是 --> AD[记录 KnownReleased; 结束活动 LeaseBatch; 更新内存关窗基线]
    AD --> AE[显示只有 Close 的成功提示; Base/Local 保持原样]
    AE --> AF([Close 返回可查看/编辑但无活动锁的保留工作区])
```

### 9.3 Abandon

```mermaid
flowchart TD
    A([Abandon]) --> B{有活动 LeaseBatch?}
    B -- 否 --> C{Base 或 Local 有残留?}
    C -- 否 --> C1[提示 Nothing to Abandon 或无副作用返回]
    C1 --> Z([保持空闲])
    C -- 是 --> C2[Q-08: 不访问 Access/Gate; 仅尝试清理 Base/Local]
    C2 --> C3{清理成功?}
    C3 -- 是 --> C4([转为空闲; 工作簿打开])
    C3 -- 否 --> C5([无副作用保留原内容; 无 LeaseBatch 不能 Submit; 可关窗])
    B -- 是 --> D{Local 有受支持可同步改动?}
    D -- 是 --> E[显示丢弃改动确认]
    E --> E1{用户操作}
    E1 -- Cancel 或 X --> E2([无副作用; 保留 Base/Local/Session/锁])
    E1 -- Confirm 丢弃 --> F[取得 WorkbookGate]
    D -- 否 --> F
    F --> G{Gate 可取得且状态确定?}
    G -- 否/Busy/Unknown --> G1[提示失败; 不触碰锁]
    G1 --> G2([保留编辑区和 Session])
    G -- 是 --> H[重核完整 BatchColumns/Username/Token/EffectiveExpiryAt/GateToken]
    H --> I{批次完整且 now < EffectiveExpiryAt?}
    I -- 否/Unknown --> I1[拒绝; 不释放匹配子集或新代次锁]
    I1 --> G2
    I -- 是 --> J[DAO 事务: 删除完整 LeaseBatch 与本次 Gate]
    J --> K{事务结果}
    K -- 明确成功 --> L[记录 KnownReleased; 结束活动 LeaseBatch; 保留 Base/Local]
    L --> L1[更新内存关窗基线为已确认放弃的当前 Local]
    L1 --> M([工作簿保持打开; 不自动启动 Picker])
    K -- 明确回滚 --> K1[按 GateToken 条件释放 Gate; 保留工作区]
    K1 --> G2
    K -- Unknown --> K2[读回批次与 Gate]
    K2 --> K3{完整释放已确认?}
    K3 -- 是 --> L
    K3 -- 否/无法确认 --> K4([RecoveryRequired; 保留安全状态并人工恢复])
```

### 9.4 直接关闭 Tool Workbook

```mermaid
flowchart TD
    A([用户关闭 Tool Workbook]) --> B{有活动 Session/LeaseBatch 或 KnownReleased 工作区?}
    B -- 否 --> C[不清理工作区; 不访问 Access/Gate/锁]
    C --> C1[设置 ThisWorkbook.Saved=True; 不调用 Save/SaveAs]
    C1 --> C2([关闭])
    B -- 是 --> D{Session/其它操作 Busy?}
    D -- 是 --> D1[取消本次关闭; 提示操作完成后重试]
    D1 --> Z([留在工作簿; Saved 状态不改])
    D -- 否 --> E[相对当前内存关窗基线检测受支持 Local 改动]
    E --> F{检测结果}
    F -- 无改动 --> G[允许关闭; 不 Submit/不访问锁]
    F -- 有改动 --> H[显示 Close with unsaved changes?; 明确不会提交]
    H --> H1{Stay/Cancel/X/Close}
    H1 -- Stay/Cancel/X --> Z
    H1 -- Close --> G
    F -- Unknown/异常 --> K[说明无法确认; 默认 Stay]
    K --> K1{Stay/Cancel/X/Close Anyway}
    K1 -- Stay/Cancel/X --> Z
    K1 -- Close Anyway --> G
    G --> G1[不取得 Gate/不读写列锁; 设置 ThisWorkbook.Saved=True]
    G1 --> G2([关闭; 活动租约按有效期自然处理])
```

### 9.5 Renew

```mermaid
flowchart TD
    A([Renew 按钮或到期提醒]) --> B{存在活动 LeaseBatch?}
    B -- 否 --> B1[提示 No Active Session; 不访问数据库]
    B1 --> Z([无副作用返回])
    B -- 是 --> C{now < EffectiveExpiryAt?}
    C -- 否 --> C1[报告租约已过有效截止时间; 拒绝 Renew]
    C1 --> Z
    C -- 是 --> D{由谁触发?}
    D -- 主动按钮 --> E[显示租期输入]
    D -- 到期提醒 --> F[显示 Renew? 提示]
    F --> F1{Renew/Cancel/X}
    F1 -- Cancel 或 X --> G[不续约; 截止时间仍固定为 LeaseExpiresAtUtc+5分钟]
    F1 -- Renew --> E
    E --> E1{输入 5-120 整数?}
    E1 -- 否 --> E2[原处提示并允许重输]
    E2 --> E
    E1 -- Cancel 或 X --> G
    E1 -- 是 --> E3{输入框 Confirm?}
    E3 -- 否/Cancel/X --> G
    E3 -- 是 --> H[取得 WorkbookGate 并重核完整批次及有效期]
    H --> I{Gate 与完整 Token/成员状态有效且未过 EffectiveExpiryAt?}
    I -- 否/Busy/Unknown/已过期 --> J[报告 Renew failed 和可确认原因]
    J --> G
    I -- 是 --> K[DAO 事务: 更新完整 LeaseBatch 并删除本次 Gate]
    K --> L{事务结果}
    L -- 明确成功 --> M[更新 Session 和共同到期时间]
    M --> N([继续编辑])
    L -- 明确回滚 --> O[确认回滚后按 GateToken 释放 Gate]
    O --> G
    L -- Unknown --> P[读回完整批次和 Gate; UI 仍报告 Renew failed]
    P --> P1{完整新到期时间且 Gate 已删除?}
    P1 -- 是 --> P2[用数据库新到期时间刷新 Session; 允许后续操作]
    P1 -- 完整旧租期且本次 Gate 仍在 --> P3[判定未续约; 条件释放 Gate]
    P1 -- 部分/不一致/无法读回 --> P4([RecoveryRequired; 保留安全状态并人工恢复])
    P2 --> G
    P3 --> G
    G --> Q[宽限始终截止于原 LeaseExpiresAtUtc+5分钟; 不因取消/失败重置]
    Q --> Z
```

### 9.6 View Changes

```mermaid
flowchart TD
    A([View Changes]) --> B{Base/Local 有可导出的受支持改动?}
    B -- 否 --> C[提示 No changes to export; 不创建/覆盖文件]
    C --> Z([保留工作区、Session 和锁])
    B -- 是 --> D[生成临时 XLSX; 未改动的 Study 单元格写保留占位符; 改为空白的仍导出空白]
    D --> E{临时文件创建及完整保存成功?}
    E -- 否 --> F[报告英文错误; 尝试清理临时文件]
    F --> F1{清理成功?}
    F1 -- 否 --> F2[同时报告临时文件位置]
    F1 -- 是 --> Z
    F2 --> Z
    E -- 是 --> G{替换同名目标成功?}
    G -- 否 --> H[保留旧目标; 清理临时文件并报告错误]
    H --> Z
    G -- 是 --> J([导出成功; 占位符非业务值; 不修改 Remote/Base/Local/Session/锁])
```

### 9.7 Working Group — LOCK

```mermaid
flowchart TD
    A([Working Group LOCK]) --> B[选择配置中的 MDDT]
    B --> B1{Refresh/Confirm/Cancel/X}
    B1 -- Cancel 或 X --> Z([无副作用])
    B1 -- Refresh --> B2[刷新配置目标]
    B2 --> B
    B1 -- Confirm 有效目标 --> C[只读扫描全部 ColumnLocks/StructureLock/Gate]
    C --> D[打开不自动保存报告: Summary + Column Locks]
    D --> E{Summary}
    E -- RecoveryRequired --> E1[列出恢复原因; 不允许 LOCK]
    E -- Unknown --> E2[列出未知资源/原因; 不允许 LOCK]
    E -- Not safe --> E3[列出有效锁; 过期列锁仅报告]
    E1 --> Z
    E2 --> Z
    E3 --> Z
    E -- Safe at scan time --> F[输入正整数分钟]
    F --> F1{输入合法且到期 UTC 可计算?}
    F1 -- 否/溢出 --> F2[明确报错; 不创建 StructureLock]
    F2 --> F
    F1 -- Cancel/X --> Z
    F1 -- 是且 Confirm --> G[取得 WorkbookGate]
    G --> H{Gate Busy/Unknown/RecoveryRequired?}
    H -- 是 --> H1[不排队/失败关闭; 报告原因]
    H1 --> Z
    H -- 否 --> I[短 DAO 事务内重读 StructureLock 与全部列锁]
    I --> J{存在 StructureLock/有效列锁/Unknown/RecoveryRequired?}
    J -- 是 --> J1[回滚事务; 报告阻塞项]
    J1 --> J2[确认回滚后按 GateToken 释放 Gate]
    J2 --> Z
    J -- 否 --> K[创建 StructureLock 并在同事务复扫列锁]
    K --> L{复扫安全?}
    L -- 否 --> L1[回滚; 确认回滚后条件释放 Gate]
    L1 --> Z
    L -- 是 --> M[同事务按 GateToken 删除 Gate 并 Commit]
    M --> N{Commit 结果}
    N -- 明确成功 --> N1([StructureLock 生效; 报告可开始维护])
    N -- 明确回滚 --> N2[按 GateToken 条件释放 Gate; 报告失败]
    N2 --> Z
    N -- Unknown --> O[读回 StructureLock 与 Gate]
    O --> P{精确新 StructureLock 且 Gate 已删除?}
    P -- 是 --> N1
    P -- 无新锁且本次 Gate 仍在 --> P1[条件释放 Gate; 报告失败]
    P1 --> Z
    P -- 部分/不一致/无法读回 --> P2([保留 Gate; RecoveryRequired; 人工恢复])
```

### 9.8 Working Group — UNLOCK

```mermaid
flowchart TD
    A([Working Group UNLOCK]) --> B[选择配置中的 MDDT]
    B --> B1{Refresh/Confirm/Cancel/X}
    B1 -- Cancel 或 X --> Z([无副作用])
    B1 -- Refresh --> B2[刷新 MDDT/StructureLock 状态]
    B2 --> B
    B1 -- Confirm --> C{StructureLock 读取结果}
    C -- 不存在 --> C1[提示 No Structure Lock]
    C1 --> Z
    C -- 损坏/不可读/到期无法判断 --> C2[显示 Unknown; 失败关闭]
    C2 --> Z
    C -- 有效或过期 --> D[显示 Owner、开始和到期时间]
    D --> E{用户 Confirm/Cancel/X}
    E -- Cancel 或 X --> Z
    E -- Confirm --> F[取得 WorkbookGate]
    F --> G{Gate 状态}
    G -- Busy --> G1[不排队; 提示稍后重试]
    G1 --> Z
    G -- Unknown/RecoveryRequired/Access error --> G2[失败关闭并报告]
    G2 --> Z
    G -- 已取得 --> H[短 DAO 事务内重读 StructureLock 与 Owner]
    H --> I{重读结果}
    I -- 锁已不存在 --> I1[同事务删除本次 Gate; 报告已由其它操作清除]
    I1 --> Z
    I -- Unknown --> I2([保留 Gate; RecoveryRequired; 人工恢复])
    I -- Owner 不匹配 --> I3[不删除 StructureLock; 同事务释放本次 Gate并报告无权]
    I3 --> Z
    I -- 当前 Username 匹配 --> J[同事务删除精确 StructureLock 与本次 Gate]
    J --> K{Commit 结果}
    K -- 明确成功 --> L([报告 StructureLock 已解除])
    K -- 明确回滚 --> K1[按 GateToken 条件释放 Gate; 报告未解除]
    K1 --> Z
    K -- Unknown --> M[读回 StructureLock 与 Gate]
    M --> N{StructureLock 已删除且 Gate 已删除?}
    N -- 是 --> L
    N -- 原锁仍在且本次 Gate 仍在 --> N1[条件释放 Gate; 报告未解除]
    N1 --> Z
    N -- 部分/不一致/无法读回 --> N2([保留 Gate; RecoveryRequired; 人工恢复])
```

### 9.9 Session 信息与通用按钮状态

```mermaid
flowchart TD
    A([任意 Ribbon 按钮点击]) --> B[按钮始终可点击]
    B --> C{当前状态满足该操作前置条件?}
    C -- 否 --> D[操作内提示原因; 不执行不合法副作用]
    C -- 是 --> E[按对应按钮流程执行]
    D --> F[刷新 Session 信息]
    E --> F
    F --> G{存在活动 Session?}
    G -- 否 --> H([显示空闲状态])
    G -- 是 --> I([显示 MDDT、Sheet、Study/列和租期剩余时间])
```
