# 旧项目参考与选择性复用映射

## 文档定位

本文件记录新仓库审阅过的旧项目资料、源码和测试，以及它们在本项目中的参考用途和采用限制。它是来源追溯清单，不是产品需求、技术设计或运行时依赖。新项目行为以 `docs/requirements/ACCESS-USER-FLOW.md` 为准，技术设计与验收以 `plans/` 为准。旧仓库内容只有经新项目需求确认、计划设计和重新测试后才能采用；旧仓库中的“Covered/Complete”状态不代表本项目已通过。

新仓库为独立 Git 仓库；不得使用旧仓库绝对路径作为构建、测试或运行依赖，不使用 submodule，也不要求后续开发者必须检出旧仓库才能理解或构建本项目。

## 参考快照

- 旧参考仓库：`G:\projects\mddt_lock`
- 固定源提交：`dd1bdd6e8bb7891af50f2bf764a2bcd01bb2d3c2`（提交时间：2026-11-27 23:21:45 +08:00；本次审阅日期：2026-11-28）
- 本映射中的路径均相对于旧仓库根目录，并以该提交中的受跟踪文件为准。
- 旧仓库工作区另有未跟踪的 `tmp/` 截图、验收输出和 open-question 文件；这些内容不属于参考快照，不复制、不暂存、不作为事实来源。
- 旧仓库没有 `.codegraph/` 索引；本次代码定位基于上述固定提交中的源码和计划文件。

## 处理决定用语

- **规则参考**：只提取可供新用户流程审阅的背景，不直接继承旧项目规则。
- **算法/场景参考**：可用于设计分支、组件算法或测试场景；新实现必须适配 Access 事务和本仓库接口。
- **候选复用**：实现前逐函数审阅，确认不带入旧宿主、文件协议或未确认行为后，才可复制/改写并登记新目标和测试。
- **重写**：仅借鉴职责或状态场景，使用新 Access/DAO 边界重新实现。
- **不采用**：不把该内容/机制带入新项目。

## A. 需求、计划与架构参考

| 旧仓库来源 | 具体参考内容 | 新仓库用途与处理决定 | 不应照搬的内容 |
|---|---|---|---|
| `docs/background/current-user-flow.md` | 旧工具中已走通的选择、签出、编辑、Submit、Abandon、Renew、View Changes、Working Group 交互与共享工作簿协作场景 | **规则参考**：帮助检查新流程是否遗漏用户操作、取消点、提示及事件交错；只有已确认并重写进新 `ACCESS-USER-FLOW.md` 的规则才对新项目有效 | 旧 `.xlam`/`.xlsm` 的加载项入口和文件锁目录/owner.txt 协议；新项目已明确成功 Submit/活动 Abandon 后保留 Base/Local，无活动 LeaseBatch 时 Q-08 才进行本地清理；旧存储/接管实现不能照搬，Access 数据库事务边界以新项目用户流程为准 |
| `docs/proposals/access-backed-user-flow.md` | 旧仓库中的 432 行 Access 版重设计交接草案；第 1–9 节覆盖 Ribbon/会话、工具工作簿、Access 记录与事务、配置、Start Editing、Abandon/关窗、Submit/三方合并、View Changes、验收矩阵、锁生命周期、Gate/Working Group 及已确认决定/未决问题 | **重点需求来源参考**：与新仓库 `docs/requirements/ACCESS-USER-FLOW.md` 对照，检查已确认决策和流程分支是否完整；在新仓库内由自包含用户流程取代，不保持为并列事实来源 | 草案明确说明它不是旧 `.xlam`/`.xlsm` 产品规范；其中“待确认”项、建议、DAO/物理 schema 设想不能直接当作已批准规则。遇到差异以新仓库当前确认的用户流程和 plans 为准，必要时询问用户 |
| `plans/PLAN.md` | 阶段依赖、职责拆分、会话/锁/提交跨事件交错、故障分级和测试层次 | **架构参考**：用于检查新总计划是否覆盖并发、Remote Save Unknown、Excel 崩溃和资源清理问题 | 旧 Phase 状态、旧模块边界和旧技术选择不作为新项目计划 |
| `plans/phases/PHASE-01-ADDIN-CONFIG-TARGETS.md` | 配置解析、UNC/映射盘路径校验、只读目标发现、Study/Product 表头与锚点识别 | **规则/算法参考**：新项目已确认保留配置格式和目标路径类型；锚点算法须以新流程 A:H 规则重写/复核 | 旧实现只扫描 A:E 的锚点边界、加载项安装位置和旧 Application 设置管理 |
| `plans/phases/PHASE-02-SHARED-COORDINATION.md` | 完整 LeaseBatch、列锁、WorkbookGate、StructureLock 的职责区分、失败状态及全有或全无场景 | **算法/场景参考并重写**：把适用状态机映射到新 Access 表和 DAO 事务，新项目 Q-01 已明确 Gate 持久化且不按 TTL 自动接管；Save Unknown 与人工恢复按新流程处理 | owner.txt、逐列锁文件、独占目录创建/删除、文件 mtime 推断及旧 Gate 人工恢复实现 |
| `plans/phases/PHASE-03-SESSION-CHECKOUT.md` | MDDT/Sheet/Study picker、会话状态、Base/Local 工作区、关闭/取消/租期提醒的职责拆分 | **UI/场景参考**：供新 Phase 设计和测试分支盘点；按新工具工作簿与 Access 一次性事务改造 | `.xlam` 加载项生命周期、同 PID 工具工作簿隔离/Token 接管规则，以及与新流程不同的关闭资源策略 |
| `plans/phases/PHASE-04-SUBMIT-MERGE.md` | Base/Local ChangeSet、Remote 快照、组件级三方合并、锚点重映射、冲突预览、Remote 单次 Save 与 Unknown 分类 | **算法/测试场景参考**：重点审阅新流程仍确认的值、逐字符字体、填充、排序/锚点与冲突规则；提交资源释放必须重接 Access 事务 | 旧共享文件 Gate、锁文件清理、旧宿主 UI/状态对象；Access CommitTrans 不能被描述为包含 Remote Excel Save 的同一事务 |
| `plans/phases/PHASE-05-EXPORT.md` | Export Changes / Export Conflicts 的范围边界、本地文件创建与验证流程 | **产品范围参考**：新项目 View Changes 可对照导出仅供人工查看且不触及 Remote/锁的边界 | 旧计划中的导出实现细节；本次旧代码快照没有 `src/vba/Phase05/` 实现，不能声称存在可迁移代码 |
| `plans/phases/PHASE-06-STRUCTURE-MAINTENANCE.md` | Working Group LOCK/UNLOCK、锁扫描、Unknown 保留和报告界面的职责划分 | **场景/职责参考**：帮助拆分未来新 Phase；Working Group 用户流程已由新项目 Q-02 确认并写入 ACCESS-USER-FLOW，Access 事务边界按 Q-15 处理 | 旧文件结构锁实现与旧报告字段不能替代新 Access 表契约；本次快照没有 `src/vba/Phase06/` 实现 |
| `plans/phases/PHASE-07-INTEGRATION-RELEASE.md` | Unit/Excel/共享目录/故障恢复分层验收、发布前检查与回滚测试思路 | **测试策略参考**：只采用可映射到新 Access 工具的验收场景 | `.xlam` 归档、XLSM 迁移发布路径、旧版本状态或通过结论 |
| `plans/migrations/XLSM-MIGRATION.md` | 仅包含旧项目从 `.xlam` 到 `.xlsm` 的迁移过程记录 | **不采用为新架构计划**；遇到 Excel 宿主技术问题时可作为历史背景单独审阅 | 它是另一条宿主迁移路线，不是 Access 新项目的迁移清单或设计依据 |
| 旧仓库 `AGENTS.md`、`reference/`、构建产物及临时目录 | 旧项目协作规则、探测和运行材料 | **不采用**，除非用户另行指定具体文件并确认用途 | 不复制旧 AGENTS、未跟踪 `tmp/`、真实业务文件、`.xlam`/`.xlsm`/数据库运行副本 |

## B. 源码参考与迁移决定

下列均为旧仓库 `src/` 下的源码路径。当前新仓库尚无产品代码，因此此表是候选参考，不代表已经复用或承诺逐文件迁入。

| 旧仓库源码 | 可参考的函数/职责 | 新项目处理决定 | 关键适配/拒绝原因 |
|---|---|---|---|
| `src/vba/Phase01/modConfig.bas`、`IConfigTextReader.cls`、`cUtf8ConfigTextReader.cls` | `DefaultConfigPath`、`LoadWorkbookPaths`、`ParseConfigText`、`ValidateWorkbookPath`；UTF-8/BOM 读取和纯配置校验 | **候选复用/逐函数复核**：配置位置与 Version/WorkbookPath 格式作为已确认背景写入新用户流程；新项目仍须为每个分支建立自己的测试 | 不能仅因为同名格式而直接依赖旧模块；新仓库必须自包含，读取端口与错误分类须按新构建/测试边界审阅 |
| `src/vba/Phase01/modSchema.bas`、`cSchemaColumn.cls` | `ListStudyColumns`、`ValidateSheetSchema`、`ValidateBatchColumnName`、`FindProductAnchors`；Study/Product 列识别和锚点候选生成 | **算法参考并重写/复核** | 旧源码按 A:E 限定 Product 锚点；新需求是前八列 A:H 中符合 Product 定义的列且排除 AMG，旧限制不得迁入 |
| `src/vba/Phase01/modWorkbookCatalog.bas`、`IWorkbookInspectionPort.cls`、`cExcelWorkbookInspectionPort.cls` | `OpenForInspection`、`ListWorksheets`、`CloseInspectionWorkbook`；将 Excel 检查 I/O 与业务流程隔离 | **候选接口参考** | Excel/DAO 错误结果需重新定义；不能照搬旧加载项中的 Application 级状态或把不可访问解释成目标不存在 |
| `src/vba/Phase02/modLeaseBatch.bas`、`modColumnLock.bas`、`cLockTargetKey.cls`、`cLeaseBatchCheckoutSnapshot.cls` | 完整批次发现/校验、整批签出/接管/续约/释放、Sheet+Study 目标键、批次前后状态核验 | **规则算法参考，DAO 层重写** | 新项目在单个 Access 事务内处理批次记录；不得移植文件原语或将多个文件写操作当成数据库事务 |
| `src/vba/Phase02/modWorkbookGate.bas`、`modStructureLock.bas` | Gate 取得/核验/释放、结构锁状态、显式 Unlock 与 owner 判断 | **职责参考，按新 Q-01/Q-02 重写** | 旧 Gate 的生命周期、恢复方式及旧结构锁存储方式不能直接继承；Gate 与长期 StructureLock 在新需求中仍是不同表/职责 |
| `src/vba/Phase02/modOwnerRecord.bas`、`modLockPaths.bas`、`ISharedFileStore.cls`、`IWindowsFileApi.cls`、`modSharedFileStore.bas`、`cWindowsSharedFileStore.cls`、`cWindowsFileApi.cls` | 旧 owner.txt 序列化、锁路径拼接、Win32 排他文件/目录操作与网络错误分类 | **不采用为产品实现** | Access 表代替文件记录和文件锁协议；不能把 owner.txt/每列目录或 Win32 文件锁适配器带进新架构。仅可将故障分类场景转成 DAO/SMB 测试用例 |
| `src/vba/Phase03/modPhase03SelectionWorkflow.bas`、`modPhase03CheckoutPreview.bas`、`modPhase03Workspace.bas`、`modSessionController.bas` | 选择步骤编排、显式确认、签出前后置条件、Base/Local 工作区准备和会话状态转换 | **候选流程参考，围绕新数据库事务重写** | Remote 工作区/Access 批次的准备与清理顺序必须以新流程为准；不得继承旧的锁文件实现或会话 Token 接管行为 |
| `src/vba/Phase03/modPhase03CloseController.bas`、`modLeaseReminder.bas`、`modPhase03Ribbon.bas`、`src/vba/Host/ThisWorkbook.cls` | 关闭提示、续约提醒、Ribbon 状态刷新、工具工作簿事件入口 | **场景参考，需按新产品约定重写** | 新流程规定直接关窗不请求 Abandon、不取得 Gate、不读写列锁；按内存关窗基线判断改动，仅在用户允许关闭时标记 ThisWorkbook.Saved=True，不调用 Save/SaveAs；新 Ribbon 和工具工作簿宿主不能依赖旧 `.xlam` 的 Application 级入口 |
| `src/vba/Phase03/ufSelectMddt.frm`、`ufSelectSheet.frm`、`ufSelectStudy.frm` 及对应 `.frx` | 列表 picker、Confirm/Cancel/X 交互 | **UI 候选参考** | 新项目的控件尺寸、工具工作簿归属和状态显示需单独验收；窗体二进制资源不能未经审阅直接复制 |
| `src/vba/Phase04/modChangeSet.bas`、`cExcelPhase04ChangeSetReader.cls`、`modPhase04Snapshot.bas`、快照/ChangeItem 类 | Base/Local 差异检测、单元格值/字体/填充快照及受支持变化筛选 | **优先算法参考/候选复用** | 所有 Excel 对象引用须绑定明确工具/Remote Workbook；按新流程重新测试逐字符字体、填充、公式和锚点边界 |
| `src/vba/Phase04/modMerge.bas`、`modRemoteWorkbook.bas`、`modSubmitController.bas`、`cPhase04SubmitTransactionResult.cls` | 三方合并、锚点映射、冲突分类、一次 Remote Save、Unknown/资源清理结果表达 | **算法参考并重构提交边界** | DAO 事务只覆盖协作表变更，不覆盖 Excel Remote Save；必须先实现新状态机，不得照搬旧 Gate/文件锁流程 |
| `src/vba/Phase05/`、`src/vba/Phase06/` | 本次固定快照中目录/产品模块不存在 | **无源码可迁移** | 仅可参考对应 Phase 计划和旧 User Flow 场景；不得在文档中声称旧实现已存在或已验证 |

## C. 测试资产参考

| 旧仓库测试来源 | 具体参考用途 | 新项目处理决定 | 限制 |
|---|---|---|---|
| `test/BRANCH-COVERAGE.md` | 已有产品分支、失败分类、取消路径和测试层次的索引 | **场景盘点参考**，将确认适用分支映射到新 `test/BRANCH-COVERAGE.md` | 旧 BC 编号、Covered 状态、测试结果不得复制成新项目通过证据 |
| `test/vba/modPhase01Tests.bas` | 配置解析、UNC/映射盘路径、Schema/锚点及目标发现断言 | **测试场景参考**，新模块建立独立测试 ID 和断言 | 新路径格式/锚点 A:H 等已变更规则必须以新需求为准 |
| `test/vba/modPhase02Tests.bas`、`modPhase02StructureTests.bas` | 列批次、Gate、StructureLock 的状态分支与失败注入思路 | **分支参考**，改建 DAO 事务测试和 rollback/Unknown 断言 | `cFakeSharedFileStore`、`cFakeWindowsFileApi` 和共享文件实现不能作为新 Access 依赖 |
| `test/vba/modPhase03Tests.bas`、`modPhase03CheckoutBoundaryTests.bas`、`modPhase03CloseTests.bas` | Picker 取消/X、签出全有或全无、会话/关闭/清理边界 | **验收场景参考**，按新 Abandon、关闭及 Access 规则重写 | 旧 Excel PID、加载项会话隔离及其接受结论不转移 |
| `test/vba/modPhase04Tests.bas`、`cFakePhase04*` | ChangeSet、组件级合并、冲突和 Remote 写入失败注入 | **算法与 Fake 设计参考**，新测试必须断言 Remote/DB/Local 最终状态 | 不得以旧测试通过替代新 DAO/Excel/SMB 验收 |
| `test/Test-ToolWorkbookIsolation.ps1`、`Test-ToolWorkbookHost.ps1`、`Test-Phase03ForcedTermination.ps1` | 同 PID 多工具工作簿、Workbook 事件、崩溃清理等宿主场景的既有测试方法 | **按新需求筛选场景**：只有仍适用于独立 Access `.xlsm` 的场景可重写 | 这些脚本测试的是旧 `.xlsm`/加载项迁移宿主，不能直接当新产品验收，也不得未经审阅运行其 Excel 进程清理逻辑 |
| `test/Run-VbaTests.ps1`、`Invoke-VbaTestWorker.ps1` 与各 `test/vba/cFake*` | 自动化启动、超时、隔离运行、Fake/故障注入模式 | **仅测试架构参考** | 构建入口、VBA 工程注入方式、宿主/进程假设要针对新模板重新实现 |

## D. 已确认的迁移边界与待核对项

1. 新用户流程已明确：配置路径和格式沿用旧项目；新需求采用 A:H 锚点、Access 数据库和 DAO 原子事务。映射中涉及的旧配置细节仅用于追溯，产品规则必须完整写在新用户流程中。
2. WorkbookGate、ColumnLocks、StructureLocks 是不同职责；数据库表替代旧锁文件协议。旧项目的“全有或全无”场景可以作为测试来源，但实现必须以 DAO 事务证明原子性。
3. ChangeSet、三方合并和 Excel 格式比较是较有价值的算法参考；远端 Excel Save 与 Access CommitTrans 仍是两个故障边界，不能假设跨资源原子提交。
4. Working Group LOCK/UNLOCK 的用户交互、扫描和 Owner 规则已由新 `ACCESS-USER-FLOW.md` 的 Q-02 明确；Access 事务、Gate 同事务释放和 Unknown 恢复规则按 Q-15/Q-01 执行。旧 `docs/proposals/access-backed-user-flow.md` 仍仅作讨论背景，其中待确认项和建议不得自动升级为规则。
5. Phase 00 结束前所有源码均仅为候选来源；进入产品实现时应把实际采用的文件/函数、重写目标、差异及新测试 ID 逐项更新到本映射。

## 约束

- 不整体复制旧仓库，不跟踪旧仓库，不复制旧 AGENTS、plans、构建历史、临时文件或真实 MDDT。
- 所有旧来源引用只用于人工审阅和来源追溯；不得由构建、测试或运行代码访问旧仓库路径。
- 选择性迁入源码时必须检查完整调用链和对象作用域，更新映射表并新增/重跑新仓库测试；未采用的旧方案应明确记为不采用或重写。
- 新仓库计划与旧仓库计划冲突时，以新用户流程和新 `plans/` 为准，并先解决新仓库内部未决项。
