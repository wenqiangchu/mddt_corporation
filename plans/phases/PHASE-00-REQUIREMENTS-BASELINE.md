# Phase 00：需求基线与可实现性门槛

## 阶段状态

In Progress。此阶段不实现产品代码。未满足退出标准前不得开始 Phase 01 产品实现。

## 阶段目的与背景

Access 版是独立新仓库，不直接继承旧项目的 AGENTS、plans、技术假设或源文件依赖。现有需求草案仍有“沿用旧流程”的压缩表达；若不展开，会造成新仓库无法独立维护或验收。Phase 00 将确认需求写成本仓库自包含用户流程，并把 Access/Gate 专属问题写成含问题、影响及已批准方案/验证安排的决策项。用户决定把 DAO/Gate 代码与对应测试安排到后续 Phase；相关测试代码完成后交由用户在目标环境执行。

## 实现方式

1. 以旧项目 `docs/background/current-user-flow.md` 的章节组织和已记录用户行为作为候选，按用户当前授权逐项复用非 Access 专属规则；优先用 `plans/migrations/LEGACY-REUSE-MAP.md` 定位来源。凡旧规则与新项目 Access 数据库事务、Gate/DAO 状态边界直接相关而不能原样复用的部分，列为具体问题请用户确认；非 Access 专属且明确的旧用户行为可直接复用，无须逐项再次确认。最终行为必须写成本仓库自包含用户流程，旧仓库不成为构建/运行依赖。
2. 按旧用户流程结构补齐各操作的端到端流程、前置假设、状态判断、所有按钮/弹窗/用户行为分支及 Mermaid 图，并完善术语表。落实已批准的审阅修复，包括 KnownReleased 状态转移、关窗基线/宿主边界、Submit 文字流程/冲突报告、Gate 同事务释放、租约过期边界及结构校验；同步修正迁移映射中的过时描述。Phase 职责拆分后再形成具体分支矩阵，且须在对应实现前完成。
3. 不在 Phase 00 执行 DAO 烟测；在后续 Phase 计划中分配 DAO 能力及事务实现，代码完成后提供可重复的测试代码/步骤，由用户在目标 64 位 Office 环境执行。
4. 将 WorkbookGate/Remote Save 组合协议分配到后续实现 Phase；规划需明确 Save Unknown、旧进程恢复、SMB 文件占用及人工恢复边界。代码完成后提供本机测试代码/步骤由用户执行；实际 SMB 双客户端验收由用户在产品开发完成后执行。
5. 更新总计划和 Phase 00 退出记录；SMB 双客户端验收场景与通过标准须定义清楚，实际 SMB 验收由用户在产品开发完成后执行。只有 Phase 00 门槛满足或受影响范围被用户明确隔离后，才拆分并启动 Phase 01+。

## 涉及模块/函数

- 不涉及产品模块/函数；本阶段只新增/修改文档、验收清单和必要的 DAO 验证脚本。
- 文档：`ACCESS-USER-FLOW.md`、`plans/PLAN.md`、本文件、`test/BRANCH-COVERAGE.md`、`plans/migrations/LEGACY-REUSE-MAP.md`。
- 若编写临时烟测工具，应放入 `test/` 或 `src/build/` 并有测试/清理说明；不得提交临时数据库/用户工作簿。

## 功能范围与不做事项

**范围：** 需求自包含、端到端用户流程及术语/流程图完善、审阅问题与影响闭环、Access 专属决策记录、迁移映射一致性、后续 Phase 测试交付策略和旧代码候选模块来源盘点。详细分支矩阵在 Phase 职责拆分后建立，并须在各 Phase 对应实现开始前完成。

**不做：** 产品 VBA、Ribbon、数据库模板二进制、自动 Gate expiry 实现、Remote Submit、SMB 上线。

## 测试方案

- 审阅每个按钮、弹窗和用户行为的正常、取消、关闭、错误及 Unknown 路径；先在用户流程中写清已确认行为和未决项。具体测试编号、层级和断言待 Phase 职责拆分后写入分支矩阵，并在对应实现前完成。
- Phase 00 不执行 DAO 产品/环境测试。后续 Phase 计划须为 Access DAO 和 Gate 行为安排可重复的测试代码；代码完成后交付给用户在目标环境执行，并记录用户回报的结果。
- DAO 环境验证设硬超时；测试结束后关闭 Excel/Access 测试进程。
- Gate 协议的 pause/crash/expiry/old-client-resume/Remote-file-busy 场景在后续 Phase 计划中分配测试；不得把本机结果宣称为 SMB 通过。真实 SMB 双客户端验收由用户在产品开发完成后执行。
- 文档变更运行 `git diff --check`，校验 Markdown 结构及 Mermaid code fences。

## 风险与未决问题

- 用户已批准 Q-01、Q-11、Q-15、Q-16 方案；本轮审阅中提出的宽限截止、KnownReleased、Submit/Export Conflicts、关窗基线、Access/Gate 原子释放、工作表/配置边界及 Working Group 溢出规则已写入用户流程。实现模块、DAO 操作和测试用例在后续 Phase 计划中拆分，不得改变已确认的行为。
- 旧用户流程中非 Access 专属且明确的选择、合并、导出、身份和 Working Group 用户行为可直接复用；Access 专属事务/Gate/Unknown 边界不得由旧文件目录锁实现推断，须明确列出并请用户确认。
- Q-01、Q-11、Q-13、Q-15、Q-16 的 Gate、Unknown、宽限和事务恢复规则均已确认并写入自包含用户流程；Q-03 DAO 环境测试按后续实现 Phase 安排。
- 64 位 ACE DAO reference 能选中，但目标环境的 `.accdb` 事务测试尚未执行；按用户要求在相关代码完成后交付测试代码给用户执行。
- SMB 文件锁行为只能由目标共享环境验证。

## 退出标准

- 自包含用户流程已逐项审阅；本轮审阅意见中的矛盾、缺项和状态衔接均已闭环，所有行为明确或列为已知的后续验证/实施安排；迁移映射没有与当前用户流程冲突的旧描述。
- Working Group、Submit、Start Editing、Close/Abandon/Renew、View Changes 等完整用户流程及未决边界已在用户流程中明确；具体分支矩阵按 Phase 计划拆分后建立，并在对应实现开始前完成。
- Q-01 Gate/Remote Save、Q-11 Start Editing Unknown、Q-15 StructureLock 事务和 Q-16 Renew Unknown 的已批准规则已录入本用户流程，并须落实到后续 Phase 计划；相关本机测试代码由用户执行，SMB 双客户端验收由用户在产品开发完成后执行。
- Phase 00 不以 DAO 烟测结果作为退出门槛；后续 DAO 实现 Phase 的测试代码由助手提供、用户在目标环境执行，结果记录在对应 Phase 验收记录中。
- 用户批准 Phase 01 的职责边界和验收标准。
