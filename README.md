# MDDT Corporation

独立开发的 Access 数据库支持 MDDT 协作工具。本仓库位于 `G:\projects\mddt_corporation`，从空白基线开始；不是旧仓库的子目录或副本。旧 `.xlam`/`.xlsm` 参考仓库位于 `G:\projects\mddt_lock`，只读参考，不是本仓库的构建、运行或文档依赖。具体参考的计划、代码、测试、固定源提交及不采用项见 `plans/migrations/LEGACY-REUSE-MAP.md`。

## 当前状态

- 仓库已初始化，尚无产品代码。
- 当前处于 Phase 00：整理自包含需求、验证 DAO/ACE 环境并关闭实现前的设计问题。
- 在 Phase 00 退出标准通过前，不开始产品代码实现。
- 目标环境报告：Excel/Access Version 2610, Build 20527.20194, 64-bit；Excel VBA 中 `Microsoft Office 16.0 Access database engine Object Library` 存在且可勾选。空白 `.accdb` DAO 事务烟测尚未完成。

## 开始协作

1. 在 Codex 中将工作区/新 Session 打开到本目录。
2. 首先阅读 `AGENTS.md`、`docs/requirements/ACCESS-USER-FLOW.md`、`plans/PLAN.md` 和当前 Phase 计划。
3. 需求和设计以本仓库文档为准。旧项目只能作为只读参考，不能作为新仓库的隐式依赖。

## 主要目录

- `src/`：产品源码及构建脚本。
- `test/`：测试和分支覆盖矩阵。
- `docs/requirements/`：自包含的产品行为要求。
- `plans/`：中文实施规划和迁移来源映射。
- `build/`：本地产物；生成文件默认不提交。
