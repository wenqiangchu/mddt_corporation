# Phase 04：变化分析与只读导出

## 阶段状态

Planned

## 阶段目的与背景

实现本地编辑区的深度内容校验、受支持组件（`TextFont` 与 `Fill`）逐单元格比较、`ChangeSet` 增量生成，以及 `View Changes` 只读差异导出。同时落地可被 Phase 05 复用的本地 `Downloads` 临时文件安全替换写入器，并正式实现 Phase 03 预留的 `ILocalChangeDetector` 接口。

本阶段将纯本地分析/只读导出与 Remote 合并/Access 锁清理拆开的原因是：逐字符字体/填充读取、公式与 `A:H` 锚点值核验、以及“只输出改动增量、导出失败绝不破坏同名旧文件”属于高复杂度且完全可脱离共享网络单独测透的能力，确保进入 Phase 05 前差异引擎 100% 准确。

## 实现方式

1. **单元格组件快照与受支持变化比较 (`WorkbookIO/`, `Editing/`)**：
   - `CellComponentReader` 读取指定工作表与列范围的受支持状态：
     - `TextFont`：单元格文本字符串与按字符区间（`Characters(Start, Length)`）绑定的直接字体属性（字体名、字号、粗体、斜体、下划线、删除线、颜色等），将文字内容与逐字符字体绑定为单一比较/裁决单位。
     - `Fill`：单元格直接填充属性（`Interior` 模式、颜色等直接填充属性），作为独立组件。
     - 显式忽略边框、对齐、数字格式、显示格式、条件格式/规则等属性。
   - `ChangeSetAnalyzer` 对比 `Local` 与指定基线（`Base` 或内存 `CloseBaseline`），生成增量 `ChangeSet = Local - Base`；仅有被忽略属性变化时产出空 `ChangeSet`。正式接入 Phase 03 `ILocalChangeDetector`，驱动 `Abandon` 与直接关闭工作簿的真实改动检测。
2. **结构、公式、锚点与值类型校验 (`Editing/WorkspaceValidator`)**：
   - 校验已签出 Study 列中是否存在公式新增、删除或表达式变更（未改变的已有公式允许保留且不进入同步）。
   - 校验是否存在不属于受支持字符串值的非法值类型（例如未转为字符串的错误值、不支持数据类型）。
   - 校验目标工作表结构与第 1 行表头未被删改/增减/重排。
   - 校验物理列 `A:H` Product 复合锚点（仅比较值、忽略字体与填充格式）：若任一锚点单元格值相对 `Base` 被改动或行序发生变化，立即拒绝并**精确列出所有受影响单元格地址及 `Base`/`Local` 值**。
3. **Downloads 原子替换写入器 (`WorkbookIO/SafeExportWriter`)**：
   - 统一承载本地 `.xlsx` 导出文件生命周期（同时供 Phase 05 `Export Conflicts` 复用）：在用户 `Downloads` 目录构造临时 `.xlsx` 路径，写出完整内容并保存关闭；确认临时文件保存与可读性完成后再替换目标文件（存在同名文件时采用备份/替换策略，绝不“先删旧文件再尝试写新文件”）。
   - 任何创建、保存或替换步骤失败时，保留原有同名目标文件完好，尝试删除临时文件并报告明确英文错误；若临时文件清理也失败，必须在错误消息中报告临时文件完整路径。
4. **View Changes 只读导出 (`Presentation/ViewChangesExporter`)**：
   - 严格只读本地 `Base` 与 `Local`：不读取/打开 Remote，不取得 Gate，不读写 Access 锁，不改变当前 Session（含 `Active`、`KnownReleased` 或恢复副本静态查看场景）。
   - 没有受支持改动时，不创建或覆盖目标文件，提示 `No changes to export`。
   - 存在改动时构造单工作表报告：包含全部 Product 列与本次全部已选 AMG Study 列（默认全部显示），仅输出至少有一个已选 Study 单元格存在值、`TextFont` 或 `Fill` 变化的业务行。Product 列保留表头和值（不要求复制格式）；有改动的 Study 单元格按 `Local` 原样写出字符串、逐字符字体与直接填充；同一行中未改动的 Study 单元格写入保留字面占位符 `<No changes>`；若单元格确被本地改为空白，则导出实际空白，不写 `<No changes>`。导出路径为 `Downloads\<MDDT文件名>_<SHEET名>_yyyy-MM-dd.xlsx`（本机 Windows 日期）。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/vba/WorkbookIO/CellComponentModels.cls` | 表示 `TextFontSpec`（文本+字符字体段）、`FillSpec`、`CellChangeItem` 与 `ChangeSet` | 无外部状态 |
| `src/vba/WorkbookIO/CellComponentReader.cls` | 从工作表读取单元格值、公式、逐字符直接字体与直接填充（忽略条件格式等） | 输入：`Worksheet`/范围；输出：结构化单元格快照 |
| `src/vba/Editing/WorkspaceValidator.cls` | 校验公式变更、不支持值类型、表结构、表头及 `A:H` 锚点值/行序（列地址+Base/Local 值） | 输入：`Base`/`Local` 快照与 Schema；输出：`AppResult` |
| `src/vba/Editing/ChangeSetAnalyzer.cls` | 实现 `ILocalChangeDetector` 及增量 `ChangeSet = Local - Base` 构建 | 依赖：`CellComponentReader`、`WorkspaceValidator` |
| `src/vba/WorkbookIO/SafeExportWriter.cls` | `Downloads` 临时 `.xlsx` 创建、完整保存、安全替换、旧文件保护与临时文件清理/路径报错 | 输入：目标路径与渲染回调；输出：`AppResult` |
| `src/vba/Presentation/ViewChangesExporter.cls` | 编排 `View Changes`（`No changes to export`、`Product`+`AMG` 渲染、`<No changes>` 与清空空白区分） | 依赖：`ChangeSetAnalyzer`、`SafeExportWriter`、`WorkbookSession` |

## 功能范围与不做事项

### 范围
- `TextFont`（含逐字符直接字体）与 `Fill` 两个独立组件的精确读取与比较。
- 公式变更、结构变更、不支持值类型、Product 锚点值变更（含地址及值清单）与行序变更校验。
- `ChangeSet` 增量集合生成与接入 Phase 03 `Abandon`/关窗 `ILocalChangeDetector`。
- `View Changes` 完整导出及 `Downloads` 安全临时文件替换基础设施。

### 不做
- 跨客户端 Remote 读取与三方合并（Phase 05）。
- `Export Conflicts` 具体三列结构渲染（Phase 05，复用本阶段 `SafeExportWriter`）。
- 任何 Access 数据库、WorkbookGate 或 Remote `Save()` 操作。

## 测试方案

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-04-*`：
- **组件比较与忽略属性 (`BC-04-01` ~ `BC-04-06`)**：
  - 仅字符串变化、仅逐字符局部字体颜色/粗体变化、文字不变仅整格字体变化、仅直接填充变化、`TextFont` 与 `Fill` 同时变化；
  - 仅边框/对齐/数字格式/条件格式变化 -> 产出空 `ChangeSet`，判定为“无改动”；混合变化（字体+边框）-> 仅 `TextFont` 进入 `ChangeSet`。
- **非法变更校验 (`BC-04-07` ~ `BC-04-12`)**：
  - 已签出列公式新增/删除/表达式更改拒绝，未变化已有公式不拒绝；不支持值类型拒绝；行列增删或表头变动拒绝；
  - Product 锚点仅格式变化 -> 忽略格式不拒绝；锚点值修改或两行对调排序 -> 拒绝并断言返回结果准确包含受影响单元格地址与 `Base`/`Local` 值。
- **View Changes 内容渲染 (`BC-04-13` ~ `BC-04-17`)**：
  - 无受支持改动（或仅忽略格式改动）-> 提示 `No changes to export` 且不创建/覆盖文件；
  - 多行多列过滤（无变化行不输出；变化行中未改动 Study 格写入 `<No changes>`；原本有值被本地清空的格导出真实空白而非 `<No changes>`；Product 列保留表头和值；保留字面占位符不与普通值混淆）；
  - `Active` 与 `KnownReleased` 状态下均可用，且断言零次触碰 Remote 与 Access/Gate 接口。
- **Downloads 安全替换与失败注入 (`BC-04-18` ~ `BC-04-22`)**：
  - 正常首次导出、同日同名覆盖成功；Downloads 无写权限、临时 `.xlsx` 保存失败、同名目标被占用/只读导致替换失败、临时文件清理失败；
  - 断言失败后原同名目标内容完整未损，临时文件被清理（若清理注入失败则错误文本包含临时文件完整路径），工作区/Session/锁状态均保持不变。
- **Phase 03 回归集成**：接入真实 `ChangeSetAnalyzer` 后复测 Phase 03 的 `Abandon` 有/无改动确认及直接关窗基线检测。

## 边界情况与错误恢复

- **工作簿被本地清空 vs 未改动空白**：比较逻辑严格区分“Base 有值 -> Local 清空”（属于值变化，导出的单元格为空白）与“Base 为空 -> Local 仍为空”（无变化，该行若有其它列变化则此格写 `<No changes>`）。
- **导出的新工作簿句柄与 Excel 状态**：`SafeExportWriter` 生成导出 `.xlsx` 后必须立即保存并关闭，绝不将其误设为工具工作簿上下文，也不触发工具 `.xlsm` 的保存状态改变。
- **占位符前提**：业务前提已规定 `<No changes>` 与 `<No conflicts>` 不作为合法业务编辑值；导出模块不在运行期扫描或阻止该文本，只在导出文档与测试中验证区分语义。

## 风险与未决问题

- **逐字符字体（`Characters(i, 1).Font`）性能与空串边界**：Excel COM 逐字符读取大区域可能较慢，且空单元格、纯换行或超长文本的 `Characters` 属性行为存在边界差异；需先仅针对“字符串确实不相等或整格字体呈现混合/Null 属性”的单元格进行细粒度字符字体读取优化，并做完整回归验证。
- **Downloads 目录重定向（OneDrive/同步盘）**：企业 Windows 环境中 `Downloads` 可能被同步客户端占用，因此 `SafeExportWriter` 的备份/替换与故障注入测试须覆盖目标短暂锁定情形。

## 验收标准

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-04-*` 测试用例 100% 编写并通过结果断言（含 Excel COM 逐字符字体/填充集成用例与临时文件故障注入用例）。
2. `View Changes` 输出格式、命名、空白与 `<No changes>` 语义完全符合 `ACCESS-USER-FLOW.md` §6.4/§6.5。
3. 所有本地验证及导出测试在硬超时下完成并确认测试 Excel 进程干净退出。
