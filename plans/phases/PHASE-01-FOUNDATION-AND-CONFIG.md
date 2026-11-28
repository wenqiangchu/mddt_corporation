# Phase 01：可复用基础与构建/测试骨架

## 阶段状态

Complete（BC-01-01 ~ BC-01-16 全部 16 项自动化构建与 Excel/VBA 测试真实运行通过）


## 阶段目的与背景

从零搭建 Access-backed MDDT 协作工具的 VBA 工程构建链路与跨能力稳定基础，确保所有产品源码能够按职责目录自动注入、导出、打包并在目标 Excel 宿主中以硬超时方式自动化测试。同时交付不依赖 Access/Remote Excel 的基础能力：统一结果/错误表达、配置读取与路径校验、Windows 身份与 UTC 时间/Token 工具，以及严格绑定 `ThisWorkbook` 的工具工作簿上下文。

将本阶段独立前置的原因是：配置语法（UTF-8/BOM、trim、判重、严格拒绝）、错误诊断分类、UTC 时间防溢出以及禁用 `ActiveWorkbook`/`Application.StatusBar` 约束贯穿后续所有工作流。先固化这些基础接口与自动化测试替身，可防止后续阶段各自复制解析或时间/路径逻辑。

## 实现方式

1. **构建与自动化测试宿主 (`src/build/`, `test/`)**：
   - 编写 PowerShell 构建与测试驱动脚本，从 `src/vba/`（及后续 `ExcelHost/`）装配 `.xlsm` 测试工作簿并注入标准模块/类模块；每次运行设置硬超时，结束前强制核验 `EXCEL.EXE` 进程退出。
   - 建立轻量级测试断言库与运行器，输出结构化通过/失败计数与详细断言位置，不隐藏错误。
2. **统一结果与错误模型 (`Foundation/`)**：
   - 设计 `AppResult` / `AppError` 封装可预期失败与未预期 COM 异常，区分 `Ok`、`ValidationError`、`AccessDeniedOrMissing`、`ConflictOrBusy`、`UnknownOutcome` 等类别；业务流不直接裸抛 `Err.Raise` 导致状态丢失，而是显式传递可向用户展示的可确认原因。
3. **身份、时间与 Token (`Foundation/`)**：
   - `UserIdentity` 获取当前 Windows 登录用户名（不记录 Domain），提供大小写不敏感比较。
   - `UtcClock` 通过 `ITimeProvider` 隔离系统时钟（便于测试注入时间点及宽限期边界），提供 UTC ISO 8601 格式化/解析与带溢出检测的分钟加法（为 Phase 02/06 的 `EffectiveExpiryAt` 与 StructureLock 到期计算提供基础）。
   - `TokenGenerator` 生成唯一会话/Gate 凭据（GUID/随机串），严禁将 Excel PID 用作 Token。
4. **工具工作簿上下文边界 (`Foundation/`, `ExcelHost/`)**：
   - `WorkbookContext` 显式持有当前工具工作簿 `ThisWorkbook` 引用，严禁任何流程通过无限定 `ActiveWorkbook`/`ActiveSheet` 推导会话归属，严禁写入 `Application.StatusBar`。
   - 在 `ThisWorkbook` 宿主打开事件骨架中落实 `ThisWorkbook.EnableAutoRecover = False`，且不修改全局 `Application.AutoRecover.Enabled`。
5. **配置解析与路径校验 (`Configuration/`)**：
   - 通过 `ITextReader` 接口隔离文件读取（生产实现使用 UTF-8 字节流/ADODB.Stream 支持带或不带 BOM，测试使用内存 Fake）。
   - `ConfigParser` 读取 `%LOCALAPPDATA%\MDDTLock\config.ini`：按首个 `=` 拆分非空行，去除键值两端 ASCII 空格与 Tab；`Version` 键名不区分大小写且必须恰好出现一次、值为 `2`；至少一条非空 `WorkbookPath`；拒绝注释、未知键、空路径、相对路径、目录路径及区分大小写的字面重复路径；按文件原顺序保留路径列表；区分路径类别（UNC `\\server\share\...`、盘符映射路径、受控测试本机路径），不将 UNC 与映射盘推导为别名；配置缺失或非法时绝不自动创建或改写文件。

## 涉及模块/函数

| 模块/函数 | 职责 | 输入/输出与依赖 |
|---|---|---|
| `src/build/Build-ToolWorkbook.ps1` | 将 `src/vba/` 与 `ExcelHost` 源文件装配为 `.xlsm` 测试/交付工作簿 | 输入：源码目录、输出路径；依赖：Excel COM（构建时） |
| `test/Run-VbaTests.ps1` | 自动运行指定 VBA 测试套件、强制硬超时并核验 Excel 进程退出 | 输入：测试工作簿与套件名；输出：退出码与结构化报告 |
| `src/vba/Foundation/AppResult.cls` | 统一结果对象（成功状态、错误类别、可确认原因、附加负载） | 无外部状态依赖 |
| `src/vba/Foundation/UserIdentity.bas` | 获取当前 Windows `Username` 与大小写不敏感匹配 | 输入：Windows 环境/测试替身；输出：用户名字符串 |
| `src/vba/Foundation/UtcClock.bas` & `ITimeProvider.cls` | 获取 UTC 时间、ISO 8601 序列化/反序列化、防溢出分钟偏移计算 | 输入：时间替身与分钟数；输出：`AppResult`（含溢出失败） |
| `src/vba/Foundation/TokenGenerator.bas` | 生成列锁 `Token` 与 `GateToken`（非 PID） | 输入：无；输出：唯一凭据字符串 |
| `src/vba/Foundation/WorkbookContext.cls` | 绑定具体 Tool Workbook 实例、`Base`/`Local` 引用与宿主约束 | 输入：目标 `Workbook`；禁止使用 `ActiveWorkbook` |
| `src/vba/ExcelHost/ThisWorkbook.cls` | 工作簿打开时关闭自身 `EnableAutoRecover`（不改全局）并初始化上下文骨架 | 宿主文档模块，由构建脚本注入 |
| `src/vba/Configuration/ITextReader.cls` & `Utf8FileReader.cls` | 读取 UTF-8（含/不含 BOM）文本文件并区分缺失/权限/编码异常 | 输入：文件路径；输出：`AppResult`（文本内容或不可读原因） |
| `src/vba/Configuration/ConfigService.cls` | 解析与校验 `%LOCALAPPDATA%\MDDTLock\config.ini`，校验 UNC/盘符路径与目标可达性检查端口 | 输入：`ITextReader`、文件存在性/目录检查端口；输出：`AppResult`（配置条目列表） |

## 功能范围与不做事项

### 范围
- 构建/注入/超时测试脚手架与 VBA 单元断言框架。
- `AppResult` 错误分级、Windows `Username`、UTC 时间解析/防溢出计算、Token 生成、Tool Workbook 上下文与自身 `EnableAutoRecover = False` 设置。
- `config.ini` 完整语法/编码/空白/重复键/字面路径判重/路径类型校验及诊断错误。

### 不做
- 任何 Access `.accdb` 连接、DAO 引用调用、schema 校验或事务（Phase 02）。
- 任何 Remote MDDT 工作簿读取、Picker 窗体、Ribbon UI、Session 锁逻辑（Phase 03+）。
- 任何 ChangeSet 比较、导出或 Submit（Phase 04/05）。

## 测试方案

- **BC-01-15 回归补充**：构建时将普通 VBA 模块的 LF、CRLF 或混合换行统一为 CRLF 后再导入 VBE，不改写源文件；分别验证 LF 与 CRLF 输入的模块名称、代码体和可执行结果一致。生成 `.xlsm` 本身不计为编译或测试通过。

映射至 `test/BRANCH-COVERAGE.md` 中 `BC-01-*`：
- **配置解析全分支 (`BC-01-01` ~ `BC-01-12`)**：
  - UTF-8 无 BOM 与带 UTF-8 BOM、空行、键名大小写混合（`version=2`、`WORKBOOKPATH=`）、键值前后 ASCII 空格与 Tab 去除。
  - 文件缺失、不可读/权限错误、无内容、含 `#`/`;` 注释行、缺少 `=`、未知键、`Version` 缺失 / 非 `2` / 出现多次。
  - 无 `WorkbookPath`、空 `WorkbookPath`、相对路径、路径实际指向目录、字面重复路径（区分大小写判重：同字面拒绝，仅大小写不同或 UNC 与盘符共存时按配置规则保留原顺序）。
  - 所有失败场景必须断言“未创建新 `config.ini` 且原文件未被改写”。
- **路径与时间/身份基础分支 (`BC-01-13` ~ `BC-01-18`)**：
  - UNC 路径、映射盘符路径、受控测试本机路径分类；目标文件缺失/不可达/无权限诊断。
  - `UserIdentity` 大小写不敏感匹配与空值拒绝；`UtcClock` ISO 8601 解析合法/非法字符串、正整数分钟溢出拒绝、`TokenGenerator` 连续生成不重复且不等于当前 PID。
  - `WorkbookContext` / `ThisWorkbook` 验证：打开工具工作簿时 `ThisWorkbook.EnableAutoRecover = False`，且全局 `Application.AutoRecover.Enabled` 保持原有值；同进程两个工具工作簿拥有独立上下文。
- **构建与宿主验证**：
  - 运行 `Build-ToolWorkbook.ps1` 与 `Run-VbaTests.ps1`（硬超时），断言所有用例通过且测试后进程中无残留测试 `EXCEL.EXE`。

## 边界情况与错误恢复

- **配置文件损坏或缺失**：返回可读失败原因并停留在空闲态，绝不回退默认路径或自动生成模板配置。
- **UTC 时间计算溢出**：在构造到期时间或解析腐败时间戳时，捕获数值溢出或非法 ISO 字符串并返回明确的错误结果（供 Phase 02/06 安全拒绝），不生成非法日期写入后续流程。
- **测试构建中断**：PowerShell 测试脚本使用 `try/finally` 确保关闭测试工作簿并在超时时终止孤立测试进程、清理临时测试目录，不污染用户真实 `%LOCALAPPDATA%\MDDTLock\`。

## 风险与未决问题

- **编码兼容风险**：不同 Windows 区域设置下 VBA 原生文件 I/O 易出现 UTF-8 乱码或吞掉 BOM，须统一采用字节流/UTF-8 解码并用含非 ASCII 字符与带/无 BOM 的测试夹具验证。
- **VBE 工程访问信任**：自动化构建 `.xlsm` 需要当前用户 Excel 启用“信任对 VBA 工程对象模型的访问”；若构建机未开启，构建脚本须给出明确前置报错而非静默生成空工作簿。

## 验收标准

1. `test/BRANCH-COVERAGE.md` 中所有 `BC-01-*` 条目均具备自动化测试及结果断言，且全部运行通过。
2. 构建脚本可从空白/模板状态可重复产出测试 `.xlsm`，并在硬超时保护下完整运行测试且无进程残留。
3. 未引入第三方未批准运行依赖，未引用旧仓库路径，且所有基础模块不依赖未实现的 Access/UI 状态。
