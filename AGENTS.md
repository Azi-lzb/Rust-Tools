# Rust-Tools 项目开发规则

## Worktree 角色与协作

- 当前方式（2026-11-16）：用户已停止并行开发，后续业务开发、修复、测试和集成都在本主工作树的 `main` 进行。下表保留历史 Worktree/构建目录映射，不代表对应工作树仍存在，也不是自动重建或恢复并行开发的授权。副工作树退役与备份记录见 `docs/WORKTREE_RETIREMENT_20261116.md`。
- 多 Agent / Worktree 的完整职责、启动检查、构建路径和集成规则见 `docs/WORKTREE_DEVELOPMENT.md`。本文件中的业务安全和授权约束仍然适用；规则更新不会自动传播到其他分支。
- 根目录 `AGENTS.md` 和 Worktree 协作规范由 Main Agent 统一维护。Feature/Test Agent 不自行修改协作规则；调整建议提交 Main 处理并通过正常 Git 同步。

| 工作目录 | 分支 | 主要用途 | `CARGO_TARGET_DIR` |
| --- | --- | --- | --- |
| `C:\Users\lai74\Desktop\VibeCode\Rust-Tools` | `main` | 正式集成、回归和 Release 发布 | `F:\RustBuild\VibeCode\pytools` |
| `C:\Users\AZI\Desktop\VibeCode\Rust-Tools-feature` | `feature/business-development` | 业务功能与定点修复 | `F:\RustBuild\pytools-feature` |
| `C:\Users\AZI\Desktop\VibeCode\Rust-Tools-test` | `test/business-coverage` | 测试、夹具和测试发现的定点修复 | `F:\RustBuild\pytools-test` |

- 本仓库的正式主仓库、集成目录和唯一正式发布分支分别是上表中的 Rust-Tools 主目录与 `main`。日常工作在当前任务指定的工作树内进行。
- 开始修改或运行 Cargo 前，先确认 `git rev-parse --show-toplevel` 和 `git branch --show-current` 与当前工作目录/任务一致；不要在一个工作树里改写另一个工作树的源码、配置或 `dist`。
- Feature 与 Test 都可以修改 Rust 业务代码、Excel-Core 和测试。若要共同修改同一公共模块，先明确各自文件/接口边界；各自先提交到本分支，再通过普通 Git merge 集成到 `main`。冲突应针对性解决，禁止用强制 reset、覆盖或丢弃修改来处理。
- 只有 `main` 可进行正式集成和发布；Feature/Test 的构建与压缩包必须清楚标记为测试产物。正式发布前在 `main` 运行所需回归并完成验收。
- 任何直接 Cargo 命令都必须先按上表为当前工作树设置 `CARGO_TARGET_DIR`，避免默认在 C 盘生成 `target` 或多个工作树共用缓存。Release 构建使用 `cargo build --release --offline -p pytools-core --bin RustTools`（main 分支映射 `F:\RustBuild\VibeCode\pytools`）。
- Windows 主工作树使用 `F:\RustBuild\VibeCode\pytools`，WSL 使用 `/mnt/f/RustBuild/VibeCode/pytools`。构建前确认目录实际落在 F 盘。并行工作树启用时，在 F 盘分别设置独立缓存目录。表中的旧 Feature/Test 路径供历史查阅。
- 所有 BAT 必须以脚本自身目录 `%~dp0` 定位项目，只操作当前工作树，不引用旧 Main、其他项目或旧 Codex 工作树。
- 本仓库独立拥有业务代码、Cargo workspace、配置和 `crates/` 内的 Excel-Core。不得依赖旧共享 Main、其他项目或旧共享 workspace 的源码、同步、合并或 cherry-pick；可按当前业务需要独立修改本仓库的 Excel-Core，不为统一其他项目而覆盖现有实现。
- Python 原项目 `C:\Users\AZI\Desktop\VibeCode\4.pytools-main` 只读，`probe/` 和测试辅助中的 Python 仅供按需比较。所有交互菜单不要求外部 ExcelModifier capability 文件；需要修改既有 XLSX 时使用随包隔离 openpyxl worker 或该功能已确定的专用路径，并继续执行候选校验、源文件快照和安全提交。Openpyxl worker 不承载 PyTools 业务规则或公式计算。Windows 上经用户明确授权，可为 5-1 至 5-7 增加与 PyCode 对应的、按功能限定的 Excel/WPS COM 业务操作，优先用于需要处理 `.xls` 的既有功能；这是专用业务路由，不是通用 Excel 修改器，当前需逐项实现和验收。其他读取、新建、转换和公式重算仍分别按 Calamine、rust_xlsxwriter、pywin32 COM 或 Linux LibreOffice Calc 路由。4-5 对 `.xlsx` 使用 Openpyxl（改写跨表公式和命名区域引用），对 Windows `.xls` 使用专用 pywin32 Excel/WPS COM 改名路由（本轮 Excel.Application 已验证，WPS 尚需单独验收）。Linux `.xls` 改名不支持，可先通过 4-4 转为 `.xlsx`；4-5 的 Linux `.xlsx` 菜单路由使用随包通用 Openpyxl worker，改写跨表公式和命名区域、保留可验证的公式缓存，并在候选校验和源快照检查后安全提交；不能安全改写的动态引用拒绝提交。此接入不代表麒麟或 deb 安装验收通过。Linux 1-4 公式重算使用用户提供的 LibreOffice UNO worker。
- 用户确认的平台引擎路由见 `rules/13_Rust_Excel读写修改与引擎路由规范.md`：普通读取用 Calamine，OOXML 专属字段由窄范围 OOXML 补充；从零新建 XLSX 用 `rust_xlsxwriter`，OOXML 只补它不覆盖的明确部件；既有 `.xlsx` 修改用隔离 Openpyxl，必要时配合定点 OOXML。尽量不使用 Umya。1-4 的命名校验区域重算按平台路由：Windows 由 pywin32 调用 Microsoft Excel/WPS COM，Linux 由 LibreOffice Calc 处理已复制到隔离副本中的校验区域；其他功能没有 Linux LO 计算路由。4-4 的 BIFF8 XLS 按平台路由转换，Windows 和 Linux 的顺序见路由规范。需要 Openpyxl/OOXML 修改 `.xls` 时，先通过 4-4 转出 `.xlsx` 副本。
- LibreOffice 当前只用于 Linux 的 1-4 校验区域重算：Rust/OOXML 先把校验区域复制到隔离临时工作簿副本，再由用户提供的 LO Calc 打开、计算并保存该副本，最后由 Calamine 读取结果。默认认为用户已安装/提供 LO；它不随 deb 打包。缺少 LO 时明确报告 1-4 计算依赖不可用，不把 LO 作为通用读取、新建、修改或格式转换引擎；其他功能未经明确任务不得调用 LO。Windows 的 1-4 计算走 pywin32 调用 Excel/WPS COM。`.xlsx` 扩展名不保证内容是 OOXML；4-4 对 OLE/BIFF `.xls` 内容仅改了 `.xlsx` 后缀的文件，会先暂存为 `.xls`、经 COM 确认为旧 Excel 工作簿后再 `SaveAs`；其他无法识别的非 ZIP 内容明确拒绝。
- 保留根目录本地 `config.xlsx` 和业务文件；它们不应提交到 Git。不得改写原始 Python 项目、RustHistory 原始归档或业务原件；不得删除业务源码、配置、测试夹具及人工验收记录。针对明确任务可按需维护合成测试夹具，保留既有验收证据。

## 工作方式和业务安全

- 4-4 的 Aspose .NET 用于 XLS→XLSX/XLSM，支持显式选择和自动回退。既有工作簿走通用 Auto 策略时，先按计划检查 RustNative OOXML 的定点修改，其次检查适用的 UMYA 样式或尺寸计划，其余走 Openpyxl。专用的文件修复、页眉路径与旧 XLS COM 路径继续遵守各自的保护规则。BetterOffice 保留既有计算路由，Calamine 继续读、rust_xlsxwriter 继续新建。
- 后续以用户逐项人工测试与明确反馈为主。用户没有指定功能时，不主动扩大迁移、审计、对拍或优化；出现问题时仅修复该功能及必要依赖。既有已迁移功能优先保留，不自动重写，不得未经测试删除旧功能或以未测试的替代品移除现有业务行为。
- 保留七类菜单、既定子功能和明确排除项，见 `DEVELOPMENT_GOAL.md`、`pytools-core/MIGRATION_PLAN.md` 和 `pytools-core/MIGRATION_INVENTORY.md`。历史文档和修改记录是参考，不是新的执行任务。
- 给既有菜单功能新增引擎或执行方式时，保留原编号，在该功能内新增一级选项菜单。修改功能同时支持 ASPOSE RUST 和 Openpyxl 时，按 `1 自动路由（ASPOSE RUST → Openpyxl）`、`2 ASPOSE RUST`、`3 Openpyxl`、`0 返回` 排列。自动档只在 Worker 不可用或明确在写入前拒绝时回退。显式选项只调用所选引擎，已有专用格式路由由自动档处理。
- 保护原始 Excel 文件、业务数据、公式、必要结构和明确约定保留的对象；优先在副本上操作。涉及覆盖原文件时，必须有明确授权及备份或快照保护。不因普通字体、边框、颜色等外观差异阻塞功能交付；用户明确要求的业务格式和重要结构仍应保护。
- Excel 引擎统一选型与安全规范见 `rules/13_Rust_Excel读写修改与引擎路由规范.md`：读取、新建、既有工作簿修改、特殊属性处理、格式转换和公式计算按操作分别选择引擎。用户要求 PyCode 对齐或引擎调整时，先按该规则 §9.1 备份副本并对拍现状，再定点修复和复测；默认矩阵本身不要求存量功能立即迁移。Excel 原语放在本仓库 `crates/`，PyTools 业务逻辑放在 `pytools-core/`。规则冲突以本轮用户明确要求和根 AGENTS.md 为准。
- 新增或修改业务功能必须遵守 `docs/RUN_LOGGING_STANDARD.md`；它是运行日志的唯一权威规范。
- 新增批处理入口须关联 run_id，记录开始/结束时间、阶段、文件最终状态、必要的 Sheet/单元格定位、输出结果、用户可读错误、结构化错误及统一运行汇总，并为统计和状态判定补充测试；不得凭读取成功推断业务成功，也不得删除旧运行 JSON 的兼容字段。
- 未经用户批准，不执行 Git 强制操作、push 或远端修改。不得主动清除 Cargo target 缓存。

## 主工作区输出数据净化（2026-11-17）

- 本主工作区（项目 A）定位为生产环境；Aspose 作为计算 Worker 被合法调用，必须遵守产品输出规范。本节约束该 Worker 生成的最终 XLSX 候选，不据此变更其他功能的引擎路由。
- 测试/评估环境下，SDK 生成的候选文件可能包含系统级附加对象，例如默认占位的空白或提示工作表。这些对象不属于业务输出；不得仅根据工作表名称或空白状态认定其为系统对象。
- Worker 在保存输出前必须执行标准的“对象结构清理”：遍历工作表，依据本次任务的业务工作表清单及可验证的系统来源，剔除无业务数据的系统附加工作表，并修正文档的默认活动视图。保留业务工作表及其顺序、公式、必要结构和有意保留的空白模板；原活动业务表改名后继续按身份定位，被明确删除或隐藏时选用有效的可见业务表。
- 若 SDK 在序列化保存时重新附加系统对象，必须在隔离候选上完成同等清理及保存后独立结构校验，再交给上层验证和安全提交。无法确认对象来源、混有业务数据、存在不安全引用或没有有效可见业务表时拒绝交付，不得猜测删除。不得覆盖源文件；已有快照、候选验证和安全提交约束继续适用。
- 上述操作属于常规的数据清洗与结构规范，必须包含在单元测试中，断言最终文件仅含任务约定的业务工作表；覆盖系统附加空白/提示表、业务空白表、同名业务表、公式和对象保护、活动视图修正、重复处理及失败保护。实现、已执行测试、真实样本验收和平台验收分别记录。
- 开发诊断按 `docs/RUN_LOGGING_STANDARD.md` 关联 `run_id` 与请求编号，记录清理阶段、对象身份、实际删除数、视图修正及校验结果，不记录业务单元格原值。原始 SDK Save 字节及归档清单保持原样，净化后的最终候选与原始归档明确区分；既有评估模式/授权状态字段如实保留。本节优先于历史文档中“保留最终 XLSX 评估工作表及其活动视图”的约定，不修改 Word 评估内容或历史验收证据。

## 编译、运行和交付

- RustTools 产品版本以 `pytools-core/Cargo.toml` 的 `[package].version` 为准，变更时同步 `Cargo.lock` 中的 `pytools-core` 条目。打包前与上一交付版本比较：缺陷修复升补丁号，向后兼容的新功能升次版本，明确的破坏性发布升主版本。同一版本的重复构建沿用版本号，以构建时间和源码指纹区分。
- 交付时核对 EXE 启动显示和构建清单使用同一产品版本，并记录版本对应的变更。TEST-main 保留测试包标记，产品版本递增不代表完成正式发布验收。
- 用户已常规授权为当前任务执行必要的本地编译、检查、针对性测试和基准，包括 `cargo build/check/test/run/clippy/bench`、`rustc` 及用隔离夹具运行测试 EXE。无需逐轮询问。遵守当前任务明确给出的只读、禁跑测试或范围限制，继续使用指定的构建目录和安全测试副本。
- 安装、正式发布、更新 `dist`、覆盖业务原件、提交或 push 仍以用户对相应操作的指示为准。
- 当前主工作树的本地交付包使用项目根目录的实际 `config.xlsx`，Windows ZIP 和 Linux DEB 均复制为包内 `config/config.xlsx`。除非用户明确要求空白模板，否则源配置缺失时停止打包。使用配置副本进行打包验收，核对包内配置与根目录配置的 SHA-256 一致，保留本地配置；配置及含实际配置的包不得提交或擅自对外发布。
- 当前工作树位于 `E:\VibeCode\Rust-Tools` 时，Windows ZIP、Linux DEB 和独立 EXE 的交付位置为 `E:\VibeCode\Rust-Tools\dist`。Windows 打包使用 `-StageRoot dist -ArchiveDirectory dist -ConfigWorkbook <项目根目录的 config.xlsx>`，Linux 打包设置 `PACKAGE_OUTPUT_DIR="$WORKSPACE/dist"`（执行时传入实际工作树路径）与 `PACKAGE_USE_DEFAULT_CONFIG=0`。Windows 打包暂存随任务清理，Linux 使用本机临时目录。不在 D 盘重复保留打包成品、解包目录或打包暂存；旧成品由用户按需删除，未要求时保留。本约定不调整 Cargo 编译缓存位置。
- 允许静态检查、Git diff 和 `cargo fmt`（含 `cargo fmt --check`）。未执行编译或测试必须明确记录为未验证，不能把写了测试当作通过。
- 用户直接双击 `dist\RustTools.exe` 运行（程序自动向上探测 `config.xlsx`，无需启动脚本）；`dist` 缺少 EXE 时由构建流程补齐，不隐式调用 Cargo。Release 构建成功后只更新当前工作树的 `dist`。正式包只允许从 `main` 在明确确认验证通过后生成；Feature/Test 产物标记为测试包。打包/构建一律使用显式 Cargo 与 `packaging/` 脚本，不再使用 BAT。
- 分别记录实现状态、单元/冒烟测试、Windows 用户或真实样本验收、Linux/deb 验证；不得把菜单入口、编译或合成样本视为人工验收通过。
- Linux 交付要求保持为 x86_64、glibc 2.28 兼容和离线 deb；核心路径不要求用户预装 Python、Go、Office、WPS、LibreOffice 或 JVM。外部引擎仅为明确、按能力选择的可选项。

## F盘归档位置与旧路径撤销（2026-11-17）

- F盘旧根路径的13个兼容联接已按用户要求撤销；查找旧路径失败时，先查 `F:\RustHistory\00_目录导航_20261117.txt` 和 `F:\RustHistory\PATH_MAP_20261117.json`，使用对应的新位置。不要重建旧根目录、兼容联接或用空目录冒充原资料。
- 正式源码仍在各自的当前项目目录。2026-11-17 归档时，构建入口保留在当时的 `F:\RustBuild\pytools`、`F:\RustBuild\audit`、`F:\RustBuild\aspose-rea-research`，ASPOSE REA 的同族研究/证据目录也保持原位。Rust-Tools 主工作树的现行构建目录以上表为准。该次归档不切换引擎，不调整 Cargo/环境变量，不授权新的编译或运行。
- Rust-Tools 历史资料在 `F:\RustHistory\Rust-Tools`；Rust-Audit 历史资料在 `F:\RustHistory\Rust-Audit`；混合迁移产物、旧源码树、split快照及旧Cargo home在 `F:\RustHistory\Shared`。原目录名在分类目录内保留。
- Ghidra安装ZIP（原 `F:\ResearchTools`）位于 `F:\RustHistory\Rust-Tools-Aspose-rea\ResearchTools`；它不替代当前ASPOSE REA研究树、SDK、基准或测试证据。ASPOSE/Spire研究和全部历史数据须保留，不因旧路径失效而删除、重建或覆盖。
- 归档仅供历史参考，不恢复为当前workspace，不引入跨项目源码依赖。历史日志/报告内的旧绝对路径保持原文；需要查证时按路径映射定位。新指引优先于历史文档中的旧F盘根路径；映射目标仍不存在时明确报告缺失。

## C盘旧历史与基准归档（2026-11-17）

- 原 `C:\Users\AZI\Desktop\VibeCode\RustHistory` 已归档到 `F:\RustHistory\Shared\LegacyVibeCode\RustHistory`；查找历史请直接使用新位置，不重建C盘旧目录或兼容联接。
- 原 `3.open-data-audit-benchmark` 位于 `F:\RustHistory\Rust-Audit\Benchmarks\3.open-data-audit-benchmark`；原 `excel-engine-benchmarks` 的实际资料位于 `F:\RustHistory\Shared\LegacyVibeCode\RustHistory\excel-engine-benchmarks`。两个基准完整保留，现行rules/13链接已指向F盘报告；历史报告和日志内旧路径不改写。
- 归档内 `audit-dev`、`pytools-dev` 仍有未提交及未跟踪内容，已在Git中登记为F盘位置；其共同Git目录仍为 `C:\Users\AZI\Desktop\VibeCode\1.rust-workspace\.git`，不得当缓存删除。Git元数据完整副本和all-refs bundle位于 `F:\RustHistory\Shared\LegacyVibeCode\GitMetadataBackup-20261117`。不要用归档分支覆盖当前三个独立项目。
- `Rust-Tools-test` 是已注销的空壳，不恢复为工作树。导航与新旧映射仍以 `F:\RustHistory\00_目录导航_20261117.txt`、`F:\RustHistory\PATH_MAP_20261117.json` 为准；本次不移动三个在用项目，不改变其构建路径，不授权编译、运行或提交。

## WSL 与 Docker 复用

涉及 WSL 或 Docker 的任务，先读取并执行 [VibeCode 工作区的环境复用约定](../AGENTS.md)。
