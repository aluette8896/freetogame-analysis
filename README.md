# FreeToGame 海外免费游戏数据采集与分析工具

一个可重复运行的数据采集、清洗、SQLite 入库、统计分析与 Excel 汇报工具。数据取自 [FreeToGame.com](https://www.freetogame.com/) 的公开 JSON API，按其 [API 文档](https://www.freetogame.com/api-doc) 建议控制请求频率并保留来源署名。

> **研究边界（请先阅读）**：FreeToGame 是免费游戏目录，包含大量成熟 F2P／MMORPG 产品，**不是独立游戏专属数据库**。本项目描述的是该站点当前上架样本（快照日期 2026-12-23，北京时间），不能外推为“全部海外独立游戏市场”。发行年份统计是当前仍被收录游戏的回溯分布，不是完整历史发行库，存在覆盖偏差与幸存者偏差。

## 项目预览

![五年内各类型游戏发行趋势](preview/03_genre_trend.png)

[类型分布](preview/01_genre_counts.png) · [硬件分层](preview/05_hardware_tiers.png) · [抽样核验流程](人工抽样核验流程.md)

这是一个使用 AI 编程工具辅助开发的个人项目。采集时保留接口原文，清洗时保留标准化字段，导出后通过数据库与工作簿对账检查结果。以详情请求失败为例，目录记录仍计入类型统计，缺失配置单独标记，避免将未知配置当作低配置。

仓库提供源码、测试及汇总图。下文的数据库、工作簿和原始数据均为本地生成物。首次运行前安装依赖，执行 `python main.py update` 生成数据，再执行 `python make_qa_sample.py` 生成核验底稿。空目录下部分集成测试会跳过。实际结果随数据源更新。

## 一、本快照的核心结果

- 当前上架 **419 款**；成功取得详情 **406 款**，13 款详情接口持续 HTTP 500（保留目录字段并登记异常）；有效截图 1,314 张，异常/缺失记录 145 条。
- **Q1 游戏类型最多**：MMORPG 159 款（37.9%）、Shooter 105 款（25.1%）、Strategy 51 款（12.2%）；前三大占 75.2%。
- **Q2 开发商最多**：按保守的“开发商品牌归并”口径，NCSoft 与 Plarium 各 7 款并列第一，NetEase 6 款；Daybreak Games、R2 Games、Valve、Wargaming 各 5 款。若完全不合并品牌别名，仅按原始名称计数，NCSoft 与 Valve 各 5 款并列第一。
- **Q3 最近五年变化（2022–2026）**：目录内共 113 款；年度总量 20、20、27、27、19 款（2026 为截至 12 月 23 日的年内数据，不宜与完整年度直接比较）。五年累计 Shooter 33 款、MMORPG 29 款、Card Game 9 款；RPG 由 2022 年 0 款升至 2026 年年内 4 款；Card Game 由 3 款降至 0 款。
- **Q4 低配置适配初筛**：357 款 PC 游戏（含双平台）中，123 款为“低配优先”（五项最低规格齐全、内存 ≤4GB 且存储 ≤5GB），76 款为“低配可考虑”（规格齐全、内存 ≤8GB 且存储 ≤10GB），合计 199 款候选；优先代表有 Tibia（128MB 内存／100MB 存储）、Ragnarok Online（128MB／2GB）、GetAmped 2（256MB／1GB）、Priston Tale（256MB／1GB）等，完整 199 款见 Excel 的「低配游戏清单」。另有 8 款规格文本待核实、47 款硬件信息不足，未纳入自动推荐。

以上数字均会在重新运行后自动更新；本段是 2026-12-23 快照的读数。

## 二、交付文件

| 文件 | 用途 |
|---|---|
| `output/freetogame_research.xlsx` | **给研究同事的 Excel**：研究摘要、7 张图看板、清洗后游戏主表、类型/开发商/趋势/硬件分析、199 款低配清单、原始数据、异常清单、口径说明等 14 个工作表；含 7 张高分辨率图和 4 个可编辑 Excel 原生图表。 |
| `data/freetogame.db` | **SQLite 数据库**：当前原始表、历次快照、采集批次、清洗表、异常表、全部分析结果。后续可按任意口径查询复用。 |
| `output/freetogame_market_report.html` | 单文件分析报告，图片已内嵌，可直接浏览器打开或发送。 |
| [人工抽样核验流程.md](人工抽样核验流程.md) | 发布前人工抽样核验 SOP：角色分工、30/80/200 档样本量、三层核对、S1/S2/S3 差异定级、通过标准与归档要求。 |
| `output/freetogame_manual_verification.xlsx` | **人工抽样核验工作底稿（空白待填）**：默认 80 款分层随机样本 + 25 条重点风险记录 + 四问独立复算 + 差异台账。 |
| `output/manual_verification_manifest.json` | 抽样清单与哈希：seed=20261223、分层配额、80 个样本 ID、25 条高风险、DB/Excel 哈希。 |
| `output/raw_games.csv` | 原始接口字段的扁平化 CSV（原值，不做单位换算、不合并开发商别名）。 |
| `output/anomalies.csv` | 145 条异常/缺失明细 CSV。 |
| `output/charts/` | 7 张 170dpi PNG，可用于 PPT 或单独汇报。 |
| `data/raw/` | 原始 JSON：`games_list.json` 为目录接口快照包装（含抓取时间/源地址），`details/{id}.json` 为逐游戏详情原始响应。 |
| `data/state.json` | 最近一次采集摘要（成功/失败数、失败 ID、请求数等）。 |

### Excel 工作表导航

| 工作表 | 内容 |
|---|---|
| 研究摘要 | 会议开场可直接使用：KPI、四个问题的直接回答、研究边界与提醒 |
| 图表看板 | 7 张高分辨率图的版式化展示（类型、开发商、趋势折线、热力图、硬件分层、低配类型、内存中位数） |
| 游戏数据 | 一行一款清洗后主表（24 列），含发行日期、开发商标名、最低配置原值/换算值、规格状态、硬件适配分层 |
| 类型统计 | Q1 完整 21 类、占比、累计占比 + 原生可编辑条形图 |
| 开发商统计 | Q2 品牌归并口径完整 329 个品牌 + 原生条形图 |
| 开发商别名 | 品牌归并的全部别名记录、原始名称 Top 12（未归并口径对账） |
| 五年类型趋势 | 重点类型折线图 + 原生可编辑折线图；全部 21 类 × 5 年矩阵、五年合计、首末变化、峰值 |
| 硬件适配总览 | 六类硬件分层数量及判定口径 + 原生条形图 |
| 低配游戏清单 | 199 款候选（优先 123 + 可考虑 76），保留 OS、CPU、内存、显卡、存储原文；按优先、内存、存储排序 |
| 类型硬件对比 | 各类型 PC 游戏数、规格完整数、内存有效样本、均值/中位数、低配候选数 |
| 原始数据 | API 目录/详情字段原值展开，含抓取时间与详情状态 |
| 异常清单 | 每条异常的游戏、字段、问题类型、原值、描述、处理方式 |
| 数据质量与口径 | 快照完整性、字段覆盖率、异常类型分布、完整口径与局限 |
| 截图明细 | 1,314 条截图 URL，可回溯素材 |

图表看板使用 `openpyxl` 原生图表 + PNG 双轨：PNG 保证开会显示一致，原生图可在 Excel 内继续编辑数据系列。所有清洗/分析表均由代码重新生成，Excel 无外部链接依赖。

## 三、安装与运行

环境：Windows，Python 3.9+（本机验证 Python 3.11）；依赖见 `requirements.txt`。

```powershell
cd freetogame-analysis
python -m pip install -r requirements.txt

# 推荐：定期更新。全量刷新详情 -> 清洗 -> 分析 -> 导出 Excel/HTML
python main.py update

# 也可在资源管理器中双击 update.bat（等价于 python main.py update，结束后会暂停显示结果）

# 快速增量：只拉目录，重抓新增/变化/失败项 -> 清洗 -> 分析 -> 导出
python main.py all
```

常用分步命令：

| 命令 | 作用 |
|---|---|
| `python main.py collect` | 仅采集：增量、断点续传、自动重试上次失败项 |
| `python main.py collect --full-refresh` | 忽略缓存，重抓全部详情（约 419 次详情 + 1 次目录；0.5 秒间隔，失败重试；本机上次约 5.5 分钟） |
| `python main.py process` | 仅重建清洗表、异常表、`output/raw_games.csv` |
| `python main.py analyze` | 仅重建 `analysis_*` 表与 `output/charts/*.png`（使用已清洗数据，约 3 秒） |
| `python main.py export` | 仅重建 Excel / 异常 CSV / HTML 报告（约 8 秒） |
| `python main.py status` | 查看最近一次采集摘要、数据库/Excel 路径 |
| `python make_qa_sample.py` | 生成人工核验工作底稿和抽样清单；默认 80 条、seed=20261223；已有文件时拒绝覆盖，可选 `--size 30/200 --output 新文件.xlsx` |
| `python -m unittest discover -s tests -v` | 运行 21 项测试：解析规则、计数对账、数据库完整性、Excel 结构/图表/无错误值、人工底稿抽样与空白校验 |

复用建议：每月或每季度执行一次 `python main.py update` 或双击 `update.bat`；若只需快速发现新上架，可用 `python main.py all`。Windows 任务计划可把程序设为固定周期运行（本工具不主动创建计划任务），例如“每月 1 日 08:00”运行 `python main.py update`，工作目录设为 `freetogame/`。

## 四、采集与数据治理设计

### 4.1 数据源与限速

- 目录：`GET https://www.freetogame.com/api/games`
- 详情（含 `minimum_system_requirements`、`description`、`screenshots`）：`GET https://www.freetogame.com/api/game?id={id}`
- 无需登录/API Key；API 文档建议请求不超过 10 次/秒。本工具串行、全局最小间隔 0.5 秒（≤2 次/秒），每次失败按 1.5^n 秒退避，尊重 `Retry-After`，最多 4 次；其他 4xx 不重试。公开数据请勿高频抓取。
- 全量采集运行（run_id=1）：UTC 2026-12-23 06:17:15 开始，06:22:44 完成；共 459 次 HTTP 请求（目录 1 + 详情 419 + 39 次重试），39 次重试；406 成功，13 持续 500。失败 ID：`5, 91, 117, 210, 249, 316, 421, 433, 434, 439, 572, 640, 641`。站点公开页面亦未展示这些项的规格，未用第三方数据补造。
- 增量幂等性校验（run_id=2）：UTC 06:29:19–06:29:20 只请求目录 1 次；结果新增 0、内容变动 0、待抓详情 0（不重试已知失败），跳过 419 条已有详情；详情仍为 406 条，证明重复运行不会重复写入或重复请求正常详情。可用 `collector.collect(retry_failed=False)` 在维护/测试时复现此校验；默认 CLI 会重试已知失败项。

### 4.2 重复运行、增量、失败恢复与历史

- **幂等**：游戏以 `id` 为主键 upsert；清洗表、分析表每次重建；输出整体覆盖，不产生重复行。
- **增量**：每次运行都拉目录，按目录项 JSON 的 SHA-256 判断新增/变化/消失；新增/变化项重抓详情，未变且已有详情不重复请求；上次失败项自动重试。需要捕获详情页本身更新时用 `update`（全量刷新）。全量刷新中若某条失败且已有旧详情，会保留旧详情并标 stale，下轮继续重试，不会丢掉可用数据。
- **断点续传**：每个详情成功后立即落盘并提交 SQLite；进程中断后重新执行，只补缺失/失败/过期项。
- **下架保留**：不在最新目录中的项标记 `is_active=0, delisted_at`，不计入当前分析但保留原始与历史。
- **保留历史**：`raw_games` 保存每款游戏的当前目录 JSON、当前详情 JSON、哈希、抓取时间、状态、错误；`raw_snapshots` 按 `run_id` 保留每轮目录整体快照与每个成功详情原始 JSON；`collection_runs` 记录每次运行起止、成功/失败数、请求/重试数。重跑不会抹掉以前快照。

### 4.3 SQLite 表结构

数据库：`data/freetogame.db`，SQLite 3（无需单独服务，单文件可复制、可备份）。

| 分组 | 表 | 说明 |
|---|---|---|
| 原始/审计 | `raw_games` | 当前目录/详情原始 JSON、哈希、抓取时间、详情状态、活跃标记 |
| 原始/审计 | `raw_snapshots` | 历次原始响应（kind=catalog/detail + run_id + game_id + JSON）：run1 目录 1 + 详情 406，run2 目录 1，共 408 行 |
| 原始/审计 | `collection_runs` | 每次采集运行的摘要：run_id=1 全量 completed；run_id=2 增量幂等校验 completed（1 次请求、0 重试、跳过 419） |
| 原始/审计 | `meta` | 最近采集/清洗/分析时间、趋势窗口、阈值等 |
| 清洗 | `games` | 当前上架 419 款的一行式主表（原始值 + 解析值 + 派生标） |
| 清洗 | `screenshots` | 1,314 条截图 |
| 清洗 | `anomalies` | 145 条异常/缺失/多值歧义/可疑/脏格式/疑似重复明细 |
| 分析 | `analysis_genre`、`analysis_developer`、`analysis_developer_raw`、`analysis_developer_alias` | Q1/Q2 统计与别名审计 |
| 分析 | `analysis_year`、`analysis_genre_year`、`analysis_trend_summary` | Q3 年度 × 类型长表、趋势汇总（21×5=105 行） |
| 分析 | `analysis_hardware_tiers`、`analysis_hardware_by_genre`、`analysis_fit_low_spec` | Q4 分层、类型对比、199 条候选明细 |
| 分析 | `analysis_answers` | 四个问题的回答与口径（供 Excel/HTML 复用） |

导出前快捷核查 SQL 示例：

```sql
-- 类型最多
SELECT genre, game_count, share_pct FROM analysis_genre ORDER BY game_count DESC LIMIT 10;
-- 近五年的类型 × 年份
SELECT year, genre, game_count FROM analysis_genre_year WHERE game_count > 0 ORDER BY genre, year;
-- 低配优先
SELECT title, genre, min_memory_raw, min_storage_raw, min_processor, min_graphics
FROM analysis_fit_low_spec WHERE hardware_tier='低配优先' ORDER BY min_memory_gb, min_storage_gb;
-- 查看某游戏原始详情（核查）
SELECT detail_json FROM raw_games WHERE id=2;
```

## 五、清洗与分析口径

### 5.1 清洗

- **去重**：以 API `id` 为主键；同名同平台的疑似重复只登记 `anomalies`，不擅自合并不同 ID（本次未发现明确疑似重复）。
- **平台**：`PC (Windows)` → `PC`；`Web Browser` → `Browser`；文本同时含 PC 与 Browser → `PC+Browser`。`platform_type` 与 `is_pc/is_browser` 同步。当前 PC（含双平台）357 款，仅浏览器 62 款。
- **日期**：统一为 ISO `YYYY-MM-DD`，可解析多种格式；空/非法置空并登记；早于 1990 或晚于采集日的日期标记可疑（Tibia 1997 为合理旧日期，不标异常）。
- **开发商**：先清洗空白；逗号拆分联合开发，但 `Cygames, Inc.` 等公司后缀不拆；同一游戏多个参与方分别计入。随后建立保守品牌别名映射（如 `NC=NCSOFT=NCSoft`、`Plarium=Plarium Games=Plarium Global Ltd`、`NetEase=NetEase Games`、`R2Games=R2 Games`）。**不强行合并母子公司**（如 Nexon 与 Neople、Nexon Games 分开列示）。映射的人工别名和原始名称 Top 均在 `analysis_developer_alias` / Excel「开发商别名」可审计；当前 419 款产生 423 个开发商-游戏归属，主口径 329 个品牌；未做品牌合并的 350 个原始名称拼写（保留大小写差异）仅供口径对照。
- **容量解析**：从自由文本提取数字与单位，支持 MB/GB/TB（含 G/M/Megabytes 等）；`MB÷1024`、`TB×1024`，保留 3 位小数。`?`、`probe`、`Not Listed` 等按占位/无效处理。
- **多值/下界/可疑**：如 `512MB for XP or 1GB for Vista` 提取出多个不同数值时，`min_memory_gb` 保守记最大值，但标为“多值歧义”，不参与低配自动分层和类型内存均值。`Higher than 8GB` 识别为严格下界（8 不满足 ≤8GB）。`2 MB RAM` 这类明显异常值标 suspicious，不参与自动分层。原始文本保留在 `min_memory_raw/min_storage_raw` 及原始 JSON 中，可逐条核查。
- **异常**：缺失、占位/非法、多值歧义、可疑、脏格式、疑似重复逐条写入 `anomalies`、`anomalies.csv` 与 Excel「异常清单」；不会删除有问题的游戏。详情接口失败的 13 款只在基础统计保留目录字段，硬件分析按信息不足处理，避免把缺失误当 0。

### 5.2 四个问题

1. **类型数量**：按 `genre` 原标签计数（不合并 RPG/ARPG 等近义标签），占比分母为当前上架 419。
2. **开发商数量**：品牌归并口径为主，联合开发分别计入；另给完全不合并别名的原始名称口径结论。指标是 FreeToGame 当前目录的收录数量，不等于公司全部作品数或市场份额。
3. **最近五年各类型发行变化**：最近 5 个自然年（含快照年）2022–2026；按 `release_date` 年份归入；全部当前上架记录。快照年截至 2026-12-23，仅年内数据；由于这是“当前仍收录”的历史分布，不能解释为全市场当年真实发行量，也不代表因果关系。趋势图为五年累计 Top 6（Shooter、MMORPG、Card Game、Strategy、RPG、MOBA）+ 其他；热力图展示 Top 10；Excel 与数据库保留全部 21 类 × 5 年矩阵及首末变化/峰值。小样本类型波动大，解读宜谨慎。
4. **低配电脑适配**：只面向 PC（含 PC+浏览器），仅依据站点公开的**最低**配置，不是实测。
   - **低配优先**：五项最低规格（OS、处理器、内存、显卡、存储）齐全且非占位符；内存、存储可解析、单一、无异常；最低内存 ≤4GB 且最低存储 ≤5GB。123 款。
   - **低配可考虑**：规格同样完整可靠；未达优先但最低内存 ≤8GB 且最低存储 ≤10GB。76 款。
   - **高于低配**：规格完整但至少一项超过可考虑门槛。103 款。
   - **待核实**：规格项非空但含多值替代或可疑值。8 款。
   - **信息不足**：PC 游戏规格缺失/占位/无法解析。47 款。
   - **非PC游戏**：仅浏览器。62 款。
   - CPU、显卡、操作系统为自由文本，不做主观跑分；199 款清单逐款保留原文供复核。最低配置不等于推荐配置，不能保证同配置实际帧率或新系统兼容性。

### 5.3 当前数据质量读数

- 当前上架 419；详情可用 406；raw_games 当前 419；`raw_snapshots` 408（两次目录 + 406 详情）；`collection_runs` 2；清洗表 `games` 419；截图 1,314；异常 145。
- 异常构成：缺失 92、非法/占位 41、多值歧义 10、可疑 1（Cosmos Invictus 的 `2 MB RAM`）、格式脏数据 1（类型多余空白）；共 145 条（同一游戏可多条，不等于 145 款有问题）。
- 最低规格覆盖率：OS 342/419（81.6%）、处理器 336（80.2%）、内存数值 339（80.9%）、显卡 330（78.8%）、存储数值 329（78.5%）。全部缺失/异常明细在 Excel「异常清单」。

## 六、二次开发提示

- 代码模块：`config.py`（地址/限速/阈值/路径）、`normalizers.py`（解析与别名）、`collector.py`（采集/重试/历史）、`processor.py`（清洗）、`analyzer.py`（统计/图表）、`exporter.py`（Excel/HTML）、`main.py`（CLI）。
- 修改阈值：改 `config.py` 的 `LOW_SPEC_RAM_GB`、`LOW_SPEC_STORAGE_GB`、`RELAXED_RAM_GB`、`RELAXED_STORAGE_GB` 后，需依次运行 `python main.py process` → `analyze` → `export`（硬件的 `hardware_tier` 在清洗阶段按阈值计算）。仅改趋势窗口/展示类型数 `TREND_YEARS`、`TREND_TOP_N` 时，直接运行 `analyze` → `export` 即可。
- 修改开发商别名：改 `normalizers.py` 的 `DEVELOPER_BRAND_ALIASES`，依次 `process` -> `analyze` -> `export`。如果只是补充别名，可不重采集。
- 新网站字段或结构调整：先检查 `raw_games.list_json/detail_json`、更新 `processor.py` 取字段逻辑，保留原始表不动。
- Excel 是自包含的：无外部公式、无宏、无外链；原生图表可继续编辑。大型原始表用自动筛选和冻结窗格，便于核查。

## 七、已知限制

- 免费游戏目录不等于独立游戏市场；站点收录范围与运营策略会随时间变化，结论具有时点性。
- 13 款详情 API 持续 500 是源站端问题；缺失全文、规格、截图已保留并标记，不用外部数据填充。
- 站点最低要求为自由文本，质量参差（多值、占位符、极低可疑值、缺失）；本工具仅做可追溯的保守处理，不能消除源数据误差。
- 趋势计数是“当前在架样本的发行时间分布”，无法校正已下架、未收录或日期错误；2026 为年内数据。
- 低配适配仅为基于内存/存储的初筛，未考虑 CPU/GPU 实际性能、驱动、系统位数、图形 API 兼容等。

## 八、来源与署名

数据来源：**[FreeToGame.com](https://www.freetogame.com/)** 公开 API（[API 文档](https://www.freetogame.com/api-doc)）。按其条款，本项目在 Excel 摘要/口径页、HTML 报告与 README 中保留来源署名及有效超链接；后续向外分享衍生结果时请一并保留。
