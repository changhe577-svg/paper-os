# Changelog

本文件记录 `paper-os`（Paper OS）的所有重要版本演进。格式遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本规范。

## [3.4.0] - 2026-12-25

### 第一性原理架构重构、性能跃升、0→1 工程流程图与属性测试下沉（零第三方依赖）
- **抽离极薄共享底座 `skills/paper-os/scripts/_common.py`**：收口 4 个核心脚本重复的 Zip Bomb/路径穿越/XXE 防护、`--out` 防覆写、编码探测、OOXML 解析、稀疏缺失内积引擎与 ≤40 行终端截断工具；4 个入口脚本净减 282 行。
- **`docx_audit.py` 新增 `patch` 子命令与结构盲区清零**：替代 `06-docx-and-defense.md` 内嵌的 45 行无防护手写源码（手册净减 50 行）；穿透 `<w:sdt>` 内容控件与嵌套表格、对 `<mc:AlternateContent>` 文本框去重、自动锁定目录控件；`verify` 消除重复解压与重复 XML 解析（ZIP 打开 4→2、XML 解析 28→8），120 段整章改写 diff 经 2-gram 粗筛提速 11.3x；补齐 SVG `<style>@import` 清洗与 `state.json` 路径穿越拦截。
- **`profile_data.py` 性能与内存跃升 + 隐私零泄漏**：`.xlsx` 改用流式 `ET.iterparse` + 列式读取（20k×20 峰值内存 225.9 MB → 26.1 MB，降 8.66x）；列式单遍快路径 + 统一稀疏缺失零填充中心内积消除 0.1% 缺失退化（100k×20 含缺失 11.39s → 2.34s，提速 4.87x，误差 0.0）；`alpha_if_deleted` 降至 O(KN)（20k×20 提速 4.78x）；硬拦截 `--group <隐私列>` 防止姓名/联系方式原值泄漏；修复 `±1e308` 下 `fsum`/`iqr` 溢出。
- **`verify_refs.py` 补齐 `--style ieee`、限流并发与本地缓存**：`check-doi` 支持 6 并发保序查询（25 条 DOI @ 250ms RTT 冷拉 6.46s → 1.34s）与 7 天本地 TTL 缓存（热命中 0.019s，提速 345x）；`audit-docx` 穿透 `<w:sdt>` 支持 Zotero/Word 文献控件；修复 BibTeX 导出截断期刊缩写末尾句点。
- **`render_chart.py` 默认安全降采样与极小量级修复**：超 5000 点散点默认确定性等步抽样（100k 散点 SVG 11.26 MB → 581 KB，降 19.8x，统计量全量精确一致，`--max-points 0` 可关闭）；修复 `[1e-12, 3e-12]` 极小跨度 `ZeroDivisionError`；热力图共享快速相关引擎。
- **安装脚本 P0 关键修复与硬核测试门禁**：修复 `scripts/install.ps1` 在 Windows PowerShell 5.1 下 `-LiteralPath` 与 `-Include` 联用误删安装文件的严重 Bug；测试套件迁为进程内执行并新增 `tests/test_invariants.py`（6 组跨脚本属性测试）及双语流程图回归测试（总计 72 项）；`validate_repo.py` 新增文档-代码契约门禁与 `verify_refs.SCRIPT_VERSION` 版本一致性强校验。
- **新增双语 0→1 工程级全流程架构图**：在 `scripts/generate_showcase.py` 新增确定性纯 Python 生成器（支持 `--workflow-only`），产出中英双语矢量图 `examples/figures/workflow_0to1_zh.svg` 与 `workflow_0to1_en.svg`（清晰呈现任意阶段切入路由、Stage 1–6 主链与产物、3 道不可跳过人工确认门禁、`state.json` 跨窗状态总线、4+1 零依赖脚本底座与返工闭环），同时保留既有概念视觉图 `assets/workflow-showcase.jpg`，并同步更新 `06-docx-and-defense.md` 瘦身后的实测静态指令体量。

## [3.3.1] - 2026-12-25

### 全量审计加固正式发版
- 将 Issue #7 一次性全量审计修复（已打回 ×2 + P0 ×7 + P1 ×30 + P2 批量收口，commit `6d663b8`，经独立复测全部通过、65 项测试全过）正式发布为 v3.3.1，与修复前的 v3.3.0 区分。详细条目见下方 [3.3.0] 记录中的审计加固一节。

## [3.3.0] - 2026-12-25

### 一次性全量深度审计加固（对应 Issue #7：已打回 ×2 + P0 ×7 + P1 ×30 + P2 批量收口 + 仓库治理）
- **Issue #4 已打回 2 项彻底修复**：
  - `docx_audit.py word-count` 改用逐行状态机与单块非贪婪规则剥离章末衔接摘要，彻底解决多处衔接摘要注释导致全文清零问题；
  - `profile_data.py --export-dims` 导出 CSV 保留所有非维度分析数值/量表列（如结果变量 `复购意愿`、控制变量）并新增可选 `--include-items`，直接打通「维度分 × 结果变量」散点/回归绘图。
- **P0（7 项数据保护与解析正确性）全线封堵**：
  - 4 个核心脚本全子命令 `--out` / `--export-dims` 统一 resolved-path 拦截覆写输入文件，并提供 `--no-clobber`（覆写非输入已有文件时向 `stderr` 明确提示）；
  - `docx_audit.py embed-svg` 拒绝替换包含正文句子的非整段 marker、拒绝重复 marker 静默只替首个、互斥检查 `--replace-marker`/`--after-paragraph` 并校验 `--width-cm` 有限范围；
  - `profile_data.py` 修复 `.xlsx` `t="n"` 日期单元格与 `date1904`（1904 日期系统）转换，禁止缺失 sheet XML 时静默回退冒充其他工作表；
  - `profile_data.py` 严禁 `--scale` 维度内重复题项（防 α 虚高到 1.0）、越界量表值逐列计数告警并按缺失剔除（防反向反转出负分）、仅匹配标准千分位模式去逗号并支持分号分隔文件欧式小数（如 `1,5 → 1.5` 不再放大 10 倍）。
- **P1（~30 项盲区覆盖与安全防护）全线补齐**：
  - **Zip Bomb & SVG 安全**：`.docx`/`.xlsx` 解析统一加入条目数/单文件/总解压/压缩比与流式限长防护；`embed-svg` 拒绝 `<!DOCTYPE`/`<!ENTITY` 并自动剥离 `<script>`、`<foreignObject>`、`on*` 事件与外部 `<image>` 引用；
  - **`docx_audit.py`**：残留 `【插图】` 纳入硬阻断；脚注/尾注/页眉/页脚纳入占位符与数字守恒核验（跳过页码域防误报）；精准过滤「表1展示了…见下表」叙述句不再误判题注；支持编号式参考文献标题（如 `5 参考文献`）；默认扫描表格、`--paragraphs` 越界报错、千分位 `1,000 == 1000` 等价守恒、`scan --strict`、GBK `.md` 自动解码、`--tolerance nan` 与 `state.json` 空配额校验；
  - **`verify_refs.py`**：支持编号式参考文献标题、数字+著者年混排双制式审计、表格/脚注引用抽取、排除年份 `[2024]`/变量下标 `x[1]`；`check-doi` 清洗尾随中文标点、去重、跳过 `#` 注释行并拒绝 HTTP 200 空响应 `{}`；APA 7 完整按 `Family, G. M.` 与 `&` 格式化；非期刊 `[D]/[C]/[M]/[EB/OL]` 字段完整保留与 BibTeX 类型/key 去重转义；`import-bib` 支持 `@string` 宏展开、LaTeX 反转义与未闭合条目容错恢复；`search-title` 校验 `--limit`、综述降权提示与非官方 `--api-base` 拦截泄露 `api_key`；
  - **`profile_data.py`**：货币列正确判 `numeric`、`50%`/`0.6` 混排与 `≤10%` 脏值显式告警并修正 `n_valid`、切换 SPSS 标准无偏样本偏度 $G_1$、姓名/邮箱/微信/手机号/身份证隔离零原值进 JSON、列向量预解析 + C 级 `map` 内积加速相关矩阵、`.xlsx` 跳过隐藏首表并告警合并单元格与无缓存公式、智能识别中文缺失词、超宽行告警、`--scale` 拒空/拒纯文本列/常量题 CITC 告警/拒维度重名与撞列名、`1e308` 防溢出、合法日历日期校验与含逗号列名转义；
  - **`render_chart.py`**：画布尺寸合法校验、XML 非法控制字符清洗、超长标题自动折行、多行自适应图例、截断标签防重名、热力图多列防冲出画布与去重校验、`scatter`/`line` `clipPath` 裁剪、折线横轴自然排序与缺口断开、大样本散点体积预警与 `--max-points` 抽样。
- **P2、展示复现与仓库治理全面收口**：
  - 新增 `scripts/generate_showcase.py` 一键刷新 5 张最新科研 SVG（含口径注脚与 `clipPath`）与 4 张苹果风终端演示卡；重写 `examples/end-to-end-walkthrough.md` 完整覆盖 Stage 1–6 且全部使用仓库真实文件与实测输出；优化压缩 `assets/hero-banner.jpg`（158 KB）与 `workflow-showcase.jpg`（163 KB）；
  - `install.sh` / `install.ps1` 默认目标统一为 `claude`、支持 `--target claude` 空格参数、`--keep-backups` 自动修剪旧备份、复制排除 `__pycache__`；
  - `validate_repo.py` 补全 Markdown 锚点、徽章版本、`CHANGELOG`、`prompt-lite`、展示 SVG 时效、真实测试数（65 项）与 OOXML 内部 XML 隐私扫描；CI 升级为 6 节点矩阵（含 Python 3.13 + Action SHA 固定 + 真实 `--apply` 隔离实测）；
  - 统一 4 份插件清单、实现中英 README 内容等价、`.gitignore` 纳入 `paper_workspace/` 并补齐 `CONTRIBUTING.md`、`SECURITY.md`、Issue/PR 模板。

### 0→1 阶段衔接闭环增强（对应 Issue #4 全流程模拟跑 4 个真缺口 + 4 个小项）
- **`docx_audit.py embed-svg` 纯标准库安全嵌入矢量 SVG 到 `.docx`（#1）**：
  - 彻底打通 `render_chart.py` → Word 终稿的最后一公里（解决 `python-docx` 不识别 SVG 报错问题）；
  - 按 MS-ODRAWXML 规范自动注册 `[Content_Types].xml`、`word/_rels/document.xml.rels` 与 `asvg:svgBlip` 矢量扩展 + 合法 PNG 兜底图（支持可选 `--fallback-png` 兼容旧版 WPS/Word 2016，无外部依赖时纯 `struct+zlib` 生成标准 PNG 兜底）；
  - 支持 `--replace-marker`（替换插图占位符并保留分节符）、`--after-paragraph` 与可选 `--caption`（自动防紧邻同号重复图题），绝不覆写输入原稿。
- **`profile_data.py --export-dims` 维度均分直出 CSV 直连绘图（#2）**：
  - 导出含 ID/分组列与全部 `--scale` 合成维度均分（已含反向题自动反转，按各维度成列完整样本口径）的 UTF-8-BOM CSV，可直接喂给 `render_chart.py bar/scatter/heatmap`，且图角 `n` / `r` 与正文汇报口径 100% 一致。
- **Stage 4 草稿组装进学校模板规范（#3）**：在 `references/06-docx-and-defense.md` 新增标准组装顺序、标题层级映射、**图题/表题单一真源防重号铁律**、三线表 Word XML 边框规范与参考文献落位指南。
- **`docx_audit.py word-count` 字数配额门禁（#4）**：支持核查 `paper_workspace/state.json` 分章配额与全篇总目标（可选 `--sync-state` 回写实测字数）、`.docx` 正文有效汉字数或单篇 `.md`，偏差超 ±20%（可调 `--tolerance`）返回退出码 `2` 并预警；`scan` 同步展示全篇汉字数；在 `references/04-drafting-and-voice.md` 纳入 Stage 4 强制出口。
- **口径与边界清晰化（#5, #6, #7, #8）**：
  - `verify_refs.py search-title` 明示「精确题名检索」定位（不适用宽泛主题关键词探索）并强化低匹配警告（#5）；
  - `verify_refs.py import-bib` 终端与 JSON 固定输出「仅查字段完整性，不核验文献真伪；中文真伪请在知网原文核对」醒目提示（#6）；
  - `profile_data.py` 与 `render_chart.py` 明确标注样本口径（`listwise_complete` / `pairwise_complete` 与 `n/N`），缺失行触发一致性核对提示（#7）；
  - `SKILL.md` 的 `state.json` 模板新增 `target_words`、`chapters[].target_words` 与 `key_stats`（记录 `n_valid`/`sample_basis`/`alpha`/`correlations`），避免跨会话写实证章回读大 JSON 或数字漂移（#8）。
- **仓库简介与演示视觉全面升级（Issue #5 + Issue #6）**：
  - `README.md` 与 `README.en.md` 双语强化中文毕业论文专属差异化定位、新增「中文毕业论文踩坑 → Paper OS 如何拦截」对照表、匿名化真实本科论文试跑记录、0→1 模拟本科论文跑通数据与 4 轮公开对抗审计背书（Issue #1–#4）；
  - 按苹果设计风规范（960×660、`#f5f5f7` 圆角画布、3 指标白卡 + 4 行关键真实输出黑色终端框）全面换装 4 张终端演示卡：`term_profile_data.svg`、`term_verify_refs.svg`、`term_docx_audit.svg` 与新增 `term_render_chart.svg`，双语 README 2×2 画廊同步上线。
- **CI 优化**：`.github/workflows/validate.yml` 新增 `concurrency` 配置，避免连续推送抢占 `macos-latest` 队列。

## [3.2.0] - 2026-12-25

### 修复与增强（对应第三轮全仓审计 Issue #2 全部 8 项清单）

#### P1 核心防误伤、隐私与环境兼容性
- **`docx_audit.py` 占位符分级审核与匿名化豁免（#1）**：
  - 将正文/表格中常用于企业与机构匿名化（如「以 XXX 公司为例」）的 `XXX` 降级为温和提示（`E4_xxx_notice`，不阻断 `verify` 终稿验收）；`【待填…】`、`[待核验]`、`TODO`、`TBD`、`FIXME` 保持硬阻断不变；
  - 参考文献区豁免题名中可能自然出现的英文 `TODO`/`TBD`/`FIXME`/`XXX`，但仍对中文未完成标记 `【待填】`/`[待核验]` 保持硬阻断；
  - `scan` 与 `verify` 新增 `--allow-placeholder` 参数（支持重复或逗号分隔，如 `--allow-placeholder XXX`），支持显式白名单静默。
- **`verify_refs.py` 移除作者个人邮箱硬编码默认 `mailto`（#2）**：
  - 默认 `User-Agent` 仅携带仓库 URL，URL 参数默认不附带任何个人邮箱，避免全网限流与滥用风险归属作者个人邮箱；
  - 支持用户通过 `--mailto 你的邮箱` 或环境变量 `PAPER_OS_MAILTO` 自填联系邮箱进入 OpenAlex / Crossref 礼貌池，并在 `validate_repo.py` 中加入脚本零默认邮箱硬门禁。
- **明确声明 Python ≥ 3.10 版本下限并升级多版本跨平台 CI 矩阵（#3）**：
  - 全部 4 个核心脚本顶部增加 `sys.version_info < (3, 10)` 显式版本检查与友好中文升级提示；
  - `README.md` / `README.en.md` / `SKILL.md` / 徽章均明示 `Python ≥ 3.10` 纯标准库要求；
  - `.github/workflows/validate.yml` 升级为 `ubuntu-latest`（Python 3.10 / 3.11 / 3.12）+ `windows-latest`（Python 3.12）+ `macos-latest`（Python 3.12）五节点矩阵，同时覆盖 `install.sh` 与 `install.ps1` 干跑检查。

#### P2 宣传口径严谨化与量表体验增强
- **低上下文预算补充实测体量与设计目标口径（#4）**：在 `README.md` / `README.en.md` 移除无支撑的「单轮稳定 4k–12k Token」绝对表述，改为呈现仓库静态指令真实行数/字节/字符统计（11.0–13.8 KB，估算 ~2.4k–4.7k Token）并明示 4k–12k Token 为含动态单章负载的设计目标。
- **`dist/prompt-lite.md` 同步最新能力（#5）**：补齐 Stage 1 知网 CNKI / NoteExpress / Zotero `.bib`/`.ris` 题录导入审计、Stage 3 Cronbach's α 信度与 `-Q3`/`Q3(R)` 反向计分排查，以及零依赖 SVG 科研绘图指引。
- **`profile_data.py --scale` 支持反向计分自动反转（#6）**：支持 `--scale "满意度=Q1,Q2,-Q3"` 与 `Q3(R)` / `Q3（R）` 两种反向标记（精确表头优先防误伤），支持自动推断 5 点 / 7 点 / 0–4 点量表上下限或通过 `--scale-range MIN-MAX` 显式指定，JSON 与终端摘要清晰记录被反转题项与所用量表范围。
- **修正「全程只读」过头口径（#7）**：全仓统一改为准确表述——「绝不修改任何输入文件（仅在显式指定 `--out` 时写出 JSON/SVG 产物；联网仅限 `verify_refs.py` 对 Crossref / OpenAlex 公开学术 API 做只读查询）」。

#### 功能缺口补齐与仓库展示增强（Issue #2 #8 + Issue #3）
- **新增第四个零依赖脚本 `skills/paper-os/scripts/render_chart.py`（Issue #2 #8，修复 `--help` `%` 转义）**：纯 Python ≥ 3.10 标准库生成出版级矢量科研图（SVG），支持 `bar`（分组柱状图+误差棒，小样本 `n < 10` 自动叠加原始散点）、`strip`（小样本抖动图+中位数线+IQR 须线）、`line`（多系列颜色/线型/点形冗余编码+误差带）、`scatter`（OLS 回归拟合+95% CI+实算 `n/r/R²/p` 标注）与 `heatmap`（下三角 `RdBu_r` 发散相关矩阵+显著性星号+色条，自动排除序号与问卷星元数据列），配套新增 `tests/test_render_chart.py` 与全 4 脚本及全部子命令 `--help` 退出码 0 回归测试。
- **可复现模拟示例数据集与双语 Showcase 展示画廊（Issue #3）**：
  - 新增 `examples/data/` 模拟演示数据（`survey_demo.csv` / `.xlsx`、`experiment_small_n.csv`、`trend_demo.csv`、`demo_orig.docx` / `demo_tampered.docx` 及明确标注「模拟数据演示」的 `examples/data/README.md`）；
  - 新增 `examples/figures/` 全套真实脚本产出物：5 张科研矢量图（`bar` / `strip` / `line` / `scatter` / `heatmap`）、3 张真实终端产出 SVG 卡片（`profile_data.py` / `verify_refs.py` / `docx_audit.py`）与 1 张去 AI 味前后对比可视化图；
  - `README.md` 与 `README.en.md` 双语同步上线「产出示例 / Showcase」画廊（每张图附可复制复现命令）及首屏「3 分钟跑通演示」。

## [3.1.0] - 2026-12-25

### 新增：问卷信度分析与中文知网题录离线导入（纯标准库，打通真实论文最后两处断点）
- **`profile_data.py` 问卷信度（Cronbach's α / CITC）与维度均分聚合**：
  - 新增 `--scale "维度名=Q1,Q2,Q3"`（支持重复多维度），按成列完整样本（与 SPSS 一致口径）计算各维度 **Cronbach's α**、信度评级、每题 **CITC（校正项总相关）**与**删题后 α**，自动预警疑似反向计分未转码题项，并输出维度合成均分统计及维度间 Pearson 相关矩阵与双侧 `p` 值；
  - 未传 `--scale` 且含 ≥ 3 个非常量 Likert 列时自动计算全量表总体 Cronbach's α；
  - 新增 `--sheet` 支持按工作表名称或 1-based 序号读取多工作表 `.xlsx`（不存在时列出全部可用工作表名并报错）。
- **`verify_refs.py import-bib` 离线导入知网 CNKI / NoteExpress / Zotero 题录**：
  - 支持零依赖解析 `.bib`（BibTeX）与 `.ris`（知网/NoteExpress/EndNote 通用，兼容 UTF-8 / BOM / GB18030 中文编码），解决中文无 DOI 期刊与学位论文核验断链；
  - 自动按文献类型标识输出 `[J]` / `[M]` / `[D]` / `[C]` / `[EB/OL]`，执行题录字段完整性审计与题名+年份去重检测，一键输出 GB/T 7714-2015 / APA 7.0 / BibTeX 及 `--out *.json` 落盘。
- **`docx_audit.py` / `verify_refs.py` 损坏 `.docx` 友好中文报错**：对非合法 Zip/OOXML 压缩包输出清晰中文错误提示。
- **阶段手册与双语文档全同步**：更新 `references/01`、`references/03`、`references/06`（均远低于 160 行低上下文预算）及中英 README。

### 修复与加固（对应模拟试跑 Issue #1 全部 25 项清单，经两轮复测 25/25 勾销）

#### P0 核心防线修复
- **`profile_data.py` 支持 `.xlsx` 与损坏二进制拦截（#1）**：检测 `PK` Zip / `.xls` 文件头，使用纯标准库 `zipfile + xml.etree.ElementTree` 直接解析 `.xlsx` 首个工作表（含共享字符串与 Excel 日期序列转换）；对损坏压缩包、旧版 `.xls` 与二进制文件直接报错并返回非零退出码，杜绝静默输出乱码。
- **`verify_refs.py search-title` 礼貌池、429 重试与 Crossref 书目检索重排（#2）**：OpenAlex 请求默认携带 `mailto` 礼貌池参数、可选 `--api-key`/`OPENALEX_API_KEY` 与合规联系邮箱 `User-Agent`；对 HTTP 429 / 5xx 及瞬态网络错误实施上限 3 次指数退避重试（支持 `Retry-After`）；限流耗尽时自动降级至 Crossref `query.bibliographic` 扩大候选池检索（兼顾主副标题），按完整题名相似度本地重排，并对低匹配度候选（< 55%）显式警告勿直接引用。
- **`verify_refs.py` GB/T 7714 副标题与外文作者规范化（#3）**：Crossref 解析自动合并 `title + subtitle`（修复如 E-S-QUAL 副标题截断问题）；GB/T 7714 外文作者统一规范为「姓 + 名首字母缩写」（如 `Parasuraman A, Zeithaml V A, Malhotra A`），中文作者原样保留。
- **`docx_audit.py` 终稿残留占位符全篇硬拦截（#15）**：新增 `E4_placeholder_residue` 硬红线，全篇（含正文、参考文献、表格）扫描 `【待填…】`、`[待核验]`、`TODO`、`TBD`、`FIXME`、`XXX`，`verify` 阶段强制阻断并精确定位段落/单元格 ID。

#### P1 准确性与防误导修复
- **`profile_data.py` 问卷数据健壮性与质量体检（#4, #5, #6, #7, #18, #19, #20）**：
  - 检测重复表头并自动加后缀区分且输出警告，避免覆盖前列数据（#4）；
  - 空文件、仅表头、以及所有分析/数据列全缺失（即使含有效序号/元数据列）均报错并返回非零退出码；仅个别数据列全缺失时警告保留（#5）；
  - 识别 1–5 / 1–7 数值型 Likert 量表与常见中英文文本 Likert 量表（自动 1–5 有序编码），输出频数与百分比分布且不误报 IQR 离群点（#6）；
  - 内置问卷星 / 腾讯问卷元数据列（序号、提交时间、所用时间、来源、来自IP 等）自动排除出分析与选图，并对 IP/隐私列单独发出脱敏提醒（#7）；
  - 新增问卷质量检测：答题时长过短（秒填）、直线作答（量表行内方差为 0）、重复答卷告警与占比；常量列不进入相关矩阵与热力图建议（#18）；
  - 支持逗号/分号/制表符分隔符嗅探、UTF-16 BOM/无 BOM 识别，以及乱码列名/单列未切开合理性报错（#19）；
  - `--group` 指定不存在列名时立即报错并列出可用列名（#20）。
- **`docx_audit.py` 默认锁段、内容对齐与精准核验（#8, #9, #17, #21）**：
  - 未传 `--allowed-paragraphs` 时默认自动锁定封面、标题、参考文献与致谢/声明/目录段，改动即阻断；传入 `--allowed-paragraphs` 时作为显式放行白名单（#8）；
  - 数字守恒自动排除图号、表号与 `[n]` 引用编号噪声，仅比对真实正文数据数值（#9）；
  - 段落比对升级为基于 `difflib.SequenceMatcher` 的内容对齐，增删段落不再引发后续段落级联误报或图片节点错位（#17）；
  - `--before` 基线快照文件缺失或 JSON 损坏时立即报错退出，禁止静默现算冒充基线比对（#21）。
- **`verify_refs.py` 期号与 APA 著者-出版年审计（#10, #16）**：
  - 修复无卷号有期号时丢期号问题，GB/T 7714 规范输出「刊名, 年(期): 页码」（#10）；
  - `audit-docx` 新增 APA 著者-出版年制识别与文内/文末交叉核对，参考文献标题容忍尾随冒号（如「参考文献：」「References:」）与独立短行；对未识别体制或零引用空转禁止假 PASS，返回非零退出码（#16）。

#### P2 一致性与体验优化
- 全仓统一 Stage 5 产物文件名为 `05_review_report.md` 并纳入 `validate_repo.py` 硬门禁（#11）；
- `scripts/install.sh` 与 `scripts/install.ps1` 拒绝未知参数报错退出，并在覆盖已有安装前自动备份旧目录至 `~/.paper-os-backups/`（#12）；
- `profile_data.py` 常量列输出零方差警告，并纯标准库实算 Pearson 双侧 `p` 值与选图建议对齐（#13）；
- `docx_audit.py verify` 精准追踪并展示表格单元格变动位置（如 `T0R0C0P0`）（#14）；
- `verify_refs.py format` 缺字段时不输出双标点并标注缺失字段提醒（#22）；
- `docx_audit.py scan` 对单一正常学术衔接词（如「综上所述」）免误报高风险 A2，仅组合命中才计分并保留引语保护（#23）；
- `docx_audit.py` 对 `--allowed-paragraphs` / `--paragraphs` 非法参数提供友好用法提示（#24）；
- 按 Cursor Native Plugin 规范为 `.cursor-plugin/plugin.json` 补齐 `"skills": "./skills/"` 路径声明并纳入 `validate_repo.py` 强制校验（#25）。

## [3.0.0] - 2026-12-24

### 架构跃升：Paper OS 论文从 0 到 1 全流程一体化工作台（`paper-os`）
- **端到端 6 阶段融合**：将原有的单一 `.docx` 去 AI 味技能升维为覆盖 **选题聚焦与文献核验 → 反防御性论证大纲 → 数据剖析与出版级科研图表/三线表 → 分章撰写与双语摘要 → 三视角模拟盲审与 18 类分层去 AI 味 → OOXML 零格式破坏模板终稿与答辩包** 的全流程工作台，支持从 0 起步或任意阶段中途切入。
- **四层低上下文防膨胀架构**：
  - 主控 `SKILL.md` 硬控 **≤ 120 行**，6 份阶段参考手册（`references/01..06`）每份硬控 **≤ 160 行** 并按阶段互斥加载（纳入 `validate_repo.py` CI 硬门禁）；
  - 引入外置项目状态机 `paper_workspace/state.json`（< 800 Token），支持阶段落盘与跨会话断点续跑；
  - 正文采用分章切片写入 + 200 字衔接摘要；模拟盲审与去 AI 味隔离在独立上下文执行；
  - 全部本地脚本采用「终端紧凑摘要 + `--out *.json` 落盘明细」模式，将单轮有效上下文稳定控制在 4k–12k Token。

### 新增零依赖 Python 工程脚本（纯标准库）
- [scripts/verify_refs.py](./skills/paper-os/scripts/verify_refs.py)：Crossref / OpenAlex 只读真伪核验、GB/T 7714-2015 / APA 7.0 / BibTeX 格式化、以及离线 `.docx` 正文 `[1]` 引用与文末参考文献一致性审计。
- [scripts/profile_data.py](./skills/paper-os/scripts/profile_data.py)：自动兼容 UTF-8 / BOM / GB18030 中文 CSV 数据剖析（描述统计、偏度、IQR 异常值、分组样本量、Pearson 相关矩阵）+ 科研选图顾问与小样本/错误图型主动拦截。
- [scripts/docx_audit.py](./skills/paper-os/scripts/docx_audit.py)：在保留既有结构零破坏、锁定段守恒、终稿洁净化与数字守恒核验的基础上，新增**图表题注编号连续性与正文交叉引用一致性核查**及统一 `--out` 落盘模式。

### 视觉、测试与生态升级
- 使用 Google Flow 生成高质感 16:9 出版级静态视觉配图（`assets/hero-banner.jpg`、`assets/workflow-showcase.jpg`）替换旧手写 SVG。
- 新增 3 套完整零依赖回归测试（`tests/test_docx_audit.py`、`tests/test_profile_data.py`、`tests/test_verify_refs.py`），并同步更新多端插件清单（Claude / Codex / Cursor）、跨平台安装脚本、中英双语 README 与 GitHub Actions CI。

## [2.0.0] - 2026-12-24

- 收敛为单品仓库 `zero-format-loss-docx` v2.0.0：引入 5 维 18 类去 AI 味模式图谱、OOXML 双路径精修手册与零依赖 `docx_audit.py`，并修复 `scripts/install.ps1` 覆盖嵌套问题。

## [1.0.0] - 2026-12-24

- 初始版本发布。
