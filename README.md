<div align="center">

<img src="./assets/logo.png" alt="Paper OS Logo" width="128">

<img src="./assets/hero-banner.jpg" alt="Paper OS — 论文从 0 到 1 全流程一体化 Agent Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-3.4.0-0ea5e9?style=flat-square" alt="Version 3.4.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/static_prompt-~2.6k--5.2k_tokens-8b5cf6?style=flat-square" alt="Measured Static Prompt Size">
  <img src="https://img.shields.io/badge/python-%E2%89%A53.10_stdlib_only-334155?style=flat-square" alt="Python >= 3.10 Stdlib Only">
</p>

<p>
  <strong>简体中文</strong> · <a href="./README.en.md">English</a> &nbsp;|&nbsp;
  <a href="#中文毕业论文踩坑--paper-os-如何拦截">中文专属差异</a> ·
  <a href="#产出示例">产出示例</a> ·
  <a href="#真实试跑匿名化与五轮对抗审计">真实试跑与审计</a> ·
  <a href="#快速安装">快速安装</a> ·
  <a href="#3-分钟跑通演示">3 分钟演示</a> ·
  <a href="#四个零依赖脚本">零依赖脚本</a> ·
  <a href="#交流与反馈">交流与反馈</a>
</p>

</div>

> **专为中文毕业论文的真实约束（GB/T 7714 国标、知网题录、问卷星数据、学校 Word 模板）而建的 0→1 一体化 Agent Skill，不是通用英文论文提示词的翻译。** 把 **选题聚焦与真实文献核验（GB/T 7714 / APA 7 / IEEE）→ 反防御性论证大纲 → 数据剖析与零依赖出版级科研图表/三线表 → 分章撰写与字数配额门禁 → 三视角模拟盲审与 18 类分层去 AI 味 → OOXML 零格式破坏 Word（`.docx`）模板组装/精修与答辩反制卡** 收束进一套 **极轻总控路由 + 外置状态机 + 4 个零依赖 Python（≥ 3.10）脚本** 的工程闭环。

---

## 为什么做 Paper OS

写一篇真正能交稿、能经得起盲审与答辩的论文，最折磨人的从来不是“缺提示词”，而是**工具碎片化与上下文灾难**：

| 常见痛点 | 传统做法 / 散装 Skill | Paper OS（本项目） |
| :--- | :--- | :--- |
| **工具东拼西凑** | 查文献、画图、写正文、审稿、去 AI 味、排 Word 各自一套风格，前后脱节 | **单一入口、6 阶段无缝衔接**，支持从 0 起步或**任意阶段中途切入** |
| **长对话爆 Token 变笨** | 动辄数万字巨无霸规则 + 全程单窗对话，滚雪球到 10 万+ Token 越写越忘 | **四层低上下文架构**：`SKILL.md` 68 行 + 单阶段互斥加载（实测静态指令共 11.5–14.1 KB，约 2.6k–5.2k Token）+ `state.json`（含 `key_stats` 与分章字数配额）跨窗续跑 + 脚本摘要回传，**设计目标将单轮有效工作上下文控制在 4k–12k Token** |
| **AI 瞎编文献与数据** | 默写假 DOI、捏造“效率提升 42%”装具体 | **零造假铁律 + 脚本硬核验**：`verify_refs.py` 联网只读直查真实 DOI；`docx_audit.py` 自动拦截任何丢失或编造数字 |
| **科研画图踩坑翻车** | 小样本画裸均值柱、饼图、双 Y 轴、中文成方框 `□□□` | **先剖析数据再直接出图**：`profile_data.py` 自动拦截错误图型与问卷质量问题，`render_chart.py` 零依赖直出出版级矢量 SVG（柱/抖动/折线/散点回归/相关热力图），另附 Nature / 中文核心 matplotlib 模板 |
| **学校 Word 模板一改全乱** | 转 Markdown 再 Pandoc 覆写，毁坏封面、分节页码与页眉页脚 | **OOXML Run 级原地精修**（含无 `python-docx` 纯标准库兜底）+ SVG 矢量直入 Word + 终稿结构/数字/图表引用全自动双验收 |

### 中文毕业论文踩坑 → Paper OS 如何拦截

区别于把英文论文提示词直译套壳的做法，以下高频崩溃点均已沉淀为可复现的本地脚本规则：

| 中文毕业论文真实踩坑 | Paper OS 的自动化拦截与处理 |
| :--- | :--- |
| **外文参考文献不合 GB/T 7714** | `verify_refs.py` 自动合并 Crossref 主副标题、统一外文作者「姓 + 名首字母缩写」、无卷号保留期号 `2023(4)` |
| **中文文献无 DOI、题录缺字段/重项** | `verify_refs.py import-bib` 离线解析知网 CNKI / NoteExpress / Zotero 导出的 `.bib`/`.ris`（支持 GB18030）并做缺字段与去重审计（显式声明仅查完整性，中文真伪须在知网原文核对） |
| **问卷星导出表夹杂元数据与 IP 隐私** | `profile_data.py` 自动隔离序号/提交时间/所用时间/来源等元数据列，对 `来自IP` 等隐私列发出脱敏警告，并自动揪出秒填、直线作答与重复答卷 |
| **Likert 文本量表与反向题算错信度** | 自动识别中英文文本 Likert 量表；`--scale "维度=Q1,Q2,-Q3"` / `Q3(R)` 自动反转计算 Cronbach's α / CITC，`--export-dims` 导出同口径维度分直连绘图 |
| **小样本裸均值柱 / SVG 插不进 Word** | 小样本 `n < 10` 主动拦截裸柱改推抖动图；`render_chart.py` 零依赖出 5 种科研 SVG，`docx_audit.py embed-svg` 按 `svgBlip` + 合法 PNG 兜底一键嵌进 `.docx` |
| **「以 XXX 公司为例」被当成未填占位符** | `docx_audit.py` 将中文常见匿名化 `XXX` 降级为温和提醒（可 `--allow-placeholder XXX` 静默），参考文献区豁免题名中的 `TODO`/`XXX`；但 `【待填】`/`[待核验]` 保持全篇硬阻断 |
| **AI 润色偷改实验数字或动了封面/文献** | `docx_audit.py verify` 默认锁定封面/标题/参考文献/致谢段、排除图/表/引用编号噪声后做精准数字守恒校验，增改或丢失任一实测数字立即 FAIL |
| **目标 8000 字实际只写了一半无人提醒** | `docx_audit.py word-count` 按 `state.json` 逐章配额与全篇目标核查有效字数，偏差超过 ±20% 立即预警阻断 |

---

## 六阶段全流程

<p align="center">
  <img src="./assets/workflow-showcase.jpg" alt="Academic Paper 0-to-1 Craft Workflow from Raw Research and Data Plots to Bound Manuscript" width="100%">
</p>

无需按部就班从头走起——Agent 会根据你的输入自动判断切入点，且**仅加载当前阶段对应的 1 份参考手册**：

| 阶段 | 你什么时候切入这里 | 互斥加载参考手册 | 零依赖 Python 脚本 | 阶段产出 |
| :--- | :--- | :--- | :--- | :--- |
| **Stage 1 · 选题与文献** | 还没定题、写开题、查真文献、核对 DOI / GB/T 7714 | [01-research-and-citations.md](./skills/paper-os/references/01-research-and-citations.md) | [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `01_topic_and_refs.md` |
| **Stage 2 · 大纲与论证** | 列三级大纲、重构故事线、消除“实验流水账/防御性写作” | [02-outline-and-argument.md](./skills/paper-os/references/02-outline-and-argument.md) | — | `02_outline_blueprint.md` |
| **Stage 3 · 数据与图表** | 给 CSV/XLSX 剖析信度、零依赖出矢量科研图、画路线图、做三线表 | [03-figures-and-tables.md](./skills/paper-os/references/03-figures-and-tables.md) | [profile_data.py](./skills/paper-os/scripts/profile_data.py) + [render_chart.py](./skills/paper-os/scripts/render_chart.py) | `03_figures/` + SVG 矢量图与三线表 |
| **Stage 4 · 分章撰写** | 写引言/文献综述/方法/实证/讨论/结论与中英双语摘要 | [04-drafting-and-voice.md](./skills/paper-os/references/04-drafting-and-voice.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `drafts/ch01.md..chXX.md` + 字数门禁 |
| **Stage 5 · 盲审与去AI** | 三视角模拟盲审（含魔鬼代言人）、降 AIGC、18 类分层去 AI 味 | [05-review-and-de-ai.md](./skills/paper-os/references/05-review-and-de-ai.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `05_review_report.md` + 精修稿 |
| **Stage 6 · Word 终稿与答辩** | 学校 `.docx` 模板原地精修、双验收、答辩 10 页 PPT 大纲与反制卡 | [06-docx-and-defense.md](./skills/paper-os/references/06-docx-and-defense.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) + [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `终稿.docx` + 核验清单 + 答辩反制卡 |

> 完整 0→1 实跑样例（含核心脚本真实终端输出与改前/改后对比）见 [examples/end-to-end-walkthrough.md](./examples/end-to-end-walkthrough.md)。

### 0→1 工程全流程图（含菱形决策门禁与返工闭环）

```mermaid
flowchart TD
    subgraph Top["智能入口路由 · SKILL.md (68行)"]
        direction LR
        Start(["收到需求"]) --> Entry{"从 0 起步?"}
    end

    subgraph P1["前半程 · 选题、大纲与实证产出（互斥加载 ref/01..03）"]
        direction LR
        S1["Stage 1 选题文献<br/>verify_refs.py"] --> G1{"门禁 1<br/>确认?"}
        G1 -->|"否"| S1
        G1 -->|"是"| S2["Stage 2 大纲论证<br/>CER · 反防御"]
        S2 --> G2{"门禁 2<br/>确认?"}
        G2 -->|"否"| S2
        G2 -->|"是"| S3["Stage 3 数据图表<br/>profile_data.py<br/>render_chart.py"]
        S3 --> G3{"质检/图型<br/>合规?"}
        G3 -->|"否"| S3
    end

    State[("外置状态机 · paper_workspace/state.json<br/>持久化 RQ / key_stats / 分章配额<br/>阶段末可 /compact 或新开会话续跑")]

    subgraph P2["后半程 · 分章撰写、独立盲审与终稿交付（互斥加载 ref/04..06）"]
        direction LR
        S4["Stage 4 分章撰写<br/>docx_audit.py<br/>word-count"] --> G4{"字数<br/>±20%?"}
        G4 -->|"否"| S4
        G4 -->|"是"| S5["Stage 5 盲审去AI<br/>3视角 · 18类<br/>docx_audit.py"]
        S5 --> G5{"门禁 3<br/>确认?"}
        G5 -->|"返修"| S4
        G5 -->|"放行"| S6["Stage 6 终稿答辩<br/>patch · embed-svg<br/>verify + audit"]
        S6 --> G6{"双验收<br/>PASS?"}
        G6 -->|"FAIL"| S6
        G6 -->|"PASS"| Done(["终稿.docx<br/>+ 答辩卡"])
    end

    Top -->|"从 0 起步"| P1
    Top -.->|"中途切入（已有大纲 / 数据 / 草稿）"| State
    P1 -->|"落盘 key_stats"| State
    State --> P2

    classDef startEnd fill:#1e3a5f,stroke:#58a6ff,stroke-width:1.5px,color:#f0f6fc
    classDef stage fill:#161b22,stroke:#388bfd,stroke-width:1.5px,color:#e6edf3
    classDef gate fill:#3b2606,stroke:#f0883e,stroke-width:1.8px,color:#ffd8a8
    classDef stateBus fill:#0c2d48,stroke:#38bdf8,stroke-width:2px,color:#e0f2fe
    classDef finish fill:#123524,stroke:#3fb950,stroke-width:2px,color:#d2fedb

    class Start startEnd
    class S1,S2,S3,S4,S5,S6 stage
    class Entry,G1,G2,G3,G4,G5,G6 gate
    class State stateBus
    class Done finish

    style Top fill:transparent,stroke:#64748b,stroke-dasharray:5 4
    style P1 fill:transparent,stroke:#64748b,stroke-dasharray:5 4
    style P2 fill:transparent,stroke:#64748b,stroke-dasharray:5 4
```

---

## 产出示例

> **0→1 全流程模拟跑实绩**：在一篇完整的模拟本科论文（150 份模拟问卷、6 阶段全链路实跑）中，注入的秒填与直线作答被全部检出，反向计分题信度准确还原，Stage 5 学术去 AI 改写将风险分由 **`20.0` 降至 `2.0`**，终稿结构/数字双验收与引用审计全部 **PASS**（详见 [端到端全链路样例](./examples/end-to-end-walkthrough.md) 与 [模拟数据集说明](./examples/data/README.md)）。
>
> 以下展示的 5 张科研图与 4 张终端演示卡均由本仓库 [examples/data/](./examples/data/README.md) 提供的**模拟演示数据（Synthetic Demo Data）**运行零依赖脚本真实生成，**绝非真实论文数据**；任一命令均可克隆后直接复制，或一键运行 `python scripts/generate_showcase.py` 100% 复现。

### 1. 零依赖出版级科研图表画廊（`render_chart.py`，纯标准库 SVG）

无需安装 `matplotlib`，直接输出白底无顶/右边框、色盲友好 Okabe-Ito / `RdBu_r` 配色、中文无乱码矢量 SVG（可直接插入 Word / WPS / PPT / LaTeX）：

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig1_bar_ci95.svg" alt="分组柱状图 95% CI（模拟数据演示）" width="100%">
      <p align="center"><strong>① 分组柱状图 + 95% CI 误差棒</strong>（模拟数据演示）</p>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig2_strip_small_n.svg" alt="小样本散点抖动图（模拟数据演示）" width="100%">
      <p align="center"><strong>② 小样本散点抖动图 + 中位数/IQR</strong>（n=6/组 · 模拟数据演示）</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig3_line_trend.svg" alt="多系列折线图与95%置信带（模拟数据演示）" width="100%">
      <p align="center"><strong>③ 多系列折线图 + 95% 置信带 + 冗余编码</strong>（模拟数据演示）</p>
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/fig4_scatter_ols.svg" alt="散点图与OLS回归线（模拟数据演示）" width="100%">
      <p align="center"><strong>④ 散点图 + OLS 拟合线 + 95% CI + r/R²/p</strong>（模拟数据演示）</p>
    </td>
  </tr>
</table>

<p align="center">
  <img src="./examples/figures/fig5_heatmap_corr.svg" alt="下三角相关系数热力图（模拟数据演示）" width="76%"><br>
  <strong>⑤ 下三角 Pearson 相关矩阵热力图（RdBu_r 发散色阶 + 显著性星号 · 直接读取 <code>.xlsx</code> 模拟数据生成）</strong>
</p>

<details>
<summary><strong>展开复制上述 5 张图表的确切复现命令（零依赖开箱运行）</strong></summary>

```bash
# ① 分组柱状图 + 95% CI 误差棒
python skills/paper-os/scripts/render_chart.py bar examples/data/survey_demo.csv --x 购买渠道 --y 复购意愿 --error ci95 --title "不同购买渠道复购意愿对比（95% CI · 模拟数据演示）" --out examples/figures/fig1_bar_ci95.svg

# ② 小样本散点抖动图 + 中位数粗横线 + IQR 须线（对应 n < 10 主动拦截建议）
python skills/paper-os/scripts/render_chart.py strip examples/data/experiment_small_n.csv --x 分组 --y 配送耗时 --ylabel "配送耗时（分钟）" --title "小样本分组配送耗时分布（n=6/组 · 模拟数据演示）" --out examples/figures/fig2_strip_small_n.svg

# ③ 多系列折线图 + 95% 置信带 + 颜色/线型/点形三重冗余编码
python skills/paper-os/scripts/render_chart.py line examples/data/trend_demo.csv --x 月份 --y 准时履约率 --hue 策略 --error ci95 --ylabel "准时履约率（%）" --title "两类调度策略月度准时履约率趋势（95% CI · 模拟数据演示）" --out examples/figures/fig3_line_trend.svg

# ④ 散点图 + OLS 线性回归拟合线 + 95% CI + 实算 n/r/R²/p 标注
python skills/paper-os/scripts/render_chart.py scatter examples/data/survey_demo.csv --x 页面清晰度 --y 复购意愿 --hue 购买渠道 --title "页面清晰度与复购意愿线性关系（OLS + 95% CI · 模拟数据演示）" --out examples/figures/fig4_scatter_ols.svg

# ⑤ 下三角 Pearson 相关矩阵热力图（直接解析 .xlsx 工作簿，无需 pandas/openpyxl）
python skills/paper-os/scripts/render_chart.py heatmap examples/data/survey_demo.xlsx --cols 界面美观,导航清晰,操作繁琐,履约时效,复购意愿 --title "量表题项与复购意愿相关矩阵（模拟数据演示）" --out examples/figures/fig5_heatmap_corr.svg
```

</details>

### 2. 核心脚本真实终端产出演示（4 个零依赖脚本实跑）

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_profile_data.svg" alt="profile_data.py 苹果风终端演示卡（模拟数据演示）" width="100%">
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_verify_refs.svg" alt="verify_refs.py 苹果风终端演示卡" width="100%">
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_docx_audit.svg" alt="docx_audit.py 苹果风终端演示卡（模拟数据演示）" width="100%">
    </td>
    <td width="50%" valign="top">
      <img src="./examples/figures/term_render_chart.svg" alt="render_chart.py 苹果风终端演示卡（模拟数据演示）" width="100%">
    </td>
  </tr>
</table>

<details>
<summary><strong>展开复制上述 4 张终端演示卡的确切复现命令</strong></summary>

```bash
# ① 数据剖析：问卷星元数据排除 + 反向题自动反转 Cronbach's α + 秒填/直线作答拦截
python skills/paper-os/scripts/profile_data.py examples/data/survey_demo.csv --group 购买渠道 --scale "界面体验=界面美观,导航清晰,-操作繁琐"

# ② 文献核验：Crossref 真实 DOI 核验 GB/T 7714 + 假 DOI 自动拦截标 [待核验]（退出码 2）
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 10.9999/fake-doi-000 --style gbt7714

# ③ 终稿验收：硬阻断页脚/页码丢失、编造数值与残留【待填】，同时对匿名化 XXX 仅温和提醒（退出码 2）
python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx

# ④ 科研画图：零依赖直出 OLS 散点回归矢量图并输出样本口径提示
python skills/paper-os/scripts/render_chart.py scatter examples/data/survey_demo.csv --x 页面清晰度 --y 复购意愿 --hue 购买渠道 --out paper_workspace/demo_scatter.svg
```

</details>

### 3. 学术去 AI 味前后对比可视化（Stage 5）

<p align="center">
  <img src="./examples/figures/deai_before_after.png" alt="18 类分层去 AI 味前后对比可视化" width="100%">
</p>

| 对比维度 | 改写前（AI 模板腔） | 精修后（学术 A 档人声） | 自动化验收指标 |
| :--- | :--- | :--- | :--- |
| **段落行文** | 依据消费者感知价值理论，2025 年该品类退货率**并非**源于商品质量，**而是**冷链物流**作为生鲜履约的重要载体扮演着不可或缺的桥梁角色**。2025 年退货率从 8.4% 降至 5.1%，**此案例充分印证了数字化赋能的至关重要性，具有重要的现实意义**。 | 2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。 | 风险分 **`24.5 → 0.0`**（命中 5 类清零） |
| **数据与格式** | 含 2025 / 8.4% / 5.1% 实测值与直接引语 | 全部实测数值原样守恒；直接引语自动跳过不误伤 | **数值守恒 OK · OOXML 结构零破坏** |

---

## 真实试跑（匿名化）与五轮对抗审计

### 1. 真实论文试跑记录（匿名化处理）

在一篇真实的电商方向问卷调查型本科毕业论文中，实测了 Paper OS 的 Stage 1 边界控制（以下已完全匿名化，不涉及具体题目、学校、样本回收数与日期）：

- **不编数据、不硬凑**：题目已定则不强行生成候选题目；苏格拉底 4 问仅按已知事实填报，未知的 6 项关键信息（目标字数与截稿日、学校模板、问卷回收数、原始数据、问卷维度结构、中文文献底库）全部显式保留 `【待填】` 占位符，**零捏造**。
- **先对齐数据再谈写作**：拟定 3 个研究问题（RQ）后主动给出硬警告——若实际问卷维度未能与 RQ 对齐，**必须调整 RQ 而非硬凑结论**。
- **敢说短板、不盲目吹捧**：给出 FINER 可行性实评 **`17 / 25`**，直言新颖性与可行性扣分最重，并明确提示“**题能写，成败在有效样本量而非文笔润色**”。
- **文献核验实测**：SERVQUAL（1985）与 E-S-QUAL（2005）两篇经典理论底座通过 Crossref 真实核验并自动生成规范 GB/T 7714 条目；故意喂入的错误 DOI 被脚本即刻拦截报 `NOT_FOUND`（`[待核验]`）。

### 2. 我们如何验证自己（五轮公开对抗审计）

好工具不是靠口号吹出来的，而是被真实试跑和挑刺打磨出来的。本仓库经历了 **五轮独立对抗审计**，全部问题、TDD 复现测试、修复 commit 与复测结果均公开留痕，随时可查：

| 审计轮次 | 公开记录 | 暴露并解决的核心问题 |
| :---: | :--- | :--- |
| **Round 1** | [Issue #1](https://github.com/changhe577-svg/paper-os/issues/1) | 两轮模拟试跑揪出 **25 条缺陷（含 4 条 P0）**：`.xlsx` 损坏拦截、OpenAlex 429 降级重排、副标题与国标外文缩写、残留占位符硬阻断、问卷星元数据与质量体检、APA 引用审计等，**25/25 复测勾销** |
| **Round 2** | [Issue #2](https://github.com/changhe577-svg/paper-os/issues/2) | 第三轮全仓审计 **8 条边角误伤与口径问题**：匿名化 `XXX` 不误伤、移除作者默认 `mailto`、声明 Python ≥ 3.10 与跨平台 CI 矩阵、静态 Token 实测化、反向计分 `-Q3` 与补齐 `render_chart.py`，**8/8 复测通过** |
| **Round 3** | [Issue #3](https://github.com/changhe577-svg/paper-os/issues/3) | 补齐可复现模拟数据集、5 种科研 SVG 画廊、真实终端产出卡片、3 分钟演示路径与仓库门面发布 |
| **Round 4** | [Issue #4](https://github.com/changhe577-svg/paper-os/issues/4) | 0→1 完整本科论文模拟跑暴露 **4 个阶段衔接缺口 + 4 项细节**：`embed-svg` 矢量直入 Word、`--export-dims` 维度分直连绘图、草稿组装防重复表题规范、`word-count` 字数门禁与口径一致性标注 |
| **Round 5** | [Issue #7](https://github.com/changhe577-svg/paper-os/issues/7) | 一次性全量深挖 **P0 × 7 + P1 × 30 + P2 批量加固**：四脚本统一 `--out` 覆写输入保护、Zip Bomb 上限、SVG `<script>`/外部引用清洗、`.xlsx` 1904/`t="n"` 日期/缺失表/隐藏表/公式/合并单元格、量表越界与重项拦截、SPSS 偏度、隐私列零泄露、`scatter`/`line` `clipPath` 与缺口断开、全量门禁与 6 节点 CI（含 Python 3.13 + Action SHA 固定） |

> 每一轮修复均坚持 **4 个纯标准库脚本（Python ≥ 3.10，零第三方依赖，共享 `_common.py` 安全底座）** + **72 项自动化单元测试** + **6 节点跨平台 CI 矩阵（Ubuntu Python 3.10 / 3.11 / 3.12 / 3.13 + Windows Python 3.12 + macOS Python 3.12）** + **所有展示图均可通过 `scripts/generate_showcase.py` 一键复现**。

---

## 四层防上下文膨胀设计

长论文任务最容易掉进“上下文膨胀 → 费用飙升 → 模型前忘后乱”的陷阱。本项目将低上下文预算做成**由 CI 自动守护的架构红线**：

1. **静态指令极限瘦身**：主控 [SKILL.md](./skills/paper-os/SKILL.md) 严控 **≤ 120 行（当前 68 行）**，6 份 `references/01..06` 每份严控 **≤ 160 行**，每次只加载当前阶段 1 份手册（由 `scripts/validate_repo.py` 自动校验行数上限）。
2. **外置状态机 + 跨会话断点续跑**：所有中间产物强制落盘到 `paper_workspace/`，由不足 1.5 KB 的 `state.json` 维护全局状态；每过一个大阶段即可 `/compact` 或新开干净对话说一句“继续 `paper-os`”零包袱接力。
3. **分章切片 + 独立沙箱盲审**：写正文按单章加载（本章提纲 + 上章 200 字衔接摘要 + 本章引用），不把前文万字草稿全塞回输入；模拟盲审与去 AI 味在独立上下文执行。
4. **脚本计算下沉 + 摘要回传**：CSV/XLSX 统计、文献 API 查询、SVG 矢量绘图与 OOXML XML 解析全部在本地 Python 消化，终端只输出 ≤ 40 行紧凑摘要，完整明细与成图走 `--out` 落盘。

### 静态指令实测体量与单轮 Token 设计目标估算

下表为当前仓库文件的**实际字节/字符数统计**，并按中英混排常见分词区间（中文 0.65–1.15 token/字，英文与符号 0.25–0.33 token/字符）换算；不同模型分词器、单章输入长度与宿主自身系统提示词会有所浮动，**4k–12k Token 为单轮工作上下文的设计目标**：

| 加载单元 | 实测行数 / 上限 | 实测 UTF-8 体积 | 实测字符数 | 估算 Token 区间 | 加载策略 |
| :--- | :---: | :---: | :---: | :---: | :--- |
| `SKILL.md`（总控路由） | 68 / 120 | 6.6 KB | 3,903 | ~1.5k–2.4k | 常驻 |
| `references/01`–`06`（单份手册） | 51–107 / 160 | 4.9–7.5 KB | 2,254–4,833 | ~1.1k–2.8k | **每阶段互斥加载 1 份** |
| **单阶段静态指令合计** | **119–175** | **11.5–14.1 KB** | **6,157–8,736** | **~2.6k–5.2k** | 实测静态底座 |
| `state.json` + 脚本摘要 + 单章切片 | — | ~4–12 KB | — | ~1.8k–7.0k | 按需动态工作负载（设计目标） |

---

## 四个零依赖脚本

全部脚本仅依赖 **Python ≥ 3.10 标准库**（无需安装 `python-docx`、`pandas`、`matplotlib`、`requests` 即可开箱运行，CI 在 Ubuntu Python 3.10–3.13 + Windows 3.12 + macOS 3.12 六节点矩阵持续验证）。**安全与读写边界**：所有脚本**绝不修改任何输入文件**（全线 `--out` / `--export-dims` 强制拒绝同路径覆写输入，另支持 `--no-clobber` 防误覆写已有文件）；联网仅限 `verify_refs.py` 的 `check-doi` / `search-title` 对 Crossref / OpenAlex 公开学术 API 做只读查询（默认不发送任何个人邮箱，建议自填 `--mailto 你的邮箱` 或设环境变量 `PAPER_OS_MAILTO` 进入礼貌池），其余全部子命令与脚本 100% 离线运行：

```bash
# 1. 文献真伪核验（6 并发+7 天本地缓存，支持 gbt7714 / apa7 / ieee / bibtex；import-bib 仅审字段完整性、不核验中文真伪）
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style gbt7714 --mailto you@example.edu
python skills/paper-os/scripts/verify_refs.py import-bib cnki_export.ris --style ieee --out paper_workspace/refs_imported.json
python skills/paper-os/scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json

# 2. CSV/TSV/XLSX 流式剖析 + 问卷质量体检 + Cronbach α（支持 -Q3 反向反转 & --export-dims 导出维度分直连绘图）
python skills/paper-os/scripts/profile_data.py survey.xlsx --group treatment --scale "满意度=Q1,Q2,-Q3" --export-dims paper_workspace/03_figures/dims.csv --out paper_workspace/data_profile.json

# 3. 零依赖出版级矢量科研图表（SVG：bar / strip / line / scatter / heatmap，大样本自动确定性抽样防爆体积）
python skills/paper-os/scripts/render_chart.py bar     survey.xlsx --x 分组 --y 满意度 --error ci95 --out paper_workspace/03_figures/fig1_bar.svg
python skills/paper-os/scripts/render_chart.py scatter paper_workspace/03_figures/dims.csv --x 服务质量 --y 满意度 --out paper_workspace/03_figures/fig2_scatter.svg
python skills/paper-os/scripts/render_chart.py heatmap survey.xlsx --cols Q1,Q2,Q3,Q4 --out paper_workspace/03_figures/fig3_corr.svg

# 4. Word（.docx）OOXML 原地 patch 精修、SVG 矢量嵌入（svgBlip + PNG 兜底）、字数配额门禁（±20%）与改后双验收
python skills/paper-os/scripts/docx_audit.py patch thesis.docx --edits paper_workspace/edits.json --out thesis_patched.docx
python skills/paper-os/scripts/docx_audit.py embed-svg thesis.docx paper_workspace/03_figures/fig1_bar.svg --replace-marker "【插图：图1】" --caption "图 1 满意度对比" --out thesis_with_fig.docx
python skills/paper-os/scripts/docx_audit.py word-count paper_workspace/state.json --sync-state
python skills/paper-os/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before paper_workspace/before_audit.json --allow-placeholder XXX
```

---

## 快速安装

### 方式一：Agent Skills CLI 一键安装（推荐）

```bash
npx skills add changhe577-svg/paper-os
```

### 方式二：Claude Code 插件市场

```text
/plugin marketplace add changhe577-svg/paper-os
/plugin install paper-os@paper-os
```

### 方式三：直接发给你的 AI Agent 安装

```text
请帮我安装这个 Agent Skill：https://github.com/changhe577-svg/paper-os
```

### 方式四：跨平台安全安装脚本（默认只读预览 Dry-Run）

<details>
<summary><strong>展开查看 Windows / macOS / Linux 脚本命令</strong></summary>

```powershell
# Windows (PowerShell；默认目标 claude，支持 claude | antigravity | codex | cursor | all，自动保留最近 5 份备份并排除 __pycache__)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
.\scripts\install.ps1 -Target claude               # 安全只读预览
.\scripts\install.ps1 -Target antigravity -Apply   # 确认安装（可加 -KeepBackups 5）
```

```bash
# macOS / Linux (Bash；默认目标 claude，同时支持 --target claude 与 --target=claude)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
bash ./scripts/install.sh --target claude          # 安全只读预览
bash ./scripts/install.sh --target claude --apply  # 确认安装（可加 --keep-backups 5）
```

</details>

### 方式五：网页聊天窗口免安装粘贴版

如果你只使用网页版 ChatGPT / Claude / DeepSeek / Kimi，直接复制 [dist/prompt-lite.md](./dist/prompt-lite.md) 粘贴即可使用。

> **可选本机联动**：本 Skill 100% 独立自包含；如果你的环境中已安装 `svg-diagram`、`pretty-mermaid`、`docx`、`ppt-master` 等专项技能，本工作台会在对应阶段自动协同增强。

---

## 3 分钟跑通演示

无需配置任何第三方 Python 包（仅需 Python ≥ 3.10），复制以下 4 条命令即可用内置模拟数据亲眼跑通核心闭环：

```bash
# 1. 克隆仓库
git clone https://github.com/changhe577-svg/paper-os.git && cd paper-os

# 2. 剖析 120 份模拟问卷并自动反转反向题算 Cronbach's α
python skills/paper-os/scripts/profile_data.py examples/data/survey_demo.csv --group 购买渠道 --scale "界面体验=界面美观,导航清晰,-操作繁琐"
# 预期输出：自动排除问卷星元数据列，算出 α=0.8412 [良好]，并报出秒填/直线作答/重复答卷质量预警与选图建议

# 3. 零依赖直出一张 95% CI 出版级矢量柱状图（SVG，可用浏览器或 Word 打开）
python skills/paper-os/scripts/render_chart.py bar examples/data/survey_demo.csv --x 购买渠道 --y 复购意愿 --error ci95 --out paper_workspace/demo_bar.svg
# 预期输出：生成 paper_workspace/demo_bar.svg（白底黑轴、Okabe-Ito 色板、95% CI 误差棒）

# 4. 核验一条真实 DOI（联网只读 Crossref；如需纯离线体验，可改跑下方 docx_audit.py）
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style gbt7714
# 预期输出：[OK] 输出规范 GB/T 7714-2015 Nature AlphaFold 条目，退出码 0
# （离线体验阻断假数据：python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx）
```

---

## 仓库结构

```text
.
├── README.md                                        # 中文主页（本文件）
├── README.en.md                                     # 英文主页（与中文版内容等价）
├── CHANGELOG.md                                     # 版本更新日志
├── CONTRIBUTING.md | SECURITY.md                    # 贡献指南与安全披露政策
├── LICENSE                                          # MIT License
├── .claude-plugin/ | .codex-plugin/ | .cursor-plugin/
├── .github/workflows/validate.yml                   # CI 6 节点矩阵（Ubuntu 3.10–3.13 + Win/macOS 3.12，Action SHA 固定）
├── assets/
│   ├── hero-banner.jpg                              # 16:9 仓库主视觉（已优化压缩）
│   ├── workflow-showcase.jpg                        # 16:9 论文工艺概念视觉图（已优化压缩）
│   └── qq-group-qr.jpg                              # Paper OS QQ 交流群二维码
├── dist/prompt-lite.md                              # 网页聊天框单文件粘贴精简版
├── examples/
│   ├── end-to-end-walkthrough.md                    # Stage 1–6 全链路实跑样例与真实脚本输出
│   ├── data/                                        # 可复现模拟演示数据（CSV / XLSX / DOCX）
│   └── figures/                                     # 5 张科研矢量 SVG + 4 张苹果风终端演示卡 + 去 AI 味对比图
├── scripts/
│   ├── install.ps1 | install.sh                     # 跨平台安全预览与幂等安装脚本（自动修剪备份、排除 __pycache__）
│   ├── generate_showcase.py                         # 一键复现 5 张科研图与 4 张苹果风终端演示卡
│   └── validate_repo.py                             # 全仓门禁校验（预算、锚点、契约、清单、测试数、隐私全检）
├── tests/
│   ├── test_docx_audit.py                           # docx_audit.py + patch/图表编号/占位符分级/双验收测试
│   ├── test_invariants.py                           # 跨脚本属性与不变量测试（数值守恒、流式等价、抽样守恒等）
│   ├── test_profile_data.py                         # profile_data.py 流式 XLSX/问卷质量/Cronbach α 反向计分测试
│   ├── test_render_chart.py                         # render_chart.py 5 种出版级 SVG 图型与抽样回归测试
│   ├── test_repo_and_install.py                     # 仓库一致性、流程图、多端清单、CI 矩阵与跨平台安装备份测试
│   └── test_verify_refs.py                          # verify_refs.py 离线审计/知网导入/IEEE + Mock 并发缓存核验测试
└── skills/paper-os/
    ├── SKILL.md                                     # 极简总控路由协议（≤ 120 行）
    ├── references/
    │   ├── 01-research-and-citations.md             # Stage 1: 选题聚焦、FINER、文献与国标
    │   ├── 02-outline-and-argument.md               # Stage 2: 骨架、CER 链与反防御性写作
    │   ├── 03-figures-and-tables.md                 # Stage 3: 数据选图拦截、零依赖出图、样式与三线表
    │   ├── 04-drafting-and-voice.md                 # Stage 4: 分章切片写作、风格校准与双语摘要
    │   ├── 05-review-and-de-ai.md                   # Stage 5: 三视角盲审 + 18 类去 AI 味图谱
    │   └── 06-docx-and-defense.md                   # Stage 6: OOXML 原地 patch、双验收与答辩反制卡
    └── scripts/
        ├── _common.py                               # 零依赖共享安全防护、OOXML 解析与稀疏矩阵内积底座
        ├── verify_refs.py                           # 零依赖文献真伪核验（6 并发+缓存）、知网导入与引用审计
        ├── profile_data.py                          # 零依赖流式数据剖析、问卷信度与科研选图顾问
        ├── render_chart.py                          # 零依赖出版级矢量科研图表（SVG）生成器
        └── docx_audit.py                            # 零依赖 .docx 体检、原地 patch、SVG 嵌入与双验收
```

---

## 学术诚信边界与致谢

本 Skill 定位于**科研写作流程管理、数据图表规范检查、格式保护与行文清晰度编辑**，严格禁止编造实验数据、捏造参考文献或规避所在机构的 AI 使用披露要求，也不保证绕过任何第三方检测工具。

本项目全部文档、案例与代码均为 MIT 原创实现，设计方法论综合借鉴了开源社区多项优秀实践：`Imbad0202/academic-research-skills`、`Yuan1z0825/nature-skills`、`K-Dense-AI/claude-scientific-writer`、`Adkid-Zephyr/anti-defensive-writing-Skill`、`Haojae/scipilot-figure-skill`、`zLanqing/codex-claude-academic-skills`、`blader/humanizer`、`op7418/Humanizer-zh`、`AIScientists-Dev/academic-humanizer`、`hardikpandya/stop-slop`。

## 交流与反馈

使用过程中遇到问题、希望适配特定高校 Word 模板或学科规范，欢迎提交 Issue、发邮件或扫码加入交流群一起打磨 **Paper OS**：

- **联系邮箱**：[changhe577@gmail.com](mailto:changhe577@gmail.com)
- **QQ 交流群**：`paper-os交流群`（群号：**`1139023102`**）

<p align="center">
  <img src="./assets/qq-group-qr.jpg" alt="paper-os QQ交流群二维码（群号：1139023102）" width="240">
</p>

## License

本项目采用 [MIT License](./LICENSE) 开源。
