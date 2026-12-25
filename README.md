<div align="center">

<img src="./assets/hero-banner.jpg" alt="Paper OS — 论文从 0 到 1 全流程一体化 Agent Skill" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/paper-os/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-3.1.0-0ea5e9?style=flat-square" alt="Version 3.1.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/context_budget-4k--12k_tokens-8b5cf6?style=flat-square" alt="Low Context Budget">
  <img src="https://img.shields.io/badge/python-stdlib_only-334155?style=flat-square" alt="Python Stdlib Only">
</p>

<p>
  <strong>简体中文</strong> · <a href="./README.en.md">English</a> &nbsp;|&nbsp;
  <a href="#快速安装">快速安装</a> ·
  <a href="#六阶段全流程">六阶段全流程</a> ·
  <a href="#四层防上下文膨胀设计">低上下文设计</a> ·
  <a href="#三个零依赖脚本">零依赖脚本</a> ·
  <a href="./examples/end-to-end-walkthrough.md">端到端样例</a> ·
  <a href="#交流与反馈">交流与反馈</a>
</p>

</div>

> **一个入口打通中文/双语论文从 0 到 1 全流程的 Agent Skill**：把 **选题聚焦与真实文献核验（GB/T 7714 / APA 7）→ 反防御性论证大纲 → 数据剖析与出版级科研图表/三线表 → 分章撰写 → 三视角模拟盲审与 18 类分层去 AI 味 → OOXML 零格式破坏 Word（`.docx`）模板终稿与答辩反制卡** 收束进一套 **极轻总控路由 + 外置状态机 + 3 个零依赖 Python 脚本** 的工程闭环。

---

## 为什么做 Paper OS

写一篇真正能交稿、能经得起盲审与答辩的论文，最折磨人的从来不是“缺提示词”，而是**工具碎片化与上下文灾难**：

| 常见痛点 | 传统做法 / 散装 Skill | Paper OS（本项目） |
| :--- | :--- | :--- |
| **工具东拼西凑** | 查文献、画图、写正文、审稿、去 AI 味、排 Word 各自一套风格，前后脱节 | **单一入口、6 阶段无缝衔接**，支持从 0 起步或**任意阶段中途切入** |
| **长对话爆 Token 变笨** | 动辄数万字巨无霸规则 + 全程单窗对话，滚雪球到 10 万+ Token 越写越忘 | **四层低上下文架构**：`SKILL.md` ≤ 120 行 + 单阶段互斥加载 + `state.json` 跨窗续跑 + 脚本摘要回传，**单轮稳定 4k–12k Token** |
| **AI 瞎编文献与数据** | 默写假 DOI、捏造“效率提升 42%”装具体 | **零造假铁律 + 脚本硬核验**：`verify_refs.py` 联网直查真实 DOI；`docx_audit.py` 自动拦截任何丢失或编造数字 |
| **科研画图踩坑翻车** | 小样本画裸均值柱、饼图、双 Y 轴、中文成方框 `□□□` | **先剖析数据再选图**：`profile_data.py` 自动拦截错误图型，提供 Nature / 中文核心“宋体+Times New Roman+负号修复”模板与 Mermaid 技术路线图规范 |
| **学校 Word 模板一改全乱** | 转 Markdown 再 Pandoc 覆写，毁坏封面、分节页码与页眉页脚 | **OOXML Run 级原地精修**（含无 `python-docx` 纯标准库兜底）+ 终稿结构/数字/图表引用全自动双验收 |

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
| **Stage 3 · 数据与图表** | 给 CSV 选图画出版级统计图、画技术路线图、做标准三线表 | [03-figures-and-tables.md](./skills/paper-os/references/03-figures-and-tables.md) | [profile_data.py](./skills/paper-os/scripts/profile_data.py) | `03_figures/` + 绘图脚本与三线表 |
| **Stage 4 · 分章撰写** | 写引言/文献综述/方法/实证/讨论/结论与中英双语摘要 | [04-drafting-and-voice.md](./skills/paper-os/references/04-drafting-and-voice.md) | — | `drafts/ch01.md..chXX.md` |
| **Stage 5 · 盲审与去AI** | 三视角模拟盲审（含魔鬼代言人）、降 AIGC、18 类分层去 AI 味 | [05-review-and-de-ai.md](./skills/paper-os/references/05-review-and-de-ai.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) | `05_review_report.md` + 精修稿 |
| **Stage 6 · Word 终稿与答辩** | 学校 `.docx` 模板原地精修、双验收、答辩 10 页 PPT 大纲与反制卡 | [06-docx-and-defense.md](./skills/paper-os/references/06-docx-and-defense.md) | [docx_audit.py](./skills/paper-os/scripts/docx_audit.py) + [verify_refs.py](./skills/paper-os/scripts/verify_refs.py) | `终稿.docx` + 核验清单 + 答辩反制卡 |

> 完整 0→1 实跑样例（含三大脚本真实终端输出与改前/改后对比）见 [examples/end-to-end-walkthrough.md](./examples/end-to-end-walkthrough.md)。

---

## 四层防上下文膨胀设计

长论文任务最容易掉进“上下文膨胀 → 费用飙升 → 模型前忘后乱”的陷阱。本项目将低上下文预算做成**由 CI 自动守护的架构红线**：

1. **静态指令极限瘦身**：主控 [SKILL.md](./skills/paper-os/SKILL.md) 严控 **≤ 120 行（当前 66 行）**，6 份 `references/01..06` 每份严控 **≤ 160 行**，每次只加载当前阶段 1 份手册（由 `scripts/validate_repo.py` 自动校验行数上限）。
2. **外置状态机 + 跨会话断点续跑**：所有中间产物强制落盘到 `paper_workspace/`，由不足 800 Token 的 `state.json` 维护全局状态；每过一个大阶段即可 `/compact` 或新开干净对话说一句“继续 `paper-os`”零包袱接力。
3. **分章切片 + 独立沙箱盲审**：写正文按单章加载（本章提纲 + 上章 200 字衔接摘要 + 本章引用），不把前文万字草稿全塞回输入；模拟盲审与去 AI 味在独立上下文执行。
4. **脚本计算下沉 + 摘要回传**：CSV 统计、文献 API 查询与 OOXML XML 解析全部在本地 Python 消化，终端只输出 ≤ 40 行紧凑摘要，完整明细走 `--out *.json` 落盘。

---

## 三个零依赖脚本

全部脚本仅使用 **Python 3 标准库**（无需安装 `python-docx`、`pandas`、`requests` 即可开箱运行），全程只读：

```bash
# 1. 文献真伪核验（副标题合并/国标缩写/429自动降级重排）& 知网 .bib/.ris 离线导入 & 顺序/APA双制式 .docx 审计
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style gbt7714
python skills/paper-os/scripts/verify_refs.py import-bib cnki_export.ris --style gbt7714 --out paper_workspace/refs_imported.json
python skills/paper-os/scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json

# 2. CSV/TSV/XLSX 零依赖剖析（UTF-8/UTF-16/GBK/问卷星导出）+ 质量体检 + Likert/Cronbach α 信度与维度聚合
python skills/paper-os/scripts/profile_data.py survey.xlsx --group treatment --scale "服务质量=Q1,Q2,Q3" --out paper_workspace/data_profile.json

# 3. Word（.docx）OOXML 体检、默认锁段、内容对齐 diff、占位符硬阻断与精准数字守恒双验收
python skills/paper-os/scripts/docx_audit.py inspect thesis.docx
python skills/paper-os/scripts/docx_audit.py scan thesis.docx --out paper_workspace/before_audit.json
python skills/paper-os/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before paper_workspace/before_audit.json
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
# Windows (PowerShell)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
.\scripts\install.ps1 -Target antigravity          # 安全只读预览
.\scripts\install.ps1 -Target antigravity -Apply   # 确认安装（antigravity | claude | codex | cursor | all）
```

```bash
# macOS / Linux (Bash)
git clone https://github.com/changhe577-svg/paper-os.git
cd paper-os
bash ./scripts/install.sh --target=claude          # 安全只读预览
bash ./scripts/install.sh --target=claude --apply  # 确认安装
```

</details>

### 方式五：网页聊天窗口免安装粘贴版

如果你只使用网页版 ChatGPT / Claude / DeepSeek / Kimi，直接复制 [dist/prompt-lite.md](./dist/prompt-lite.md) 粘贴即可使用。

> **可选本机联动**：本 Skill 100% 独立自包含；如果你的环境中已安装 `svg-diagram`、`pretty-mermaid`、`docx`、`ppt-master` 等专项技能，本工作台会在对应阶段自动协同增强。

---

## 仓库结构

```text
.
├── README.md                                        # 中文主页（本文件）
├── README.en.md                                     # 英文主页
├── CHANGELOG.md                                     # 版本更新日志
├── LICENSE                                          # MIT License
├── .claude-plugin/ | .codex-plugin/ | .cursor-plugin/
├── .github/workflows/validate.yml                   # CI 自动校验 + 3 套回归测试 + Skills 发现
├── assets/
│   ├── hero-banner.jpg                              # Google Flow 生成 16:9 仓库主视觉
│   ├── workflow-showcase.jpg                        # Google Flow 生成 16:9 论文工艺视觉图
│   └── qq-group-qr.jpg                              # Paper OS QQ 交流群二维码
├── dist/prompt-lite.md                              # 网页聊天框单文件粘贴精简版
├── examples/end-to-end-walkthrough.md               # 0→1 完整实跑案例与脚本输出对照
├── scripts/
│   ├── install.ps1 | install.sh                     # 跨平台安全预览与幂等安装脚本
│   └── validate_repo.py                             # 全仓门禁校验（含低上下文行数上限硬检查）
├── tests/
│   ├── test_docx_audit.py                           # docx_audit.py + 图表编号 + stdlib 改写测试
│   ├── test_profile_data.py                         # profile_data.py 中文编码/统计/拦截测试
│   └── test_verify_refs.py                          # verify_refs.py 离线审计 + Mock API 核验测试
└── skills/paper-os/
    ├── SKILL.md                                     # 极简总控路由协议（≤ 120 行）
    ├── references/
    │   ├── 01-research-and-citations.md             # Stage 1: 选题聚焦、FINER、文献与国标
    │   ├── 02-outline-and-argument.md               # Stage 2: 骨架、CER 链与反防御性写作
    │   ├── 03-figures-and-tables.md                 # Stage 3: 数据选图拦截、科研样式、路线图与三线表
    │   ├── 04-drafting-and-voice.md                 # Stage 4: 分章切片写作、风格校准与双语摘要
    │   ├── 05-review-and-de-ai.md                   # Stage 5: 三视角盲审 + 18 类去 AI 味图谱
    │   └── 06-docx-and-defense.md                   # Stage 6: OOXML 双路径精修、验收与答辩反制卡
    └── scripts/
        ├── verify_refs.py                           # 零依赖文献真伪核验与交叉引用审计
        ├── profile_data.py                          # 零依赖数据剖析与科研选图顾问
        └── docx_audit.py                            # 零依赖 .docx 体检、图表核查与双验收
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
