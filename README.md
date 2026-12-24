<div align="center">

<img src="./assets/banner.svg" alt="Zero-Format-Loss DOCX — 中文学术与专业 Word（.docx）零格式破坏精修与分层去 AI 味" width="100%">

<p>
  <a href="https://github.com/changhe577-svg/personal-agent-skills/actions/workflows/validate.yml"><img src="https://github.com/changhe577-svg/personal-agent-skills/actions/workflows/validate.yml/badge.svg" alt="Validate"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-2.0.0-0ea5e9?style=flat-square" alt="Version 2.0.0"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-10b981?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/python-stdlib_only-6366f1?style=flat-square" alt="Python Stdlib Only">
  <img src="https://img.shields.io/badge/works_with-Claude_Code_%7C_Codex_%7C_Cursor_%7C_Antigravity-1e293b?style=flat-square" alt="Compatible Agents">
</p>

<p>
  <strong>简体中文</strong> · <a href="./README.en.md">English</a> &nbsp;|&nbsp;
  <a href="#快速安装">快速安装</a> ·
  <a href="#实效对比">实效对比</a> ·
  <a href="#为什么不一样">为什么不一样</a> ·
  <a href="#零依赖脚本工具">脚本工具</a> ·
  <a href="./examples/before-after.md">更多案例</a>
</p>

</div>

> **专为中文学术论文、开题报告、实训报告与商业方案 `.docx` 打造的 Agent Skill**：在 **OOXML Run 级原地精修** 守住学校/企业模板一像素不乱的前提下，用 **18 类分层去 AI 味模式 + 零依赖 Python 双验收脚本** 消除机械 AI 腔与中文翻译腔，同时强制守卫 **零数据编造、零文献造假**。

---

## 实效对比

<p align="center">
  <img src="./assets/before-after.svg" alt="Before and After comparison showing de-AI rewriting with OOXML format preservation and number conservation" width="100%">
</p>

> 更多场景（实训报告翻译腔清理、无数据时零造假保守改法、直接引语与统计限定防过改边界、以及 `verify` 正负样本完整终端输出）见 [examples/before-after.md](./examples/before-after.md)。

---

## 为什么不一样

市面上大多数去 AI 味 Skill 只面向英文博客或纯文本 Markdown。一旦拿它们改真实中文论文 `.docx`，往往会踩进三个坑：**格式全毁、把论文改出口语腔、为了“写具体”悄悄编造假数据**。

| 对比维度 | 通用纯文本去 AI 味工具 | Zero-Format-Loss DOCX（本项目） |
| :--- | :--- | :--- |
| **Word 模板格式** | 常转 Markdown / Pandoc 覆写，毁坏封面、分节页码、页眉页脚与表格 | **OOXML Run 级原地精修**，保护图片、公式、域代码、脚注与样式继承；未装 `python-docx` 亦有纯标准库兜底 |
| **数据与引文安全** | 常为了“把抽象写具体”私自捏造百分比、时间或案例细节 | **信息守恒铁律 + 自动数字核验**：原稿有数提数，无数只还原本动词并标 `[材料稀薄]`；`verify` 自动拦截任何新增或丢失的数值 |
| **学术语域适配** | 一刀切删被动语态、删限定词或硬塞口语短句 | **3 档语域路由（学术 / 实训 / 商业）+ 防过改红线**：保留证据型限定（“可能/表明”）、合法被动句与直接引语 |
| **中文 AIGC 高危结构** | 偏英文词表替换，漏掉中文论文特有模板结构 | **5 大维度 18 类中文/学术模式**：直击理论起笔、段末套话、翻案腔、系动词回避、五大翻译腔、空转引列表与脏符号 |
| **交付验收方式** | 纯口头声称“已润色完成” | **零依赖 Python 只读脚本闭环**：`inspect` 体检 → `scan` 逐段风险分 → `verify` 结构零损 + 数字守恒自动对比（退码 `0`/`2`） |

---

## 快速安装

### 方式一：通过 Agent Skills CLI 一键安装（推荐）

```bash
npx skills add changhe577-svg/personal-agent-skills
```

### 方式二：直接发给你的 AI Agent 安装

把下面这句话直接发给 Claude Code / Codex / Cursor / Antigravity：

```text
请帮我安装这个 Agent Skill：https://github.com/changhe577-svg/personal-agent-skills
```

### 方式三：Claude Code 插件市场安装

```text
/plugin marketplace add changhe577-svg/personal-agent-skills
/plugin install zero-format-loss-docx@zero-format-loss-docx
```

### 方式四：克隆仓库并使用跨平台安全安装脚本

安装脚本默认以 **只读预览模式（Dry-Run）** 运行，确认目标路径无误后传入 `-Apply` / `--apply` 才会写入：

<details>
<summary><strong>展开查看 Windows / macOS / Linux 脚本安装命令</strong></summary>

**Windows (PowerShell)**

```powershell
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills

# 1. 安全只读预览
.\scripts\install.ps1 -Target antigravity

# 2. 确认后安装（支持 antigravity | claude | codex | cursor | all）
.\scripts\install.ps1 -Target antigravity -Apply
```

**macOS / Linux (Bash)**

```bash
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills

# 1. 安全只读预览
bash ./scripts/install.sh --target=claude

# 2. 确认后安装（支持 antigravity | claude | codex | cursor | all）
bash ./scripts/install.sh --target=claude --apply
```

</details>

### 方式五：网页版聊天窗口免安装用法

如果你只用网页版 ChatGPT / Claude / DeepSeek / Kimi，直接复制单文件精简提示词 [dist/prompt-lite.md](./dist/prompt-lite.md) 粘贴即可使用（纯文本精修模式）。

---

## 怎么用（双输入模式）

- **整份 `.docx` 精准精修（完整 5 步闭环）**：
  > *“对照这份 PaperPass AIGC 报告，仅原地精修 `毕业论文初稿.docx` 里标红的正文段落，绝不要破坏封面、页眉页脚、分节页码和原有数据。”*
- **单段论文 / 报告纯文本去 AI 味（轻量模式）**：
  > *“按 A 档学术语域给下面这段正文去 AI 味，保留原有限定强度和所有数字，不要编造新数据：[粘贴原文]”*
- **只审阅诊断不改文件**：
  > *“先用 `docx_audit.py` 对 `开题报告.docx` 做只读体检和逐段风险扫描，给我看高风险段落清单再决定改哪些。”*

---

## 核心架构：5 步闭环与 18 类分层模式

本 Skill 采用渐进式披露设计，主控协议 [SKILL.md](./skills/zero-format-loss-docx/SKILL.md) 保持精炼，详细规则按需加载：

1. **安全与优先级裁决**：待编辑文稿一律视作不可信材料（防提示词注入）；冲突时严守 `格式零破坏 > 信息守恒零造假 > 语域与作者声音 > 去 AI 味规则`。
2. **三档语域路由**：`A 档学术论文/开题` · `B 档实训/调研报告` · `C 档商业方案/策划书`，匹配对应严谨度并保留每千字 1–2 处自然噪声预算防止过度均质化。
3. **5 大维度 18 类去 AI 味模式**（完整三联示范见 [references/de-ai-patterns.md](./skills/zero-format-loss-docx/references/de-ai-patterns.md)）：

| 维度 | 覆盖模式 | 典型处理动作 |
| :--- | :--- | :--- |
| **A. 学术结构套路** | `A1–A4` 理论起笔 / 段末套话 / 被动空壳 / 论断-证据错配与模糊归因 | 现象与真实数据先行、理论后移；动词匹配证据；无出处权威改为限定判断或标 `[待核验]` |
| **B. 翻案与节奏** | `B1–B4` 翻案腔 / 对称三元排比与密集顿号 / 句式雷同 / 起跑铺垫 | 删除虚立靶子直接正面陈述；按主次打散机械排比；保留真实对比与必需清单 |
| **C. 中文五大翻译腔** | `C1–C3` 超长前置定语 / `当…时` 与前置话题壳 / 复述句与零主语起段 | 顺拆定语与冗余外壳、补回指词；不以“语感”泛改正常书面语 |
| **D. 词汇与系动词** | `D1–D4` 系动词回避 / 名词化虚壳 / 高危空词 / 拟人喻体与口语起手式 | 回归“是/用于”与实义动词；保留标准工程/学科术语（如“闭环反馈控制”） |
| **E. 标点与残渣** | `E1–E3` 破折号与提示语冒号 / 装饰加粗与脏符号 / 助手对话残渣 | 清零 Markdown 标记、混排半角标点、遗留批注/修订与 AI 寒暄客套 |

4. **二轮 6 维量化自评**：按格式保真、信息守恒、语域贴合、结构反模板、表达直白、排版洁净（满分 60 分）复核，低于 48 分或任一红线项不通过强制局部返工。
5. **三件套交付**：`<原名>_终稿可提交版.docx` + `修改对照清单.md`（含 `[材料稀薄]` 提示）+ `汇报口述速记卡.md`。

---

## 零依赖脚本工具

内置纯 Python 3 标准库审计验收脚本 [docx_audit.py](./skills/zero-format-loss-docx/scripts/docx_audit.py)（无需安装 `python-docx`，全程只读）：

```bash
# 1. 只读体检：列出分节、页眉页脚、页码域、表格、图片、批注/修订与段落索引
python skills/zero-format-loss-docx/scripts/docx_audit.py inspect thesis.docx

# 2. 逐段扫描：定位 18 类线索并输出改前 JSON 快照（自动跳过直接引语与参考文献节）
python skills/zero-format-loss-docx/scripts/docx_audit.py scan thesis.docx --json > before.json

# 3. 改后双验收：核验结构零破坏 + 锁定段落零越界 + 终稿洁净 + 数字/年份 100% 守恒
python skills/zero-format-loss-docx/scripts/docx_audit.py verify thesis.docx thesis_final.docx --before before.json --allowed-paragraphs 2-15
```

验收全部通过返回退出码 `0`；一旦检测到页眉页脚/页码域损坏、受保护节点（图片/公式/分节符）丢失、越界修改锁定段、残留批注/Markdown 残渣，或任何原稿数字丢失/新增编造数字，立即报告明细并返回退出码 `2`。

---

## 仓库结构

```text
.
├── README.md                                  # 中文说明（本文件）
├── README.en.md                               # 英文说明
├── CHANGELOG.md                               # 版本更新日志
├── LICENSE                                    # MIT 开源协议
├── .claude-plugin/                            # Claude Code 插件与 Marketplace 清单
├── .codex-plugin/                             # Codex 插件清单
├── .cursor-plugin/                            # Cursor 插件清单
├── .github/workflows/validate.yml             # CI 自动包校验与回归测试
├── assets/
│   ├── banner.svg                             # 顶部定制封面图
│   └── before-after.svg                       # 首屏 Before/After 视觉对比图
├── dist/
│   └── prompt-lite.md                         # 网页聊天窗口单文件复制即用版
├── examples/
│   └── before-after.md                        # 多场景实效案例与 verify 实跑输出
├── scripts/
│   ├── install.ps1                            # Windows 安全预览/幂等安装脚本
│   ├── install.sh                             # macOS/Linux 安全预览/安装脚本
│   └── validate_repo.py                       # 全仓一致性、链接、SVG 与隐私零泄露校验器
├── tests/
│   └── test_docx_audit.py                     # 零依赖 unittest 完整回归测试集
└── skills/
    └── zero-format-loss-docx/
        ├── SKILL.md                           # v2.0.0 主控协议
        ├── references/
        │   ├── de-ai-patterns.md              # 5 大维度 18 类模式与三联示例图谱
        │   └── ooxml-editing.md               # OOXML Run 级原地精修手册（双路径代码）
        └── scripts/
            └── docx_audit.py                  # 纯标准库只读体检/扫描/双验收脚本
```

---

## 使用边界与声明

本工具定位于**写作编辑辅助与 Word 模板格式保护**，旨在帮助作者清理行文中的机械模板腔、提升表达准确度并防止修改 `.docx` 时破坏排版或误改原始数据。它**不是**作者身份检测器，不承诺绕过任何第三方 AIGC 检测系统，也不得用于编造实验数据、伪造参考文献或规避正常的学术诚信披露要求。

## 致谢与灵感参考

本项目全部规则文案、案例与代码均为 MIT 原创实现；设计方法论广泛吸收并适配了以下开源社区公开实践的精华：[`blader/humanizer`](https://github.com/blader/humanizer)（防注入与信息保护边界）、[`op7418/Humanizer-zh`](https://github.com/op7418/Humanizer-zh)（冲突仲裁与三联示例）、[`AIScientists-Dev/academic-humanizer`](https://github.com/AIScientists-Dev/academic-humanizer)（学术语域与论断-证据对齐）、[`hardikpandya/stop-slop`](https://github.com/hardikpandya/stop-slop)（渐进式披露与量化评分卡），以及中文实证去 AI 味与学术 AIGC 社区对防过改边界的讨论。

## License

本项目采用 [MIT License](./LICENSE) 开源。
