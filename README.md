# Personal Agent Skills

> 从真实跨平台 AI 协作中蒸馏出的 **4 个实战级 Agent Skills** —— 防翻车协作总协议、零格式破坏 Word 精修、多模型路由与网关排障、考前极速知识蒸馏。

[![Skills](https://img.shields.io/badge/Skills-4-111111?style=flat-square)](#skills-一览)
[![Compatible](https://img.shields.io/badge/Works%20with-Antigravity%20%7C%20Claude%20Code%20%7C%20Codex%20%7C%20Cursor-2f6feb?style=flat-square)](#快速安装)
[![License: MIT](https://img.shields.io/badge/License-MIT-2ea043?style=flat-square)](./LICENSE)

---

## 为什么做这个仓库

相比于在硬盘里囤积上百个吃灰的通用提示词，真正能拉开效率差距的，往往是**每天高频触发、从真实踩坑里长出来的 3–5 条个人协议**。

这 4 个 Skill 遵循通用的 `SKILL.md`（YAML Frontmatter + Markdown）规范，开箱兼容 **Antigravity、Claude Code、Codex、Cursor** 等主流 AI Agent 客户端。

---

## Skills 一览

| Skill | 解决的核心痛点 | 核心机制 | 详情 |
| :--- | :--- | :--- | :--- |
| **`my-collab-protocol`** | 改错本地/远程环境、私自升级破坏兼容、交付找不到文件、凭据裸奔 | 5 大防翻车铁律（环境锁 / 禁静默升级 / 只读分级确认 / 落盘核验 / 脱敏）+ 交付口述速记卡 | [SKILL.md](./skills/my-collab-protocol/SKILL.md) |
| **`zero-format-loss-docx`** | 修改论文/模板 `.docx` 时破坏封面、页眉页脚、分节页码与表格；AI 腔与翻译腔过重；润色易编造数据 | 三档语域路由 + 信息守恒防过改 + OOXML Run 级原地精修 + 18 类分层去 AI 味图谱 + 零依赖 Python 双验收脚本 | [SKILL.md](./skills/zero-format-loss-docx/SKILL.md) |
| **`multi-model-triage`** | 多模型切换混乱、为临时识图改坏主力模型、中转站报 401/400 无从排查 | 主力/视觉隔离硬规则 + 4 角色多 Agent 分工 + 网络/协议/模型后缀/覆盖 4 步只读诊断树 | [SKILL.md](./skills/multi-model-triage/SKILL.md) |
| **`course-cram-distiller`** | 考前复习资料冗长、PDF 单页速查卡出现方框乱码、背原题不真懂 | 范围权重锁定 + 速懂手册/高密度单页 Cheat Sheet 双形态（零方框规范）+ 同构变式刷题闭环 | [SKILL.md](./skills/course-cram-distiller/SKILL.md) |

---

## 快速安装

### 方式一：使用 Agent Skills CLI 一键安装（推荐）

```bash
npx skills add changhe577-svg/personal-agent-skills
```

### 方式二：克隆仓库并使用跨平台安全安装脚本

安装脚本默认运行在 **安全只读预览模式（Dry-Run）**，先打印目标目录确认无误后，传入 `-Apply` / `--apply` 才会真正复制。

**Windows (PowerShell)**

```powershell
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills

# 1. 安全只读预览目标路径
.\scripts\install.ps1 -Target antigravity

# 2. 确认后安装（支持 antigravity | claude | codex | cursor | all）
.\scripts\install.ps1 -Target antigravity -Apply
```

**macOS / Linux (Bash)**

```bash
git clone https://github.com/changhe577-svg/personal-agent-skills.git
cd personal-agent-skills

# 1. 安全只读预览目标路径
bash ./scripts/install.sh --target=claude

# 2. 确认后安装（支持 antigravity | claude | codex | cursor | all）
bash ./scripts/install.sh --target=claude --apply
```

### 方式三：按需复制单个 Skill

直接把 `skills/<skill-name>` 整个目录复制到对应客户端的技能目录即可：

- **Antigravity**: `~/.gemini/config/skills/`
- **Claude Code**: `~/.claude/skills/`
- **Codex**: `~/.codex/skills/`
- **Cursor**: `~/.cursor/skills/`

---

## 使用示例

安装完成后，在日常对话中自然触发即可，无需记忆复杂斜杠命令：

- **协作防翻车**：*“帮我排查下服务器上的代理配置，别动我本地环境，先只读诊断给方案。”* → 自动命中 `my-collab-protocol`
- **保格式论文精修**：*“对照这份 AIGC 报告把正文标红段落去一下 AI 味，绝对不要破坏学校模板的封面、页眉和页码。”* → 自动命中 `zero-format-loss-docx`
- **多模型与网关排障**：*“这个中转站一直报 400 model does not exist，帮我只读查一下协议路径和模型后缀，别改我的主力配置。”* → 自动命中 `multi-model-triage`
- **考前极速蒸馏**：*“只考第 1、3、4、6 章，把这几份 PPT 和历年真题蒸馏成一份零基础复习手册 + 一张纯黑 A4 三栏单页速查卡，再出 10 道变式题测我。”* → 自动命中 `course-cram-distiller`

---

## 仓库结构

```text
personal-agent-skills/
├── README.md
├── LICENSE
├── .gitignore
├── scripts/
│   ├── install.ps1                    # Windows PowerShell 安全预览 / 安装器
│   └── install.sh                     # macOS / Linux Bash 安全预览 / 安装器
└── skills/
    ├── my-collab-protocol/
    │   └── SKILL.md                   # 个人 AI 协作总协议与 5 大防翻车铁律
    ├── zero-format-loss-docx/
    │   ├── SKILL.md                   # 零格式破坏 Word 精修与分层降 AI 味主协议
    │   ├── references/
    │   │   ├── de-ai-patterns.md      # 5 大维度 18 类中文/学术去 AI 味模式与保留边界图谱
    │   │   └── ooxml-editing.md       # OOXML Run 级保格式精修与无 python-docx 兜底细则
    │   └── scripts/
    │       └── docx_audit.py          # 纯 Python 标准库只读体检、AI 痕迹预检与双验收脚本
    ├── multi-model-triage/
    │   └── SKILL.md                   # 多模型视觉隔离与 API 网关 4 步诊断树
    └── course-cram-distiller/
        └── SKILL.md                   # 考前极速蒸馏与零乱码单页速查卡流水线
```

---

## License

本项目采用 [MIT License](./LICENSE) 开源，欢迎 Fork 并按自己的工作流二次定制。
