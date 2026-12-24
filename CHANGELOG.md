# Changelog

本文件记录 `zero-format-loss-docx` 的所有重要版本演进。格式遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本规范。

## [2.0.0] - 2026-12-24

### 核心重构（单品聚焦）
- **仓库聚焦**：将本仓库收敛为专注 `zero-format-loss-docx` 的垂直单品开源项目，移除早期合集中的其余 3 个无关 Skill，集中打磨中文/学术 `.docx` 零格式破坏精修与分层去 AI 味体验。
- **渐进式披露架构**：主文件 [SKILL.md](./skills/zero-format-loss-docx/SKILL.md) 升级为 v2.0.0，按需拆分 [references/de-ai-patterns.md](./skills/zero-format-loss-docx/references/de-ai-patterns.md) 与 [references/ooxml-editing.md](./skills/zero-format-loss-docx/references/ooxml-editing.md)。

### 新增能力
- **4 级冲突仲裁与防提示词注入**：明确 `格式零破坏 > 信息守恒零造假 > 语域与作者声音 > 去 AI 味规则` 优先级，修复旧版“禁造假但示范造数据”的内部矛盾。
- **三档语域路由 + 防过改红线**：区分 A 档学术论文/开题、B 档实训/调研报告、C 档商业方案/策划书；引入绝对不动区、不作为改写理由清单与适度自然噪声预算。
- **5 大维度 18 类去 AI 味模式图谱**：每类均配备“改写前 / 改写后 / 保留边界”三联示范（严守信息守恒，不凭空编造数据），支持 `.docx` 原地精修与纯文本/Markdown 轻量双输入模式。
- **零依赖 Python 审计与双验收脚本**：新增 [scripts/docx_audit.py](./skills/zero-format-loss-docx/scripts/docx_audit.py)（纯标准库，无需 `python-docx`），提供 `inspect`、`scan`、`verify` 三大只读子命令，自动核验分节/页眉页脚/页码域/表格/图片完整性与**数字/年份守恒**。
- **无 `python-docx` 纯标准库原地改写手册**：在 `ooxml-editing.md` 补充 `zipfile + ElementTree` 双路径实操代码，保护图片、公式、域代码与脚注节点。
- **多生态插件清单、网页版、测试与 CI**：新增 `.claude-plugin/`、`.codex-plugin/`、`.cursor-plugin/`、`dist/prompt-lite.md`、`examples/before-after.md`、`scripts/validate_repo.py`、`tests/test_docx_audit.py` 与 `.github/workflows/validate.yml`。

### 修复
- 修复 [scripts/install.ps1](./scripts/install.ps1) 在目标 Skill 目录已存在时重复执行 `-Apply` 产生一层嵌套目录的问题。
- 在 `.gitignore` 中补充 `__pycache__/` 与 `*.py[cod]` 忽略规则。

## [1.0.0] - 2026-12-24

- 初始版本发布：47 行基础版 `zero-format-loss-docx/SKILL.md` 与基础跨平台安装脚本。
