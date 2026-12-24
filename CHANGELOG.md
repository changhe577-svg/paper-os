# Changelog

本文件记录 `paper-zero-to-one` 的所有重要版本演进。格式遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本规范。

## [3.0.0] - 2026-12-24

### 架构跃升：论文从 0 到 1 全流程一体化工作台（`paper-zero-to-one`）
- **端到端 6 阶段融合**：将原有的单一 `.docx` 去 AI 味技能升维为覆盖 **选题聚焦与文献核验 → 反防御性论证大纲 → 数据剖析与出版级科研图表/三线表 → 分章撰写与双语摘要 → 三视角模拟盲审与 18 类分层去 AI 味 → OOXML 零格式破坏模板终稿与答辩包** 的全流程工作台，支持从 0 起步或任意阶段中途切入。
- **四层低上下文防膨胀架构**：
  - 主控 `SKILL.md` 硬控 **≤ 120 行**，6 份阶段参考手册（`references/01..06`）每份硬控 **≤ 160 行** 并按阶段互斥加载（纳入 `validate_repo.py` CI 硬门禁）；
  - 引入外置项目状态机 `paper_workspace/state.json`（< 800 Token），支持阶段落盘与跨会话断点续跑；
  - 正文采用分章切片写入 + 200 字衔接摘要；模拟盲审与去 AI 味隔离在独立上下文执行；
  - 全部本地脚本采用「终端紧凑摘要 + `--out *.json` 落盘明细」模式，将单轮有效上下文稳定控制在 4k–12k Token。

### 新增零依赖 Python 工程脚本（纯标准库）
- [scripts/verify_refs.py](./skills/paper-zero-to-one/scripts/verify_refs.py)：Crossref / OpenAlex 只读真伪核验、GB/T 7714-2015 / APA 7.0 / BibTeX 格式化、以及离线 `.docx` 正文 `[1]` 引用与文末参考文献一致性审计。
- [scripts/profile_data.py](./skills/paper-zero-to-one/scripts/profile_data.py)：自动兼容 UTF-8 / BOM / GB18030 中文 CSV 数据剖析（描述统计、偏度、IQR 异常值、分组样本量、Pearson 相关矩阵）+ 科研选图顾问与小样本/错误图型主动拦截。
- [scripts/docx_audit.py](./skills/paper-zero-to-one/scripts/docx_audit.py)：在保留既有结构零破坏、锁定段守恒、终稿洁净化与数字守恒核验的基础上，新增**图表题注编号连续性与正文交叉引用一致性核查**及统一 `--out` 落盘模式。

### 视觉、测试与生态升级
- 使用 Google Flow 生成高质感 16:9 出版级静态视觉配图（`assets/hero-banner.jpg`、`assets/workflow-showcase.jpg`）替换旧手写 SVG。
- 新增 3 套完整零依赖回归测试（`tests/test_docx_audit.py`、`tests/test_profile_data.py`、`tests/test_verify_refs.py`），并同步更新多端插件清单（Claude / Codex / Cursor）、跨平台安装脚本、中英双语 README 与 GitHub Actions CI。

## [2.0.0] - 2026-12-24

- 收敛为单品仓库 `zero-format-loss-docx` v2.0.0：引入 5 维 18 类去 AI 味模式图谱、OOXML 双路径精修手册与零依赖 `docx_audit.py`，并修复 `scripts/install.ps1` 覆盖嵌套问题。

## [1.0.0] - 2026-12-24

- 初始版本发布。
