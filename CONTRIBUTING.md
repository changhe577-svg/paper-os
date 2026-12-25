# Contributing to Paper OS

感谢你愿意参与打磨 **Paper OS**！本项目坚持「**极轻低上下文 + 纯 Python ≥ 3.10 标准库 + TDD 回归验证 + 诚实口径**」四项工程红线。

## 提交 PR 前必检清单

1. **零第三方依赖**：`skills/paper-os/scripts/` 下全部脚本仅允许使用 Python ≥ 3.10 标准库，禁止引入 `pandas`/`matplotlib`/`python-docx`/`requests` 等外部强依赖。
2. **低上下文预算**：
   - `skills/paper-os/SKILL.md` 严格 **≤ 120 行**；
   - `skills/paper-os/references/01..06-*.md` 每份严格 **≤ 160 行**。
3. **TDD 回归测试**：每项缺陷修复或新功能都需在 `tests/` 补充离线可复现的 `unittest` 用例（网络功能使用本地 Mock HTTP Server）。
4. **绝不覆写输入文件 & 零隐私泄露**：任何脚本不得覆写输入路径；严禁提交真实论文数据、本机绝对路径、邮箱凭据、API Key 或真实 IP。
5. **运行全量本地门禁**：
   ```bash
   python -B scripts/validate_repo.py
   python -B -m unittest discover -s tests -v
   ```
6. **示例图同步**：如修改了 `render_chart.py` 或示例数据，请运行 `python -B scripts/generate_showcase.py` 刷新 `examples/figures/` 并确保与 README 命令一致。
