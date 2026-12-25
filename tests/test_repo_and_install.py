#!/usr/bin/env python3
"""
paper-os 仓库一致性、插件清单与安装脚本回归测试（纯标准库）。
覆盖 Issue #11（Stage 5 产物文件名统一）、#12（安装脚本拒绝未知参数 + 覆盖前备份）、#25（Cursor 清单 skills 字段）。
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


class TestRepoAndInstall(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_home = Path(tempfile.mkdtemp(prefix="test_paper_os_install_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_home, ignore_errors=True)

    # --- Issue #11: Stage 5 产物文件名全仓统一 ---
    def test_stage5_artifact_filename_consistent_across_docs(self) -> None:
        targets = [
            ROOT / "skills" / "paper-os" / "SKILL.md",
            ROOT / "README.md",
            ROOT / "README.en.md",
            ROOT / "skills" / "paper-os" / "references" / "05-review-and-de-ai.md",
        ]
        for path in targets:
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("05_review_and_deai.md", text, f"{path.name} 残留旧文件名")
            self.assertIn("05_review_report.md", text, f"{path.name} 缺少统一文件名 05_review_report.md")

    # --- Issue #25: Cursor 插件清单含有效 skills 路径字段 ---
    def test_cursor_plugin_manifest_declares_skills_path(self) -> None:
        cursor_json = ROOT / ".cursor-plugin" / "plugin.json"
        data = json.loads(cursor_json.read_text(encoding="utf-8"))
        skills_field = data.get("skills")
        self.assertTrue(skills_field, ".cursor-plugin/plugin.json 必须声明 skills 路径字段")
        if isinstance(skills_field, list):
            for entry in skills_field:
                self.assertTrue((ROOT / entry).exists(), f"路径不存在: {entry}")
        else:
            self.assertTrue((ROOT / str(skills_field)).exists(), f"路径不存在: {skills_field}")

    # --- Issue #12: install.sh 未知参数报错退出 + 覆盖前自动备份 ---
    def test_install_sh_unknown_arg_and_backup_on_overwrite(self) -> None:
        bash = shutil.which("bash")
        if not bash:
            git_exe = shutil.which("git")
            candidates = []
            if git_exe:
                git_root = Path(git_exe).resolve().parent.parent
                candidates.extend([git_root / "bin" / "bash.exe", git_root / "usr" / "bin" / "bash.exe"])
            candidates.append(Path(os.environ.get("ProgramFiles", "")) / "Git" / "bin" / "bash.exe")
            for cand in candidates:
                if cand.is_file():
                    bash = str(cand)
                    break
        if not bash:
            self.skipTest("当前环境无 bash")
        script = str(ROOT / "scripts" / "install.sh")
        env = dict(os.environ)
        env["HOME"] = str(self.tmp_home)

        # 未知参数必须报错非零
        bad = subprocess.run(
            [bash, script, "--bogus-flag"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertNotEqual(bad.returncode, 0, "install.sh 未拒绝未知参数 --bogus-flag")

        # 首次安装 -> 放入自定义标记文件 -> 二次覆盖安装应先备份
        first = subprocess.run(
            [bash, script, "--target=claude", "--apply"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertEqual(first.returncode, 0, first.stdout + first.stderr)
        installed_dir = self.tmp_home / ".claude" / "skills" / "paper-os"
        marker = installed_dir / "USER_CUSTOM_NOTE.txt"
        marker.write_text("do-not-lose-me", encoding="utf-8")

        second = subprocess.run(
            [bash, script, "--target=claude", "--apply"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertEqual(second.returncode, 0, second.stdout + second.stderr)
        self.assertIn("BACKUP", second.stdout.upper())
        # 验证备份中保留了用户的自定义文件
        backup_root = self.tmp_home / ".paper-os-backups"
        found_markers = list(backup_root.rglob("USER_CUSTOM_NOTE.txt")) if backup_root.exists() else []
        self.assertTrue(len(found_markers) >= 1, "二次覆盖安装未在备份目录保留旧文件")

    # --- Issue #12: install.ps1 未知参数报错退出 + 覆盖前自动备份 ---
    def test_install_ps1_unknown_arg_and_backup_on_overwrite(self) -> None:
        pwsh = shutil.which("powershell") or shutil.which("pwsh")
        if not pwsh:
            self.skipTest("当前环境无 PowerShell")
        script = str(ROOT / "scripts" / "install.ps1")
        env = dict(os.environ)
        env["USERPROFILE"] = str(self.tmp_home)

        bad = subprocess.run(
            [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-BogusFlag"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertNotEqual(bad.returncode, 0, "install.ps1 未拒绝未知参数 -BogusFlag")

        first = subprocess.run(
            [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-Target", "antigravity", "-Apply"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertEqual(first.returncode, 0, first.stdout + first.stderr)
        installed_dir = self.tmp_home / ".gemini" / "config" / "skills" / "paper-os"
        marker = installed_dir / "USER_CUSTOM_NOTE.txt"
        marker.write_text("do-not-lose-me", encoding="utf-8")

        second = subprocess.run(
            [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-Target", "antigravity", "-Apply"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
        )
        self.assertEqual(second.returncode, 0, second.stdout + second.stderr)
        self.assertIn("BACKUP", second.stdout.upper())
        # 硬验收：安装产物完整存在（防 PS 5.1 -LiteralPath + -Include 静默清空全部文件）
        self.assertTrue((installed_dir / "SKILL.md").is_file(), "install.ps1 安装后缺失 SKILL.md")
        for py_name in ("_common.py", "docx_audit.py", "profile_data.py", "render_chart.py", "verify_refs.py"):
            self.assertTrue((installed_dir / "scripts" / py_name).is_file(), f"install.ps1 安装后缺失 scripts/{py_name}")
        self.assertEqual(list(installed_dir.rglob("*.pyc")), [])
        self.assertEqual(list(installed_dir.rglob("__pycache__")), [])
        backup_root = self.tmp_home / ".paper-os-backups"
        found_markers = list(backup_root.rglob("USER_CUSTOM_NOTE.txt")) if backup_root.exists() else []
        self.assertTrue(len(found_markers) >= 1, "PowerShell 二次覆盖安装未在备份目录保留旧文件")

    # --- Issue #2 #2/#3/#4/#5/#7: 无硬编码默认邮箱 / Python>=3.10 / 口径准确 / prompt-lite 同步 / CI 矩阵 ---
    def test_issue2_docs_scripts_and_ci_hygiene(self) -> None:
        # 1) 脚本源码绝不得硬编码作者个人邮箱
        scripts_dir = ROOT / "skills" / "paper-os" / "scripts"
        for py in scripts_dir.glob("*.py"):
            src = py.read_text(encoding="utf-8")
            self.assertNotIn("changhe577@gmail.com", src, f"{py.name} 不得硬编码作者个人邮箱")
            self.assertIn("sys.version_info < (3, 10)", src, f"{py.name} 缺少 Python >= 3.10 显式版本检查")

        # 2) README / README.en / SKILL.md 明确声明 Python >= 3.10，且不使用过头的「全程只读」
        readme_zh = (ROOT / "README.md").read_text(encoding="utf-8")
        readme_en = (ROOT / "README.en.md").read_text(encoding="utf-8")
        skill_md = (ROOT / "skills" / "paper-os" / "SKILL.md").read_text(encoding="utf-8")
        for label, txt in (("README.md", readme_zh), ("README.en.md", readme_en), ("SKILL.md", skill_md)):
            self.assertIn("3.10", txt, f"{label} 须明确声明 Python >= 3.10")
        self.assertNotIn("全程只读", readme_zh, "README.md 不应使用过头的「全程只读」表述")
        self.assertNotIn("单轮稳定 4k–12k Token", readme_zh, "README.md 应使用实测估算/设计目标口径")
        self.assertTrue("设计目标" in readme_zh or "实测" in readme_zh)

        # 3) dist/prompt-lite.md 同步 Cronbach α、知网 .bib/.ris 导入与零依赖出图能力
        lite = (ROOT / "dist" / "prompt-lite.md").read_text(encoding="utf-8")
        self.assertIn("Cronbach", lite)
        self.assertIn("import-bib", lite)
        self.assertIn("render_chart.py", lite)

        # 4) CI workflow 覆盖 Python 3.10/3.11/3.12 与多平台矩阵
        wf = (ROOT / ".github" / "workflows" / "validate.yml").read_text(encoding="utf-8")
        for token in ("3.10", "3.11", "3.12", "ubuntu-latest", "windows-latest", "macos-latest"):
            self.assertIn(token, wf, f"validate.yml 缺少矩阵项: {token}")

    # --- Issue #2 复测回归: 全部 4 个核心脚本及其子命令 --help 均须退出码 0 ---
    def test_all_scripts_and_subcommands_help_exit_zero(self) -> None:
        scripts_dir = ROOT / "skills" / "paper-os" / "scripts"
        cases = [
            ("verify_refs.py", []),
            ("verify_refs.py", ["check-doi"]),
            ("verify_refs.py", ["search-title"]),
            ("verify_refs.py", ["import-bib"]),
            ("verify_refs.py", ["audit-docx"]),
            ("verify_refs.py", ["format"]),
            ("profile_data.py", []),
            ("render_chart.py", []),
            ("render_chart.py", ["bar"]),
            ("render_chart.py", ["strip"]),
            ("render_chart.py", ["line"]),
            ("render_chart.py", ["scatter"]),
            ("render_chart.py", ["heatmap"]),
            ("docx_audit.py", []),
            ("docx_audit.py", ["inspect"]),
            ("docx_audit.py", ["scan"]),
            ("docx_audit.py", ["patch"]),
            ("docx_audit.py", ["verify"]),
            ("docx_audit.py", ["embed-svg"]),
            ("docx_audit.py", ["word-count"]),
        ]
        for script_name, subcmd in cases:
            proc = subprocess.run(
                [sys.executable, "-B", str(scripts_dir / script_name), *subcmd, "--help"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            self.assertEqual(
                proc.returncode,
                0,
                f"{script_name} {' '.join(subcmd)} --help 失败: {proc.stderr}",
            )
            self.assertIn("usage:", proc.stdout.lower())

    # --- Issue #4 #3/#4/#8: 组装规范、字数门禁与 state.json key_stats 约定 ---
    def test_issue4_assembly_guide_word_gate_and_state_schema(self) -> None:
        skill_md = (ROOT / "skills" / "paper-os" / "SKILL.md").read_text(encoding="utf-8")
        ref04 = (ROOT / "skills" / "paper-os" / "references" / "04-drafting-and-voice.md").read_text(encoding="utf-8")
        ref06 = (ROOT / "skills" / "paper-os" / "references" / "06-docx-and-defense.md").read_text(encoding="utf-8")
        self.assertIn("key_stats", skill_md)
        self.assertIn("target_words", skill_md)
        self.assertIn("word-count", ref04)
        self.assertIn("embed-svg", ref06)
        self.assertTrue("组装" in ref06 and "表题" in ref06)

    # --- Issue #5: 匿名化真实试跑、四轮对抗审计链接、中文差异化卖点与双语同步 ---
    def test_issue5_bilingual_readme_differentiation_and_audit_links(self) -> None:
        readme_zh = (ROOT / "README.md").read_text(encoding="utf-8")
        readme_en = (ROOT / "README.en.md").read_text(encoding="utf-8")
        for url in (
            "https://github.com/changhe577-svg/paper-os/issues/1",
            "https://github.com/changhe577-svg/paper-os/issues/2",
            "https://github.com/changhe577-svg/paper-os/issues/3",
            "https://github.com/changhe577-svg/paper-os/issues/4",
        ):
            self.assertIn(url, readme_zh, f"README.md 缺少公开审计链接: {url}")
            self.assertIn(url, readme_en, f"README.en.md 缺少公开审计链接: {url}")
        for token in ("17 / 25", "SERVQUAL", "E-S-QUAL", "20.0", "2.0"):
            self.assertIn(token, readme_zh)
            self.assertIn(token, readme_en)
        self.assertIn("中文毕业论文踩坑", readme_zh)
        self.assertIn("Built for Chinese Thesis Constraints", readme_en)
        # 严格校验口径无夸大（不承诺绕过检测，import-bib 明确不核真）
        self.assertIn("不保证绕过任何第三方检测工具", readme_zh)
        self.assertIn("仅查完整性", readme_zh)

    # --- Issue #7: 安装脚本统一默认值/空格参数/备份修剪/无__pycache__、CI 3.13 + SHA Pin、walkthrough 与治理文件 ---
    def test_issue7_installers_ci_walkthrough_and_governance(self) -> None:
        sh_txt = (ROOT / "scripts" / "install.sh").read_text(encoding="utf-8")
        ps_txt = (ROOT / "scripts" / "install.ps1").read_text(encoding="utf-8")
        # 默认目标对齐为 claude
        self.assertIn('TARGET="claude"', sh_txt)
        self.assertIn('$Target = "claude"', ps_txt)
        self.assertIn("__pycache__", sh_txt)
        self.assertIn("__pycache__", ps_txt)
        self.assertIn("KEEP_BACKUPS", sh_txt)
        self.assertIn("KeepBackups", ps_txt)

        # CI 含 Python 3.13、SHA pin 与真 --apply 验证
        wf = (ROOT / ".github" / "workflows" / "validate.yml").read_text(encoding="utf-8")
        self.assertIn('"3.13"', wf)
        self.assertIn("actions/checkout@11d5960a326750d5838078e36cf38b85af677262", wf)
        self.assertIn("actions/setup-python@a26af69be951a213d495a4c3e4e4022e16d87065", wf)
        self.assertIn("--apply", wf)
        self.assertIn("-Apply", wf)

        # walkthrough 不再引用不存在的 coldchain_exp.csv，且完整覆盖 Stage 1..6
        wt = (ROOT / "examples" / "end-to-end-walkthrough.md").read_text(encoding="utf-8")
        self.assertNotIn("coldchain_exp.csv", wt)
        for st in ("Stage 1", "Stage 2", "Stage 3", "Stage 4", "Stage 5", "Stage 6"):
            self.assertIn(st, wt)
        self.assertIn("examples/data/experiment_small_n.csv", wt)

        # 正式展示生成器与建议级治理文件存在
        for rel in (
            "scripts/generate_showcase.py",
            "CONTRIBUTING.md",
            "SECURITY.md",
            ".github/ISSUE_TEMPLATE/bug_report.md",
            ".github/ISSUE_TEMPLATE/feature_request.md",
            ".github/pull_request_template.md",
        ):
            self.assertTrue((ROOT / rel).is_file(), f"缺少文件: {rel}")
        self.assertIn("paper_workspace/", (ROOT / ".gitignore").read_text(encoding="utf-8"))

        # .codex-plugin/plugin.json 不再无条件承诺 300 DPI（准确说明 SVG 矢量或 300 DPI matplotlib）
        codex_json = (ROOT / ".codex-plugin" / "plugin.json").read_text(encoding="utf-8")
        self.assertIn("SVG", codex_json)

        # 实测 install.sh 支持空格参数 --target claude 且不拷贝 __pycache__
        bash = shutil.which("bash")
        if not bash:
            git_exe = shutil.which("git")
            if git_exe:
                cand = Path(git_exe).resolve().parent.parent / "bin" / "bash.exe"
                if cand.is_file():
                    bash = str(cand)
        if bash:
            env = dict(os.environ)
            env["HOME"] = str(self.tmp_home)
            r_space = subprocess.run(
                [bash, str(ROOT / "scripts" / "install.sh"), "--target", "claude", "--keep-backups", "2", "--apply"],
                capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
            )
            self.assertEqual(r_space.returncode, 0, r_space.stdout + r_space.stderr)
            inst = self.tmp_home / ".claude" / "skills" / "paper-os"
            self.assertTrue((inst / "SKILL.md").is_file())
            self.assertEqual(list(inst.rglob("__pycache__")), [])

    # --- v3.4.0: 双语 README 保留概念图并内嵌带菱形判断节点的 GitHub 原生 Mermaid 0→1 流程图 ---
    def test_workflow_concept_art_and_mermaid_flowchart(self) -> None:
        import re

        self.assertTrue((ROOT / "assets" / "workflow-showcase.jpg").is_file())
        for fname in ("README.md", "README.en.md"):
            txt = (ROOT / fname).read_text(encoding="utf-8")
            self.assertIn("./assets/workflow-showcase.jpg", txt, f"{fname} 未保留概念图引用")
            m = re.search(r"```mermaid\s*\r?\n(.*?)\r?\n```", txt, re.DOTALL)
            self.assertIsNotNone(m, f"{fname} 缺少 Mermaid 代码块")
            mmd = m.group(1)
            self.assertIn("flowchart TD", mmd)
            # 确认至少包含 5 个标准菱形判断框 { "..." }
            diamonds = re.findall(r'\w+\{"[^"]+"\}', mmd)
            self.assertGreaterEqual(len(diamonds), 5, f"{fname} 菱形判断节点不足: {len(diamonds)}")
            for token in (
                "Stage 1",
                "Stage 2",
                "Stage 3",
                "Stage 4",
                "Stage 5",
                "Stage 6",
                "paper_workspace/state.json",
                "verify_refs.py",
                "profile_data.py",
                "render_chart.py",
                "docx_audit.py",
            ):
                self.assertIn(token, mmd, f"{fname} Mermaid 流程图缺少: {token}")


if __name__ == "__main__":
    unittest.main()
