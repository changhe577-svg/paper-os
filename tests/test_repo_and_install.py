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
        backup_root = self.tmp_home / ".paper-os-backups"
        found_markers = list(backup_root.rglob("USER_CUSTOM_NOTE.txt")) if backup_root.exists() else []
        self.assertTrue(len(found_markers) >= 1, "PowerShell 二次覆盖安装未在备份目录保留旧文件")


if __name__ == "__main__":
    unittest.main()
