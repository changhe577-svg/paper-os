#!/usr/bin/env python3
"""
零依赖全仓一致性与发布前质量门禁校验器。

校验项：
1. skills/zero-format-loss-docx/SKILL.md YAML Frontmatter 与版本号；
2. .claude-plugin / .codex-plugin / .cursor-plugin JSON 语法、版本号与 SKILL.md 一致性、声明路径存在性；
3. references/de-ai-patterns.md 中 18 类模式编号完整且无重复；
4. 所有 Markdown 文档中的相对链接（./...）零断链；
5. assets/*.svg 为合法 XML 且声明 viewBox；
6. 全仓零本机用户路径、密钥、明文凭据或隐私泄露。
"""

from __future__ import annotations

import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / "skills" / "zero-format-loss-docx"
SKILL_MD = SKILL_DIR / "SKILL.md"


def fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    raise SystemExit(1)


def read_utf8(path: Path) -> str:
    if not path.is_file():
        fail(f"缺失必要文件: {path.relative_to(ROOT)}")
    return path.read_text(encoding="utf-8")


def check_skill_frontmatter() -> str:
    text = read_utf8(SKILL_MD)
    m = re.match(r"\A---\r?\n(.*?)\r?\n---\r?\n", text, re.DOTALL)
    if not m:
        fail("skills/zero-format-loss-docx/SKILL.md 缺少合法 YAML Frontmatter")
    fm = m.group(1)
    if not re.search(r"(?m)^name:\s*zero-format-loss-docx\s*$", fm):
        fail("SKILL.md Frontmatter 的 name 必须为 zero-format-loss-docx")
    if not re.search(r"(?m)^description:\s*\S+", fm):
        fail("SKILL.md Frontmatter 缺少 description")
    if not re.search(r"(?m)^license:\s*MIT\s*$", fm):
        fail("SKILL.md Frontmatter 缺少 license: MIT")
    vm = re.search(r'(?m)^\s*version:\s*"([^"]+)"\s*$', fm)
    if not vm:
        fail("SKILL.md Frontmatter 缺少 metadata.version")
    version = vm.group(1)
    print(f"[OK] SKILL.md Frontmatter 合法 (version={version})")
    return version


def check_plugin_manifests(expected_version: str) -> None:
    plugin_files = [
        ROOT / ".claude-plugin" / "plugin.json",
        ROOT / ".codex-plugin" / "plugin.json",
        ROOT / ".cursor-plugin" / "plugin.json",
    ]
    for pf in plugin_files:
        data = json.loads(read_utf8(pf))
        if data.get("name") != "zero-format-loss-docx":
            fail(f"{pf.relative_to(ROOT)} 的 name 不匹配")
        if data.get("version") != expected_version:
            fail(f"{pf.relative_to(ROOT)} 版本号 {data.get('version')} 与 SKILL.md ({expected_version}) 不一致")
        if data.get("license") != "MIT":
            fail(f"{pf.relative_to(ROOT)} license 不为 MIT")
        skills_ref = data.get("skills")
        if isinstance(skills_ref, list):
            for s in skills_ref:
                if not (ROOT / s).exists():
                    fail(f"{pf.relative_to(ROOT)} 引用的 skills 路径不存在: {s}")
        elif isinstance(skills_ref, str):
            if not (ROOT / skills_ref).exists():
                fail(f"{pf.relative_to(ROOT)} 引用的 skills 路径不存在: {skills_ref}")

    mkt_path = ROOT / ".claude-plugin" / "marketplace.json"
    mkt = json.loads(read_utf8(mkt_path))
    plugins = mkt.get("plugins", [])
    if not plugins or plugins[0].get("version") != expected_version:
        fail(".claude-plugin/marketplace.json 缺少匹配版本号的插件条目")
    for s in plugins[0].get("skills", []):
        if not (ROOT / s).exists():
            fail(f"marketplace.json 引用的 skills 路径不存在: {s}")
    print(f"[OK] 4 份多端插件清单均合法且与 v{expected_version} 同步")


def check_patterns_catalog() -> None:
    pat_md = read_utf8(SKILL_DIR / "references" / "de-ai-patterns.md")
    codes = re.findall(r"(?m)^###\s+([A-E]\d+)\.", pat_md)
    expected = [
        "A1", "A2", "A3", "A4",
        "B1", "B2", "B3", "B4",
        "C1", "C2", "C3",
        "D1", "D2", "D3", "D4",
        "E1", "E2", "E3",
    ]
    if codes != expected:
        fail(f"de-ai-patterns.md 模式编号不一致: got={codes}, expected={expected}")
    print(f"[OK] de-ai-patterns.md 完整覆盖 18 类模式 ({codes[0]}..{codes[-1]})")


def check_markdown_links() -> None:
    md_files = sorted(ROOT.rglob("*.md"))
    link_re = re.compile(r"(?:!?\[[^\]]*\]|src=)\(?['\"]?(\./[^)'\"#\s]+)")
    checked = 0
    for md in md_files:
        if ".git" in md.parts:
            continue
        txt = read_utf8(md)
        for m in link_re.finditer(txt):
            rel = m.group(1)
            target = (md.parent / rel).resolve()
            if not target.exists():
                fail(f"{md.relative_to(ROOT)} 存在断链: {rel}")
            checked += 1
    print(f"[OK] 全部 {len(md_files)} 个 Markdown 文件中的 {checked} 处相对链接均有效")


def check_svgs() -> None:
    svgs = sorted((ROOT / "assets").glob("*.svg"))
    if len(svgs) < 2:
        fail("assets/ 目录下缺少必要的 SVG 视觉图（预期至少 2 张）")
    for svg in svgs:
        try:
            root = ET.fromstring(read_utf8(svg))
        except ET.ParseError as exc:
            fail(f"SVG XML 语法无效 {svg.relative_to(ROOT)}: {exc}")
        if "viewBox" not in root.attrib:
            fail(f"SVG 缺少 viewBox 属性: {svg.relative_to(ROOT)}")
    print(f"[OK] {len(svgs)} 张 SVG 矢量图均通过 XML 与 viewBox 校验")


def check_single_skill_focus() -> None:
    skill_dirs = sorted(p.name for p in (ROOT / "skills").iterdir() if p.is_dir())
    if skill_dirs != ["zero-format-loss-docx"]:
        fail(f"仓库应聚焦单品 zero-format-loss-docx，当前 skills/ 目录包含: {skill_dirs}")
    print("[OK] skills/ 目录单品聚焦校验通过")


def check_privacy_and_hygiene() -> None:
    forbidden = [
        ("local_user_path", re.compile(r"C:\\Users\\|/Users/[^/\s]+/|50907", re.IGNORECASE)),
        ("api_secret", re.compile(r"(?:sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,}|AIza[0-9A-Za-z\-_]{20,}|AKIA[0-9A-Z]{16})")),
        ("ipv4", re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")),
    ]
    for p in sorted(ROOT.rglob("*")):
        if ".git" in p.parts or "__pycache__" in p.parts or not p.is_file():
            continue
        if p.name == "validate_repo.py":
            continue
        if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".gif", ".ico", ".pyc"}:
            continue
        txt = p.read_text(encoding="utf-8", errors="ignore")
        for label, rx in forbidden:
            m = rx.search(txt)
            if m:
                fail(f"检测到敏感/隐私内容 ({label}) 于 {p.relative_to(ROOT)}: {m.group(0)}")
    print("[OK] 全仓隐私与凭据零泄露检查通过")


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    version = check_skill_frontmatter()
    check_single_skill_focus()
    check_plugin_manifests(version)
    check_patterns_catalog()
    check_markdown_links()
    check_svgs()
    check_privacy_and_hygiene()
    print("\n=== ALL REPOSITORY CHECKS PASSED ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
