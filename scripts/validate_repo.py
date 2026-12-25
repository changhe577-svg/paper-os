#!/usr/bin/env python3
"""
paper-os 全仓一致性与低上下文预算硬门禁校验器（纯标准库）。

校验项：
1. skills/paper-os/SKILL.md YAML Frontmatter、版本号与行数硬上限（≤ 120 行）；
2. 6 份阶段参考手册完整存在，且每份严格满足低上下文行数硬上限（≤ 160 行）；
3. 4 个零依赖 Python（≥ 3.10）脚本全部存在且可 py_compile 语法编译，且不含作者个人邮箱硬编码；
4. 4 份多端插件清单（Claude / Codex / Cursor）JSON 合法、版本号一致、引用路径有效；
5. 全部 Markdown 相对链接（./...）零断链；
6. assets/ 下 2 张高质感 PNG/JPG 视觉主图存在、非空且具备合法图像文件头；
7. 全仓零本机用户路径、密钥、明文凭据或隐私泄露。
"""

from __future__ import annotations

import json
import py_compile
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / "skills" / "paper-os"
SKILL_MD = SKILL_DIR / "SKILL.md"

MAX_SKILL_LINES = 120
MAX_REFERENCE_LINES = 160

EXPECTED_REFS = [
    "01-research-and-citations.md",
    "02-outline-and-argument.md",
    "03-figures-and-tables.md",
    "04-drafting-and-voice.md",
    "05-review-and-de-ai.md",
    "06-docx-and-defense.md",
]

EXPECTED_SCRIPTS = [
    "verify_refs.py",
    "profile_data.py",
    "render_chart.py",
    "docx_audit.py",
]

EXPECTED_VISUALS = [
    "hero-banner.jpg",
    "workflow-showcase.jpg",
    "qq-group-qr.jpg",
]


def fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    raise SystemExit(1)


def read_utf8(path: Path) -> str:
    if not path.is_file():
        fail(f"缺失必要文件: {path.relative_to(ROOT)}")
    return path.read_text(encoding="utf-8")


def check_skill_frontmatter_and_budget() -> str:
    text = read_utf8(SKILL_MD)
    lines = text.splitlines()
    if len(lines) > MAX_SKILL_LINES:
        fail(f"SKILL.md 超过低上下文硬上限: {len(lines)} 行 > {MAX_SKILL_LINES} 行")

    m = re.match(r"\A---\r?\n(.*?)\r?\n---\r?\n", text, re.DOTALL)
    if not m:
        fail("skills/paper-os/SKILL.md 缺少合法 YAML Frontmatter")
    fm = m.group(1)
    if not re.search(r"(?m)^name:\s*paper-os\s*$", fm):
        fail("SKILL.md Frontmatter 的 name 必须为 paper-os")
    if not re.search(r"(?m)^description:\s*\S+", fm):
        fail("SKILL.md Frontmatter 缺少 description")
    if not re.search(r"(?m)^license:\s*MIT\s*$", fm):
        fail("SKILL.md Frontmatter 缺少 license: MIT")
    vm = re.search(r'(?m)^\s*version:\s*"([^"]+)"\s*$', fm)
    if not vm:
        fail("SKILL.md Frontmatter 缺少 metadata.version")
    version = vm.group(1)
    print(f"[OK] SKILL.md 合法且符合低上下文预算 (v{version}, {len(lines)}/{MAX_SKILL_LINES} 行)")
    return version


def check_single_skill_focus() -> None:
    skill_dirs = sorted(p.name for p in (ROOT / "skills").iterdir() if p.is_dir())
    if skill_dirs != ["paper-os"]:
        fail(f"仓库应聚焦单品 paper-os，当前 skills/ 包含: {skill_dirs}")
    print("[OK] skills/ 目录单品聚焦校验通过")


def check_references_and_budget() -> None:
    refs_dir = SKILL_DIR / "references"
    for name in EXPECTED_REFS:
        p = refs_dir / name
        lines = read_utf8(p).splitlines()
        if len(lines) > MAX_REFERENCE_LINES:
            fail(f"references/{name} 超过低上下文硬上限: {len(lines)} 行 > {MAX_REFERENCE_LINES} 行")
    # 校验 05 手册完整覆盖 A1..E3 全部 18 类去 AI 味模式
    r05 = read_utf8(refs_dir / "05-review-and-de-ai.md")
    codes = re.findall(r"\|\s*\*\*([A-E]\d+)\*\*\s*\|", r05)
    expected_codes = [
        "A1", "A2", "A3", "A4",
        "B1", "B2", "B3", "B4",
        "C1", "C2", "C3",
        "D1", "D2", "D3", "D4",
        "E1", "E2", "E3",
    ]
    if codes != expected_codes:
        fail(f"05-review-and-de-ai.md 模式编号不完整: got={codes}")
    print(f"[OK] 6 份阶段手册完整存在且均 ≤ {MAX_REFERENCE_LINES} 行（含 18 类去 AI 味模式）")


def check_scripts_syntax() -> None:
    for name in EXPECTED_SCRIPTS:
        p = SKILL_DIR / "scripts" / name
        if not p.is_file():
            fail(f"缺失核心脚本: {p.relative_to(ROOT)}")
        try:
            py_compile.compile(str(p), doraise=True)
        except py_compile.PyCompileError as exc:
            fail(f"脚本语法检查失败 {name}: {exc}")
        src = read_utf8(p)
        if "changhe577@gmail.com" in src:
            fail(f"核心脚本禁止硬编码作者个人邮箱: {name}")
    # 顺手清理 py_compile 可能产生的 __pycache__
    pc = SKILL_DIR / "scripts" / "__pycache__"
    if pc.exists():
        import shutil
        shutil.rmtree(pc, ignore_errors=True)
    print(f"[OK] {len(EXPECTED_SCRIPTS)} 个零依赖核心脚本语法编译与无默认邮箱检查全部通过 ({', '.join(EXPECTED_SCRIPTS)})")


def check_plugin_manifests(expected_version: str) -> None:
    plugin_files = [
        ROOT / ".claude-plugin" / "plugin.json",
        ROOT / ".codex-plugin" / "plugin.json",
        ROOT / ".cursor-plugin" / "plugin.json",
    ]
    for pf in plugin_files:
        data = json.loads(read_utf8(pf))
        if data.get("name") != "paper-os":
            fail(f"{pf.relative_to(ROOT)} 的 name 不匹配")
        if data.get("version") != expected_version:
            fail(f"{pf.relative_to(ROOT)} 版本号 {data.get('version')} != {expected_version}")
        if data.get("license") != "MIT":
            fail(f"{pf.relative_to(ROOT)} license 不为 MIT")
        skills_ref = data.get("skills")
        if not skills_ref:
            fail(f"{pf.relative_to(ROOT)} 缺少 skills 路径声明字段")
        if isinstance(skills_ref, list):
            for s in skills_ref:
                if not (ROOT / s).exists():
                    fail(f"{pf.relative_to(ROOT)} 引用路径不存在: {s}")
        elif isinstance(skills_ref, str):
            if not (ROOT / skills_ref).exists():
                fail(f"{pf.relative_to(ROOT)} 引用路径不存在: {skills_ref}")
        else:
            fail(f"{pf.relative_to(ROOT)} 的 skills 字段类型无效")

    mkt = json.loads(read_utf8(ROOT / ".claude-plugin" / "marketplace.json"))
    plugins = mkt.get("plugins", [])
    if not plugins or plugins[0].get("version") != expected_version:
        fail(".claude-plugin/marketplace.json 缺少匹配版本号的插件条目")
    for s in plugins[0].get("skills", []):
        if not (ROOT / s).exists():
            fail(f"marketplace.json 引用路径不存在: {s}")
    print(f"[OK] 4 份多端插件清单均合法且与 v{expected_version} 同步")


def check_markdown_links() -> None:
    md_files = sorted(ROOT.rglob("*.md"))
    link_re = re.compile(r"(?:!?\[[^\]]*\]|src=)\(?['\"]?(\./[^)'\"#\s]+)")
    checked = 0
    for md in md_files:
        if ".git" in md.parts:
            continue
        txt = read_utf8(md)
        if md.name != "CHANGELOG.md" and "05_review_and_deai.md" in txt:
            fail(f"{md.relative_to(ROOT)} 残留旧 Stage 5 文件名 05_review_and_deai.md（应统一为 05_review_report.md）")
        for m in link_re.finditer(txt):
            rel = m.group(1)
            target = (md.parent / rel).resolve()
            if not target.exists():
                fail(f"{md.relative_to(ROOT)} 存在断链: {rel}")
            checked += 1
    print(f"[OK] 全部 {len(md_files)} 个 Markdown 文件中的 {checked} 处相对链接均有效")


def check_visual_assets() -> None:
    assets_dir = ROOT / "assets"
    for name in EXPECTED_VISUALS:
        p = assets_dir / name
        if not p.is_file():
            fail(f"缺失视觉资产文件: assets/{name}")
        raw = p.read_bytes()
        if len(raw) < 10_000:
            fail(f"视觉资产体积异常偏小（疑似空文件或占位图）: assets/{name} ({len(raw)} B)")
        is_png = raw.startswith(b"\x89PNG\r\n\x1a\n")
        is_jpg = raw.startswith(b"\xff\xd8\xff")
        is_webp = raw[:4] == b"RIFF" and raw[8:12] == b"WEBP"
        if not (is_png or is_jpg or is_webp):
            fail(f"视觉资产文件头无效（非 PNG/JPEG/WebP）: assets/{name}")
    print(f"[OK] {len(EXPECTED_VISUALS)} 张高质量视觉配图均存在且头校验通过")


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
        if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".gif", ".ico", ".pyc", ".xlsx", ".docx"}:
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
    version = check_skill_frontmatter_and_budget()
    check_single_skill_focus()
    check_references_and_budget()
    check_scripts_syntax()
    check_plugin_manifests(version)
    check_visual_assets()
    check_markdown_links()
    check_privacy_and_hygiene()
    print("\n=== ALL REPOSITORY CHECKS PASSED ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
