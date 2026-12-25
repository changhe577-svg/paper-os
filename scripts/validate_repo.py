#!/usr/bin/env python3
"""
paper-os 全仓一致性与低上下文预算硬门禁校验器（纯标准库）。

校验项：
1. skills/paper-os/SKILL.md YAML Frontmatter、版本号与行数硬上限（≤ 120 行）；
2. 6 份阶段参考手册完整存在，且每份严格满足低上下文行数硬上限（≤ 160 行）；
3. 4 个零依赖 Python（≥ 3.10）脚本全部存在且可 py_compile 语法编译，且不含作者个人邮箱硬编码；
4. 4 份多端插件清单（Claude / Codex / Cursor）JSON 合法、核心字段与版本号严格一致、引用路径有效；
5. 全部 Markdown 相对链接（./...）与文档内标题锚点（#...）零断链；
6. README / README.en 徽章版本号、CHANGELOG 条目、dist/prompt-lite.md 同步与测试数量真实性校验；
7. assets/ 主图与 examples/figures/ 全套 10 张展示 SVG 合法且不过期（含口径注脚与 clipPath），且双语 README 保留概念图并内嵌含菱形判断节点的原生 Mermaid 0→1 流程图；
8. 全仓文本及 .docx/.xlsx 内部 XML 零本机用户路径、密钥、明文凭据或隐私泄露。
"""

from __future__ import annotations

import json
import py_compile
import re
import sys
import unittest
import zipfile
import xml.etree.ElementTree as ET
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

SHARED_MODULES = [
    "_common.py",
]

EXPECTED_VISUALS = [
    "hero-banner.jpg",
    "workflow-showcase.jpg",
    "qq-group-qr.jpg",
]

EXPECTED_SHOWCASE_SVGS = [
    "fig1_bar_ci95.svg",
    "fig2_strip_small_n.svg",
    "fig3_line_trend.svg",
    "fig4_scatter_ols.svg",
    "fig5_heatmap_corr.svg",
    "term_profile_data.svg",
    "term_verify_refs.svg",
    "term_docx_audit.svg",
    "term_render_chart.svg",
    "deai_before_after.svg",
]


def fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    raise SystemExit(1)


def read_utf8(path: Path) -> str:
    if not path.is_file():
        fail(f"缺失必要文件: {path.relative_to(ROOT)}")
    return path.read_text(encoding="utf-8")


def _github_heading_slug(text: str) -> str:
    """按 GitHub Markdown 标题锚点规则生成 slug（保留中文/字母/数字/连字符，空格转连字符）。"""
    s = re.sub(r"`([^`]*)`", r"\1", text)
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    s = re.sub(r"<[^>]+>", "", s)
    s = s.strip().lower()
    # 移除非单词、非空白、非连字符、非 CJK 标点
    cleaned: list[str] = []
    for ch in s:
        if ch.isalnum() or ch in {" ", "-"} or ("\u4e00" <= ch <= "\u9fff"):
            cleaned.append(ch)
    return "".join(cleaned).replace(" ", "-")


def _extract_markdown_anchors(text: str) -> set[str]:
    anchors: set[str] = set()
    counts: dict[str, int] = {}
    in_fence = False
    for line in text.splitlines():
        if re.match(r"^\s*```", line):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        m = re.match(r"^\s*#{1,6}\s+(.+?)\s*#*$", line)
        if not m:
            continue
        base = _github_heading_slug(m.group(1))
        if not base:
            continue
        n = counts.get(base, 0)
        slug = base if n == 0 else f"{base}-{n}"
        counts[base] = n + 1
        anchors.add(slug)
    return anchors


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
    all_py = EXPECTED_SCRIPTS + SHARED_MODULES
    for name in all_py:
        p = SKILL_DIR / "scripts" / name
        if not p.is_file():
            fail(f"缺失核心脚本/共享模块: {p.relative_to(ROOT)}")
        try:
            py_compile.compile(str(p), doraise=True)
        except py_compile.PyCompileError as exc:
            fail(f"脚本语法检查失败 {name}: {exc}")
        src = read_utf8(p)
        if "changhe577@gmail.com" in src:
            fail(f"核心脚本禁止硬编码作者个人邮箱: {name}")
    # 顺带清理 py_compile 可能产生的 __pycache__
    pc = SKILL_DIR / "scripts" / "__pycache__"
    if pc.exists():
        import shutil
        shutil.rmtree(pc, ignore_errors=True)
    print(f"[OK] {len(EXPECTED_SCRIPTS)} 个零依赖核心脚本 + {len(SHARED_MODULES)} 个共享底座语法编译与无默认邮箱检查全部通过 ({', '.join(all_py)})")


def check_docs_code_contract(expected_version: str) -> None:
    """文档-代码契约门禁：自动核验文档宣称的引用格式、脚本版本号、子命令、内嵌脚本下沉与双平台安装目标一致。"""
    scripts_dir = SKILL_DIR / "scripts"
    if str(scripts_dir) not in sys.path:
        sys.path.insert(0, str(scripts_dir))
    import docx_audit  # noqa: E402
    import render_chart  # noqa: E402
    import verify_refs  # noqa: E402

    # 0. verify_refs.SCRIPT_VERSION 与 SKILL.md 版本号必须同步
    script_ver = getattr(verify_refs, "SCRIPT_VERSION", "")
    if script_ver != expected_version:
        fail(f"verify_refs.SCRIPT_VERSION ({script_ver}) != SKILL.md version ({expected_version})")

    # 1. 文档宣称支持 IEEE，脚本必须真实支持 gbt7714/apa7/ieee/bibtex
    expected_styles = {"gbt7714", "apa7", "ieee", "bibtex"}
    actual_styles = set(getattr(verify_refs, "SUPPORTED_STYLES", ()))
    if not expected_styles.issubset(actual_styles):
        fail(f"文档-代码契约断裂：verify_refs.SUPPORTED_STYLES={actual_styles} 缺少 {expected_styles - actual_styles}")

    # 2. 06 手册已下沉为 docx_audit.py patch，严禁回退手写无防护内嵌脚本
    r06 = read_utf8(SKILL_DIR / "references" / "06-docx-and-defense.md")
    if "patch_docx_paragraphs_stdlib" in r06:
        fail("06-docx-and-defense.md 仍残留旧版手写无防护 patch_docx_paragraphs_stdlib 源码，请统一使用 docx_audit.py patch")
    if "docx_audit.py patch" not in r06:
        fail("06-docx-and-defense.md 缺少 docx_audit.py patch 调用指引")

    # 3. 核心脚本子命令集合校验
    docx_subs = set(docx_audit.build_parser()._subparsers._group_actions[0].choices.keys())
    chart_subs = set(render_chart.build_parser()._subparsers._group_actions[0].choices.keys())
    verify_subs = set(verify_refs.build_parser()._subparsers._group_actions[0].choices.keys())
    if not {"inspect", "scan", "patch", "verify", "embed-svg", "word-count"}.issubset(docx_subs):
        fail(f"docx_audit.py 子命令缺失: got={docx_subs}")
    if not {"bar", "strip", "line", "scatter", "heatmap"}.issubset(chart_subs):
        fail(f"render_chart.py 子命令缺失: got={chart_subs}")
    if not {"check-doi", "search-title", "audit-docx", "format", "import-bib"}.issubset(verify_subs):
        fail(f"verify_refs.py 子命令缺失: got={verify_subs}")

    # 4. install.sh 与 install.ps1 默认目标对齐
    sh_txt = read_utf8(ROOT / "scripts" / "install.sh")
    ps_txt = read_utf8(ROOT / "scripts" / "install.ps1")
    sh_def = re.search(r'TARGET="([a-z0-9_-]+)"', sh_txt)
    ps_def = re.search(r'\$Target\s*=\s*"([a-z0-9_-]+)"', ps_txt)
    if not (sh_def and ps_def and sh_def.group(1) == ps_def.group(1)):
        fail("install.sh 与 install.ps1 默认安装目标不一致")

    # 清理动态导入可能产生的 __pycache__
    pc = scripts_dir / "__pycache__"
    if pc.exists():
        import shutil
        shutil.rmtree(pc, ignore_errors=True)
    print("[OK] 文档-代码契约门禁通过（引用格式/子命令/patch下沉/双端安装脚本严格对齐）")


def check_plugin_manifests(expected_version: str) -> None:
    plugin_files = [
        ROOT / ".claude-plugin" / "plugin.json",
        ROOT / ".codex-plugin" / "plugin.json",
        ROOT / ".cursor-plugin" / "plugin.json",
    ]
    expected_repo = "https://github.com/changhe577-svg/paper-os"
    keyword_sets: list[tuple[str, list[str]]] = []

    for pf in plugin_files:
        rel = str(pf.relative_to(ROOT))
        data = json.loads(read_utf8(pf))
        if data.get("name") != "paper-os":
            fail(f"{rel} 的 name 不匹配")
        if data.get("version") != expected_version:
            fail(f"{rel} 版本号 {data.get('version')} != {expected_version}")
        if data.get("license") != "MIT":
            fail(f"{rel} license 不为 MIT")
        if not str(data.get("description") or "").strip():
            fail(f"{rel} 缺少 description")
        if data.get("homepage") != expected_repo or data.get("repository") != expected_repo:
            fail(f"{rel} homepage/repository 不一致（期望 {expected_repo}）")
        author = data.get("author")
        if not isinstance(author, dict) or author.get("name") != "changhe577-svg" or not author.get("url"):
            fail(f"{rel} author 字段须为含 name/url 的标准对象")
        kws = data.get("keywords")
        if not isinstance(kws, list) or not kws:
            fail(f"{rel} 缺少 keywords 列表")
        keyword_sets.append((rel, sorted(kws)))
        skills_ref = data.get("skills")
        if not skills_ref:
            fail(f"{rel} 缺少 skills 路径声明字段")
        if isinstance(skills_ref, list):
            for s in skills_ref:
                if not (ROOT / s).exists():
                    fail(f"{rel} 引用路径不存在: {s}")
        elif isinstance(skills_ref, str):
            if not (ROOT / skills_ref).exists():
                fail(f"{rel} 引用路径不存在: {skills_ref}")
        else:
            fail(f"{rel} 的 skills 字段类型无效")

    mkt = json.loads(read_utf8(ROOT / ".claude-plugin" / "marketplace.json"))
    plugins = mkt.get("plugins", [])
    if not plugins or plugins[0].get("version") != expected_version:
        fail(".claude-plugin/marketplace.json 缺少匹配版本号的插件条目")
    if plugins[0].get("license") != "MIT":
        fail(".claude-plugin/marketplace.json license 不为 MIT")
    for s in plugins[0].get("skills", []):
        if not (ROOT / s).exists():
            fail(f"marketplace.json 引用路径不存在: {s}")
    keyword_sets.append((".claude-plugin/marketplace.json", sorted(plugins[0].get("keywords") or [])))

    # 校验 4 份清单 keywords 保持一致
    base_kws = keyword_sets[0][1]
    for label, kws in keyword_sets[1:]:
        if kws != base_kws:
            fail(f"{label} keywords 与 {keyword_sets[0][0]} 不一致: {kws} != {base_kws}")

    print(f"[OK] 4 份多端插件清单均合法、字段一致且与 v{expected_version} 同步")


def check_markdown_links_and_anchors() -> None:
    md_files = sorted(ROOT.rglob("*.md"))
    rel_link_re = re.compile(r"(?:!?\[[^\]]*\]|src=)\(?['\"]?(\./[^)'\"#\s]+)(?:#([^)'\"\s]+))?")
    in_doc_anchor_re = re.compile(r"(?:href=\"#([^\"]+)\"|\[[^\]]+\]\(#([^)\s]+)\))")
    checked_links = 0
    checked_anchors = 0
    anchor_cache: dict[Path, set[str]] = {}

    def get_anchors(p: Path) -> set[str]:
        if p not in anchor_cache:
            anchor_cache[p] = _extract_markdown_anchors(read_utf8(p))
        return anchor_cache[p]

    for md in md_files:
        if ".git" in md.parts:
            continue
        txt = read_utf8(md)
        if md.name != "CHANGELOG.md" and "05_review_and_deai.md" in txt:
            fail(f"{md.relative_to(ROOT)} 残留旧 Stage 5 文件名 05_review_and_deai.md（应统一为 05_review_report.md）")
        for m in rel_link_re.finditer(txt):
            rel = m.group(1)
            frag = m.group(2)
            target = (md.parent / rel).resolve()
            if not target.exists():
                fail(f"{md.relative_to(ROOT)} 存在断链: {rel}")
            checked_links += 1
            if frag and target.suffix.lower() == ".md":
                if frag.lower() not in get_anchors(target):
                    fail(f"{md.relative_to(ROOT)} 跨文件锚点无效: {rel}#{frag}")
                checked_anchors += 1

        own_anchors = get_anchors(md)
        for am in in_doc_anchor_re.finditer(txt):
            frag = (am.group(1) or am.group(2) or "").strip()
            if not frag:
                continue
            if frag.lower() not in own_anchors:
                fail(f"{md.relative_to(ROOT)} 文档内锚点无效: #{frag}（可用锚点样例: {sorted(own_anchors)[:6]}）")
            checked_anchors += 1

    print(f"[OK] 全部 {len(md_files)} 个 Markdown 文件中的 {checked_links} 处相对链接与 {checked_anchors} 处锚点均有效")


def check_docs_sync_and_test_count(expected_version: str) -> None:
    readme_zh = read_utf8(ROOT / "README.md")
    readme_en = read_utf8(ROOT / "README.en.md")
    changelog = read_utf8(ROOT / "CHANGELOG.md")
    prompt_lite = read_utf8(ROOT / "dist" / "prompt-lite.md")

    # 1. 徽章版本号同步
    badge_token = f"version-{expected_version}"
    for label, txt in (("README.md", readme_zh), ("README.en.md", readme_en)):
        if badge_token not in txt:
            fail(f"{label} 徽章版本号未同步至 {badge_token}")

    # 2. CHANGELOG 包含当前版本条目
    if f"## [{expected_version}]" not in changelog:
        fail(f"CHANGELOG.md 缺少当前版本段落 ## [{expected_version}]")

    # 3. dist/prompt-lite.md 同步最新四脚本与关键子命令
    for req_tok in ("verify_refs.py", "profile_data.py", "render_chart.py", "docx_audit.py", "import-bib", "--scale", "word-count", "embed-svg"):
        if req_tok not in prompt_lite:
            fail(f"dist/prompt-lite.md 未同步最新关键能力: {req_tok}")

    # 4. 实测单元测试总数与 README/EN 声明一致（禁止夸大或滞后）
    suite = unittest.defaultTestLoader.discover(str(ROOT / "tests"), pattern="test_*.py")
    actual_tests = suite.countTestCases()
    for label, txt in (("README.md", readme_zh), ("README.en.md", readme_en)):
        for m in re.finditer(r"(\d+)\+?\s*(?:项自动化单元测试|automated regression tests)", txt):
            claimed = int(m.group(1))
            if claimed != actual_tests:
                fail(f"{label} 声明的测试数 ({claimed}) 与实测 tests/ 用例数 ({actual_tests}) 不一致")

    print(f"[OK] 徽章版本、CHANGELOG、prompt-lite 同步及测试数一致性校验通过（实测 {actual_tests} 项单测）")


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

    # 校验 examples/figures/ 下全部 10 张展示 SVG 合法且 fig4/fig5 未过期
    fig_dir = ROOT / "examples" / "figures"
    for name in EXPECTED_SHOWCASE_SVGS:
        p = fig_dir / name
        if not p.is_file():
            fail(f"缺失展示 SVG: examples/figures/{name}")
        txt = read_utf8(p)
        try:
            root = ET.fromstring(txt)
        except ET.ParseError as exc:
            fail(f"展示 SVG 不是合法 XML ({name}): {exc}")
        if not root.tag.endswith("svg"):
            fail(f"展示 SVG 根节点不是 <svg>: {name}")
        if name == "fig4_scatter_ols.svg":
            if "成对完整样本" not in txt or "plot-clip" not in txt:
                fail("examples/figures/fig4_scatter_ols.svg 已过期（缺少口径注脚或 clipPath），请运行 scripts/generate_showcase.py 重新生成")
        if name == "fig5_heatmap_corr.svg":
            if "成对完整样本" not in txt:
                fail("examples/figures/fig5_heatmap_corr.svg 已过期（缺少样本口径注脚），请运行 scripts/generate_showcase.py 重新生成")

    # 校验双语 README 均保留概念图并内嵌带菱形判断节点的原生 Mermaid 0→1 流程图
    for label in ("README.md", "README.en.md"):
        md_txt = read_utf8(ROOT / label)
        if "./assets/workflow-showcase.jpg" not in md_txt:
            fail(f"{label} 缺少保留的概念图引用 ./assets/workflow-showcase.jpg")
        m_blk = re.search(r"```mermaid\s*\r?\n(.*?)\r?\n```", md_txt, re.DOTALL)
        if not m_blk:
            fail(f"{label} 缺少 GitHub 原生 Mermaid 0→1 流程图代码块")
        mmd = m_blk.group(1)
        if "flowchart TD" not in mmd or "direction LR" not in mmd or '{"' not in mmd:
            fail(f"{label} 的 Mermaid 流程图缺少双排横向布局（flowchart TD + direction LR）或菱形判断节点")
        for req in ("Stage 1", "Stage 6", "paper_workspace/state.json", "verify_refs.py", "profile_data.py", "render_chart.py", "docx_audit.py"):
            if req not in mmd:
                fail(f"{label} 的 Mermaid 流程图缺少关键节点: {req}")

    print(f"[OK] {len(EXPECTED_VISUALS)} 张视觉配图与 {len(EXPECTED_SHOWCASE_SVGS)} 张展示 SVG 均有效且与当前版本同步")


def check_privacy_and_hygiene() -> None:
    forbidden_all = [
        ("local_user_path", re.compile(r"C:\\Users\\|/Users/[^/\s]+/|50907", re.IGNORECASE)),
        ("api_secret", re.compile(r"(?:sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,}|AIza[0-9A-Za-z\-_]{20,}|AKIA[0-9A-Z]{16})")),
    ]
    forbidden_text_only = forbidden_all + [
        ("ipv4", re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")),
    ]
    for p in sorted(ROOT.rglob("*")):
        if ".git" in p.parts or "__pycache__" in p.parts or not p.is_file():
            continue
        if p.name == "validate_repo.py":
            continue
        suf = p.suffix.lower()
        if suf in {".png", ".jpg", ".jpeg", ".webp", ".gif", ".ico", ".pyc"}:
            continue
        if suf in {".docx", ".xlsx"}:
            # 对 OOXML 打包文档内部 XML 同样做隐私路径与凭据扫描（不盲跳过）
            try:
                with zipfile.ZipFile(p, "r") as zf:
                    for name in zf.namelist():
                        if not name.lower().endswith((".xml", ".rels")):
                            continue
                        xml_txt = zf.read(name).decode("utf-8", errors="ignore")
                        for label, rx in forbidden_all:
                            m = rx.search(xml_txt)
                            if m:
                                fail(f"检测到敏感/隐私内容 ({label}) 于 {p.relative_to(ROOT)}::{name}: {m.group(0)}")
            except zipfile.BadZipFile:
                fail(f"仓库内打包文档损坏: {p.relative_to(ROOT)}")
            continue
        txt = p.read_text(encoding="utf-8", errors="ignore")
        for label, rx in forbidden_text_only:
            m = rx.search(txt)
            if m:
                fail(f"检测到敏感/隐私内容 ({label}) 于 {p.relative_to(ROOT)}: {m.group(0)}")
    print("[OK] 全仓文本与 OOXML 打包文档隐私/凭据零泄露检查通过")


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    version = check_skill_frontmatter_and_budget()
    check_single_skill_focus()
    check_references_and_budget()
    check_scripts_syntax()
    check_docs_code_contract(version)
    check_plugin_manifests(version)
    check_visual_assets()
    check_markdown_links_and_anchors()
    check_docs_sync_and_test_count(version)
    check_privacy_and_hygiene()
    print("\n=== ALL REPOSITORY CHECKS PASSED ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
