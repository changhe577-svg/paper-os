#!/usr/bin/env python3
"""
Paper OS 展示图、苹果风终端演示卡与双语 0→1 工程流程图可复现生成器（纯 Python >= 3.10 标准库）。

用途：
- 一键按 README 中完全一致的命令重新生成 5 张科研矢量图（examples/figures/fig1..fig5.svg）；
- 实时运行仓库核心脚本生成 4 张苹果设计风终端演示卡（examples/figures/term_*.svg，960x660）；
- 确定性生成中英双语 0→1 工程级全流程架构图（examples/figures/workflow_0to1_{zh,en}.svg，1160x768）；
- 支持 `--charts-only`（仅重绘 5 张离线科研图）、`--workflow-only`（仅重绘双语流程图）与 `--offline`（跳过联网 DOI 卡片）。

协议：MIT License
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

if sys.version_info < (3, 10):
    sys.stderr.write("[ERROR] generate_showcase.py 需要 Python >= 3.10。\n")
    raise SystemExit(1)

REPO = Path(__file__).resolve().parent.parent
FIG_DIR = REPO / "examples" / "figures"
SCRIPTS = REPO / "skills" / "paper-os" / "scripts"

UI_FONT = "'SF Pro Display', 'SF Pro Text', -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', 'Noto Sans CJK SC', system-ui, sans-serif"
MONO_FONT = "'SF Mono', Menlo, Monaco, Consolas, 'Liberation Mono', 'Courier New', monospace"

CHART_COMMANDS: list[tuple[str, list[str]]] = [
    (
        "fig1_bar_ci95.svg",
        [
            "bar", "examples/data/survey_demo.csv",
            "--x", "购买渠道", "--y", "复购意愿", "--error", "ci95",
            "--title", "不同购买渠道复购意愿对比（95% CI · 模拟数据演示）",
        ],
    ),
    (
        "fig2_strip_small_n.svg",
        [
            "strip", "examples/data/experiment_small_n.csv",
            "--x", "分组", "--y", "配送耗时", "--ylabel", "配送耗时（分钟）",
            "--title", "小样本分组配送耗时分布（n=6/组 · 模拟数据演示）",
        ],
    ),
    (
        "fig3_line_trend.svg",
        [
            "line", "examples/data/trend_demo.csv",
            "--x", "月份", "--y", "准时履约率", "--hue", "策略", "--error", "ci95",
            "--ylabel", "准时履约率（%）",
            "--title", "两类调度策略月度准时履约率趋势（95% CI · 模拟数据演示）",
        ],
    ),
    (
        "fig4_scatter_ols.svg",
        [
            "scatter", "examples/data/survey_demo.csv",
            "--x", "页面清晰度", "--y", "复购意愿", "--hue", "购买渠道",
            "--title", "页面清晰度与复购意愿线性关系（OLS + 95% CI · 模拟数据演示）",
        ],
    ),
    (
        "fig5_heatmap_corr.svg",
        [
            "heatmap", "examples/data/survey_demo.xlsx",
            "--cols", "界面美观,导航清晰,操作繁琐,履约时效,复购意愿",
            "--title", "量表题项与复购意愿相关矩阵（模拟数据演示）",
        ],
    ),
]


def run_live(args: list[str]) -> tuple[int, str, str]:
    p = subprocess.run(
        [sys.executable, "-B", *args],
        cwd=str(REPO),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return p.returncode, p.stdout, p.stderr


def truncate_display(text: str, max_units: int = 102) -> str:
    """按显示宽度（中文=2, ASCII=1）在词边界/标点处优雅截断，绝不劈断单词或数字。"""
    total = sum(2 if ord(ch) > 127 else 1 for ch in text)
    if total <= max_units:
        return text
    units = 0
    last_good = -1
    cut = len(text)
    for i, ch in enumerate(text):
        w = 2 if ord(ch) > 127 else 1
        if units + w > max_units - 2:
            cut = last_good if last_good > max(12, i - 18) else i
            break
        units += w
        if ch in " ,|;，。（(":
            last_good = i
    return text[:cut].rstrip(" ,|;，。（(") + " …"


def build_apple_card_svg(
    *,
    doc_title: str,
    eyebrow: str,
    headline_lines: tuple[str, str],
    subtitle_lines: tuple[str, str],
    metrics: list[tuple[str, str, str]],
    terminal_lines: list[tuple[str, str]],
    footer_text: str = "模拟数据演示 · 输出为脚本真实运行结果 · paper-os",
) -> str:
    assert len(metrics) == 3
    assert len(terminal_lines) == 4
    w, h = 960, 660
    pad_x = 56
    parts = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">',
        f"  <title>{escape(doc_title)}</title>",
        "  <defs>",
        '    <filter id="cardShadow" x="-4%" y="-8%" width="108%" height="124%">',
        '      <feDropShadow dx="0" dy="4" stdDeviation="10" flood-color="#000000" flood-opacity="0.045"/>',
        "    </filter>",
        "  </defs>",
        f'  <rect x="0" y="0" width="{w}" height="{h}" rx="28" fill="#f5f5f7"/>',
        f'  <text x="{pad_x}" y="66" font-family="{UI_FONT}" font-size="15" font-weight="600" letter-spacing="3" fill="#0066cc">{escape(eyebrow)}</text>',
        f'  <text x="{pad_x}" y="128" font-family="{UI_FONT}" font-size="46" font-weight="700" letter-spacing="-0.5" fill="#1d1d1f">{escape(headline_lines[0])}</text>',
        f'  <text x="{pad_x}" y="186" font-family="{UI_FONT}" font-size="46" font-weight="700" letter-spacing="-0.5" fill="#1d1d1f">{escape(headline_lines[1])}</text>',
        f'  <text x="{pad_x}" y="226" font-family="{UI_FONT}" font-size="19" font-weight="400" fill="#6e6e73">{escape(subtitle_lines[0])}</text>',
        f'  <text x="{pad_x}" y="256" font-family="{UI_FONT}" font-size="19" font-weight="400" fill="#6e6e73">{escape(subtitle_lines[1])}</text>',
    ]
    card_y, card_h, card_w, card_gap = 286, 114, 268, 22
    for idx, (num_txt, cap_txt, num_col) in enumerate(metrics):
        cx = pad_x + idx * (card_w + card_gap)
        num_size = 30 if len(num_txt) >= 9 else 34
        parts.append(f'  <rect x="{cx}" y="{card_y}" width="{card_w}" height="{card_h}" rx="18" fill="#ffffff" filter="url(#cardShadow)"/>')
        parts.append(f'  <text x="{cx + 24}" y="{card_y + 56}" font-family="{UI_FONT}" font-size="{num_size}" font-weight="700" letter-spacing="-0.5" fill="{num_col}">{escape(num_txt)}</text>')
        parts.append(f'  <text x="{cx + 24}" y="{card_y + 88}" font-family="{UI_FONT}" font-size="14.5" font-weight="500" fill="#6e6e73">{escape(cap_txt)}</text>')

    term_x, term_y, term_w, term_h = pad_x, 422, w - pad_x * 2, 176
    parts.extend([
        f'  <rect x="{term_x}" y="{term_y}" width="{term_w}" height="{term_h}" rx="18" fill="#1d1d1f"/>',
        f'  <circle cx="{term_x + 24}" cy="{term_y + 24}" r="5" fill="#ff5f56"/>',
        f'  <circle cx="{term_x + 42}" cy="{term_y + 24}" r="5" fill="#ffbd2e"/>',
        f'  <circle cx="{term_x + 60}" cy="{term_y + 24}" r="5" fill="#27c93f"/>',
    ])
    for i, (line_txt, col) in enumerate(terminal_lines):
        safe_txt = truncate_display(line_txt, max_units=102)
        fw = ' font-weight="600"' if i == 0 else ""
        parts.append(
            f'  <text x="{term_x + 24}" y="{term_y + 62 + i * 29}" font-family="{MONO_FONT}" font-size="12.5"{fw} fill="{col}" xml:space="preserve">{escape(safe_txt)}</text>'
        )
    parts.append(f'  <text x="{w / 2:.0f}" y="632" text-anchor="middle" font-family="{UI_FONT}" font-size="13" fill="#86868b">{escape(footer_text)}</text>')
    parts.append("</svg>")
    return "\n".join(parts) + "\n"


def build_workflow_0to1_svg(lang: str = "zh") -> str:
    """生成 Paper OS 0→1 工程级全流程架构图（支持 zh / en，严格遵守 CJK 安全排版与零重叠规范）。"""
    if lang not in {"zh", "en"}:
        raise ValueError(f"不支持的流程图语言: {lang}")

    zh = lang == "zh"
    w, h = 1160, 768

    doc_title = (
        "Paper OS · 论文从 0 到 1 工程级全流程架构图"
        if zh
        else "Paper OS · End-to-End 0-to-1 Academic Paper Workflow Architecture"
    )
    eyebrow = (
        "PAPER OS · 0→1 工程级全流程架构"
        if zh
        else "PAPER OS · 0→1 END-TO-END ARCHITECTURE"
    )
    headline = (
        "六阶段低上下文闭环：任意阶段切入 · 三道人工门禁 · 四脚本硬核验"
        if zh
        else "Six-Stage Low-Context Loop: Jump In Anywhere · 3 Gates · 4 Scripts"
    )
    legend_gate = "人工必审门禁" if zh else "Human Gate"
    legend_bus = "状态机总线" if zh else "State Bus"
    legend_rework = "盲审/验收返工" if zh else "Fail Rework"

    router_badge = "智能入口路由" if zh else "SMART ROUTER"
    router_text = (
        "从 Stage 1 零起点起步，或直接带着大纲 / CSV / 草稿 / .docx 从任意阶段中途切入"
        if zh
        else "Start at Stage 1 or jump into any stage with an outline, CSV/XLSX, draft, or .docx"
    )
    router_cap = (
        "SKILL.md (68行) · 每阶段互斥仅加载 1 份手册"
        if zh
        else "SKILL.md (68L) · 1 Stage Guide Loaded"
    )

    stages_row1 = [
        {
            "badge": "STAGE 1",
            "title": "选题与文献" if zh else "Topic & Refs",
            "ref": "ref/01",
            "color": "#0066cc",
            "border": "#e2e8f0",
            "lines": (
                ("• 苏格拉底 4 问聚焦 + FINER 可行性评估", "• Crossref 真伪核验 · 知网题录离线审计")
                if zh
                else ("• Socratic scoping & FINER feasibility", "• Live DOI verify & CNKI .bib/.ris audit")
            ),
            "artifact": "→ 01_topic_and_refs.md",
            "script": "verify_refs.py",
        },
        {
            "badge": "STAGE 2",
            "title": "大纲与论证" if zh else "Outline & CER",
            "ref": "ref/02",
            "color": "#2563eb",
            "border": "#e2e8f0",
            "lines": (
                ("• 三级章节骨架 + CER 论点-证据-推理链", "• 反防御性叙事重构 + 拟配图表规划表")
                if zh
                else ("• 3-level outline + CER argument chain", "• Anti-defensive story & figure blueprint")
            ),
            "artifact": "→ 02_outline_blueprint.md",
            "script": "无脚本 · 纯论证" if zh else "Pure reasoning",
        },
        {
            "badge": "STAGE 3",
            "title": "数据与图表" if zh else "Data & Figures",
            "ref": "ref/03",
            "color": "#0284c7",
            "border": "#e2e8f0",
            "lines": (
                ("• 问卷质检 + 反向题 Cronbach α + 维度导出", "• 零依赖 5 类矢量 SVG 科研图 + 标准三线表")
                if zh
                else ("• Survey QC, reverse Cronbach α & dims", "• 5 stdlib SVG charts & 3-line tables")
            ),
            "artifact": "→ 03_figures/*.svg",
            "script": "profile + render",
        },
    ]

    stages_row2 = [
        {
            "badge": "STAGE 4",
            "title": "分章撰写" if zh else "Drafting",
            "ref": "ref/04",
            "color": "#4f46e5",
            "border": "#e2e8f0",
            "lines": (
                ("• 单章切片写作 + 200 字章末衔接摘要", "• 风格校准 + 中英摘要 + ±20% 字数门禁")
                if zh
                else ("• Chapter-sliced drafts + 200w handoff", "• Voice calibration & ±20% word gate")
            ),
            "artifact": "→ drafts/ch01..chXX.md",
            "script": "docx_audit.py",
        },
        {
            "badge": "STAGE 5",
            "title": "盲审与去 AI" if zh else "Review & De-AI",
            "ref": "ref/05",
            "color": "#7c3aed",
            "border": "#e2e8f0",
            "lines": (
                ("• 领域 + 方法 + 魔鬼代言人 3 视角盲审", "• 18 类分层去 AI 味 + 60 分学术自评")
                if zh
                else ("• 3-role review (incl. Devil's Advocate)", "• 18-pattern de-AI & 60-pt voice rubric")
            ),
            "artifact": "→ 05_review_report.md",
            "script": "docx_audit.py",
        },
        {
            "badge": "STAGE 6",
            "title": "Word 终稿与答辩" if zh else "Final & Defense",
            "ref": "ref/06",
            "color": "#16a34a",
            "border": "#86efac",
            "lines": (
                ("• OOXML Run 级 patch 精修 + SVG 直入", "• 结构/数字/引用全自动双验收 + 答辩包")
                if zh
                else ("• Run-level OOXML patch & SVG embed", "• Structure/number/ref dual gate + deck")
            ),
            "artifact": "→ 终稿.docx + 答辩卡" if zh else "→ final.docx + kit",
            "script": "audit + refs",
        },
    ]

    bus_line1 = (
        "外置状态机总线（< 1.5 KB）· 持久化 RQ / key_stats / 分章字数配额 / 待填项"
        if zh
        else "External State Bus (< 1.5 KB) · Persists RQs, key_stats, word quotas & placeholders"
    )
    bus_line2 = (
        "每阶段末可 /compact 或新开干净会话说「继续 paper-os」断点续跑 · 单轮上下文目标 4k–12k Token"
        if zh
        else "Run /compact or start a clean chat at any stage boundary · 4k–12k token/turn target"
    )
    bus_badge = "静态底座 ~2.6k–5.2k Tok" if zh else "Static ~2.6k–5.2k Tok"

    sync_label = "落盘 key_stats" if zh else "Sync key_stats"
    resume_label = "断点续跑切入" if zh else "Resume clean"
    sandbox_label = "独立沙箱" if zh else "Clean ctx"
    gate_sub = "必审确认" if zh else "Confirm"
    rework_text = (
        "盲审大修 / 终稿双验收 FAIL（退出码 2）→ 回流 Stage 4 / 5 返工闭环"
        if zh
        else "Major Revision / Dual Verify FAIL (exit 2) → Rework Loop to Stage 4 / 5"
    )

    engine_title = (
        "零依赖 Python ≥ 3.10 本地计算底座（纯标准库 · 共享 _common.py · 绝不修改输入文件）"
        if zh
        else "Zero-Dependency Python >= 3.10 Local Engine (Stdlib Only · Shared _common.py · Never Mutates Inputs)"
    )
    engine_meta = "72 Tests · 6-Node CI · Stdlib Only"
    scripts_meta = [
        (
            "verify_refs.py",
            "S1 · S6",
            "#64d2ff",
            "6并发DOI缓存 · 国标/APA7/IEEE · 审计" if zh else "6x DOI cache · GBT/APA7/IEEE · audit",
        ),
        (
            "profile_data.py",
            "S3",
            "#30d158",
            "流式XLSX · 问卷质检 · 反向题 α 导出" if zh else "Stream XLSX · QC · reverse α export",
        ),
        (
            "render_chart.py",
            "S3",
            "#ffd60a",
            "5类出版级SVG · 大样本确定性抽样" if zh else "5 pub-grade SVGs · auto downsample",
        ),
        (
            "docx_audit.py",
            "S4 · S5 · S6",
            "#ff9f0a",
            "OOXML patch · embed-svg · 字数/双验收" if zh else "OOXML patch · embed-svg · dual verify",
        ),
    ]
    footer_text = (
        "Paper OS v3.4.0 · 运行 python scripts/generate_showcase.py 一键复现 · MIT License"
        if zh
        else "Paper OS v3.4.0 · Reproducible via python scripts/generate_showcase.py · MIT License"
    )

    card_xs = (36, 424, 812)
    card_w = 312
    card_h = 146
    row1_y = 162
    bus_y, bus_h = 342, 62
    row2_y = 438
    engine_y, engine_h = 632, 98

    parts: list[str] = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">',
        f"  <title>{escape(doc_title)}</title>",
        "  <style>",
        f"    .ui {{ font-family: {UI_FONT}; }}",
        f"    .mono {{ font-family: {MONO_FONT}; }}",
        "  </style>",
        "  <defs>",
        '    <filter id="wfShadow" x="-4%" y="-8%" width="108%" height="124%">',
        '      <feDropShadow dx="0" dy="3" stdDeviation="8" flood-color="#0f172a" flood-opacity="0.055"/>',
        "    </filter>",
        '    <marker id="arrow-blue" markerWidth="8" markerHeight="8" refX="2" refY="4" orient="auto" markerUnits="userSpaceOnUse">',
        '      <path d="M0,0 L8,4 L0,8 L2,4 z" fill="#0066cc"/>',
        "    </marker>",
        '    <marker id="arrow-sky" markerWidth="8" markerHeight="8" refX="2" refY="4" orient="auto" markerUnits="userSpaceOnUse">',
        '      <path d="M0,0 L8,4 L0,8 L2,4 z" fill="#60a5fa"/>',
        "    </marker>",
        '    <marker id="arrow-amber" markerWidth="8" markerHeight="8" refX="2" refY="4" orient="auto" markerUnits="userSpaceOnUse">',
        '      <path d="M0,0 L8,4 L0,8 L2,4 z" fill="#d97706"/>',
        "    </marker>",
        '    <marker id="arrow-red" markerWidth="8" markerHeight="8" refX="2" refY="4" orient="auto" markerUnits="userSpaceOnUse">',
        '      <path d="M0,0 L8,4 L0,8 L2,4 z" fill="#e11d48"/>',
        "    </marker>",
        "  </defs>",
        # 1. 背景底板
        f'  <rect x="0" y="0" width="{w}" height="{h}" rx="24" fill="#f5f5f7"/>',
        # 顶部标题与右侧图例
        f'  <text x="36" y="34" class="ui" font-size="12" font-weight="700" letter-spacing="2.2" fill="#0066cc">{escape(eyebrow)}</text>',
        f'  <text x="36" y="63" class="ui" font-size="21" font-weight="700" letter-spacing="-0.3" fill="#1d1d1f">{escape(headline)}</text>',
        # 顶部右上角图例（y=26..44，远离主标题右端）
        '  <rect x="814" y="18" width="310" height="26" rx="13" fill="#ffffff" stroke="#e2e8f0" stroke-width="1"/>',
        '  <circle cx="831" cy="31" r="4.5" fill="#f59e0b"/>',
        f'  <text x="841" y="35" class="ui" font-size="11" font-weight="600" fill="#475569">{escape(legend_gate)}</text>',
        '  <circle cx="928" cy="31" r="4.5" fill="#0066cc"/>',
        f'  <text x="938" y="35" class="ui" font-size="11" font-weight="600" fill="#475569">{escape(legend_bus)}</text>',
        '  <line x1="1012" y1="31" x2="1028" y2="31" stroke="#e11d48" stroke-width="2" stroke-dasharray="4,3"/>',
        f'  <text x="1034" y="35" class="ui" font-size="11" font-weight="600" fill="#475569">{escape(legend_rework)}</text>',
        # 2. 智能入口路由横条 (y=84..132)
        '  <rect x="36" y="84" width="1088" height="48" rx="12" fill="#eff6ff" stroke="#93c5fd" stroke-width="1.2"/>',
        '  <rect x="50" y="96" width="124" height="24" rx="12" fill="#0066cc"/>',
        f'  <text x="112" y="112" text-anchor="middle" class="ui" font-size="11.5" font-weight="700" fill="#ffffff">{escape(router_badge)}</text>',
        f'  <text x="188" y="112.5" class="ui" font-size="13" font-weight="600" fill="#1e3a8a">{escape(router_text)}</text>',
        '  <rect x="836" y="96" width="274" height="24" rx="12" fill="#dbeafe"/>',
        f'  <text x="973" y="112" text-anchor="middle" class="mono" font-size="11" font-weight="600" fill="#1e40af">{escape(router_cap)}</text>',
        # 3. 常规连接线层（置于卡片下方或空隙中，严格 5px 起点 / 11px 终点留白）
        # 入口路由 -> Row 1 三个阶段
        '  <path d="M192,137 L192,151" fill="none" stroke="#0066cc" stroke-width="2" marker-end="url(#arrow-blue)"/>',
        '  <path d="M580,137 L580,151" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        '  <path d="M968,137 L968,151" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        # Row 1 水平箭头 (y=246)
        '  <path d="M353,246 L413,246" fill="none" stroke="#d97706" stroke-width="2" marker-end="url(#arrow-amber)"/>',
        '  <path d="M741,246 L801,246" fill="none" stroke="#d97706" stroke-width="2" marker-end="url(#arrow-amber)"/>',
        # Row 1 -> 状态机总线 (y=308 -> 342)
        '  <path d="M192,313 L192,331" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        '  <path d="M580,313 L580,331" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        '  <path d="M968,313 L968,331" fill="none" stroke="#0066cc" stroke-width="2" marker-end="url(#arrow-blue)"/>',
        f'  <text x="982" y="329" class="ui" font-size="11" font-weight="600" fill="#0066cc">{escape(sync_label)}</text>',
        # 状态机总线 -> Row 2 (y=404 -> 438)
        '  <path d="M192,409 L192,427" fill="none" stroke="#0066cc" stroke-width="2" marker-end="url(#arrow-blue)"/>',
        f'  <text x="206" y="425" class="ui" font-size="11" font-weight="600" fill="#0066cc">{escape(resume_label)}</text>',
        '  <path d="M580,409 L580,427" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        '  <path d="M968,409 L968,427" fill="none" stroke="#60a5fa" stroke-width="1.5" stroke-dasharray="4,3" marker-end="url(#arrow-sky)"/>',
        # Row 2 水平箭头 (y=522)
        '  <path d="M353,522 L413,522" fill="none" stroke="#0066cc" stroke-width="2" marker-end="url(#arrow-blue)"/>',
        '  <path d="M741,522 L801,522" fill="none" stroke="#d97706" stroke-width="2" marker-end="url(#arrow-amber)"/>',
    ]

    # 门禁胶囊 & 独立沙箱胶囊（放在箭头正上方，距箭线 14-16px 零压线）
    gate_boxes = [
        (354, 196, "门禁 1" if zh else "GATE 1", gate_sub),
        (742, 196, "门禁 2" if zh else "GATE 2", gate_sub),
        (742, 472, "门禁 3" if zh else "GATE 3", gate_sub),
    ]
    for gx, gy, g_top, g_bot in gate_boxes:
        parts.extend([
            f'  <rect x="{gx}" y="{gy}" width="64" height="34" rx="9" fill="#fffbeb" stroke="#f59e0b" stroke-width="1.3"/>',
            f'  <text x="{gx + 32}" y="{gy + 14}" text-anchor="middle" class="ui" font-size="10.5" font-weight="700" fill="#b45309">{escape(g_top)}</text>',
            f'  <text x="{gx + 32}" y="{gy + 27.5}" text-anchor="middle" class="ui" font-size="9.5" font-weight="500" fill="#92400e">{escape(g_bot)}</text>',
        ])
    parts.extend([
        '  <rect x="354" y="484" width="64" height="22" rx="11" fill="#f3e8ff" stroke="#c084fc" stroke-width="1"/>',
        f'  <text x="386" y="499" text-anchor="middle" class="ui" font-size="10" font-weight="600" fill="#6b21a8">{escape(sandbox_label)}</text>',
    ])

    # 4. 渲染 Row 1 & Row 2 六张阶段卡片
    def append_stage_card(cx: int, cy: int, spec: dict[str, object]) -> None:
        badge = str(spec["badge"])
        title = str(spec["title"])
        ref_tag = str(spec["ref"])
        color = str(spec["color"])
        border = str(spec["border"])
        line1, line2 = spec["lines"]  # type: ignore[misc]
        artifact = str(spec["artifact"])
        script = str(spec["script"])
        bw = 2 if border != "#e2e8f0" else 1
        parts.extend([
            f'  <rect x="{cx}" y="{cy}" width="{card_w}" height="{card_h}" rx="16" fill="#ffffff" stroke="{border}" stroke-width="{bw}" filter="url(#wfShadow)"/>',
            f'  <rect x="{cx + 16}" y="{cy + 14}" width="66" height="22" rx="11" fill="{color}"/>',
            f'  <text x="{cx + 49}" y="{cy + 29}" text-anchor="middle" class="mono" font-size="10.5" font-weight="700" fill="#ffffff">{escape(badge)}</text>',
            f'  <text x="{cx + 92}" y="{cy + 30}" class="ui" font-size="15.5" font-weight="700" fill="#1d1d1f">{escape(title)}</text>',
            f'  <text x="{cx + card_w - 16}" y="{cy + 29}" text-anchor="end" class="mono" font-size="10.5" fill="#94a3b8">{escape(ref_tag)}</text>',
            f'  <line x1="{cx + 16}" y1="{cy + 46}" x2="{cx + card_w - 16}" y2="{cy + 46}" stroke="#f1f5f9" stroke-width="1"/>',
            f'  <text x="{cx + 16}" y="{cy + 69}" class="ui" font-size="12" fill="#334155">{escape(str(line1))}</text>',
            f'  <text x="{cx + 16}" y="{cy + 90}" class="ui" font-size="12" fill="#334155">{escape(str(line2))}</text>',
            f'  <rect x="{cx + 14}" y="{cy + 106}" width="{card_w - 28}" height="28" rx="8" fill="#f8fafc" stroke="#f1f5f9" stroke-width="1"/>',
            f'  <text x="{cx + 24}" y="{cy + 124}" class="mono" font-size="11" font-weight="600" fill="#0f172a">{escape(artifact)}</text>',
            f'  <text x="{cx + card_w - 24}" y="{cy + 124}" text-anchor="end" class="mono" font-size="10" font-weight="600" fill="{color}">{escape(script)}</text>',
        ])

    for cx, spec in zip(card_xs, stages_row1):
        append_stage_card(cx, row1_y, spec)
    for cx, spec in zip(card_xs, stages_row2):
        append_stage_card(cx, row2_y, spec)

    # 5. 中央外置状态机总线 (y=342..404)
    parts.extend([
        f'  <rect x="36" y="{bus_y}" width="1088" height="{bus_h}" rx="14" fill="#f0f9ff" stroke="#0284c7" stroke-width="1.6" filter="url(#wfShadow)"/>',
        f'  <rect x="52" y="{bus_y + 15}" width="198" height="32" rx="8" fill="#0066cc"/>',
        f'  <text x="151" y="{bus_y + 35}" text-anchor="middle" class="mono" font-size="11.5" font-weight="700" fill="#ffffff">paper_workspace/state.json</text>',
        f'  <text x="266" y="{bus_y + 27}" class="ui" font-size="13" font-weight="700" fill="#0c4a6e">{escape(bus_line1)}</text>',
        f'  <text x="266" y="{bus_y + 47}" class="ui" font-size="11.5" fill="#0369a1">{escape(bus_line2)}</text>',
        f'  <rect x="936" y="{bus_y + 15}" width="172" height="32" rx="8" fill="#e0f2fe" stroke="#7dd3fc" stroke-width="1"/>',
        f'  <text x="1022" y="{bus_y + 35}" text-anchor="middle" class="mono" font-size="11" font-weight="700" fill="#0369a1">{escape(bus_badge)}</text>',
    ])

    # 6. 顶层返工回环路径（走廊 y=589..620，末端控制点共轴垂直指向 Stage 4 底边 y=584+11=595）
    parts.extend([
        '  <path d="M968,589 Q968,608 944,608 L216,608 Q192,608 192,595" fill="none" stroke="#e11d48" stroke-width="1.8" stroke-dasharray="6,4" marker-end="url(#arrow-red)"/>',
        '  <rect x="368" y="596" width="424" height="24" rx="12" fill="#fff1f2" stroke="#fda4af" stroke-width="1.1"/>',
        f'  <text x="580" y="612" text-anchor="middle" class="ui" font-size="11" font-weight="700" fill="#be123c">{escape(rework_text)}</text>',
    ])

    # 7. 底部零依赖 Python 本地计算底座 (y=632..730)
    parts.extend([
        f'  <rect x="36" y="{engine_y}" width="1088" height="{engine_h}" rx="16" fill="#1d1d1f" filter="url(#wfShadow)"/>',
        f'  <circle cx="58" cy="{engine_y + 20}" r="4.5" fill="#ff5f56"/>',
        f'  <circle cx="74" cy="{engine_y + 20}" r="4.5" fill="#ffbd2e"/>',
        f'  <circle cx="90" cy="{engine_y + 20}" r="4.5" fill="#27c93f"/>',
        f'  <text x="108" y="{engine_y + 24}" class="ui" font-size="12" font-weight="600" fill="#f5f5f7">{escape(engine_title)}</text>',
        f'  <text x="1108" y="{engine_y + 24}" text-anchor="end" class="mono" font-size="11" font-weight="600" fill="#64d2ff">{escape(engine_meta)}</text>',
    ])
    for idx, (sc_name, sc_stage, sc_col, sc_desc) in enumerate(scripts_meta):
        sx = 52 + idx * (255 + 12)
        sy = engine_y + 38
        parts.extend([
            f'  <rect x="{sx}" y="{sy}" width="255" height="46" rx="10" fill="#2c2c2e" stroke="#3f3f46" stroke-width="1"/>',
            f'  <text x="{sx + 12}" y="{sy + 19}" class="mono" font-size="12" font-weight="700" fill="{sc_col}">{escape(sc_name)}</text>',
            f'  <text x="{sx + 243}" y="{sy + 18}" text-anchor="end" class="mono" font-size="10" font-weight="600" fill="#a1a1aa">{escape(sc_stage)}</text>',
            f'  <text x="{sx + 12}" y="{sy + 37}" class="ui" font-size="11" fill="#e4e4e7">{escape(sc_desc)}</text>',
        ])

    # 8. 页脚
    parts.append(
        f'  <text x="{w / 2:.0f}" y="753" text-anchor="middle" class="ui" font-size="11.5" fill="#86868b">{escape(footer_text)}</text>'
    )
    parts.append("</svg>")
    return "\n".join(parts) + "\n"


def generate_workflow_diagrams() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    for lang in ("zh", "en"):
        out_path = FIG_DIR / f"workflow_0to1_{lang}.svg"
        out_path.write_text(build_workflow_0to1_svg(lang), encoding="utf-8")
        print(f"[WORKFLOW] {out_path.name} OK")


def generate_charts() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    for filename, cmd in CHART_COMMANDS:
        out_path = FIG_DIR / filename
        rc, out, err = run_live([str(SCRIPTS / "render_chart.py"), *cmd, "--out", str(out_path)])
        if rc != 0:
            raise RuntimeError(f"生成 {filename} 失败: {out}\n{err}")
        print(f"[CHART] {filename} OK")


def generate_terminal_cards(*, offline: bool = False) -> None:
    # 1. profile_data.py
    rc1, out1, err1 = run_live([
        str(SCRIPTS / "profile_data.py"),
        "examples/data/survey_demo.csv",
        "--group", "购买渠道",
        "--scale", "界面体验=界面美观,导航清晰,-操作繁琐",
    ])
    if rc1 != 0:
        raise RuntimeError(f"profile_data.py 失败: {err1}")
    lines1 = [ln.strip() for ln in out1.splitlines() if ln.strip()]
    alpha_line = next(ln for ln in lines1 if "α=" in ln)
    speed_line = next(ln for ln in lines1 if "答题时长过短" in ln)
    meta_line = next(ln for ln in lines1 if "排除元数据" in ln)
    (FIG_DIR / "term_profile_data.svg").write_text(
        build_apple_card_svg(
            doc_title="Paper OS · 数据剖析终端演示卡（profile_data.py）",
            eyebrow="数据剖析 · PROFILE",
            headline_lines=("问卷数据，", "一眼看清问题。"),
            subtitle_lines=("自动隔离问卷星元数据、反转反向计分题计算 Cronbach α，", "并提前揪出秒填、直线作答与小样本画图陷阱。"),
            metrics=[
                ("120 份", "自动排除 4 列问卷星元数据", "#1d1d1f"),
                ("α = 0.84", "反向题自动反转 · 信度良好", "#0066cc"),
                ("4 份秒填", "最短 8 秒 · 质量风险即刻拦截", "#1d1d1f"),
            ],
            terminal_lines=[
                ('$ profile_data.py survey_demo.csv --scale "界面体验=界面美观,导航清晰,-操作繁琐"', "#64d2ff"),
                (alpha_line, "#30d158"),
                (meta_line, "#ffd60a"),
                (speed_line, "#ffd60a"),
            ],
        ),
        encoding="utf-8",
    )
    print("[CARD] term_profile_data.svg OK")

    # 2. verify_refs.py (联网项)
    if not offline:
        rc2, out2, err2 = run_live([
            str(SCRIPTS / "verify_refs.py"),
            "check-doi", "10.1038/s41586-021-03819-2", "10.9999/fake-doi-000", "--style", "gbt7714",
        ])
        if rc2 != 2 or "[OK]" not in out2:
            raise RuntimeError(f"verify_refs.py 联网演示失败: {out2}\n{err2}")
        lines2 = [ln.strip() for ln in out2.splitlines() if ln.strip()]
        head2 = lines2[0]
        ok2 = next(ln for ln in lines2 if ln.startswith("[OK]"))
        bad2 = next(ln for ln in lines2 if ln.startswith("[NOT_FOUND]"))
        (FIG_DIR / "term_verify_refs.svg").write_text(
            build_apple_card_svg(
                doc_title="Paper OS · 文献核验终端演示卡（verify_refs.py）",
                eyebrow="文献核验 · VERIFY REFS",
                headline_lines=("每一条引用，", "都有据可查。"),
                subtitle_lines=("直连 Crossref 只读核验真实元数据并按 GB/T 7714 排版，", "任何编造或失效 DOI 即刻拦截标为 [待核验]。"),
                metrics=[
                    ("1 / 2", "真 DOI 核验通过 · 退出码 2 拦截", "#1d1d1f"),
                    ("NOT_FOUND", "假 DOI 零放行 · 标 [待核验]", "#ff3b30"),
                    ("GB/T 7714", "作者缩写、卷期页码自动规范", "#0066cc"),
                ],
                terminal_lines=[
                    ("$ verify_refs.py check-doi 10.1038/s41586-021-03819-2 10.9999/fake-doi-000 --style gbt7714", "#64d2ff"),
                    (head2, "#f5f5f7"),
                    (ok2, "#30d158"),
                    (bad2, "#ff453a"),
                ],
            ),
            encoding="utf-8",
        )
        print("[CARD] term_verify_refs.svg OK")

    # 3. docx_audit.py verify
    rc3, out3, err3 = run_live([
        str(SCRIPTS / "docx_audit.py"),
        "verify", "examples/data/demo_orig.docx", "examples/data/demo_tampered.docx",
    ])
    if rc3 != 2:
        raise RuntimeError(f"docx_audit.py 失败: {out3}\n{err3}")
    lines3 = [ln.strip() for ln in out3.splitlines() if ln.strip()]
    head3 = lines3[0]
    ph3 = next(ln for ln in lines3 if "占位符" in ln)
    num3 = next(ln for ln in lines3 if "新增数值" in ln)
    xxx3 = next(ln for ln in lines3 if "匿名化" in ln)
    (FIG_DIR / "term_docx_audit.svg").write_text(
        build_apple_card_svg(
            doc_title="Paper OS · 终稿验收终端演示卡（docx_audit.py）",
            eyebrow="终稿验收 · DOCX AUDIT",
            headline_lines=("改完一稿，", "结构数字不走样。"),
            subtitle_lines=("零依赖深度体检 OOXML：硬阻断页脚页码丢失、编造数值与残留待填，", "同时对中文论文常规匿名化 XXX 温和提醒不误杀。"),
            metrics=[
                ("FAIL 阻断", "篡改稿退出码 2 · 杜绝带病交稿", "#ff3b30"),
                ("3 类定位", "页码域 / 编造数值 / 【待填】", "#1d1d1f"),
                ("0 误伤", "匿名化 XXX 降级提醒不阻断", "#0066cc"),
            ],
            terminal_lines=[
                (head3, "#ff453a"),
                (ph3, "#ff453a"),
                (num3, "#ff453a"),
                (xxx3, "#ffd60a"),
            ],
        ),
        encoding="utf-8",
    )
    print("[CARD] term_docx_audit.svg OK")

    # 4. render_chart.py
    with tempfile.TemporaryDirectory(prefix="paper_os_card_") as td:
        tmp_svg = Path(td) / "fig4_scatter_ols.svg"
        rc4, out4, err4 = run_live([
            str(SCRIPTS / "render_chart.py"),
            "scatter", "examples/data/survey_demo.csv",
            "--x", "页面清晰度", "--y", "复购意愿", "--hue", "购买渠道",
            "--out", str(tmp_svg),
        ])
        if rc4 != 0:
            raise RuntimeError(f"render_chart.py 失败: {out4}\n{err4}")
        lines4 = [ln.strip() for ln in out4.splitlines() if ln.strip()]
        gen4 = lines4[0].replace(str(tmp_svg), "examples/figures/fig4_scatter_ols.svg")
        sum4 = lines4[1]
        basis4 = next(ln for ln in lines4 if ln.startswith("[口径]"))
    (FIG_DIR / "term_render_chart.svg").write_text(
        build_apple_card_svg(
            doc_title="Paper OS · 科研画图终端演示卡（render_chart.py）",
            eyebrow="科研画图 · RENDER CHART",
            headline_lines=("零依赖直出，", "出版级矢量图表。"),
            subtitle_lines=("无需安装 matplotlib，直接读取 CSV/XLSX 输出 5 种科研 SVG，", "自动计算 OLS 回归、95% CI 与样本口径，并可一键嵌入 Word。"),
            metrics=[
                ("5 种图型", "柱状 · 抖动 · 折线 · 散点 · 热力图", "#1d1d1f"),
                ("r = 0.86", "OLS + 95% CI + p 值实算标注", "#0066cc"),
                ("SVG 矢量", "无损缩放 · embed-svg 直入 Word", "#1d1d1f"),
            ],
            terminal_lines=[
                ("$ render_chart.py scatter survey_demo.csv --x 页面清晰度 --y 复购意愿 --hue 购买渠道 --out fig4.svg", "#64d2ff"),
                (gen4, "#30d158"),
                (sum4, "#f5f5f7"),
                (basis4, "#ffd60a"),
            ],
        ),
        encoding="utf-8",
    )
    print("[CARD] term_render_chart.svg OK")


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="一键复现 Paper OS 5 张科研矢量图、4 张苹果风终端演示卡与双语 0→1 工程流程图")
    parser.add_argument("--charts-only", action="store_true", help="仅重新生成 5 张离线科研图表")
    parser.add_argument("--workflow-only", action="store_true", help="仅重新生成中英双语 0→1 工程流程图 SVG")
    parser.add_argument("--offline", action="store_true", help="离线模式：跳过需联网 Crossref 的 term_verify_refs.svg")
    args = parser.parse_args(argv)

    if args.workflow_only:
        generate_workflow_diagrams()
        print("=== WORKFLOW GENERATION COMPLETE ===")
        return 0

    generate_charts()
    if not args.charts_only:
        generate_workflow_diagrams()
        generate_terminal_cards(offline=args.offline)
    print("=== SHOWCASE GENERATION COMPLETE ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
