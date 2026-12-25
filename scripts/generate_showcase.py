#!/usr/bin/env python3
"""
Paper OS 展示图与苹果风终端演示卡可复现生成器（纯 Python >= 3.10 标准库）。

用途：
- 一键按 README 中完全一致的命令重新生成 5 张科研矢量图（examples/figures/fig1..fig5.svg）；
- 实时运行仓库核心脚本生成 4 张苹果设计风终端演示卡（examples/figures/term_*.svg，960x660）；
- 支持 `--charts-only`（仅重绘 5 张离线科研图，无需联网）与 `--offline`（离线跳过联网 DOI 卡片）。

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

UI_FONT = "'SF Pro Display', 'SF Pro Text', -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', sans-serif"
MONO_FONT = "'SF Mono', Menlo, Monaco, Consolas, 'Courier New', monospace"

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
    parser = argparse.ArgumentParser(description="一键复现 Paper OS 5 张科研矢量图与 4 张苹果风终端演示卡")
    parser.add_argument("--charts-only", action="store_true", help="仅重新生成 5 张离线科研图表")
    parser.add_argument("--offline", action="store_true", help="离线模式：跳过需联网 Crossref 的 term_verify_refs.svg")
    args = parser.parse_args(argv)

    generate_charts()
    if not args.charts_only:
        generate_terminal_cards(offline=args.offline)
    print("=== SHOWCASE GENERATION COMPLETE ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
