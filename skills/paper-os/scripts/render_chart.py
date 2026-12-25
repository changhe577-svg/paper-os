#!/usr/bin/env python3
"""
零依赖出版级科研矢量图表（SVG）生成脚本（纯 Python >= 3.10 标准库）。

用途：
- 绝不修改任何输入数据文件，仅向 --out 指定路径写出标准矢量 SVG（可直接嵌入 Word/WPS/PPT/LaTeX/浏览器）；
- 兼容 CSV / TSV / XLSX（UTF-8 / BOM / UTF-16 / GB18030，支持 --sheet）；
- 遵循 Nature / 中文核心期刊出版美学：纯白底色、无顶/右边框、色盲友好 Okabe-Ito 分类色板与 RdBu_r 发散色阶、
  冗余线型/点形编码（黑白打印可辨）、防文字截断排版；
- 支持 5 种核心科研图型：
  1. bar     分组柱状图 + 误差线（SD / SE / 95% CI），小样本 n < 10 自动叠加原始散点并提醒；
  2. strip   小样本散点抖动图 + 中位数粗横线 + IQR 须线；
  3. line    单/多系列折线图 + 误差棒/95% 置信带 + 颜色/线型/点形三重冗余编码；
  4. scatter 散点图 + OLS 线性回归线 + 95% 置信区间阴影带 + 实算 n/r/R²/p 图角标注；
  5. heatmap 下三角/全矩阵 Pearson 相关热力图（RdBu_r 蓝白红发散 + 显著性星号 + 色条）。

协议：MIT License
"""

from __future__ import annotations

import sys

if sys.version_info < (3, 10):
    sys.stderr.write(
        f"[ERROR] paper-os 脚本需要 Python >= 3.10（当前版本: {sys.version.split()[0]}），请升级 Python 后重试。\n"
    )
    raise SystemExit(1)

import argparse
import math
import statistics
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from profile_data import (  # noqa: E402
    ID_COL_NAME_RE,
    MISSING_TOKENS,
    _classify_metadata_role,
    _match_text_likert,
    _pearson_with_p,
    _percentile,
    _read_table,
    _try_float,
)

# 色盲安全 Okabe-Ito 学术分类配色
OKABE_ITO = [
    "#0072B2",  # 蓝
    "#E69F00",  # 橙
    "#009E73",  # 青绿
    "#D55E00",  # 朱红
    "#CC79A7",  # 紫红
    "#56B4E9",  # 天蓝
    "#7F7F7F",  # 中性灰
]

LINE_DASHES = ["", "6,3", "2,2", "8,3,2,3", "10,3", "4,4", "1,3"]
MARKER_SHAPES = ["circle", "square", "triangle", "diamond"]

FONT_ZH = "'Microsoft YaHei', 'SimSun', 'PingFang SC', 'Noto Sans CJK SC', 'Times New Roman', sans-serif"
FONT_EN = "'Arial', 'Helvetica Neue', 'DejaVu Sans', sans-serif"


def _font_family(lang: str) -> str:
    return FONT_EN if lang == "en" else FONT_ZH


def _t_crit_95(df: int) -> float:
    """双侧 95% 置信区间 t 临界值表（纯标准库精确查表 + Cornish-Fisher 大自由度近似）。"""
    table = {
        1: 12.706, 2: 4.303, 3: 3.182, 4: 2.776, 5: 2.571,
        6: 2.447, 7: 2.365, 8: 2.306, 9: 2.262, 10: 2.228,
        11: 2.201, 12: 2.179, 13: 2.160, 14: 2.145, 15: 2.131,
        16: 2.120, 17: 2.110, 18: 2.101, 19: 2.093, 20: 2.086,
        22: 2.074, 24: 2.064, 26: 2.056, 28: 2.048, 30: 2.042,
        40: 2.021, 60: 2.000, 120: 1.980,
    }
    if df <= 1:
        return 12.706
    if df in table:
        return table[df]
    keys = sorted(table)
    if df > keys[-1]:
        return 1.960
    for a, b in zip(keys, keys[1:]):
        if a < df < b:
            ratio = (df - a) / (b - a)
            return table[a] + ratio * (table[b] - table[a])
    return 1.960


def _nice_ticks(vmin: float, vmax: float, target_ticks: int = 5, *, force_zero: bool = False) -> tuple[float, float, list[float]]:
    """计算美观整洁的坐标轴刻度。"""
    if force_zero:
        vmin = min(0.0, vmin)
        vmax = max(0.0, vmax)
    if vmin == vmax:
        delta = abs(vmin) * 0.2 if vmin != 0 else 1.0
        vmin -= delta
        vmax += delta

    span = vmax - vmin
    raw_step = span / max(target_ticks - 1, 1)
    mag = 10.0 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    if norm <= 1.0:
        step = 1.0 * mag
    elif norm <= 2.0:
        step = 2.0 * mag
    elif norm <= 2.5:
        step = 2.5 * mag
    elif norm <= 5.0:
        step = 5.0 * mag
    else:
        step = 10.0 * mag

    lo = math.floor(vmin / step) * step
    hi = math.ceil(vmax / step) * step
    if force_zero and vmin >= 0.0:
        lo = 0.0
    ticks: list[float] = []
    cur = lo
    guard = 0
    while cur <= hi + step * 1e-6 and guard < 20:
        ticks.append(0.0 if abs(cur) < step * 1e-9 else round(cur, 10))
        cur += step
        guard += 1
    return ticks[0], ticks[-1], ticks


def _fmt_tick(v: float) -> str:
    if abs(v) < 1e-12:
        return "0"
    if abs(v) >= 10000 or (0 < abs(v) < 0.001):
        return f"{v:.2e}"
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.3f}".rstrip("0").rstrip(".")


def _error_half_width(vals: list[float], mode: str) -> float:
    n = len(vals)
    if n < 2 or mode == "none":
        return 0.0
    sd = statistics.stdev(vals)
    if mode == "sd":
        return sd
    se = sd / math.sqrt(n)
    if mode == "se":
        return se
    if mode == "ci95":
        return se * _t_crit_95(n - 1)
    return 0.0


def _draw_marker(shape: str, cx: float, cy: float, r: float, fill: str, stroke: str = "#FFFFFF", sw: float = 1.0, opacity: float = 0.92) -> str:
    if shape == "square":
        s = r * 1.75
        return (
            f'<rect x="{cx - s / 2:.2f}" y="{cy - s / 2:.2f}" width="{s:.2f}" height="{s:.2f}" '
            f'fill="{fill}" fill-opacity="{opacity}" stroke="{stroke}" stroke-width="{sw}"/>'
        )
    if shape == "triangle":
        pts = f"{cx:.2f},{cy - r * 1.25:.2f} {cx - r * 1.15:.2f},{cy + r * 0.95:.2f} {cx + r * 1.15:.2f},{cy + r * 0.95:.2f}"
        return f'<polygon points="{pts}" fill="{fill}" fill-opacity="{opacity}" stroke="{stroke}" stroke-width="{sw}"/>'
    if shape == "diamond":
        pts = f"{cx:.2f},{cy - r * 1.25:.2f} {cx + r * 1.15:.2f},{cy:.2f} {cx:.2f},{cy + r * 1.25:.2f} {cx - r * 1.15:.2f},{cy:.2f}"
        return f'<polygon points="{pts}" fill="{fill}" fill-opacity="{opacity}" stroke="{stroke}" stroke-width="{sw}"/>'
    return (
        f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{r:.2f}" '
        f'fill="{fill}" fill-opacity="{opacity}" stroke="{stroke}" stroke-width="{sw}"/>'
    )


def _deterministic_jitter(idx: int, count: int, max_half: float) -> float:
    """确定性抖动偏移（黄金比例低差异序列，零随机波动、可 100% 复现）。"""
    if count <= 1:
        return 0.0
    frac = ((idx * 0.61803398875) % 1.0) * 2.0 - 1.0
    return frac * max_half


def _require_columns(headers: list[str], needed: list[str]) -> None:
    missing = [c for c in needed if c and c not in headers]
    if missing:
        raise ValueError(f"指定的列不存在: {missing}；可用列名: {headers}")


def _extract_numeric_series(rows: list[dict[str, str]], col: str) -> list[float | None]:
    raw_vals = [r.get(col, "").strip() for r in rows]
    non_missing = [v for v in raw_vals if v.lower() not in MISSING_TOKENS]
    nums = [_try_float(v) for v in non_missing]
    if non_missing and sum(1 for x in nums if x is not None) / len(non_missing) >= 0.8:
        return [None if v.lower() in MISSING_TOKENS else _try_float(v) for v in raw_vals]
    tl = _match_text_likert(non_missing)
    if tl is not None:
        used_map, _ = tl
        return [float(used_map[v]) if v in used_map else None for v in raw_vals]
    return [None if v.lower() in MISSING_TOKENS else _try_float(v) for v in raw_vals]


def _svg_open(width: int, height: int, lang: str, title: str) -> list[str]:
    ff = _font_family(lang)
    return [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        f'  <title>{escape(title or "Paper OS Scientific Figure")}</title>',
        "  <defs>",
        f"    <style>text {{ font-family: {ff}; fill: #1F2937; }}</style>",
        "  </defs>",
        f'  <rect x="0" y="0" width="{width}" height="{height}" fill="#FFFFFF"/>',
    ]


def _render_legend(
    parts: list[str],
    items: list[tuple[str, str, str, str]],
    x_right: float,
    y_top: float,
    *,
    is_line: bool = False,
) -> None:
    """顶部水平无框图例（项格式: label, color, dash, shape）。"""
    if not items:
        return
    est_widths = [max(48, len(lbl) * 11 + 32) for lbl, _, _, _ in items]
    total_w = sum(est_widths) + 12 * (len(items) - 1)
    x = max(76.0, x_right - total_w)
    for (lbl, col, dash, shape), w in zip(items, est_widths):
        if is_line:
            dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
            parts.append(
                f'  <line x1="{x:.1f}" y1="{y_top:.1f}" x2="{x + 18:.1f}" y2="{y_top:.1f}" '
                f'stroke="{col}" stroke-width="2.2"{dash_attr}/>'
            )
            parts.append("  " + _draw_marker(shape, x + 9, y_top, 3.6, col))
            tx = x + 24
        else:
            parts.append(f'  <rect x="{x:.1f}" y="{y_top - 5.5:.1f}" width="11" height="11" rx="1.5" fill="{col}"/>')
            tx = x + 16
        parts.append(f'  <text x="{tx:.1f}" y="{y_top + 4:.1f}" font-size="11.5">{escape(lbl)}</text>')
        x += w + 12


def _draw_axes(
    parts: list[str],
    left: float,
    top: float,
    plot_w: float,
    plot_h: float,
    y_min: float,
    y_max: float,
    y_ticks: list[float],
    xlabel: str,
    ylabel: str,
    title: str,
    width: int,
    height: int,
) -> None:
    bottom = top + plot_h
    right = left + plot_w

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    if title:
        parts.append(
            f'  <text x="{width / 2:.1f}" y="28" text-anchor="middle" font-size="15" font-weight="600">{escape(title)}</text>'
        )

    # 水平淡灰网格线 + Y 刻度
    for tv in y_ticks:
        yp = y_px(tv)
        parts.append(
            f'  <line x1="{left:.1f}" y1="{yp:.2f}" x2="{right:.1f}" y2="{yp:.2f}" '
            f'stroke="#E5E7EB" stroke-width="0.9"/>'
        )
        parts.append(
            f'  <line x1="{left - 5:.1f}" y1="{yp:.2f}" x2="{left:.1f}" y2="{yp:.2f}" '
            f'stroke="#1F2937" stroke-width="1.2"/>'
        )
        parts.append(
            f'  <text x="{left - 9:.1f}" y="{yp + 4:.2f}" text-anchor="end" font-size="11">{escape(_fmt_tick(tv))}</text>'
        )

    # 左轴 & 底轴（顶、右轴去除，符合学术期刊风格）
    parts.append(f'  <line x1="{left:.1f}" y1="{top:.1f}" x2="{left:.1f}" y2="{bottom:.1f}" stroke="#1F2937" stroke-width="1.3"/>')
    parts.append(f'  <line x1="{left:.1f}" y1="{bottom:.1f}" x2="{right:.1f}" y2="{bottom:.1f}" stroke="#1F2937" stroke-width="1.3"/>')

    if xlabel:
        parts.append(
            f'  <text x="{left + plot_w / 2:.1f}" y="{height - 14}" text-anchor="middle" font-size="12.5" font-weight="500">{escape(xlabel)}</text>'
        )
    if ylabel:
        parts.append(
            f'  <text x="20" y="{top + plot_h / 2:.1f}" text-anchor="middle" font-size="12.5" font-weight="500" '
            f'transform="rotate(-90 20 {top + plot_h / 2:.1f})">{escape(ylabel)}</text>'
        )


def render_bar_or_strip(
    rows: list[dict[str, str]],
    headers: list[str],
    *,
    kind: str,
    x_col: str,
    y_col: str,
    hue_col: str | None,
    error_mode: str,
    show_points: bool,
    title: str,
    xlabel: str,
    ylabel: str,
    width: int,
    height: int,
    lang: str,
) -> tuple[str, dict[str, Any]]:
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    y_series = _extract_numeric_series(rows, y_col)

    x_order: list[str] = []
    hue_order: list[str] = []
    buckets: dict[tuple[str, str], list[float]] = {}
    for r, yv in zip(rows, y_series):
        xv = r.get(x_col, "").strip()
        if not xv or xv.lower() in MISSING_TOKENS or yv is None:
            continue
        hv = r.get(hue_col, "").strip() if hue_col else "__single__"
        if hue_col and (not hv or hv.lower() in MISSING_TOKENS):
            continue
        if xv not in x_order:
            x_order.append(xv)
        if hv not in hue_order:
            hue_order.append(hv)
        buckets.setdefault((xv, hv), []).append(yv)

    if not x_order or not buckets:
        raise ValueError(f"列 `{x_col}` 与 `{y_col}` 组合后无有效数值样本，无法绘图")

    min_group_n = min(len(vs) for vs in buckets.values())
    auto_points = (kind == "bar" and min_group_n < 10 and not show_points)
    draw_points = show_points or auto_points or (kind == "strip")

    # 计算值域
    all_vals: list[float] = []
    for vs in buckets.values():
        all_vals.extend(vs)
        if kind == "bar":
            m = statistics.fmean(vs)
            hw = _error_half_width(vs, error_mode)
            all_vals.extend([m - hw, m + hw])

    y_min, y_max, y_ticks = _nice_ticks(min(all_vals), max(all_vals), target_ticks=5, force_zero=(kind == "bar"))
    if y_max <= y_min:
        y_max = y_min + 1.0

    left, right_m, top, bottom_m = 74.0, 28.0, (68.0 if hue_col else 50.0), 66.0
    plot_w = width - left - right_m
    plot_h = height - top - bottom_m
    bottom = top + plot_h

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} by {x_col}")
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title, width, height)

    if hue_col:
        legend_items = [(h, OKABE_ITO[i % len(OKABE_ITO)], "", MARKER_SHAPES[i % len(MARKER_SHAPES)]) for i, h in enumerate(hue_order)]
        _render_legend(parts, legend_items, left + plot_w, 48.0, is_line=False)

    n_x = len(x_order)
    n_h = len(hue_order)
    cat_slot = plot_w / max(n_x, 1)
    group_w = min(cat_slot * 0.72, 110.0 * n_h)
    sub_w = group_w / max(n_h, 1)
    bar_w = sub_w * 0.78

    if y_min < 0 < y_max:
        y0 = y_px(0.0)
        parts.append(f'  <line x1="{left:.1f}" y1="{y0:.2f}" x2="{left + plot_w:.1f}" y2="{y0:.2f}" stroke="#4B5563" stroke-width="1.0"/>')

    for xi, xv in enumerate(x_order):
        cx_cat = left + (xi + 0.5) * cat_slot
        parts.append(f'  <line x1="{cx_cat:.2f}" y1="{bottom:.1f}" x2="{cx_cat:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        lbl_disp = xv if len(xv) <= 14 else xv[:13] + "…"
        parts.append(f'  <text x="{cx_cat:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11.5">{escape(lbl_disp)}</text>')

        for hi, hv in enumerate(hue_order):
            vs = buckets.get((xv, hv))
            if not vs:
                continue
            col = OKABE_ITO[(hi if hue_col else xi) % len(OKABE_ITO)]
            cx = cx_cat - group_w / 2.0 + (hi + 0.5) * sub_w

            if kind == "bar":
                mean_v = statistics.fmean(vs)
                hw = _error_half_width(vs, error_mode)
                y_zero = y_px(0.0 if y_min <= 0 <= y_max else y_min)
                y_val = y_px(mean_v)
                ry = min(y_val, y_zero)
                rh = max(1.0, abs(y_val - y_zero))
                parts.append(
                    f'  <rect x="{cx - bar_w / 2:.2f}" y="{ry:.2f}" width="{bar_w:.2f}" height="{rh:.2f}" '
                    f'fill="{col}" fill-opacity="{0.76 if draw_points else 0.88}" stroke="#1F2937" stroke-width="0.9"/>'
                )
                if hw > 0:
                    y_hi = y_px(mean_v + hw)
                    y_lo = y_px(mean_v - hw)
                    cap = min(6.0, bar_w * 0.25)
                    parts.append(f'  <line x1="{cx:.2f}" y1="{y_hi:.2f}" x2="{cx:.2f}" y2="{y_lo:.2f}" stroke="#111827" stroke-width="1.4"/>')
                    parts.append(f'  <line x1="{cx - cap:.2f}" y1="{y_hi:.2f}" x2="{cx + cap:.2f}" y2="{y_hi:.2f}" stroke="#111827" stroke-width="1.4"/>')
                    parts.append(f'  <line x1="{cx - cap:.2f}" y1="{y_lo:.2f}" x2="{cx + cap:.2f}" y2="{y_lo:.2f}" stroke="#111827" stroke-width="1.4"/>')

            if draw_points:
                jitter_r = min(bar_w * 0.34, 18.0)
                for p_idx, val in enumerate(vs):
                    px = cx + _deterministic_jitter(p_idx, len(vs), jitter_r)
                    py = y_px(val)
                    pt_fill = "#111827" if kind == "bar" else col
                    parts.append(
                        f'  <circle cx="{px:.2f}" cy="{py:.2f}" r="{3.2 if kind == "bar" else 4.2}" '
                        f'fill="{pt_fill}" fill-opacity="{0.65 if kind == "bar" else 0.82}" stroke="#FFFFFF" stroke-width="0.9"/>'
                    )

            if kind == "strip":
                s_vs = sorted(vs)
                med = statistics.median(s_vs)
                q1 = _percentile(s_vs, 0.25)
                q3 = _percentile(s_vs, 0.75)
                y_med = y_px(med)
                y_q1, y_q3 = y_px(q1), y_px(q3)
                bar_half = min(bar_w * 0.38, 24.0)
                parts.append(f'  <line x1="{cx:.2f}" y1="{y_q3:.2f}" x2="{cx:.2f}" y2="{y_q1:.2f}" stroke="#111827" stroke-width="1.6"/>')
                parts.append(f'  <line x1="{cx - bar_half * 0.45:.2f}" y1="{y_q3:.2f}" x2="{cx + bar_half * 0.45:.2f}" y2="{y_q3:.2f}" stroke="#111827" stroke-width="1.3"/>')
                parts.append(f'  <line x1="{cx - bar_half * 0.45:.2f}" y1="{y_q1:.2f}" x2="{cx + bar_half * 0.45:.2f}" y2="{y_q1:.2f}" stroke="#111827" stroke-width="1.3"/>')
                parts.append(f'  <line x1="{cx - bar_half:.2f}" y1="{y_med:.2f}" x2="{cx + bar_half:.2f}" y2="{y_med:.2f}" stroke="#111827" stroke-width="2.6"/>')

    # 图注：注明误差棒口径
    if kind == "bar" and error_mode != "none":
        note = {"sd": "误差棒: ±SD", "se": "误差棒: ±SE", "ci95": "误差棒: 95% CI"}.get(error_mode, "")
        if lang == "en":
            note = {"sd": "Error bars: ±SD", "se": "Error bars: ±SE", "ci95": "Error bars: 95% CI"}.get(error_mode, "")
        if auto_points:
            note += " | 小样本已自动叠加原始散点" if lang != "en" else " | Raw points overlaid (small n)"
        parts.append(f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">{escape(note)}</text>')
    elif kind == "strip":
        note = "粗横线: 中位数 | 须线: IQR (Q1–Q3)" if lang != "en" else "Bold bar: Median | Whiskers: IQR (Q1–Q3)"
        parts.append(f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">{escape(note)}</text>')

    parts.append("</svg>")
    meta = {
        "kind": kind,
        "groups": len(buckets),
        "points": sum(len(v) for v in buckets.values()),
        "min_group_n": min_group_n,
        "auto_points_overlaid": auto_points,
    }
    return "\n".join(parts), meta


def render_line(
    rows: list[dict[str, str]],
    headers: list[str],
    *,
    x_col: str,
    y_col: str,
    hue_col: str | None,
    error_mode: str,
    title: str,
    xlabel: str,
    ylabel: str,
    width: int,
    height: int,
    lang: str,
) -> tuple[str, dict[str, Any]]:
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    y_series = _extract_numeric_series(rows, y_col)

    x_order: list[str] = []
    hue_order: list[str] = []
    buckets: dict[tuple[str, str], list[float]] = {}
    for r, yv in zip(rows, y_series):
        xv = r.get(x_col, "").strip()
        if not xv or xv.lower() in MISSING_TOKENS or yv is None:
            continue
        hv = r.get(hue_col, "").strip() if hue_col else "__single__"
        if hue_col and (not hv or hv.lower() in MISSING_TOKENS):
            continue
        if xv not in x_order:
            x_order.append(xv)
        if hv not in hue_order:
            hue_order.append(hv)
        buckets.setdefault((xv, hv), []).append(yv)

    if len(x_order) < 2:
        raise ValueError(f"折线图要求 `{x_col}` 至少包含 2 个有效横轴刻度点（当前: {len(x_order)}）")

    # 聚合均值与误差半宽
    agg: dict[tuple[str, str], tuple[float, float]] = {}
    all_vals: list[float] = []
    for k, vs in buckets.items():
        m = statistics.fmean(vs)
        hw = _error_half_width(vs, error_mode)
        agg[k] = (m, hw)
        all_vals.extend([m - hw, m + hw])

    y_min, y_max, y_ticks = _nice_ticks(min(all_vals), max(all_vals), target_ticks=5, force_zero=False)
    left, right_m, top, bottom_m = 74.0, 28.0, (68.0 if hue_col else 50.0), 66.0
    plot_w = width - left - right_m
    plot_h = height - top - bottom_m
    bottom = top + plot_h

    def x_px(i: int) -> float:
        return left + (i / max(len(x_order) - 1, 1)) * (plot_w - 32.0) + 16.0

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} over {x_col}")
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title, width, height)

    if hue_col:
        legend_items = [
            (h, OKABE_ITO[i % len(OKABE_ITO)], LINE_DASHES[i % len(LINE_DASHES)], MARKER_SHAPES[i % len(MARKER_SHAPES)])
            for i, h in enumerate(hue_order)
        ]
        _render_legend(parts, legend_items, left + plot_w, 48.0, is_line=True)

    # X 轴刻度
    step_lbl = max(1, math.ceil(len(x_order) / 10))
    for i, xv in enumerate(x_order):
        xp = x_px(i)
        parts.append(f'  <line x1="{xp:.2f}" y1="{bottom:.1f}" x2="{xp:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        if i % step_lbl == 0 or i == len(x_order) - 1:
            lbl = xv if len(xv) <= 12 else xv[:11] + "…"
            parts.append(f'  <text x="{xp:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11">{escape(lbl)}</text>')

    # 绘制每个系列的误差带 + 折线 + 点形
    for hi, hv in enumerate(hue_order):
        col = OKABE_ITO[hi % len(OKABE_ITO)]
        dash = LINE_DASHES[hi % len(LINE_DASHES)] if hue_col else ""
        shape = MARKER_SHAPES[hi % len(MARKER_SHAPES)]
        pts: list[tuple[float, float, float, float]] = []
        for i, xv in enumerate(x_order):
            if (xv, hv) in agg:
                m, hw = agg[(xv, hv)]
                pts.append((x_px(i), y_px(m), y_px(m + hw), y_px(m - hw)))
        if not pts:
            continue

        # 误差带（当有误差且 ≥2 点）
        if any(abs(p[2] - p[3]) > 0.5 for p in pts) and len(pts) >= 2:
            upper = " ".join(f"{p[0]:.2f},{p[2]:.2f}" for p in pts)
            lower = " ".join(f"{p[0]:.2f},{p[3]:.2f}" for p in reversed(pts))
            parts.append(f'  <polygon points="{upper} {lower}" fill="{col}" fill-opacity="0.14" stroke="none"/>')

        poly = " ".join(f"{p[0]:.2f},{p[1]:.2f}" for p in pts)
        dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
        parts.append(f'  <polyline points="{poly}" fill="none" stroke="{col}" stroke-width="2.2"{dash_attr}/>')

        for xp, yp, yhi, ylo in pts:
            if abs(yhi - ylo) > 0.5:
                parts.append(f'  <line x1="{xp:.2f}" y1="{yhi:.2f}" x2="{xp:.2f}" y2="{ylo:.2f}" stroke="{col}" stroke-width="1.1" stroke-opacity="0.75"/>')
            parts.append("  " + _draw_marker(shape, xp, yp, 4.2, col))

    parts.append("</svg>")
    return "\n".join(parts), {"kind": "line", "series": len(hue_order), "x_points": len(x_order)}


def render_scatter(
    rows: list[dict[str, str]],
    headers: list[str],
    *,
    x_col: str,
    y_col: str,
    hue_col: str | None,
    show_reg: bool,
    title: str,
    xlabel: str,
    ylabel: str,
    width: int,
    height: int,
    lang: str,
) -> tuple[str, dict[str, Any]]:
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    xs_all = _extract_numeric_series(rows, x_col)
    ys_all = _extract_numeric_series(rows, y_col)

    points: list[tuple[float, float, str]] = []
    hue_order: list[str] = []
    for r, xv, yv in zip(rows, xs_all, ys_all):
        if xv is None or yv is None:
            continue
        hv = r.get(hue_col, "").strip() if hue_col else "__single__"
        if hue_col and (not hv or hv.lower() in MISSING_TOKENS):
            continue
        if hv not in hue_order:
            hue_order.append(hv)
        points.append((xv, yv, hv))

    if len(points) < 3:
        raise ValueError(f"散点图至少需要 3 个有效成对数值点（当前: {len(points)}）")

    xs = [p[0] for p in points]
    ys = [p[1] for p in points]
    x_min, x_max, x_ticks = _nice_ticks(min(xs), max(xs), target_ticks=5)
    y_min, y_max, y_ticks = _nice_ticks(min(ys), max(ys), target_ticks=5)

    left, right_m, top, bottom_m = 74.0, 28.0, (68.0 if hue_col else 50.0), 66.0
    plot_w = width - left - right_m
    plot_h = height - top - bottom_m
    bottom = top + plot_h

    def x_px(v: float) -> float:
        return left + (v - x_min) / (x_max - x_min) * plot_w

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} vs {x_col}")
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title, width, height)

    if hue_col:
        legend_items = [(h, OKABE_ITO[i % len(OKABE_ITO)], "", MARKER_SHAPES[i % len(MARKER_SHAPES)]) for i, h in enumerate(hue_order)]
        _render_legend(parts, legend_items, left + plot_w, 48.0, is_line=False)

    # X 刻度与淡灰竖网格线
    for tv in x_ticks:
        xp = x_px(tv)
        parts.append(f'  <line x1="{xp:.2f}" y1="{top:.1f}" x2="{xp:.2f}" y2="{bottom:.1f}" stroke="#F3F4F6" stroke-width="0.8"/>')
        parts.append(f'  <line x1="{xp:.2f}" y1="{bottom:.1f}" x2="{xp:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        parts.append(f'  <text x="{xp:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11">{escape(_fmt_tick(tv))}</text>')

    r_val, p_val = _pearson_with_p(xs, ys)

    # OLS 回归拟合线与 95% 置信区间带
    if show_reg and len(points) >= 3:
        mx, my = statistics.fmean(xs), statistics.fmean(ys)
        sxx = sum((x - mx) ** 2 for x in xs)
        if sxx > 1e-12:
            slope = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / sxx
            intercept = my - slope * mx
            n = len(xs)
            if n >= 4:
                sse = sum((y - (intercept + slope * x)) ** 2 for x, y in zip(xs, ys))
                s_err = math.sqrt(max(0.0, sse / (n - 2)))
                t_val = _t_crit_95(n - 2)
                x_grid = [min(xs) + (max(xs) - min(xs)) * i / 30.0 for i in range(31)]
                upper_pts: list[str] = []
                lower_pts: list[str] = []
                for xg in x_grid:
                    yg = intercept + slope * xg
                    se_mean = s_err * math.sqrt(1.0 / n + ((xg - mx) ** 2) / sxx)
                    ci = t_val * se_mean
                    upper_pts.append(f"{x_px(xg):.2f},{y_px(min(y_max, max(y_min, yg + ci))):.2f}")
                    lower_pts.append(f"{x_px(xg):.2f},{y_px(min(y_max, max(y_min, yg - ci))):.2f}")
                parts.append(
                    f'  <polygon points="{" ".join(upper_pts)} {" ".join(reversed(lower_pts))}" '
                    f'fill="#374151" fill-opacity="0.14" stroke="none"/>'
                )
            x1, x2 = min(xs), max(xs)
            y1, y2 = intercept + slope * x1, intercept + slope * x2
            parts.append(
                f'  <line x1="{x_px(x1):.2f}" y1="{y_px(y1):.2f}" x2="{x_px(x2):.2f}" y2="{y_px(y2):.2f}" '
                f'stroke="#111827" stroke-width="2.0"/>'
            )

    # 绘制原始散点
    hue_idx_map = {h: i for i, h in enumerate(hue_order)}
    for xv, yv, hv in points:
        hi = hue_idx_map[hv]
        col = OKABE_ITO[hi % len(OKABE_ITO)]
        shape = MARKER_SHAPES[hi % len(MARKER_SHAPES)] if hue_col else "circle"
        parts.append("  " + _draw_marker(shape, x_px(xv), y_px(yv), 4.2, col, opacity=0.84))

    # 图角标注实算统计量
    if r_val is not None:
        r2 = r_val * r_val
        if p_val is not None:
            p_str = "p &lt; 0.0001" if p_val < 0.0001 else f"p = {p_val:.4f}"
            stat_line = f"n = {len(points)}, r = {r_val:.3f}, R² = {r2:.3f}, {p_str}"
        else:
            stat_line = f"n = {len(points)}, r = {r_val:.3f}, R² = {r2:.3f}"
        box_x = left + 12
        box_y = top + 10
        box_w = max(210, len(stat_line) * 6.5)
        parts.append(
            f'  <rect x="{box_x:.1f}" y="{box_y:.1f}" width="{box_w:.1f}" height="24" rx="3" '
            f'fill="#FFFFFF" fill-opacity="0.9" stroke="#D1D5DB" stroke-width="0.9"/>'
        )
        parts.append(f'  <text x="{box_x + 8:.1f}" y="{box_y + 16:.1f}" font-size="11">{stat_line}</text>')

    parts.append(
        f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">'
        f'{escape(f"口径: 成对完整样本 n={len(points)}/{len(rows)}" if lang != "en" else f"Basis: pairwise complete n={len(points)}/{len(rows)}")}</text>'
    )
    parts.append("</svg>")
    return "\n".join(parts), {
        "kind": "scatter",
        "points": len(points),
        "n_total": len(rows),
        "sample_basis": f"pairwise_complete ({len(points)}/{len(rows)})",
        "pearson_r": r_val,
        "p_value": p_val,
    }


def _rdbu_color(r: float) -> tuple[str, str]:
    """发散 RdBu_r 色阶（-1 蓝 -> 0 纯白 -> +1 红），返回 (填充色, 适配对比度文字色)。"""
    v = max(-1.0, min(1.0, r))
    if v >= 0.0:
        # 白 (255,255,255) -> 深红 (178,24,43)
        red = int(round(255 + (178 - 255) * v))
        grn = int(round(255 + (24 - 255) * v))
        blu = int(round(255 + (43 - 255) * v))
    else:
        t = -v
        # 白 (255,255,255) -> 深蓝 (33,102,172)
        red = int(round(255 + (33 - 255) * t))
        grn = int(round(255 + (102 - 255) * t))
        blu = int(round(255 + (172 - 255) * t))
    fill = f"#{red:02X}{grn:02X}{blu:02X}"
    lum = 0.299 * red + 0.587 * grn + 0.114 * blu
    txt_col = "#FFFFFF" if lum < 145 else "#111827"
    return fill, txt_col


def _p_stars(p: float | None) -> str:
    if p is None:
        return ""
    if p < 0.001:
        return "***"
    if p < 0.01:
        return "**"
    if p < 0.05:
        return "*"
    return ""


def render_heatmap(
    rows: list[dict[str, str]],
    headers: list[str],
    *,
    cols_spec: str | None,
    full_matrix: bool,
    title: str,
    width: int,
    height: int,
    lang: str,
) -> tuple[str, dict[str, Any]]:
    if cols_spec:
        cols = [c.strip() for c in cols_spec.split(",") if c.strip()]
        _require_columns(headers, cols)
    else:
        cols = []
        for h in headers:
            if ID_COL_NAME_RE.match(h):
                continue
            raw_non_missing = [r.get(h, "").strip() for r in rows if r.get(h, "").strip().lower() not in MISSING_TOKENS]
            if _classify_metadata_role(h, raw_non_missing) is not None:
                continue
            ser = [x for x in _extract_numeric_series(rows, h) if x is not None]
            if len(ser) >= 3 and len(set(ser)) > 1:
                cols.append(h)
    if len(cols) < 2:
        raise ValueError(f"相关性热力图至少需要 2 个有效非常量数值/量表列（当前: {cols}）")

    series_map = {c: _extract_numeric_series(rows, c) for c in cols}
    k = len(cols)
    matrix_r: list[list[float | None]] = [[None] * k for _ in range(k)]
    matrix_p: list[list[float | None]] = [[None] * k for _ in range(k)]

    for i in range(k):
        matrix_r[i][i] = 1.0
        for j in range(i + 1, k):
            xs, ys = [], []
            for a, b in zip(series_map[cols[i]], series_map[cols[j]]):
                if a is not None and b is not None:
                    xs.append(a)
                    ys.append(b)
            rv, pv = _pearson_with_p(xs, ys)
            matrix_r[i][j] = rv
            matrix_r[j][i] = rv
            matrix_p[i][j] = pv
            matrix_p[j][i] = pv

    max_lbl_len = max(len(c) for c in cols)
    left = min(180.0, max(76.0, max_lbl_len * 11.0 + 18.0))
    top = 52.0
    right_m = 82.0
    bottom_m = min(130.0, max(66.0, max_lbl_len * 7.0 + 36.0))
    avail_w = width - left - right_m
    avail_h = height - top - bottom_m
    cell = max(24.0, min(avail_w / k, avail_h / k))
    grid_size = cell * k
    gx0 = left + (avail_w - grid_size) / 2.0
    gy0 = top + (avail_h - grid_size) / 2.0

    parts = _svg_open(width, height, lang, title or "Correlation Matrix Heatmap")
    if title:
        parts.append(
            f'  <text x="{width / 2:.1f}" y="28" text-anchor="middle" font-size="15" font-weight="600">{escape(title)}</text>'
        )

    # 发散色条渐变定义
    cb_x = gx0 + grid_size + 18.0
    cb_y = gy0
    cb_h = grid_size
    parts.insert(
        4,
        '    <linearGradient id="rdbu_r" x1="0" y1="0" x2="0" y2="1">'
        '<stop offset="0%" stop-color="#B2182B"/>'
        '<stop offset="50%" stop-color="#FFFFFF"/>'
        '<stop offset="100%" stop-color="#2166AC"/>'
        "</linearGradient>",
    )

    for i in range(k):
        cy = gy0 + i * cell + cell / 2.0
        lbl_y = cols[i] if len(cols[i]) <= 14 else cols[i][:13] + "…"
        parts.append(f'  <text x="{gx0 - 8:.1f}" y="{cy + 4:.2f}" text-anchor="end" font-size="11.5">{escape(lbl_y)}</text>')
        cx_lbl = gx0 + i * cell + cell / 2.0
        parts.append(
            f'  <text x="{cx_lbl:.2f}" y="{gy0 + grid_size + 18:.2f}" text-anchor="middle" font-size="11.5">{escape(lbl_y)}</text>'
        )

        for j in range(k):
            if not full_matrix and j > i:
                continue
            rv = matrix_r[i][j]
            pv = matrix_p[i][j]
            x0 = gx0 + j * cell
            y0 = gy0 + i * cell
            if rv is None:
                fill, tcol = "#F3F4F6", "#6B7280"
                txt = "N/A"
            else:
                fill, tcol = _rdbu_color(rv)
                stars = "" if i == j else _p_stars(pv)
                txt = f"{rv:.2f}{stars}"
            parts.append(
                f'  <rect x="{x0:.2f}" y="{y0:.2f}" width="{cell:.2f}" height="{cell:.2f}" '
                f'fill="{fill}" stroke="#E5E7EB" stroke-width="0.9"/>'
            )
            fsize = max(9.0, min(11.5, cell * 0.28))
            parts.append(
                f'  <text x="{x0 + cell / 2:.2f}" y="{y0 + cell / 2 + fsize * 0.35:.2f}" '
                f'text-anchor="middle" font-size="{fsize:.1f}" fill="{tcol}">{escape(txt)}</text>'
            )

    # Colorbar
    parts.append(f'  <rect x="{cb_x:.1f}" y="{cb_y:.1f}" width="14" height="{cb_h:.1f}" fill="url(#rdbu_r)" stroke="#9CA3AF" stroke-width="0.8"/>')
    for lbl, frac in (("+1.0", 0.0), ("0.0", 0.5), ("-1.0", 1.0)):
        ty = cb_y + frac * cb_h
        parts.append(f'  <text x="{cb_x + 20:.1f}" y="{ty + 4:.1f}" font-size="10.5">{lbl}</text>')

    note = f"注：* p<0.05, ** p<0.01, *** p<0.001（Pearson 成对完整样本口径, 总行数 N={len(rows)}, RdBu_r）" if lang != "en" else f"Note: * p<0.05, ** p<0.01, *** p<0.001 (pairwise Pearson r, N={len(rows)}, RdBu_r)"
    parts.append(f'  <text x="{width / 2:.1f}" y="{height - 10}" text-anchor="middle" font-size="10" fill="#6B7280">{escape(note)}</text>')
    parts.append("</svg>")
    return "\n".join(parts), {"kind": "heatmap", "cols": cols, "n_total": len(rows), "sample_basis": "pairwise_complete", "full_matrix": full_matrix}


def _add_common_args(p: argparse.ArgumentParser) -> None:
    p.add_argument("file", type=Path, help="输入 CSV / TSV / XLSX 数据文件")
    p.add_argument("--sheet", type=str, default=None, help="指定 .xlsx 工作表名称或序号（默认第 1 个工作表）")
    p.add_argument("--title", type=str, default="", help="图表标题（论文插图通常放文下图题，可留空）")
    p.add_argument("--xlabel", type=str, default="", help="X 轴标题（默认取列名）")
    p.add_argument("--ylabel", type=str, default="", help="Y 轴标题（默认取列名）")
    p.add_argument("--width", type=int, default=720, help="画布宽度 px（默认 720）")
    p.add_argument("--height", type=int, default=460, help="画布高度 px（默认 460）")
    p.add_argument("--lang", choices=["zh", "en"], default="zh", help="字体栈与标注语言（默认 zh）")
    p.add_argument("--out", type=Path, required=True, help="输出矢量 .svg 文件路径")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="零依赖出版级科研矢量图表（SVG）生成脚本")
    sub = parser.add_subparsers(dest="command", required=True)

    p_bar = sub.add_parser("bar", help="分组柱状图 + 误差线（小样本自动叠加原始散点）")
    _add_common_args(p_bar)
    p_bar.add_argument("--x", required=True, help="分类横轴列名")
    p_bar.add_argument("--y", required=True, help="数值纵轴列名")
    p_bar.add_argument("--hue", default=None, help="可选：次分组着色列名")
    p_bar.add_argument("--error", choices=["sd", "se", "ci95", "none"], default="sd", help="误差线口径（默认 sd）")
    p_bar.add_argument("--show-points", action="store_true", help="强制叠加原始样本散点")

    p_strip = sub.add_parser("strip", help="小样本散点抖动图 + 中位数粗横线 + IQR 须线")
    _add_common_args(p_strip)
    p_strip.add_argument("--x", required=True, help="分类横轴列名")
    p_strip.add_argument("--y", required=True, help="数值纵轴列名")
    p_strip.add_argument("--hue", default=None, help="可选：次分组着色列名")

    p_line = sub.add_parser("line", help="单/多系列折线图 + 误差棒/置信带 + 冗余线型点形编码")
    _add_common_args(p_line)
    p_line.add_argument("--x", required=True, help="时间/有序横轴列名")
    p_line.add_argument("--y", required=True, help="数值纵轴列名")
    p_line.add_argument("--hue", default=None, help="可选：多系列分组列名")
    p_line.add_argument("--error", choices=["sd", "se", "ci95", "none"], default="ci95", help="误差带/棒口径（默认 ci95）")

    p_scat = sub.add_parser("scatter", help="散点图 + OLS 线性回归拟合线 + 95%% CI + 实算 r/p 标注")
    _add_common_args(p_scat)
    p_scat.add_argument("--x", required=True, help="数值横轴列名")
    p_scat.add_argument("--y", required=True, help="数值纵轴列名")
    p_scat.add_argument("--hue", default=None, help="可选：分组着色与点形列名")
    p_scat.add_argument("--no-reg", action="store_true", help="仅绘散点，不叠加回归拟合线与置信带")

    p_hm = sub.add_parser("heatmap", help="Pearson 相关矩阵热力图（RdBu_r 发散配色 + 显著性星号）")
    _add_common_args(p_hm)
    p_hm.add_argument("--cols", default=None, help="逗号分隔列名（默认自动选取全部非常量数值/量表列）")
    p_hm.add_argument("--full", action="store_true", help="输出完整对称矩阵（默认下三角避免冗余）")

    return parser


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

    args = build_parser().parse_args(argv)
    try:
        headers, rows, enc, _, sheet_name = _read_table(args.file, sheet=args.sheet)
        if args.command == "bar":
            svg, meta = render_bar_or_strip(
                rows, headers, kind="bar", x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode=args.error, show_points=args.show_points, title=args.title,
                xlabel=args.xlabel, ylabel=args.ylabel, width=args.width, height=args.height, lang=args.lang,
            )
        elif args.command == "strip":
            svg, meta = render_bar_or_strip(
                rows, headers, kind="strip", x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode="none", show_points=True, title=args.title,
                xlabel=args.xlabel, ylabel=args.ylabel, width=args.width, height=args.height, lang=args.lang,
            )
        elif args.command == "line":
            svg, meta = render_line(
                rows, headers, x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode=args.error, title=args.title, xlabel=args.xlabel, ylabel=args.ylabel,
                width=args.width, height=args.height, lang=args.lang,
            )
        elif args.command == "scatter":
            svg, meta = render_scatter(
                rows, headers, x_col=args.x, y_col=args.y, hue_col=args.hue,
                show_reg=not args.no_reg, title=args.title, xlabel=args.xlabel, ylabel=args.ylabel,
                width=args.width, height=args.height, lang=args.lang,
            )
        elif args.command == "heatmap":
            svg, meta = render_heatmap(
                rows, headers, cols_spec=args.cols, full_matrix=args.full,
                title=args.title, width=args.width, height=args.height, lang=args.lang,
            )
        else:
            raise ValueError(f"未知子命令: {args.command}")

        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(svg, encoding="utf-8")

        sheet_tag = f", sheet={sheet_name}" if sheet_name else ""
        print(f"=== SVG 出版级科研图已生成: {args.out} ({args.width}x{args.height}, {enc}{sheet_tag}) ===")
        print(f"图型: {meta['kind']} | 摘要: {meta}")
        if meta.get("sample_basis"):
            print(f"[口径] {meta['sample_basis']}（请确认与正文统计表汇报的样本口径一致）")
        if meta.get("auto_points_overlaid"):
            print("[提示] 检测到最小分组样本量 n < 10，已自动在柱图上叠加原始样本散点（亦可改用 `strip` 抖动图）。")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
