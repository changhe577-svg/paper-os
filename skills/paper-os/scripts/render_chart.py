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
    raise SystemExit(f"[ERROR] paper-os 脚本需要 Python >= 3.10（当前: {sys.version.split()[0]}）")
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from _common import (  # noqa: E402
    XML_INVALID_CHARS_RE as XML_INVALID_CTRL_RE,
    assert_safe_output_path as _assert_safe_output_path,
    compute_pairwise_correlations_fast,
    configure_stdio,
    pearson_with_p as _pearson_with_p,
    print_truncated_lines,
    sanitize_xml_text,
)

import argparse
import math
import re
import statistics
from collections import Counter
from typing import Any
from xml.sax.saxutils import escape

from profile_data import (  # noqa: E402
    ID_COL_NAME_RE,
    MISSING_TOKENS,
    _classify_metadata_role,
    _is_valid_date_str,
    _match_text_likert,
    _percentile,
    _read_table,
    _try_float,
)

MIN_CANVAS_W, MAX_CANVAS_W = 320, 6000
MIN_CANVAS_H, MAX_CANVAS_H = 240, 6000
LARGE_SCATTER_WARN_THRESHOLD = 5000
DEFAULT_MAX_SCATTER_POINTS = 5000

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
    # 动态精度舍入：修复 [1e-12, 3e-12] 极小跨度被 round(..., 10) 归零导致 ZeroDivisionError
    step_dec = max(0, -math.floor(math.log10(step)) + 4) if step > 0 else 10
    while cur <= hi + step * 1e-6 and guard < 20:
        if abs(cur) < step * 1e-9:
            ticks.append(0.0)
        elif step_dec <= 12:
            ticks.append(round(cur, step_dec))
        else:
            ticks.append(cur)
        cur += step
        guard += 1
    if len(ticks) < 2 or ticks[-1] <= ticks[0]:
        ticks = [lo, hi if hi > lo else lo + max(step, 1e-15)]
    return ticks[0], ticks[-1], ticks


def _fmt_tick(v: float) -> str:
    if v == 0.0:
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


def _xml_safe(text: Any) -> str:
    """剔除 XML 1.0 非法控制字符/非字符/孤立代理字符后再转义，确保永不产出非法 SVG XML。"""
    return escape(sanitize_xml_text(str(text)))


def _validate_canvas_size(width: int, height: int) -> None:
    if not isinstance(width, int) or not isinstance(height, int):
        raise ValueError(f"画布尺寸必须为正整数: width={width}, height={height}")
    if width < MIN_CANVAS_W or width > MAX_CANVAS_W:
        raise ValueError(f"--width 须在 {MIN_CANVAS_W}..{MAX_CANVAS_W} px 范围内（防止负 viewBox 或布局崩溃），当前: {width}")
    if height < MIN_CANVAS_H or height > MAX_CANVAS_H:
        raise ValueError(f"--height 须在 {MIN_CANVAS_H}..{MAX_CANVAS_H} px 范围内（防止负 viewBox 或布局崩溃），当前: {height}")


def _est_text_px(text: str, font_size: float = 12.0) -> float:
    total = 0.0
    for ch in text:
        total += font_size if ord(ch) > 127 else font_size * 0.58
    return total


def _wrap_title_lines(title: str, max_px_w: float, font_size: float = 15.0) -> tuple[list[str], list[str]]:
    """按视觉宽度自动折行超长标题（最多 3 行），并在超长时返回布局提醒。"""
    cleaned = XML_INVALID_CTRL_RE.sub("", title or "").strip()
    if not cleaned:
        return [], []
    if _est_text_px(cleaned, font_size) <= max_px_w:
        return [cleaned], []

    lines: list[str] = []
    cur: list[str] = []
    cur_w = 0.0
    for ch in cleaned:
        cw = font_size if ord(ch) > 127 else font_size * 0.58
        if cur and cur_w + cw > max_px_w:
            lines.append("".join(cur).strip())
            cur = [ch]
            cur_w = cw
        else:
            cur.append(ch)
            cur_w += cw
    if cur:
        lines.append("".join(cur).strip())

    warns: list[str] = []
    if len(lines) > 3:
        lines = lines[:3]
        lines[-1] = lines[-1][:-1] + "…" if len(lines[-1]) > 1 else "…"
        warns.append(f"【布局提醒】标题过长（{len(cleaned)} 字符），已折行截断至 3 行，建议精简标题或移入论文正文图题")
    else:
        warns.append(f"【布局提醒】标题较长（{len(cleaned)} 字符），已自动折行为 {len(lines)} 行以防溢出画布")
    return lines, warns


def _disambiguate_truncated_labels(labels: list[str], max_chars: int = 14) -> tuple[list[str], list[str]]:
    """截断过长标签并检测截断后重名冲突，必要时保留首尾或加序号区分并告警。"""
    warns: list[str] = []
    clean_orig = [XML_INVALID_CTRL_RE.sub("", lbl) for lbl in labels]
    raw_trunc = [s if len(s) <= max_chars else s[: max_chars - 1] + "…" for s in clean_orig]
    if any(len(s) > max_chars for s in clean_orig):
        # 检查是否存在不同原标签截断后同名
        groups: dict[str, list[int]] = {}
        for idx, t in enumerate(raw_trunc):
            groups.setdefault(t, []).append(idx)
        collisions = [idxs for idxs in groups.values() if len({clean_orig[i] for i in idxs}) > 1]
        if collisions:
            head_k = max(4, (max_chars - 3) // 2)
            tail_k = max(3, max_chars - head_k - 1)
            for idxs in collisions:
                for i in idxs:
                    s = clean_orig[i]
                    if len(s) > max_chars:
                        raw_trunc[i] = f"{s[:head_k]}…{s[-tail_k:]}"
            # 若首尾保留后仍撞名，强制追加序号
            seen_final: Counter[str] = Counter()
            for i, val in enumerate(raw_trunc):
                seen_final[val] += 1
                if seen_final[val] > 1:
                    raw_trunc[i] = f"{val[: max(2, max_chars - 3)]}#{seen_final[val]}"
            warns.append("【布局提醒】检测到超长标签截断后发生重名，已自动切换首尾保留/序号区分，建议缩短原始标签名")
    return raw_trunc, warns


def _sort_line_x_order(x_order: list[str]) -> tuple[list[str], bool]:
    """对折线图横轴按数值、日期或“前缀+数字+后缀”（如 1月/2月/10月、T1/T2/T10）自然排序。"""
    if len(x_order) < 2:
        return x_order, False
    # 1. 纯数值
    num_keys: list[tuple[float, str]] = []
    all_num = True
    for xv in x_order:
        fv = _try_float(xv)
        if fv is None:
            all_num = False
            break
        num_keys.append((fv, xv))
    if all_num:
        sorted_x = [x for _, x in sorted(num_keys, key=lambda t: t[0])]
        return sorted_x, sorted_x != x_order

    # 2. 合法日期（含 YYYY-MM / YYYY-MM-DD / YYYY年MM月）
    if all(_is_valid_date_str(xv) for xv in x_order):
        def _date_key(s: str) -> tuple[int, int, int, int, int, int]:
            m = re.match(r"^(\d{4})[-/年](\d{1,2})(?:[-/月](\d{1,2})日?)?(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$", s.strip())
            if not m:
                return (0, 0, 0, 0, 0, 0)
            return (
                int(m.group(1)),
                int(m.group(2)),
                int(m.group(3) or 1),
                int(m.group(4) or 0),
                int(m.group(5) or 0),
                int(m.group(6) or 0),
            )

        sorted_x = sorted(x_order, key=_date_key)
        return sorted_x, sorted_x != x_order

    # 3. 统一前缀 + 数字 + 统一后缀（如 "1月".."12月"、"T1".."T10"、"第1周".."第10周"）
    pat = re.compile(r"^([^\d]*?)(\d+(?:\.\d+)?)([^\d]*)$")
    parsed_nat: list[tuple[str, float, str, str]] = []
    for xv in x_order:
        m = pat.match(xv.strip())
        if not m:
            return x_order, False
        parsed_nat.append((m.group(1), float(m.group(2)), m.group(3), xv))
    prefixes = {p[0] for p in parsed_nat}
    suffixes = {p[2] for p in parsed_nat}
    if len(prefixes) == 1 and len(suffixes) == 1:
        sorted_x = [p[3] for p in sorted(parsed_nat, key=lambda t: t[1])]
        return sorted_x, sorted_x != x_order

    return x_order, False


def _extract_numeric_series(rows: list[dict[str, str]], col: str, *, allow_euro_decimal: bool = False) -> list[float | None]:
    raw_vals = [r.get(col, "").strip() for r in rows]
    non_missing = [v for v in raw_vals if v.lower() not in MISSING_TOKENS]
    nums = [_try_float(v, allow_euro_decimal=allow_euro_decimal) for v in non_missing]
    if non_missing and sum(1 for x in nums if x is not None) / len(non_missing) >= 0.8:
        return [None if v.lower() in MISSING_TOKENS else _try_float(v, allow_euro_decimal=allow_euro_decimal) for v in raw_vals]
    tl = _match_text_likert(non_missing)
    if tl is not None:
        used_map, _ = tl
        return [float(used_map[v]) if v in used_map else None for v in raw_vals]
    return [None if v.lower() in MISSING_TOKENS else _try_float(v, allow_euro_decimal=allow_euro_decimal) for v in raw_vals]


def _svg_open(width: int, height: int, lang: str, title: str, *, clip_rect: tuple[float, float, float, float] | None = None) -> list[str]:
    ff = _font_family(lang)
    lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        f'  <title>{_xml_safe(title or "Paper OS Scientific Figure")}</title>',
        "  <defs>",
        f"    <style>text {{ font-family: {ff}; fill: #1F2937; }}</style>",
    ]
    if clip_rect is not None:
        cx, cy, cw, ch = clip_rect
        lines.append(
            f'    <clipPath id="plot-clip"><rect x="{cx:.2f}" y="{cy:.2f}" width="{max(1.0, cw):.2f}" height="{max(1.0, ch):.2f}"/></clipPath>'
        )
    lines.extend([
        "  </defs>",
        f'  <rect x="0" y="0" width="{width}" height="{height}" fill="#FFFFFF"/>',
    ])
    return lines


def _plan_legend_rows(
    items: list[tuple[str, str, str, str]],
    avail_w: float,
) -> tuple[list[list[tuple[tuple[str, str, str, str], float]]], list[str]]:
    """按可用画布宽度将图例折为多行，杜绝 hue 类别过多时图例溢出画布。"""
    if not items:
        return [], []
    warns: list[str] = []
    if len(items) > 7:
        warns.append(
            f"【布局提醒】图例含 {len(items)} 个分组/系列（>7），色板循环复用且图例偏密，建议合并类别或改用分面图（Small Multiples）"
        )
    rows_out: list[list[tuple[tuple[str, str, str, str], float]]] = []
    cur_row: list[tuple[tuple[str, str, str, str], float]] = []
    cur_w = 0.0
    gap = 12.0
    for it in items:
        lbl = XML_INVALID_CTRL_RE.sub("", it[0])
        disp = lbl if len(lbl) <= 16 else lbl[:15] + "…"
        item_w = max(52.0, _est_text_px(disp, 11.5) + 30.0)
        norm_it = (disp, it[1], it[2], it[3])
        if cur_row and cur_w + gap + item_w > avail_w:
            rows_out.append(cur_row)
            cur_row = [(norm_it, item_w)]
            cur_w = item_w
        else:
            cur_w = item_w if not cur_row else (cur_w + gap + item_w)
            cur_row.append((norm_it, item_w))
    if cur_row:
        rows_out.append(cur_row)
    if len(rows_out) > 2:
        warns.append(f"【布局提醒】图例已自动折为 {len(rows_out)} 行防止溢出画布，建议加宽 --width 或精简分组名")
    return rows_out, warns


def _render_legend_rows(
    parts: list[str],
    legend_rows: list[list[tuple[tuple[str, str, str, str], float]]],
    x_left: float,
    x_right: float,
    y_start: float,
    *,
    is_line: bool = False,
) -> None:
    """绘制单行或多行水平无框图例（靠右/居中对齐，不冲出画布左右边界）。"""
    gap = 12.0
    row_h = 18.0
    for r_idx, row in enumerate(legend_rows):
        y = y_start + r_idx * row_h
        total_w = sum(w for _, w in row) + gap * max(0, len(row) - 1)
        x = max(x_left, x_right - total_w)
        for (lbl, col, dash, shape), w in row:
            if is_line:
                dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
                parts.append(
                    f'  <line x1="{x:.1f}" y1="{y:.1f}" x2="{x + 18:.1f}" y2="{y:.1f}" '
                    f'stroke="{col}" stroke-width="2.2"{dash_attr}/>'
                )
                parts.append("  " + _draw_marker(shape, x + 9, y, 3.6, col))
                tx = x + 24
            else:
                parts.append(f'  <rect x="{x:.1f}" y="{y - 5.5:.1f}" width="11" height="11" rx="1.5" fill="{col}"/>')
                tx = x + 16
            parts.append(f'  <text x="{tx:.1f}" y="{y + 4:.1f}" font-size="11.5">{_xml_safe(lbl)}</text>')
            x += w + gap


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
    title_lines: list[str],
    width: int,
    height: int,
) -> None:
    bottom = top + plot_h
    right = left + plot_w

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    for t_idx, t_line in enumerate(title_lines):
        ty = 26.0 + t_idx * 19.0
        parts.append(
            f'  <text x="{width / 2:.1f}" y="{ty:.1f}" text-anchor="middle" font-size="15" font-weight="600">{_xml_safe(t_line)}</text>'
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
            f'  <text x="{left - 9:.1f}" y="{yp + 4:.2f}" text-anchor="end" font-size="11">{_xml_safe(_fmt_tick(tv))}</text>'
        )

    # 左轴 & 底轴（顶、右轴去除，符合学术期刊风格）
    parts.append(f'  <line x1="{left:.1f}" y1="{top:.1f}" x2="{left:.1f}" y2="{bottom:.1f}" stroke="#1F2937" stroke-width="1.3"/>')
    parts.append(f'  <line x1="{left:.1f}" y1="{bottom:.1f}" x2="{right:.1f}" y2="{bottom:.1f}" stroke="#1F2937" stroke-width="1.3"/>')

    if xlabel:
        parts.append(
            f'  <text x="{left + plot_w / 2:.1f}" y="{height - 14}" text-anchor="middle" font-size="12.5" font-weight="500">{_xml_safe(xlabel)}</text>'
        )
    if ylabel:
        parts.append(
            f'  <text x="20" y="{top + plot_h / 2:.1f}" text-anchor="middle" font-size="12.5" font-weight="500" '
            f'transform="rotate(-90 20 {top + plot_h / 2:.1f})">{_xml_safe(ylabel)}</text>'
        )


def _setup_cartesian_canvas(
    width: int,
    height: int,
    title: str,
    hue_col: str | None,
    hue_order: list[str],
    *,
    is_line: bool = False,
) -> tuple[float, float, float, float, float, list[str], list[list[tuple[tuple[str, str, str, str], float]]], float, list[str]]:
    """统一规划笛卡尔坐标系（bar/strip/line/scatter）边距、折行标题与多行图例，消除三处重复初始化。"""
    layout_warnings: list[str] = []
    title_lines, title_warns = _wrap_title_lines(title, max(200.0, width - 80.0))
    layout_warnings.extend(title_warns)

    left, right_m, bottom_m = 74.0, 28.0, 66.0
    plot_w = width - left - right_m
    title_bottom = 26.0 + max(len(title_lines) - 1, 0) * 19.0 + (12.0 if title_lines else 0.0)

    legend_rows: list[list[tuple[tuple[str, str, str, str], float]]] = []
    if hue_col:
        legend_items = [
            (
                h,
                OKABE_ITO[i % len(OKABE_ITO)],
                LINE_DASHES[i % len(LINE_DASHES)] if is_line else "",
                MARKER_SHAPES[i % len(MARKER_SHAPES)],
            )
            for i, h in enumerate(hue_order)
        ]
        legend_rows, leg_warns = _plan_legend_rows(legend_items, plot_w)
        layout_warnings.extend(leg_warns)
    legend_y_start = max(46.0, title_bottom + 8.0) if title_lines else 30.0
    top = max(
        50.0,
        (legend_y_start + len(legend_rows) * 18.0 + 4.0)
        if legend_rows
        else (title_bottom + 14.0 if title_lines else 36.0),
    )
    plot_h = height - top - bottom_m
    if plot_w < 80.0 or plot_h < 80.0:
        raise ValueError(f"当前画布尺寸 ({width}x{height}) 在扣除标题/图例边距后绘图区不足，请增大 --width 或 --height")
    bottom = top + plot_h
    return left, top, plot_w, plot_h, bottom, title_lines, legend_rows, legend_y_start, layout_warnings


def _bucket_xy_series(
    rows: list[dict[str, str]],
    x_col: str,
    y_series: list[float | None],
    hue_col: str | None,
) -> tuple[list[str], list[str], dict[tuple[str, str], list[float]]]:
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
    return x_order, hue_order, buckets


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
    allow_euro_decimal: bool = False,
) -> tuple[str, dict[str, Any]]:
    _validate_canvas_size(width, height)
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    y_series = _extract_numeric_series(rows, y_col, allow_euro_decimal=allow_euro_decimal)
    x_order, hue_order, buckets = _bucket_xy_series(rows, x_col, y_series, hue_col)

    if not x_order or not buckets:
        raise ValueError(f"列 `{x_col}` 与 `{y_col}` 组合后无有效数值样本，无法绘图")

    min_group_n = min(len(vs) for vs in buckets.values())
    auto_points = (kind == "bar" and min_group_n < 10 and not show_points)
    draw_points = show_points or auto_points or (kind == "strip")

    all_vals: list[float] = []
    for vs in buckets.values():
        all_vals.extend(vs)
        if kind == "bar":
            m = statistics.fmean(vs)
            hw = _error_half_width(vs, error_mode)
            all_vals.extend([m - hw, m + hw])

    y_min, y_max, y_ticks = _nice_ticks(min(all_vals), max(all_vals), target_ticks=5, force_zero=(kind == "bar"))
    if y_max <= y_min:
        y_max = y_min + max(abs(y_min) * 0.2, 1e-12)

    left, top, plot_w, plot_h, bottom, title_lines, legend_rows, legend_y_start, layout_warnings = _setup_cartesian_canvas(
        width, height, title, hue_col, hue_order, is_line=False
    )

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} by {x_col}", clip_rect=(left, top, plot_w, plot_h))
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title_lines, width, height)

    if legend_rows:
        _render_legend_rows(parts, legend_rows, left, left + plot_w, legend_y_start, is_line=False)

    n_x = len(x_order)
    n_h = len(hue_order)
    cat_slot = plot_w / max(n_x, 1)
    if n_x > 12:
        layout_warnings.append(f"【布局提醒】横轴含 {n_x} 个类别，标签可能偏密，建议加宽 --width 或改用水平条形图/筛选 Top 类别")
    x_disp_labels, lbl_warns = _disambiguate_truncated_labels(x_order, max_chars=14)
    layout_warnings.extend(lbl_warns)

    group_w = min(cat_slot * 0.72, 110.0 * n_h)
    sub_w = group_w / max(n_h, 1)
    bar_w = sub_w * 0.78

    if y_min < 0 < y_max:
        y0 = y_px(0.0)
        parts.append(f'  <line x1="{left:.1f}" y1="{y0:.2f}" x2="{left + plot_w:.1f}" y2="{y0:.2f}" stroke="#4B5563" stroke-width="1.0"/>')

    for xi, (xv, lbl_disp) in enumerate(zip(x_order, x_disp_labels)):
        cx_cat = left + (xi + 0.5) * cat_slot
        parts.append(f'  <line x1="{cx_cat:.2f}" y1="{bottom:.1f}" x2="{cx_cat:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        parts.append(f'  <text x="{cx_cat:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11.5">{_xml_safe(lbl_disp)}</text>')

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
        parts.append(f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">{_xml_safe(note)}</text>')
    elif kind == "strip":
        note = "粗横线: 中位数 | 须线: IQR (Q1–Q3)" if lang != "en" else "Bold bar: Median | Whiskers: IQR (Q1–Q3)"
        parts.append(f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">{_xml_safe(note)}</text>')

    parts.append("</svg>")
    meta = {
        "kind": kind,
        "groups": len(buckets),
        "points": sum(len(v) for v in buckets.values()),
        "min_group_n": min_group_n,
        "auto_points_overlaid": auto_points,
        "layout_warnings": layout_warnings,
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
    allow_euro_decimal: bool = False,
) -> tuple[str, dict[str, Any]]:
    _validate_canvas_size(width, height)
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    y_series = _extract_numeric_series(rows, y_col, allow_euro_decimal=allow_euro_decimal)
    x_order, hue_order, buckets = _bucket_xy_series(rows, x_col, y_series, hue_col)

    if len(x_order) < 2:
        raise ValueError(f"折线图要求 `{x_col}` 至少包含 2 个有效横轴刻度点（当前: {len(x_order)}）")

    x_order, x_sorted = _sort_line_x_order(x_order)

    agg: dict[tuple[str, str], tuple[float, float]] = {}
    all_vals: list[float] = []
    for k, vs in buckets.items():
        m = statistics.fmean(vs)
        hw = _error_half_width(vs, error_mode)
        agg[k] = (m, hw)
        all_vals.extend([m - hw, m + hw])

    y_min, y_max, y_ticks = _nice_ticks(min(all_vals), max(all_vals), target_ticks=5, force_zero=False)
    if y_max <= y_min:
        y_max = y_min + max(abs(y_min) * 0.2, 1e-12)
    left, top, plot_w, plot_h, bottom, title_lines, legend_rows, legend_y_start, layout_warnings = _setup_cartesian_canvas(
        width, height, title, hue_col, hue_order, is_line=True
    )

    def x_px(i: int) -> float:
        return left + (i / max(len(x_order) - 1, 1)) * (plot_w - 32.0) + 16.0

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} over {x_col}", clip_rect=(left, top, plot_w, plot_h))
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title_lines, width, height)

    if legend_rows:
        _render_legend_rows(parts, legend_rows, left, left + plot_w, legend_y_start, is_line=True)

    # X 轴刻度（防截断重名）
    x_disp_labels, lbl_warns = _disambiguate_truncated_labels(x_order, max_chars=12)
    layout_warnings.extend(lbl_warns)
    step_lbl = max(1, math.ceil(len(x_order) / 10))
    for i, lbl in enumerate(x_disp_labels):
        xp = x_px(i)
        parts.append(f'  <line x1="{xp:.2f}" y1="{bottom:.1f}" x2="{xp:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        if i % step_lbl == 0 or i == len(x_order) - 1:
            parts.append(f'  <text x="{xp:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11">{_xml_safe(lbl)}</text>')

    # 绘制每个系列的误差带 + 折线 + 点形（P1: 遇到缺失横轴点时断开分段，绝不跨缺口直连）
    gap_breaks = 0
    parts.append('  <g clip-path="url(#plot-clip)">')
    for hi, hv in enumerate(hue_order):
        col = OKABE_ITO[hi % len(OKABE_ITO)]
        dash = LINE_DASHES[hi % len(LINE_DASHES)] if hue_col else ""
        shape = MARKER_SHAPES[hi % len(MARKER_SHAPES)]
        segments: list[list[tuple[float, float, float, float]]] = []
        cur_seg: list[tuple[float, float, float, float]] = []
        for i, xv in enumerate(x_order):
            if (xv, hv) in agg:
                m, hw = agg[(xv, hv)]
                cur_seg.append((x_px(i), y_px(m), y_px(m + hw), y_px(m - hw)))
            else:
                if cur_seg:
                    segments.append(cur_seg)
                    cur_seg = []
        if cur_seg:
            segments.append(cur_seg)
        if len(segments) > 1:
            gap_breaks += len(segments) - 1

        dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
        for seg in segments:
            if any(abs(p[2] - p[3]) > 0.5 for p in seg) and len(seg) >= 2:
                upper = " ".join(f"{p[0]:.2f},{p[2]:.2f}" for p in seg)
                lower = " ".join(f"{p[0]:.2f},{p[3]:.2f}" for p in reversed(seg))
                parts.append(f'    <polygon points="{upper} {lower}" fill="{col}" fill-opacity="0.14" stroke="none"/>')
            if len(seg) >= 2:
                poly = " ".join(f"{p[0]:.2f},{p[1]:.2f}" for p in seg)
                parts.append(f'    <polyline points="{poly}" fill="none" stroke="{col}" stroke-width="2.2"{dash_attr}/>')
            for xp, yp, yhi, ylo in seg:
                if abs(yhi - ylo) > 0.5:
                    parts.append(f'    <line x1="{xp:.2f}" y1="{yhi:.2f}" x2="{xp:.2f}" y2="{ylo:.2f}" stroke="{col}" stroke-width="1.1" stroke-opacity="0.75"/>')
                parts.append("    " + _draw_marker(shape, xp, yp, 4.2, col))
    parts.append("  </g>")

    if gap_breaks > 0:
        layout_warnings.append(f"【数据缺口提醒】折线存在 {gap_breaks} 处中间横轴缺失断点，已自动断开连线避免跨缺口误导趋势")

    parts.append("</svg>")
    return "\n".join(parts), {
        "kind": "line",
        "series": len(hue_order),
        "x_points": len(x_order),
        "x_sorted": x_sorted,
        "gap_breaks": gap_breaks,
        "layout_warnings": layout_warnings,
    }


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
    allow_euro_decimal: bool = False,
    max_points: int | None = None,
) -> tuple[str, dict[str, Any]]:
    _validate_canvas_size(width, height)
    if max_points is not None and max_points != 0 and max_points < 10:
        raise ValueError(f"--max-points 须为 0（关闭自动降采样）或 >= 10 的正整数，当前: {max_points}")
    _require_columns(headers, [x_col, y_col] + ([hue_col] if hue_col else []))
    xs_all = _extract_numeric_series(rows, x_col, allow_euro_decimal=allow_euro_decimal)
    ys_all = _extract_numeric_series(rows, y_col, allow_euro_decimal=allow_euro_decimal)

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
    if x_max <= x_min:
        x_max = x_min + max(abs(x_min) * 0.2, 1e-12)
    if y_max <= y_min:
        y_max = y_min + max(abs(y_min) * 0.2, 1e-12)

    left, top, plot_w, plot_h, bottom, title_lines, legend_rows, legend_y_start, layout_warnings = _setup_cartesian_canvas(
        width, height, title, hue_col, hue_order, is_line=False
    )

    def x_px(v: float) -> float:
        return left + (v - x_min) / (x_max - x_min) * plot_w

    def y_px(v: float) -> float:
        return bottom - (v - y_min) / (y_max - y_min) * plot_h

    parts = _svg_open(width, height, lang, title or f"{y_col} vs {x_col}", clip_rect=(left, top, plot_w, plot_h))
    _draw_axes(parts, left, top, plot_w, plot_h, y_min, y_max, y_ticks, xlabel or x_col, ylabel or y_col, title_lines, width, height)

    if legend_rows:
        _render_legend_rows(parts, legend_rows, left, left + plot_w, legend_y_start, is_line=False)

    # X 刻度与淡灰竖网格线
    for tv in x_ticks:
        xp = x_px(tv)
        parts.append(f'  <line x1="{xp:.2f}" y1="{top:.1f}" x2="{xp:.2f}" y2="{bottom:.1f}" stroke="#F3F4F6" stroke-width="0.8"/>')
        parts.append(f'  <line x1="{xp:.2f}" y1="{bottom:.1f}" x2="{xp:.2f}" y2="{bottom + 5:.1f}" stroke="#1F2937" stroke-width="1.2"/>')
        parts.append(f'  <text x="{xp:.2f}" y="{bottom + 20:.1f}" text-anchor="middle" font-size="11">{_xml_safe(_fmt_tick(tv))}</text>')

    r_val, p_val = _pearson_with_p(xs, ys)

    # 数据层与 OLS 回归层统一包在 plot-clip 裁剪区中，杜绝回归线或 95% CI 冲出坐标轴（P1）
    parts.append('  <g clip-path="url(#plot-clip)">')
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
                    upper_pts.append(f"{x_px(xg):.2f},{y_px(yg + ci):.2f}")
                    lower_pts.append(f"{x_px(xg):.2f},{y_px(yg - ci):.2f}")
                parts.append(
                    f'    <polygon points="{" ".join(upper_pts)} {" ".join(reversed(lower_pts))}" '
                    f'fill="#374151" fill-opacity="0.14" stroke="none"/>'
                )
            x1, x2 = min(xs), max(xs)
            y1, y2 = intercept + slope * x1, intercept + slope * x2
            parts.append(
                f'    <line x1="{x_px(x1):.2f}" y1="{y_px(y1):.2f}" x2="{x_px(x2):.2f}" y2="{y_px(y2):.2f}" '
                f'stroke="#111827" stroke-width="2.0"/>'
            )

    # 大样本散点默认自动确定性降采样（默认上限 5000 点，防止 11MB 巨型 SVG 卡死 Word；--max-points 0 可显式关闭）
    draw_pts = points
    plotted_sampled = False
    effective_cap = DEFAULT_MAX_SCATTER_POINTS if max_points is None else (None if max_points == 0 else max_points)
    if effective_cap is not None and len(points) > effective_cap:
        step = len(points) / effective_cap
        draw_pts = [points[int(i * step)] for i in range(effective_cap)]
        plotted_sampled = True
        mode_hint = "默认阈值" if max_points is None else "--max-points"
        layout_warnings.append(
            f"【抽样绘制】样本点共 {len(points)} 个，已按 {mode_hint} {effective_cap} 确定性等步抽样绘制点层"
            f"（回归拟合线与 r/p 仍按全量 n={len(points)} 实算；传 --max-points 0 可关闭）"
        )
    elif len(points) > LARGE_SCATTER_WARN_THRESHOLD:
        est_mb = round(len(points) * 115 / (1024 * 1024), 1)
        layout_warnings.append(
            f"【大体积 SVG 预警】已显式关闭降采样，散点图含 {len(points)} 个原始点，预计 SVG 体积约 {est_mb} MB（易拖慢 Word/浏览器）"
        )

    hue_idx_map = {h: i for i, h in enumerate(hue_order)}
    for xv, yv, hv in draw_pts:
        hi = hue_idx_map[hv]
        col = OKABE_ITO[hi % len(OKABE_ITO)]
        shape = MARKER_SHAPES[hi % len(MARKER_SHAPES)] if hue_col else "circle"
        parts.append("    " + _draw_marker(shape, x_px(xv), y_px(yv), 4.2, col, opacity=0.84))
    parts.append("  </g>")

    # 图角标注实算统计量（按左上/右上空白度自动选角，避免遮挡数据点）
    if r_val is not None:
        r2 = r_val * r_val
        if p_val is not None:
            p_str = "p < 0.0001" if p_val < 0.0001 else f"p = {p_val:.4f}"
            stat_line = f"n = {len(points)}, r = {r_val:.3f}, R² = {r2:.3f}, {p_str}"
        else:
            stat_line = f"n = {len(points)}, r = {r_val:.3f}, R² = {r2:.3f}"
        box_w = min(plot_w - 24.0, max(210.0, len(stat_line) * 6.5))
        x_mid = (x_min + x_max) / 2.0
        y_top_cut = y_min + (y_max - y_min) * 0.72
        tl_cnt = sum(1 for xv, yv, _ in draw_pts if xv <= x_mid and yv >= y_top_cut)
        tr_cnt = sum(1 for xv, yv, _ in draw_pts if xv > x_mid and yv >= y_top_cut)
        box_x = (left + plot_w - box_w - 12.0) if (tr_cnt < tl_cnt) else (left + 12.0)
        box_y = top + 10.0
        parts.append(
            f'  <rect x="{box_x:.1f}" y="{box_y:.1f}" width="{box_w:.1f}" height="24" rx="3" '
            f'fill="#FFFFFF" fill-opacity="0.92" stroke="#D1D5DB" stroke-width="0.9"/>'
        )
        parts.append(f'  <text x="{box_x + 8:.1f}" y="{box_y + 16:.1f}" font-size="11">{_xml_safe(stat_line)}</text>')

    sample_note = f"（点层抽样 {len(draw_pts)} 点）" if (plotted_sampled and lang != "en") else (f" ({len(draw_pts)} pts plotted)" if plotted_sampled else "")
    parts.append(
        f'  <text x="{left + plot_w:.1f}" y="{height - 4}" text-anchor="end" font-size="10" fill="#6B7280">'
        f'{_xml_safe(f"口径: 成对完整样本 n={len(points)}/{len(rows)}{sample_note}" if lang != "en" else f"Basis: pairwise complete n={len(points)}/{len(rows)}{sample_note}")}</text>'
    )
    parts.append("</svg>")
    return "\n".join(parts), {
        "kind": "scatter",
        "points": len(points),
        "plotted_points": len(draw_pts),
        "plotted_sampled": plotted_sampled,
        "n_total": len(rows),
        "sample_basis": f"pairwise_complete ({len(points)}/{len(rows)})",
        "pearson_r": r_val,
        "p_value": p_val,
        "layout_warnings": layout_warnings,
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
    allow_euro_decimal: bool = False,
) -> tuple[str, dict[str, Any]]:
    _validate_canvas_size(width, height)
    if cols_spec:
        cols = [c.strip() for c in cols_spec.split(",") if c.strip()]
        _require_columns(headers, cols)
        # P2: 拒绝 --cols a,a 重复列自相关自欺
        dups = [c for c, cnt in Counter(cols).items() if cnt > 1]
        if dups:
            raise ValueError(f"heatmap --cols 包含重复列名 {dups}，拒绝生成自相关冗余矩阵，请去重后重试。")
    else:
        cols = []
        for h in headers:
            if ID_COL_NAME_RE.match(h):
                continue
            raw_non_missing = [r.get(h, "").strip() for r in rows if r.get(h, "").strip().lower() not in MISSING_TOKENS]
            if _classify_metadata_role(h, raw_non_missing) is not None:
                continue
            ser = [x for x in _extract_numeric_series(rows, h, allow_euro_decimal=allow_euro_decimal) if x is not None]
            if len(ser) >= 3 and len(set(ser)) > 1:
                cols.append(h)
    if len(cols) < 2:
        raise ValueError(f"相关性热力图至少需要 2 个有效非常量数值/量表列（当前: {cols}）")

    series_map = {c: _extract_numeric_series(rows, c, allow_euro_decimal=allow_euro_decimal) for c in cols}
    k = len(cols)
    matrix_r: list[list[float | None]] = [[None] * k for _ in range(k)]
    matrix_p: list[list[float | None]] = [[None] * k for _ in range(k)]
    col_idx = {c: idx for idx, c in enumerate(cols)}
    for i in range(k):
        matrix_r[i][i] = 1.0
    for c1, c2, _, rv, pv in compute_pairwise_correlations_fast(cols, series_map, len(rows)):
        i, j = col_idx[c1], col_idx[c2]
        matrix_r[i][j] = rv
        matrix_r[j][i] = rv
        matrix_p[i][j] = pv
        matrix_p[j][i] = pv

    layout_warnings: list[str] = []
    title_lines, title_warns = _wrap_title_lines(title, max(200.0, width - 80.0))
    layout_warnings.extend(title_warns)

    disp_cols, lbl_warns = _disambiguate_truncated_labels(cols, max_chars=14)
    layout_warnings.extend(lbl_warns)

    max_lbl_px = max(_est_text_px(c, 11.0) for c in disp_cols)
    left = min(160.0, max(72.0, max_lbl_px + 20.0))
    top = max(48.0, 26.0 + max(len(title_lines) - 1, 0) * 19.0 + (22.0 if title_lines else 0.0))
    right_m = 80.0
    bottom_m = min(135.0, max(68.0, (max_lbl_px * 0.72 + 42.0) if k > 10 else 68.0))
    avail_w = width - left - right_m
    avail_h = height - top - bottom_m
    if avail_w < 80.0 or avail_h < 80.0:
        raise ValueError(f"当前画布尺寸 ({width}x{height}) 不足以容纳热力图，请增大 --width 与 --height")

    # P1: 严格限定在可用区域内避免 30 列冲出画布，并在格子偏小时明确预警
    cell = min(avail_w / k, avail_h / k)
    if k > 12 or cell < 24.0:
        layout_warnings.append(
            f"【布局提醒】热力图包含 {k} 个变量（单格宽 {cell:.1f}px），标签或格内数字较拥挤；"
            "建议按维度拆分出图或增大 --width/--height（如 1200×900）"
        )
    grid_size = cell * k
    gx0 = left + (avail_w - grid_size) / 2.0
    gy0 = top + (avail_h - grid_size) / 2.0

    parts = _svg_open(width, height, lang, title or "Correlation Matrix Heatmap")
    for t_idx, t_line in enumerate(title_lines):
        ty = 26.0 + t_idx * 19.0
        parts.append(
            f'  <text x="{width / 2:.1f}" y="{ty:.1f}" text-anchor="middle" font-size="15" font-weight="600">{_xml_safe(t_line)}</text>'
        )

    # 发散色条渐变定义
    cb_x = gx0 + grid_size + 16.0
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

    lbl_font = max(7.5, min(11.5, cell * 0.42))
    show_cell_text = cell >= 18.0
    for i in range(k):
        cy = gy0 + i * cell + cell / 2.0
        lbl_y = disp_cols[i]
        parts.append(f'  <text x="{gx0 - 8:.1f}" y="{cy + lbl_font * 0.35:.2f}" text-anchor="end" font-size="{lbl_font:.1f}">{_xml_safe(lbl_y)}</text>')
        cx_lbl = gx0 + i * cell + cell / 2.0
        if k > 10:
            parts.append(
                f'  <text x="{cx_lbl:.2f}" y="{gy0 + grid_size + 12:.2f}" text-anchor="end" font-size="{lbl_font:.1f}" '
                f'transform="rotate(-40 {cx_lbl:.2f} {gy0 + grid_size + 12:.2f})">{_xml_safe(lbl_y)}</text>'
            )
        else:
            parts.append(
                f'  <text x="{cx_lbl:.2f}" y="{gy0 + grid_size + 18:.2f}" text-anchor="middle" font-size="{lbl_font:.1f}">{_xml_safe(lbl_y)}</text>'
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
            if show_cell_text:
                fsize = max(7.0, min(11.5, cell * 0.27))
                parts.append(
                    f'  <text x="{x0 + cell / 2:.2f}" y="{y0 + cell / 2 + fsize * 0.35:.2f}" '
                    f'text-anchor="middle" font-size="{fsize:.1f}" fill="{tcol}">{_xml_safe(txt)}</text>'
                )

    # Colorbar
    parts.append(f'  <rect x="{cb_x:.1f}" y="{cb_y:.1f}" width="14" height="{cb_h:.1f}" fill="url(#rdbu_r)" stroke="#9CA3AF" stroke-width="0.8"/>')
    for lbl, frac in (("+1.0", 0.0), ("0.0", 0.5), ("-1.0", 1.0)):
        ty = cb_y + frac * cb_h
        parts.append(f'  <text x="{cb_x + 20:.1f}" y="{ty + 4:.1f}" font-size="10.5">{lbl}</text>')

    note = f"注：* p<0.05, ** p<0.01, *** p<0.001（Pearson 成对完整样本口径, 总行数 N={len(rows)}, RdBu_r）" if lang != "en" else f"Note: * p<0.05, ** p<0.01, *** p<0.001 (pairwise Pearson r, N={len(rows)}, RdBu_r)"
    parts.append(f'  <text x="{width / 2:.1f}" y="{height - 10}" text-anchor="middle" font-size="10" fill="#6B7280">{_xml_safe(note)}</text>')
    parts.append("</svg>")
    return "\n".join(parts), {
        "kind": "heatmap",
        "cols": cols,
        "n_total": len(rows),
        "sample_basis": "pairwise_complete",
        "full_matrix": full_matrix,
        "layout_warnings": layout_warnings,
    }


def _add_common_args(p: argparse.ArgumentParser) -> None:
    p.add_argument("file", type=Path, help="输入 CSV / TSV / XLSX 数据文件")
    p.add_argument("--sheet", type=str, default=None, help="指定 .xlsx 工作表名称或序号（默认首个可见工作表）")
    p.add_argument("--title", type=str, default="", help="图表标题（论文插图通常放文下图题，可留空）")
    p.add_argument("--xlabel", type=str, default="", help="X 轴标题（默认取列名）")
    p.add_argument("--ylabel", type=str, default="", help="Y 轴标题（默认取列名）")
    p.add_argument("--width", type=int, default=720, help="画布宽度 px（320..6000，默认 720）")
    p.add_argument("--height", type=int, default=460, help="画布高度 px（240..6000，默认 460）")
    p.add_argument("--lang", choices=["zh", "en"], default="zh", help="字体栈与标注语言（默认 zh）")
    p.add_argument("--out", type=Path, required=True, help="输出矢量 .svg 文件路径")
    p.add_argument("--no-clobber", action="store_true", help="目标 --out 已存在时拒绝覆写")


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
    p_line.add_argument("--x", required=True, help="时间/有序横轴列名（自动按数值/日期排序，缺口自动断开）")
    p_line.add_argument("--y", required=True, help="数值纵轴列名")
    p_line.add_argument("--hue", default=None, help="可选：多系列分组列名")
    p_line.add_argument("--error", choices=["sd", "se", "ci95", "none"], default="ci95", help="误差带/棒口径（默认 ci95）")

    p_scat = sub.add_parser("scatter", help="散点图 + OLS 线性回归拟合线 + 95%% CI + 实算 r/p 标注")
    _add_common_args(p_scat)
    p_scat.add_argument("--x", required=True, help="数值横轴列名")
    p_scat.add_argument("--y", required=True, help="数值纵轴列名")
    p_scat.add_argument("--hue", default=None, help="可选：分组着色与点形列名")
    p_scat.add_argument("--no-reg", action="store_true", help="仅绘散点，不叠加回归拟合线与置信带")
    p_scat.add_argument("--max-points", type=int, default=None, help=f"散点绘制上限（超 {DEFAULT_MAX_SCATTER_POINTS} 点默认自动等步抽样至 {DEFAULT_MAX_SCATTER_POINTS} 点，统计量仍全量实算；传 0 可关闭）")

    p_hm = sub.add_parser("heatmap", help="Pearson 相关矩阵热力图（RdBu_r 发散配色 + 显著性星号）")
    _add_common_args(p_hm)
    p_hm.add_argument("--cols", default=None, help="逗号分隔列名（默认自动选取全部非常量数值/量表列，禁止重复列名）")
    p_hm.add_argument("--full", action="store_true", help="输出完整对称矩阵（默认下三角避免冗余）")

    return parser


def main(argv: list[str] | None = None) -> int:
    configure_stdio()

    args = build_parser().parse_args(argv)
    try:
        _assert_safe_output_path(args.out, [args.file], no_clobber=args.no_clobber)
        _validate_canvas_size(args.width, args.height)
        headers, rows, enc, parse_warnings, sheet_name = _read_table(args.file, sheet=args.sheet)
        allow_euro_decimal = any("欧式逗号小数" in w for w in parse_warnings)
        if args.command == "bar":
            svg, meta = render_bar_or_strip(
                rows, headers, kind="bar", x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode=args.error, show_points=args.show_points, title=args.title,
                xlabel=args.xlabel, ylabel=args.ylabel, width=args.width, height=args.height, lang=args.lang,
                allow_euro_decimal=allow_euro_decimal,
            )
        elif args.command == "strip":
            svg, meta = render_bar_or_strip(
                rows, headers, kind="strip", x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode="none", show_points=True, title=args.title,
                xlabel=args.xlabel, ylabel=args.ylabel, width=args.width, height=args.height, lang=args.lang,
                allow_euro_decimal=allow_euro_decimal,
            )
        elif args.command == "line":
            svg, meta = render_line(
                rows, headers, x_col=args.x, y_col=args.y, hue_col=args.hue,
                error_mode=args.error, title=args.title, xlabel=args.xlabel, ylabel=args.ylabel,
                width=args.width, height=args.height, lang=args.lang,
                allow_euro_decimal=allow_euro_decimal,
            )
        elif args.command == "scatter":
            svg, meta = render_scatter(
                rows, headers, x_col=args.x, y_col=args.y, hue_col=args.hue,
                show_reg=not args.no_reg, title=args.title, xlabel=args.xlabel, ylabel=args.ylabel,
                width=args.width, height=args.height, lang=args.lang,
                allow_euro_decimal=allow_euro_decimal,
                max_points=args.max_points,
            )
        elif args.command == "heatmap":
            svg, meta = render_heatmap(
                rows, headers, cols_spec=args.cols, full_matrix=args.full,
                title=args.title, width=args.width, height=args.height, lang=args.lang,
                allow_euro_decimal=allow_euro_decimal,
            )
        else:
            raise ValueError(f"未知子命令: {args.command}")

        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(svg, encoding="utf-8")

        sheet_tag = f", sheet={sheet_name}" if sheet_name else ""
        print(f"=== SVG 出版级科研图已生成: {args.out} ({args.width}x{args.height}, {enc}{sheet_tag}) ===")
        compact_meta = {k: v for k, v in meta.items() if k != "layout_warnings"}
        if "cols" in compact_meta and len(compact_meta["cols"]) > 8:
            compact_meta["cols"] = compact_meta["cols"][:8] + [f"...(+{len(compact_meta['cols']) - 8})"]
        print(f"图型: {meta['kind']} | 摘要: {compact_meta}")
        if meta.get("sample_basis"):
            print(f"[口径] {meta['sample_basis']}（请确认与正文统计表汇报的样本口径一致）")
        if meta.get("auto_points_overlaid"):
            print("[提示] 检测到最小分组样本量 n < 10，已自动在柱图上叠加原始样本散点（亦可改用 `strip` 抖动图）。")
        all_warns = [f"  [数据提醒] {pw}" for pw in parse_warnings] + [f"  [!] {lw}" for lw in (meta.get("layout_warnings") or [])]
        print_truncated_lines(all_warns, limit=12, label="提醒")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
