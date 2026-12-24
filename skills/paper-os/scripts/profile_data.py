#!/usr/bin/env python3
"""
零依赖科研数据剖析与防踩坑选图顾问脚本（纯 Python 3 标准库）。

用途：
- 在画论文统计图前，先只读剖析 CSV/TSV 数据表（自动兼容 UTF-8 / UTF-8-BOM / GB18030 中文编码）；
- 计算各列类型、样本量、缺失率、描述统计、偏度、IQR 异常值、分组样本量与 Pearson 相关矩阵；
- 主动给出科研图型推荐并拦截典型错误图型（如小样本画裸均值柱、饼图、3D 图、双 Y 轴、rainbow 色图）；
- 默认向终端输出紧凑摘要（防上下文膨胀），完整明细支持 --out 落盘 JSON。

协议：MIT License
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import statistics
import sys
from collections import Counter
from pathlib import Path
from typing import Any

DATE_LIKE_RE = re.compile(r"^\d{4}[-/年]\d{1,2}(?:[-/月]\d{1,2}日?)?$")
MISSING_TOKENS = {"", "na", "n/a", "nan", "null", "none", "-", "--", "缺失"}


def _read_table(path: Path) -> tuple[list[str], list[dict[str, str]], str]:
    if not path.is_file():
        raise FileNotFoundError(f"数据文件不存在: {path}")
    raw = path.read_bytes()
    used_enc = "utf-8-sig"
    text = ""
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            text = raw.decode(enc)
            used_enc = enc
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("utf-8", errors="replace")
        used_enc = "utf-8-replace"

    sample = text[:4096]
    delimiter = "\t" if (path.suffix.lower() == ".tsv" or sample.count("\t") > sample.count(",")) else ","
    reader = csv.DictReader(text.splitlines(), delimiter=delimiter)
    headers = [h.strip() for h in (reader.fieldnames or []) if h is not None]
    rows: list[dict[str, str]] = []
    for row in reader:
        cleaned = {k.strip(): (v or "").strip() for k, v in row.items() if k is not None}
        if any(cleaned.values()):
            rows.append(cleaned)
    return headers, rows, used_enc


def _try_float(val: str) -> float | None:
    s = val.replace(",", "").rstrip("%").strip()
    try:
        x = float(s)
        return x if math.isfinite(x) else None
    except ValueError:
        return None


def _percentile(sorted_vals: list[float], p: float) -> float:
    if not sorted_vals:
        return float("nan")
    k = (len(sorted_vals) - 1) * p
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return sorted_vals[int(k)]
    return sorted_vals[f] * (c - k) + sorted_vals[c] * (k - f)


def _skewness(vals: list[float], mean: float, stdev: float) -> float:
    n = len(vals)
    if n < 3 or stdev == 0:
        return 0.0
    m3 = sum(((x - mean) / stdev) ** 3 for x in vals) / n
    return round(m3, 3)


def _pearson(xs: list[float], ys: list[float]) -> float | None:
    if len(xs) < 3 or len(xs) != len(ys):
        return None
    mx = statistics.fmean(xs)
    my = statistics.fmean(ys)
    num = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    dx = math.sqrt(sum((x - mx) ** 2 for x in xs))
    dy = math.sqrt(sum((y - my) ** 2 for y in ys))
    if dx == 0 or dy == 0:
        return None
    return round(num / (dx * dy), 3)


def profile_csv(path: Path, group_cols: list[str] | None = None) -> dict[str, Any]:
    headers, rows, enc = _read_table(path)
    n_rows = len(rows)
    columns_info: list[dict[str, Any]] = []
    numeric_cols: list[str] = []
    categorical_cols: list[str] = []
    date_cols: list[str] = []
    warnings: list[str] = []
    recommendations: list[str] = []

    for col in headers:
        raw_vals = [r.get(col, "") for r in rows]
        non_missing = [v for v in raw_vals if v.lower() not in MISSING_TOKENS]
        n_valid = len(non_missing)
        missing_rate = round((n_rows - n_valid) / n_rows, 4) if n_rows else 0.0

        nums = [x for x in (_try_float(v) for v in non_missing) if x is not None]
        is_numeric = n_valid > 0 and (len(nums) / n_valid) >= 0.9
        is_date = (not is_numeric) and n_valid > 0 and (
            sum(1 for v in non_missing if DATE_LIKE_RE.match(v)) / n_valid >= 0.8
        )
        n_unique = len(set(non_missing))

        if is_numeric:
            all_int_unique = (
                n_valid >= 5
                and n_unique == n_valid
                and all(abs(x - round(x)) < 1e-9 for x in nums)
                and re.search(r"(?:^id$|_id$|编号|序号|code)", col, re.IGNORECASE) is not None
            )
            if all_int_unique:
                col_type = "id_like"
            else:
                col_type = "numeric"
                numeric_cols.append(col)
        elif is_date:
            col_type = "date_like"
            date_cols.append(col)
        elif n_unique <= max(15, int(n_valid * 0.4)) and n_valid > 0:
            col_type = "categorical"
            categorical_cols.append(col)
        else:
            col_type = "text"

        info: dict[str, Any] = {
            "name": col,
            "type": col_type,
            "n_valid": n_valid,
            "missing_count": n_rows - n_valid,
            "missing_rate": missing_rate,
            "n_unique": n_unique,
        }

        if col_type == "numeric" and nums:
            s_nums = sorted(nums)
            mean = statistics.fmean(s_nums)
            stdev = statistics.stdev(s_nums) if len(s_nums) >= 2 else 0.0
            med = statistics.median(s_nums)
            q1 = _percentile(s_nums, 0.25)
            q3 = _percentile(s_nums, 0.75)
            iqr = q3 - q1
            lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
            outliers = sum(1 for x in s_nums if x < lo or x > hi)
            skew = _skewness(s_nums, mean, stdev)
            info["stats"] = {
                "mean": round(mean, 4),
                "std": round(stdev, 4),
                "median": round(med, 4),
                "q1": round(q1, 4),
                "q3": round(q3, 4),
                "iqr": round(iqr, 4),
                "min": round(s_nums[0], 4),
                "max": round(s_nums[-1], 4),
                "skewness": skew,
                "outliers_iqr": outliers,
            }
            if abs(skew) >= 1.5:
                warnings.append(f"列 `{col}` 明显偏态（skew={skew}），建议使用中位数+IQR 或箱线图/对数坐标，勿仅汇报均值")
            if outliers > 0:
                warnings.append(f"列 `{col}` 存在 {outliers} 个 IQR 离群点，画图时须叠加原始散点展示真实分布")
        elif col_type == "categorical":
            top_counts = Counter(non_missing).most_common(6)
            info["top_values"] = [{"value": k, "count": v} for k, v in top_counts]
            if n_unique > 8:
                warnings.append(f"分类列 `{col}` 含 {n_unique} 个类别（>8），建议使用水平条形图或分面图，禁止饼图与超过 8 种颜色")

        if missing_rate >= 0.1:
            warnings.append(f"列 `{col}` 缺失率达 {missing_rate*100:.1f}%，须在方法章节交代缺失值处理口径")

        columns_info.append(info)

    # 分组样本量统计与小样本拦截
    group_summary: dict[str, dict[str, int]] = {}
    target_groups = [g for g in (group_cols or []) if g in headers]
    if not target_groups and categorical_cols:
        target_groups = categorical_cols[:1]

    for gcol in target_groups:
        counts = Counter(r.get(gcol, "") for r in rows if r.get(gcol, "").lower() not in MISSING_TOKENS)
        group_summary[gcol] = dict(counts.most_common(12))
        if counts:
            min_n = min(counts.values())
            if min_n < 10:
                warnings.append(
                    f"分组列 `{gcol}` 存在小样本组（最小 n={min_n} < 10）：【主动拦截】严禁仅画均值柱状图，应改用散点抖动图（Strip/Swarm）+ 中位数/均值线"
                )

    # 数值列两两相关系数
    correlations: list[dict[str, Any]] = []
    for i in range(len(numeric_cols)):
        for j in range(i + 1, len(numeric_cols)):
            c1, c2 = numeric_cols[i], numeric_cols[j]
            xs: list[float] = []
            ys: list[float] = []
            for r in rows:
                v1, v2 = _try_float(r.get(c1, "")), _try_float(r.get(c2, ""))
                if v1 is not None and v2 is not None:
                    xs.append(v1)
                    ys.append(v2)
            r_val = _pearson(xs, ys)
            if r_val is not None:
                correlations.append({"col_a": c1, "col_b": c2, "n_pair": len(xs), "pearson_r": r_val})

    # 顾问式选图建议
    if date_cols and numeric_cols:
        recommendations.append(
            f"时间趋势（{date_cols[0]} × {numeric_cols[0]}）：推荐【折线图 + 95% 置信区间带】（多系列 >5 时用分面 Small Multiples，禁双 Y 轴）"
        )
    if target_groups and numeric_cols:
        g = target_groups[0]
        min_n = min(group_summary.get(g, {}).values()) if group_summary.get(g) else 0
        if min_n < 10:
            recommendations.append(
                f"小样本分组对比（{g} × {numeric_cols[0]}，最小 n={min_n}）：推荐【散点抖动图 + 中位数/误差棒】，避免柱状图掩盖样本分布"
            )
        else:
            recommendations.append(
                f"分组分布对比（{g} × {numeric_cols[0]}）：推荐【箱线图/小提琴图叠加半透明散点】或【带误差棒与显著性标注的柱状图】"
            )
    if len(numeric_cols) >= 2:
        top_corr = sorted(correlations, key=lambda x: abs(x["pearson_r"]), reverse=True)
        if top_corr:
            tc = top_corr[0]
            recommendations.append(
                f"双连续变量关系（{tc['col_a']} vs {tc['col_b']}，r={tc['pearson_r']}）：推荐【散点图 + 回归拟合线 + 95% CI】，并在图角标注 r 与 p 值"
            )
    if len(numeric_cols) >= 4:
        recommendations.append(
            f"多指标相关结构（共 {len(numeric_cols)} 个数值变量）：推荐【下三角相关性热力图（RdBu_r 发散配色，标注数值，禁用 rainbow）】"
        )
    if not recommendations:
        recommendations.append("数据维度较简单（或少于 3 个有效观测点），建议直接采用学术标准三线表或正文文字呈现，避免为画图而画图。")

    return {
        "file": str(path),
        "encoding": enc,
        "rows": n_rows,
        "cols": len(headers),
        "numeric_cols": numeric_cols,
        "categorical_cols": categorical_cols,
        "date_cols": date_cols,
        "columns": columns_info,
        "group_counts": group_summary,
        "correlations": correlations,
        "warnings": warnings,
        "recommendations": recommendations,
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="零依赖科研数据剖析与防踩坑选图顾问脚本")
    parser.add_argument("file", type=Path, help="输入 CSV/TSV 数据文件")
    parser.add_argument("--group", action="append", default=[], help="指定分组列名（可重复传入）")
    parser.add_argument("--out", type=Path, default=None, help="完整剖析明细落盘 JSON 路径")
    parser.add_argument("--json", action="store_true", help="直接向标准输出打印 JSON")
    args = parser.parse_args(argv)

    try:
        res = profile_csv(args.file, group_cols=args.group)
        if args.out is not None:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")

        if args.json:
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        print(f"=== 科研数据剖析摘要: {Path(res['file']).name} ({res['rows']} 行 × {res['cols']} 列, {res['encoding']}) ===")
        for c in res["columns"]:
            if c["type"] == "numeric" and "stats" in c:
                st = c["stats"]
                print(
                    f"  [数值] {c['name']:<16} n={c['n_valid']} 缺={c['missing_count']} | "
                    f"mean={st['mean']}±{st['std']} med={st['median']} (IQR={st['iqr']}) skew={st['skewness']} out={st['outliers_iqr']}"
                )
            else:
                print(f"  [{c['type']:<11}] {c['name']:<16} n={c['n_valid']} 缺={c['missing_count']} 唯一值={c['n_unique']}")

        if res["group_counts"]:
            print("\n--- 分组样本量 ---")
            for g, cnts in res["group_counts"].items():
                print(f"  {g}: {cnts}")

        if res["warnings"]:
            print("\n--- 主动拦截与风险提醒 ---")
            for w in res["warnings"]:
                print(f"  [!] {w}")

        print("\n--- 选图建议 ---")
        for rec in res["recommendations"]:
            print(f"  * {rec}")
        return 0
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
