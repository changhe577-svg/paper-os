#!/usr/bin/env python3
"""
零依赖科研数据剖析、问卷信度检验与防踩坑选图顾问脚本（纯 Python >= 3.10 标准库）。

用途：
- 绝不修改输入文件（仅在指定 --out 时写出分析结果 JSON）；支持 CSV / TSV / XLSX
  （UTF-8 / UTF-8-BOM / UTF-16 / GB18030，自动嗅探逗号/分号/制表符，纯标准库解析多工作表 .xlsx）；
- 识别重复表头、空表/全缺失、问卷星/腾讯问卷元数据列与 IP 隐私列、数值与文本 Likert 量表、
  常量零方差列以及问卷质量问题（秒填时长异常、直线作答、重复答卷）；
- 计算描述统计、偏度、IQR 异常值、分组样本量、Pearson 相关系数与双侧 p 值，以及
  Cronbach's α 信度 / CITC / 维度均分聚合（支持 -Q3 / Q3(R) 反向计分自动反转与 --scale-range）；
- 主动给出科研图型推荐并拦截典型错误图型，默认向终端输出紧凑摘要，完整明细支持 --out 落盘 JSON。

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
import csv
import datetime as dt
import json
import math
import re
import statistics
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Any

DATE_LIKE_RE = re.compile(
    r"^\d{4}[-/年]\d{1,2}(?:[-/月]\d{1,2}日?)?(?:[T\s]+\d{1,2}:\d{2}(?::\d{2})?)?$"
)
MISSING_TOKENS = {
    "", "na", "n/a", "n.a.", "#n/a", "nan", "null", "none", "nil",
    "-", "--", "—", "——", "缺失", "无数据", "missing", "(空)", "（空）",
}

# 问卷星 / 腾讯问卷常见元数据列名识别（精确避开实验因变量“耗时”）
META_SUBMIT_TIME_RE = re.compile(
    r"^(?:提交(?:答卷)?时间|开始(?:答题)?时间|结束(?:答题)?时间|答题开始时间|提交日期|填写时间|"
    r"submit_?time|start_?time|end_?time|created_?at|timestamp)$",
    re.IGNORECASE,
)
META_DURATION_RE = re.compile(
    r"^(?:所用时间|答题时长|答题时间|填答时长|填写时长|完成时长|用时|"
    r"duration(?:_?sec)?|time_?spent|elapsed_?time)(?:\s*[（(][^）)]*[）)])?$",
    re.IGNORECASE,
)
META_SOURCE_RE = re.compile(
    r"^(?:来源|来源详情|填写来源|答题渠道|渠道|设备|操作系统|浏览器|微信昵称|openid|unionid|"
    r"source|source_?detail|channel|device|user_?agent)$",
    re.IGNORECASE,
)
META_IP_PRIVACY_RE = re.compile(
    r"^(?:来自\s*ip|ip(?:地址)?|提交\s*ip|填写\s*ip|client_?ip|remote_?addr|"
    r"手机号?|联系电话|电话号码|邮箱|email|身份证号?|真实姓名)$",
    re.IGNORECASE,
)
ID_COL_NAME_RE = re.compile(
    r"^(?:序号|编号|答卷编号|样本编号|受访者编号|问卷编号|id|.*_id|id_.*|sample_?id|sample_?no|case_?id|row_?id|response_?id|respondent_?id|submit_?id)$",
    re.IGNORECASE,
)
NON_LIKERT_NAME_RE = re.compile(
    r"(?:年龄|age|人数|次数|数量|count|年份|year|金额|消费|收入|价格|耗时|duration|体重|身高|得分|分数|成绩|score)",
    re.IGNORECASE,
)
IPV4_VALUE_RE = re.compile(r"^(?:\d{1,3}\.){3}\d{1,3}(?:\s*[（(].*[)）])?$")
CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffd]")
LIKERT_PREFIX_RE = re.compile(r"^(?:[A-Ga-g]|\d{1,2})\s*[.、:：\-—)\s]\s*")

# 常见中英文文本型 Likert 有序量表映射（按低->高 1..5 编码）
TEXT_LIKERT_SCALES: list[dict[str, int]] = [
    {
        "非常不满意": 1, "很不满意": 1, "极不满意": 1,
        "不满意": 2, "比较不满意": 2, "不太满意": 2,
        "一般": 3, "中立": 3, "无所谓": 3,
        "满意": 4, "比较满意": 4, "较满意": 4,
        "非常满意": 5, "很满意": 5, "十分满意": 5, "极其满意": 5,
    },
    {
        "非常不同意": 1, "完全不同意": 1, "强烈反对": 1, "非常不赞同": 1,
        "不同意": 2, "比较不同意": 2, "不太同意": 2, "不赞同": 2,
        "一般": 3, "中立": 3, "不确定": 3, "说不清": 3,
        "同意": 4, "比较同意": 4, "基本同意": 4, "赞同": 4,
        "非常同意": 5, "完全同意": 5, "强烈赞同": 5, "非常赞同": 5,
    },
    {
        "完全不符合": 1, "非常不符合": 1, "很不符合": 1,
        "不符合": 2, "比较不符合": 2, "不太符合": 2,
        "一般": 3, "不确定": 3,
        "符合": 4, "比较符合": 4, "基本符合": 4,
        "完全符合": 5, "非常符合": 5, "很符合": 5,
    },
    {
        "从不": 1, "几乎不": 1, "从来没有": 1,
        "很少": 2, "偶尔": 2,
        "有时": 3, "一般": 3,
        "经常": 4, "常常": 4,
        "总是": 5, "频繁": 5, "每次": 5,
    },
    {
        "非常不重要": 1, "很不重要": 1, "完全不重要": 1,
        "不重要": 2, "不太重要": 2,
        "一般": 3,
        "重要": 4, "比较重要": 4,
        "非常重要": 5, "很重要": 5,
    },
    {
        "非常不认同": 1, "完全不认同": 1,
        "不认同": 2, "比较不认同": 2, "不太认同": 2,
        "一般": 3, "中立": 3,
        "认同": 4, "比较认同": 4,
        "非常认同": 5, "完全认同": 5,
    },
    {
        "strongly disagree": 1, "disagree": 2, "neutral": 3,
        "neither agree nor disagree": 3, "agree": 4, "strongly agree": 5,
    },
    {
        "very dissatisfied": 1, "dissatisfied": 2, "neutral": 3,
        "satisfied": 4, "very satisfied": 5,
    },
]

# Excel 内置日期/时间格式编号
EXCEL_DATE_NUMFMT_IDS = set(range(14, 23)) | {27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47}


def _col_ref_to_index(cell_ref: str) -> int | None:
    m = re.match(r"^([A-Za-z]+)", cell_ref.strip())
    if not m:
        return None
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _excel_serial_to_str(serial: float) -> str:
    base = dt.datetime(1899, 12, 30)
    try:
        val = base + dt.timedelta(days=serial)
    except (OverflowError, ValueError):
        return str(serial)
    if abs(serial - round(serial)) < 1e-6:
        return val.strftime("%Y-%m-%d")
    return val.strftime("%Y-%m-%d %H:%M:%S")


def _extract_xlsx_date_style_indices(zf: zipfile.ZipFile) -> set[int]:
    if "xl/styles.xml" not in zf.namelist():
        return set()
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except ET.ParseError:
        return set()
    custom_date_ids: set[int] = set()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "numFmt":
            try:
                fid = int(el.attrib.get("numFmtId", "-1"))
            except ValueError:
                continue
            code = el.attrib.get("formatCode", "").lower()
            if any(tok in code for tok in ("yy", "mm", "dd", "hh:mm")) and not any(c in code for c in ("$", "¥", "€")):
                custom_date_ids.add(fid)

    date_xf_indices: set[int] = set()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "cellXfs":
            xf_list = [c for c in list(el) if c.tag.rsplit("}", 1)[-1] == "xf"]
            for idx, xf in enumerate(xf_list):
                try:
                    fid = int(xf.attrib.get("numFmtId", "-1"))
                except ValueError:
                    continue
                if fid in EXCEL_DATE_NUMFMT_IDS or fid in custom_date_ids:
                    date_xf_indices.add(idx)
            break
    return date_xf_indices


def _read_xlsx_rows(path: Path, sheet: str | None = None) -> tuple[list[list[str]], str, str]:
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"检测到损坏的 .xlsx / 压缩包文件，无法解析，请在 Excel 中另存为 UTF-8 CSV 后重试: {path.name}") from exc

    with zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError(f"文件不是有效的 .xlsx 工作簿（缺少 xl/workbook.xml），请传入 CSV/TSV/XLSX 数据表: {path.name}")

        # 1. 共享字符串表
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            try:
                ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            except ET.ParseError as exc:
                raise ValueError(f".xlsx 共享字符串表损坏: {path.name}") from exc
            for si in ss_root:
                if si.tag.rsplit("}", 1)[-1] != "si":
                    continue
                parts = [t.text or "" for t in si.iter() if t.tag.rsplit("}", 1)[-1] == "t"]
                shared_strings.append("".join(parts))

        # 2. 解析全部工作表列表并按 --sheet 定位（默认首个工作表）
        sheet_entries: list[tuple[str, str]] = []
        try:
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_map: dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in names:
                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                for rel in rels_root:
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels_map[rid] = tgt.lstrip("/")
            for el in wb_root.iter():
                if el.tag.rsplit("}", 1)[-1] == "sheet":
                    sname = el.attrib.get("name", "")
                    rid = ""
                    for k, v in el.attrib.items():
                        if k.endswith("}id") or k == "r:id":
                            rid = v
                            break
                    target = rels_map.get(rid, "")
                    if target:
                        full_target = target if target.startswith("xl/") else f"xl/{target}"
                        sheet_entries.append((sname or Path(full_target).stem, full_target))
        except ET.ParseError as exc:
            raise ValueError(f".xlsx 工作簿元数据损坏: {path.name}") from exc

        sheet_name = ""
        sheet_path = ""
        if sheet_entries:
            if sheet is None:
                sheet_name, sheet_path = sheet_entries[0]
            else:
                matched = next(((n, p) for n, p in sheet_entries if n == sheet), None)
                if matched is None and sheet.isdigit():
                    idx_1 = int(sheet)
                    if 1 <= idx_1 <= len(sheet_entries):
                        matched = sheet_entries[idx_1 - 1]
                if matched is None:
                    avail = [f"{i}:{n}" for i, (n, _) in enumerate(sheet_entries, 1)]
                    raise ValueError(f".xlsx 工作表 {sheet!r} 不存在；可用工作表: {avail}")
                sheet_name, sheet_path = matched

        if not sheet_path or sheet_path not in names:
            candidates = sorted(n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
            if not candidates:
                raise ValueError(f".xlsx 未包含任何可读工作表: {path.name}")
            sheet_path = candidates[0]
            sheet_name = sheet_name or Path(sheet_path).stem

        date_styles = _extract_xlsx_date_style_indices(zf)
        try:
            ws_root = ET.fromstring(zf.read(sheet_path))
        except ET.ParseError as exc:
            raise ValueError(f".xlsx 工作表 XML 损坏: {path.name}") from exc

        raw_rows: list[list[str]] = []
        max_cols = 0
        for el in ws_root.iter():
            if el.tag.rsplit("}", 1)[-1] != "row":
                continue
            row_map: dict[int, str] = {}
            next_col = 0
            for cell in el:
                if cell.tag.rsplit("}", 1)[-1] != "c":
                    continue
                ref = cell.attrib.get("r", "")
                c_idx = _col_ref_to_index(ref) if ref else next_col
                if c_idx is None:
                    c_idx = next_col
                next_col = c_idx + 1

                ctype = cell.attrib.get("t", "")
                style_id = cell.attrib.get("s", "")
                val_text = ""
                if ctype == "s":
                    v_el = next((c for c in cell if c.tag.rsplit("}", 1)[-1] == "v"), None)
                    if v_el is not None and v_el.text and v_el.text.strip().isdigit():
                        s_i = int(v_el.text.strip())
                        if 0 <= s_i < len(shared_strings):
                            val_text = shared_strings[s_i]
                elif ctype == "inlineStr":
                    val_text = "".join(t.text or "" for t in cell.iter() if t.tag.rsplit("}", 1)[-1] == "t")
                elif ctype == "b":
                    v_el = next((c for c in cell if c.tag.rsplit("}", 1)[-1] == "v"), None)
                    val_text = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                else:
                    v_el = next((c for c in cell if c.tag.rsplit("}", 1)[-1] == "v"), None)
                    if v_el is not None and v_el.text is not None:
                        val_text = v_el.text.strip()
                        if not ctype and style_id.isdigit() and int(style_id) in date_styles:
                            try:
                                val_text = _excel_serial_to_str(float(val_text))
                            except ValueError:
                                pass
                row_map[c_idx] = val_text.strip()
                if c_idx + 1 > max_cols:
                    max_cols = c_idx + 1
            if row_map:
                row_vals = [row_map.get(i, "") for i in range(max_cols)]
                if any(v != "" for v in row_vals):
                    raw_rows.append(row_vals)

        padded = [r + [""] * (max_cols - len(r)) for r in raw_rows]
        return padded, "xlsx", sheet_name


def _decode_text_bytes(raw: bytes, path: Path) -> tuple[str, str]:
    if not raw or not raw.strip():
        raise ValueError(f"数据文件为空，无表头与有效数据: {path.name}")

    # BOM 检测（优先处理 UTF-32 / UTF-16 / UTF-8-BOM）
    if raw.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return raw.decode("utf-32"), "utf-32"
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig"

    # 若无 BOM 但含 NUL 字节，先检查是否为无 BOM UTF-16，否则按二进制损坏文件拒绝
    head = raw[:4096]
    if b"\x00" in head:
        even_nuls = sum(1 for i in range(0, len(head), 2) if head[i] == 0)
        odd_nuls = sum(1 for i in range(1, len(head), 2) if head[i] == 0)
        half = max(len(head) // 2, 1)
        if odd_nuls / half > 0.35 and even_nuls / half < 0.05:
            try:
                return raw.decode("utf-16-le"), "utf-16-le"
            except UnicodeDecodeError:
                pass
        if even_nuls / half > 0.35 and odd_nuls / half < 0.05:
            try:
                return raw.decode("utf-16-be"), "utf-16-be"
            except UnicodeDecodeError:
                pass
        raise ValueError(f"检测到二进制或损坏文件（含 NUL 字节），无法按文本 CSV 解析: {path.name}")

    for enc in ("utf-8", "gb18030"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise ValueError(f"文件编码无法识别（非 UTF-8 / UTF-16 / GB18030）或内容损坏: {path.name}")


def _detect_delimiter(lines: list[str], suffix: str) -> str:
    sample_lines = [ln for ln in lines[:25] if ln.strip()]
    if not sample_lines:
        return ","

    candidates = ["\t", ",", ";"] if suffix == ".tsv" else [",", ";", "\t"]
    best_delim = "\t" if suffix == ".tsv" else ","
    best_score = (-1.0, -1)

    for delim in candidates:
        try:
            parsed = [row for row in csv.reader(sample_lines, delimiter=delim) if any(c.strip() for c in row)]
        except csv.Error:
            continue
        if not parsed:
            continue
        header_len = len(parsed[0])
        if header_len < 2:
            continue
        consistent = sum(1 for r in parsed if len(r) == header_len) / len(parsed)
        score = (consistent, header_len)
        if score > best_score:
            best_score = score
            best_delim = delim

    if best_score[0] >= 0.8:
        return best_delim

    try:
        dialect = csv.Sniffer().sniff("\n".join(sample_lines), delimiters=",\t;")
        if dialect.delimiter in {",", "\t", ";"}:
            return dialect.delimiter
    except csv.Error:
        pass
    return best_delim


def _read_table(path: Path, sheet: str | None = None) -> tuple[list[str], list[dict[str, str]], str, list[str], str]:
    if not path.is_file():
        raise FileNotFoundError(f"数据文件不存在: {path}")

    raw = path.read_bytes()
    if not raw:
        raise ValueError(f"数据文件为空，无表头与有效数据: {path.name}")

    suffix = path.suffix.lower()
    if raw.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1") or suffix == ".xls":
        raise ValueError(f"检测到旧版 Excel (.xls) 二进制文件，请先另存为 .xlsx 或 UTF-8 CSV 后再剖析: {path.name}")

    parse_warnings: list[str] = []
    sheet_name = ""
    if raw.startswith((b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")) or suffix == ".xlsx":
        grid, used_enc, sheet_name = _read_xlsx_rows(path, sheet=sheet)
    else:
        if sheet is not None:
            parse_warnings.append(f"提示：输入为纯文本表格，已忽略 --sheet={sheet!r} 参数")
        text, used_enc = _decode_text_bytes(raw, path)
        lines = [ln for ln in text.splitlines() if ln.strip()]
        if not lines:
            raise ValueError(f"数据文件为空，无表头与有效数据: {path.name}")
        delimiter = _detect_delimiter(lines, suffix)
        grid = [
            [cell.strip() for cell in row]
            for row in csv.reader(lines, delimiter=delimiter)
            if any(cell.strip() for cell in row)
        ]

    if not grid:
        raise ValueError(f"数据文件为空，无表头与有效数据: {path.name}")

    raw_headers = [h.strip() for h in grid[0]]
    data_rows = grid[1:]

    # 合理性校验：乱码/控制字符列名或单列内残留分隔符
    for h in raw_headers:
        if CONTROL_CHAR_RE.search(h):
            raise ValueError(f"表头包含非法控制字符或乱码（{h!r}），疑似编码或文件格式错误")
    if len(raw_headers) == 1:
        only_header = raw_headers[0]
        sample_cells = [only_header] + [r[0] for r in data_rows[:5] if r]
        if any(any(sep in c for sep in (";", "\t", ",", "|")) for c in sample_cells):
            raise ValueError(
                f"解析结果异常：仅识别出 1 列（{only_header!r}），但表头或数据中含未切分的分隔符，请检查分隔符或文件格式"
            )

    if not data_rows:
        raise ValueError(f"数据文件仅包含表头，无有效数据行: {path.name}")

    # 重复表头自动去重并警告（#4）
    headers: list[str] = []
    used_names: set[str] = set()
    dup_names: list[str] = []
    seen_raw: Counter[str] = Counter()
    for idx, h in enumerate(raw_headers):
        base = h if h else f"未命名列_{idx + 1}"
        seen_raw[base] += 1
        if base not in used_names:
            final_name = base
        else:
            if base not in dup_names:
                dup_names.append(base)
            suffix_num = seen_raw[base]
            final_name = f"{base}_{suffix_num}"
            while final_name in used_names:
                suffix_num += 1
                final_name = f"{base}_{suffix_num}"
        used_names.add(final_name)
        headers.append(final_name)

    if dup_names:
        parse_warnings.append(
            f"检测到重复表头 {dup_names}，已自动加数字后缀区分（如 {dup_names[0]}_2）避免数据被覆盖，请核对原始问卷列名"
        )

    rows: list[dict[str, str]] = []
    for r in data_rows:
        padded = r + [""] * (len(headers) - len(r))
        cleaned = {headers[i]: padded[i].strip() for i in range(len(headers))}
        if any(cleaned.values()):
            rows.append(cleaned)

    if not rows:
        raise ValueError(f"数据文件仅包含表头或空行，无有效数据: {path.name}")
    return headers, rows, used_enc, parse_warnings, sheet_name


def _try_float(val: str) -> float | None:
    s = val.replace(",", "").rstrip("%").strip()
    try:
        x = float(s)
        return x if math.isfinite(x) else None
    except ValueError:
        return None


def _parse_duration_seconds(val: str) -> float | None:
    s = val.strip()
    if not s or s.lower() in MISSING_TOKENS:
        return None
    # HH:MM:SS 或 MM:SS
    m_hms = re.fullmatch(r"(\d+):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?", s)
    if m_hms:
        a, b, c = int(m_hms.group(1)), int(m_hms.group(2)), m_hms.group(3)
        return a * 3600 + b * 60 + float(c) if c is not None else a * 60 + b
    # 中文/英文单位组合，如 1分20秒 / 12秒 / 80s / 2m10s
    m_cn = re.fullmatch(
        r"(?:(\d+(?:\.\d+)?)\s*(?:小时|时|h))?\s*(?:(\d+(?:\.\d+)?)\s*(?:分钟|分|m|min))?\s*(?:(\d+(?:\.\d+)?)\s*(?:秒钟|秒|s|sec))?",
        s,
        re.IGNORECASE,
    )
    if m_cn and any(m_cn.groups()):
        h = float(m_cn.group(1) or 0)
        m = float(m_cn.group(2) or 0)
        sec = float(m_cn.group(3) or 0)
        return h * 3600 + m * 60 + sec
    return _try_float(s)


def _match_text_likert(non_missing: list[str]) -> tuple[dict[str, int], list[int]] | None:
    if len(non_missing) < 3:
        return None
    best_scale: dict[str, int] | None = None
    best_hits = 0
    for scale in TEXT_LIKERT_SCALES:
        hits = 0
        for v in non_missing:
            norm = LIKERT_PREFIX_RE.sub("", v.strip()).strip().lower()
            if norm in scale:
                hits += 1
        if hits > best_hits:
            best_hits = hits
            best_scale = scale
    if not best_scale or best_hits / len(non_missing) < 0.8:
        return None

    used_map: dict[str, int] = {}
    encoded: list[int] = []
    for v in non_missing:
        norm = LIKERT_PREFIX_RE.sub("", v.strip()).strip().lower()
        if norm in best_scale:
            score = best_scale[norm]
            used_map[v.strip()] = score
            encoded.append(score)
    return used_map, encoded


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


def _betacf(a: float, b: float, x: float) -> float:
    max_iter = 200
    eps = 3.0e-12
    fpmin = 1.0e-300
    qab = a + b
    qap = a + 1.0
    qam = a - 1.0
    c = 1.0
    d = 1.0 - qab * x / qap
    if abs(d) < fpmin:
        d = fpmin
    d = 1.0 / d
    h = d
    for m in range(1, max_iter + 1):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < eps:
            break
    return h


def _reg_incomplete_beta(a: float, b: float, x: float) -> float:
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    bt = math.exp(
        math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b) + a * math.log(x) + b * math.log(1.0 - x)
    )
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1.0 - x) / b


def _pearson_with_p(xs: list[float], ys: list[float]) -> tuple[float | None, float | None]:
    n = len(xs)
    if n < 3 or n != len(ys):
        return None, None
    mx = statistics.fmean(xs)
    my = statistics.fmean(ys)
    num = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    dx = math.sqrt(sum((x - mx) ** 2 for x in xs))
    dy = math.sqrt(sum((y - my) ** 2 for y in ys))
    if dx == 0 or dy == 0:
        return None, None
    r_exact = max(-1.0, min(1.0, num / (dx * dy)))
    p_val: float | None = None
    if n >= 4:
        df = n - 2
        if abs(r_exact) >= 1.0 - 1e-12:
            p_val = 0.0
        else:
            t2 = (r_exact * r_exact * df) / (1.0 - r_exact * r_exact)
            x = df / (df + t2)
            p_val = round(max(0.0, min(1.0, _reg_incomplete_beta(df / 2.0, 0.5, x))), 6)
    return round(r_exact, 3), p_val


def _classify_metadata_role(col: str, non_missing: list[str]) -> str | None:
    if META_IP_PRIVACY_RE.match(col):
        return "ip_privacy"
    if non_missing and sum(1 for v in non_missing if IPV4_VALUE_RE.match(v)) / len(non_missing) >= 0.5:
        return "ip_privacy"
    if META_SUBMIT_TIME_RE.match(col):
        return "submit_time"
    if META_DURATION_RE.match(col):
        return "duration"
    if META_SOURCE_RE.match(col):
        return "source"
    return None


def _basic_stats(s_nums: list[float]) -> dict[str, Any]:
    mean = statistics.fmean(s_nums)
    stdev = statistics.stdev(s_nums) if len(s_nums) >= 2 else 0.0
    med = statistics.median(s_nums)
    q1 = _percentile(s_nums, 0.25)
    q3 = _percentile(s_nums, 0.75)
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    outliers = sum(1 for x in s_nums if x < lo or x > hi)
    skew = _skewness(s_nums, mean, stdev)
    return {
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


def _alpha_grade(alpha: float) -> str:
    if alpha >= 0.90:
        return "极佳（注意核查题项是否存在冗余）"
    if alpha >= 0.80:
        return "良好"
    if alpha >= 0.70:
        return "可接受"
    if alpha >= 0.60:
        return "偏低（建议结合 CITC 精简低相关题项）"
    return "不足（建议检查反向计分题或量表结构）"


def _compute_cronbach_alpha(matrix: list[list[float]]) -> float | None:
    """按成列完整样本计算 Cronbach's α（与 SPSS 口径一致）。matrix: N 行 × K 列。"""
    n = len(matrix)
    if n < 3 or not matrix[0]:
        return None
    k = len(matrix[0])
    if k < 2:
        return None
    col_vars = [statistics.variance(row[j] for row in matrix) for j in range(k)]
    totals = [sum(row) for row in matrix]
    total_var = statistics.variance(totals)
    if total_var <= 1e-12:
        return None
    alpha = (k / (k - 1)) * (1.0 - sum(col_vars) / total_var)
    return round(alpha, 4)


REVERSE_SUFFIX_RE = re.compile(r"^(.+?)\s*[（(]\s*[Rr]\s*[)）]$")
SCALE_RANGE_RE = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(?:[-~～,，:]|\.\.)\s*(-?\d+(?:\.\d+)?)\s*$")


def _parse_scale_range(spec: str | None) -> tuple[float, float] | None:
    if spec is None:
        return None
    m = SCALE_RANGE_RE.match(spec)
    if not m:
        raise ValueError(
            f"--scale-range 格式无效: {spec!r}。正确用法示例: --scale-range 1-5 或 --scale-range 1-7"
        )
    lo, hi = float(m.group(1)), float(m.group(2))
    if not (math.isfinite(lo) and math.isfinite(hi) and lo < hi):
        raise ValueError(
            f"--scale-range 范围无效（下限必须小于上限）: {spec!r}。正确用法示例: --scale-range 1-5"
        )
    return (lo, hi)


def _infer_scale_range(
    item_specs: list[tuple[str, bool]],
    rows: list[dict[str, str]],
    likert_extractors: dict[str, dict[str, int] | None],
    explicit_range: tuple[float, float] | None,
) -> tuple[float, float, str]:
    if explicit_range is not None:
        return explicit_range[0], explicit_range[1], "explicit"

    # 若反向题项本身属于文本量表，其编码已固定为 1..5
    if any(is_rev and likert_extractors.get(col) is not None for col, is_rev in item_specs):
        return 1.0, 5.0, "text_likert_1_5"

    obs: list[float] = []
    for col, _ in item_specs:
        mp = likert_extractors.get(col)
        for r in rows:
            raw_v = r.get(col, "").strip()
            if raw_v.lower() in MISSING_TOKENS:
                continue
            if mp is not None:
                if raw_v in mp:
                    obs.append(float(mp[raw_v]))
            else:
                fv = _try_float(raw_v)
                if fv is not None:
                    obs.append(fv)

    if not obs:
        return 1.0, 5.0, "inferred_likert_5"

    obs_min, obs_max = min(obs), max(obs)
    all_int = all(abs(x - round(x)) < 1e-9 for x in obs)
    if all_int and obs_min >= 1.0 and obs_max <= 5.0:
        return 1.0, 5.0, "inferred_likert_5"
    if all_int and obs_min >= 1.0 and obs_max <= 7.0:
        return 1.0, 7.0, "inferred_likert_7"
    if all_int and obs_min >= 0.0 and obs_max <= 4.0:
        return 0.0, 4.0, "inferred_scale_0_4"
    return obs_min, obs_max, "observed_minmax"


def _analyze_scale_reliability(
    scale_name: str,
    item_specs: list[tuple[str, bool]],
    rows: list[dict[str, str]],
    likert_extractors: dict[str, dict[str, int] | None],
    explicit_range: tuple[float, float] | None = None,
) -> tuple[dict[str, Any], list[float | None]]:
    """计算单维度 Cronbach's α、各题 CITC、删题后 α 及逐行维度均分（支持反向计分自动反转）。"""
    item_cols = [col for col, _ in item_specs]
    reversed_items = [col for col, is_rev in item_specs if is_rev]
    has_reversed = bool(reversed_items)
    rng_min, rng_max, rng_source = (
        _infer_scale_range(item_specs, rows, likert_extractors, explicit_range)
        if has_reversed
        else (None, None, "none")
    )

    row_means: list[float | None] = []
    complete_matrix: list[list[float]] = []

    for r in rows:
        vals: list[float] = []
        complete = True
        for col, is_rev in item_specs:
            raw_v = r.get(col, "").strip()
            if raw_v.lower() in MISSING_TOKENS:
                complete = False
                break
            mp = likert_extractors.get(col)
            if mp is not None:
                if raw_v not in mp:
                    complete = False
                    break
                val = float(mp[raw_v])
            else:
                fv = _try_float(raw_v)
                if fv is None:
                    complete = False
                    break
                val = fv
            if is_rev and rng_min is not None and rng_max is not None:
                val = (rng_min + rng_max) - val
            vals.append(val)
        if complete and len(vals) == len(item_specs):
            complete_matrix.append(vals)
            row_means.append(statistics.fmean(vals))
        else:
            row_means.append(None)

    alpha = _compute_cronbach_alpha(complete_matrix)
    items_detail: list[dict[str, Any]] = []
    scale_warnings: list[str] = []

    if has_reversed and rng_source == "observed_minmax":
        scale_warnings.append(
            f"维度 `{scale_name}` 反向题 {reversed_items} 按观测极值 [{rng_min:g}, {rng_max:g}] 自动反转，建议用 `--scale-range MIN-MAX` 显式指定理论量表上下限"
        )

    if complete_matrix and len(item_specs) >= 2:
        for idx, (col, is_rev) in enumerate(item_specs):
            xs = [row[idx] for row in complete_matrix]
            rest_sum = [sum(row) - row[idx] for row in complete_matrix]
            citc, _ = _pearson_with_p(xs, rest_sum)
            alpha_del: float | None = None
            if len(item_specs) >= 3:
                sub_mat = [row[:idx] + row[idx + 1 :] for row in complete_matrix]
                alpha_del = _compute_cronbach_alpha(sub_mat)
            items_detail.append({"item": col, "reversed": is_rev, "citc": citc, "alpha_if_deleted": alpha_del})
            if citc is not None and citc < 0.3:
                hint = (
                    f"（负相关，高度疑似反向计分题未转码，可在 --scale 中写作 -{col} 或 {col}(R) 自动反转）"
                    if (citc < 0 and not is_rev)
                    else ("（已反转但仍负相关，请核对题项方向或量表上下限）" if citc < 0 else "（低于 0.3 常用门槛）")
                )
                del_txt = f"，删除后 α={alpha_del}" if alpha_del is not None else ""
                scale_warnings.append(f"维度 `{scale_name}` 题项 `{col}` 的 CITC={citc}{hint}{del_txt}")

    valid_means = sorted(x for x in row_means if x is not None)
    comp_stats = _basic_stats(valid_means) if valid_means else None
    if alpha is not None and alpha < 0.7:
        scale_warnings.append(f"维度 `{scale_name}` 的 Cronbach's α={alpha}（{_alpha_grade(alpha)}）")

    out: dict[str, Any] = {
        "name": scale_name,
        "items": item_cols,
        "reversed_items": reversed_items,
        "scale_range_used": [rng_min, rng_max] if has_reversed else None,
        "scale_range_source": rng_source,
        "n_items": len(item_cols),
        "n_complete": len(complete_matrix),
        "n_total": len(rows),
        "sample_basis": f"listwise_complete ({len(complete_matrix)}/{len(rows)})",
        "cronbach_alpha": alpha,
        "grade": _alpha_grade(alpha) if alpha is not None else "无法计算（零方差或有效样本不足）",
        "composite_stats": comp_stats,
        "items_detail": items_detail,
        "warnings": scale_warnings,
    }
    return out, row_means


def _parse_scale_specs(
    scale_specs: list[str] | None,
    headers: list[str],
) -> list[tuple[str, list[tuple[str, bool]]]]:
    header_set = set(headers)
    parsed: list[tuple[str, list[tuple[str, bool]]]] = []
    for raw in scale_specs or []:
        spec = raw.strip()
        if not spec:
            continue
        if "=" not in spec:
            raise ValueError(
                f"--scale 格式无效: {spec!r}。正确用法示例: --scale \"服务质量=Q1,Q2,-Q3\" 或 \"服务质量=Q1,Q2,Q3(R)\""
            )
        name, cols_str = spec.split("=", 1)
        name = name.strip()
        tokens = [c.strip() for c in re.split(r"[,，]", cols_str) if c.strip()]
        if not name or len(tokens) < 2:
            raise ValueError(
                f"--scale 维度 `{name or '?'}` 至少需要 2 个题项列（当前: {tokens}）。示例: --scale \"服务质量=Q1,Q2,-Q3\""
            )
        resolved: list[tuple[str, bool]] = []
        missing: list[str] = []
        for tok in tokens:
            if tok in header_set:
                resolved.append((tok, False))
                continue
            if tok.startswith("-") and tok[1:].strip() in header_set:
                resolved.append((tok[1:].strip(), True))
                continue
            m_rev = REVERSE_SUFFIX_RE.match(tok)
            if m_rev and m_rev.group(1).strip() in header_set:
                resolved.append((m_rev.group(1).strip(), True))
                continue
            missing.append(tok)
        if missing:
            raise ValueError(f"--scale 维度 `{name}` 包含不存在的列: {missing}；可用列名: {headers}")
        parsed.append((name, resolved))
    return parsed


def profile_csv(
    path: Path,
    group_cols: list[str] | None = None,
    scale_specs: list[str] | None = None,
    sheet: str | None = None,
    scale_range: str | None = None,
    export_dims_path: Path | None = None,
) -> dict[str, Any]:
    headers, rows, enc, parse_warnings, sheet_name = _read_table(path, sheet=sheet)

    # --group / --scale / --scale-range / --export-dims 严格校验（#20 + Issue #2 #6 + Issue #4 #2）
    requested_groups = [g.strip() for g in (group_cols or []) if g.strip()]
    missing_groups = [g for g in requested_groups if g not in headers]
    if missing_groups:
        raise ValueError(f"指定的分组列不存在: {missing_groups}；可用列名: {headers}")
    parsed_scales = _parse_scale_specs(scale_specs, headers)
    if export_dims_path is not None and not parsed_scales:
        raise ValueError("使用 --export-dims 导出维度分时必须同时指定至少一个 --scale 维度定义，例如: --scale \"维度A=Q1,Q2,-Q3\"")
    explicit_scale_range = _parse_scale_range(scale_range)

    n_rows = len(rows)
    columns_info: list[dict[str, Any]] = []
    numeric_cols: list[str] = []
    likert_cols: list[str] = []
    categorical_cols: list[str] = []
    date_cols: list[str] = []
    metadata_cols: list[str] = []
    constant_cols: list[str] = []
    duration_cols: list[str] = []
    likert_row_extractors: dict[str, dict[str, int] | None] = {}
    warnings: list[str] = list(parse_warnings)
    recommendations: list[str] = []

    for col in headers:
        raw_vals = [r.get(col, "") for r in rows]
        non_missing = [v for v in raw_vals if v.lower() not in MISSING_TOKENS]
        n_valid = len(non_missing)
        missing_rate = round((n_rows - n_valid) / n_rows, 4) if n_rows else 0.0
        n_unique = len(set(non_missing))

        nums = [x for x in (_try_float(v) for v in non_missing) if x is not None]
        is_numeric = n_valid > 0 and (len(nums) / n_valid) >= 0.9
        is_date = (not is_numeric) and n_valid > 0 and (
            sum(1 for v in non_missing if DATE_LIKE_RE.match(v)) / n_valid >= 0.8
        )

        meta_role = _classify_metadata_role(col, non_missing)
        is_id_like = (
            ID_COL_NAME_RE.match(col) is not None
            or (
                is_numeric
                and n_valid >= 5
                and n_unique == n_valid
                and all(abs(x - round(x)) < 1e-9 for x in nums)
                and re.search(r"(?:^id$|_id$|编号|序号|code)", col, re.IGNORECASE) is not None
            )
        )

        text_likert = None if (is_numeric or is_date or meta_role or is_id_like) else _match_text_likert(non_missing)
        is_numeric_likert = (
            is_numeric
            and not is_id_like
            and not meta_role
            and n_valid >= 3
            and NON_LIKERT_NAME_RE.search(col) is None
            and all(abs(x - round(x)) < 1e-9 for x in nums)
            and min(nums) >= 1
            and max(nums) <= 7
            and n_unique <= 7
        )

        info: dict[str, Any] = {
            "name": col,
            "type": "empty",
            "n_valid": n_valid,
            "missing_count": n_rows - n_valid,
            "missing_rate": missing_rate,
            "n_unique": n_unique,
            "is_constant": False,
        }

        if n_valid == 0:
            col_type = "empty"
            warnings.append(f"列 `{col}` 全部为缺失值（n_valid=0），无有效数据")
        elif meta_role is not None:
            col_type = "metadata"
            info["meta_role"] = meta_role
            metadata_cols.append(col)
            if meta_role == "duration":
                duration_cols.append(col)
            elif meta_role == "ip_privacy":
                warnings.append(
                    f"【隐私安全提醒】列 `{col}` 包含 IP/个人隐私信息，已自动排除出分析；严禁写入论文或公开附录，请先脱敏删除"
                )
        elif is_id_like:
            col_type = "id_like"
            metadata_cols.append(col)
        elif is_numeric_likert:
            col_type = "likert"
            likert_cols.append(col)
            likert_row_extractors[col] = None
            s_nums = sorted(nums)
            st = _basic_stats(s_nums)
            st["outliers_iqr"] = 0  # 量表端点不视为离群点
            info["stats"] = st
            cnts = Counter(int(round(x)) for x in nums)
            info["distribution"] = [
                {"value": k, "count": cnts[k], "pct": round(cnts[k] / n_valid * 100, 1)}
                for k in sorted(cnts)
            ]
        elif text_likert is not None:
            col_type = "likert_text"
            likert_cols.append(col)
            used_map, encoded = text_likert
            likert_row_extractors[col] = used_map
            s_enc = sorted(float(x) for x in encoded)
            st = _basic_stats(s_enc)
            st["outliers_iqr"] = 0
            info["encoding_map"] = used_map
            info["encoded_stats"] = st
            cnts = Counter(v.strip() for v in non_missing if v.strip() in used_map)
            info["distribution"] = [
                {"label": k, "score": used_map[k], "count": cnts[k], "pct": round(cnts[k] / len(encoded) * 100, 1)}
                for k in sorted(cnts, key=lambda x: used_map[x])
            ]
        elif is_numeric:
            col_type = "numeric"
            numeric_cols.append(col)
            s_nums = sorted(nums)
            st = _basic_stats(s_nums)
            info["stats"] = st
            if n_unique > 1:
                if abs(st["skewness"]) >= 1.5:
                    warnings.append(f"列 `{col}` 明显偏态（skew={st['skewness']}），建议使用中位数+IQR 或箱线图/对数坐标，勿仅汇报均值")
                if st["outliers_iqr"] > 0:
                    warnings.append(f"列 `{col}` 存在 {st['outliers_iqr']} 个 IQR 离群点，画图时须叠加原始散点展示真实分布")
        elif is_date:
            col_type = "date_like"
            date_cols.append(col)
        elif n_unique <= max(15, int(n_valid * 0.4)):
            col_type = "categorical"
            categorical_cols.append(col)
            top_counts = Counter(non_missing).most_common(6)
            info["top_values"] = [{"value": k, "count": v} for k, v in top_counts]
            if n_unique > 8:
                warnings.append(f"分类列 `{col}` 含 {n_unique} 个类别（>8），建议使用水平条形图或分面图，禁止饼图与超过 8 种颜色")
        else:
            col_type = "text"

        info["type"] = col_type

        # 非元数据常量列零方差检测（#13）
        if col_type not in {"metadata", "id_like", "empty"} and n_valid >= 2 and n_unique == 1:
            info["is_constant"] = True
            constant_cols.append(col)
            sample_val = non_missing[0]
            warnings.append(
                f"列 `{col}` 为常量列（所有有效值均为 {sample_val!r}，零方差），不纳入差异检验或相关性/热力图分析（如为注意力检测题请单独剥离）"
            )

        if col_type not in {"metadata", "id_like", "empty"} and missing_rate >= 0.1:
            warnings.append(f"列 `{col}` 缺失率达 {missing_rate*100:.1f}%，须在方法章节交代缺失值处理口径")

        columns_info.append(info)

    # 全部分析/数据列均无有效数据时拦截报错（仅个别列全缺失时警告保留，#5）
    analysis_col_infos = [c for c in columns_info if c["type"] not in {"metadata", "id_like"}]
    if not analysis_col_infos or all(c["n_valid"] == 0 for c in analysis_col_infos):
        raise ValueError("所有分析/数据列均为缺失值，无任何有效数据可供剖析")

    if metadata_cols:
        warnings.append(f"已自动识别并从分析/选图中排除元数据或 ID 列: {metadata_cols}")

    # 问卷质量检测（#18）：秒填时长异常、直线作答、重复答卷
    analysis_cols = [c["name"] for c in columns_info if c["type"] not in {"metadata", "id_like", "empty"}]
    quality_checks: dict[str, Any] = {}

    if duration_cols:
        dcol = duration_cols[0]
        secs = [s for s in (_parse_duration_seconds(r.get(dcol, "")) for r in rows) if s is not None]
        if secs:
            threshold = max(15.0, min(60.0, len(analysis_cols) * 3.0))
            short_cnt = sum(1 for s in secs if s < threshold)
            short_pct = round(short_cnt / len(secs) * 100, 1)
            quality_checks["short_duration"] = {
                "column": dcol,
                "threshold_sec": threshold,
                "count": short_cnt,
                "total": len(secs),
                "pct": short_pct,
                "min_sec": round(min(secs), 1),
            }
            if short_cnt > 0:
                warnings.append(
                    f"【问卷质量警告】列 `{dcol}` 检测到 {short_cnt}/{len(secs)} 份（{short_pct}%）答题时长过短（<{threshold:.0f}秒，最短 {min(secs):.0f}秒），疑似秒填无效问卷"
                )

    if len(likert_cols) >= 3:
        sl_cnt = 0
        eligible = 0
        for r in rows:
            vals: list[int] = []
            for lcol in likert_cols:
                raw_v = r.get(lcol, "").strip()
                if raw_v.lower() in MISSING_TOKENS:
                    continue
                mp = likert_row_extractors[lcol]
                if mp is None:
                    fv = _try_float(raw_v)
                    if fv is not None:
                        vals.append(int(round(fv)))
                else:
                    if raw_v in mp:
                        vals.append(mp[raw_v])
            if len(vals) >= 3:
                eligible += 1
                if len(set(vals)) == 1:
                    sl_cnt += 1
        sl_pct = round(sl_cnt / eligible * 100, 1) if eligible else 0.0
        quality_checks["straight_lining"] = {
            "likert_cols_checked": len(likert_cols),
            "count": sl_cnt,
            "total": eligible,
            "pct": sl_pct,
        }
        if sl_cnt > 0:
            warnings.append(
                f"【问卷质量警告】检测到 {sl_cnt}/{eligible} 份（{sl_pct}%）答卷存在直线作答（量表题行内方差为 0），建议筛查剔除"
            )

    if len(analysis_cols) >= 3 and n_rows >= 2:
        sig_counts = Counter(tuple(r.get(c, "") for c in analysis_cols) for r in rows)
        dup_extra = sum(cnt - 1 for cnt in sig_counts.values() if cnt > 1)
        dup_involved = sum(cnt for cnt in sig_counts.values() if cnt > 1)
        dup_pct = round(dup_extra / n_rows * 100, 1)
        quality_checks["duplicate_rows"] = {
            "extra_duplicate_count": dup_extra,
            "involved_rows_count": dup_involved,
            "total": n_rows,
            "pct": dup_pct,
        }
        if dup_extra > 0:
            warnings.append(
                f"【问卷质量警告】检测到 {dup_extra} 份多余重复答卷（共涉及 {dup_involved}/{n_rows} 行，重复率 {dup_pct}%，分析列内容完全一致），建议核查去重"
            )

    # 分组样本量统计与小样本拦截（元数据不参与自动分组）
    group_summary: dict[str, dict[str, int]] = {}
    target_groups = list(requested_groups)
    if not target_groups:
        non_const_cats = [c for c in categorical_cols if c not in constant_cols]
        if non_const_cats:
            target_groups = non_const_cats[:1]

    for gcol in target_groups:
        if gcol in metadata_cols:
            warnings.append(f"注意：手动指定的分组列 `{gcol}` 属于元数据列，请确认是否具有研究分组意义")
        counts = Counter(r.get(gcol, "") for r in rows if r.get(gcol, "").lower() not in MISSING_TOKENS)
        group_summary[gcol] = dict(counts.most_common(12))
        if counts:
            min_n = min(counts.values())
            if min_n < 10:
                warnings.append(
                    f"分组列 `{gcol}` 存在小样本组（最小 n={min_n} < 10）：【主动拦截】严禁仅画均值柱状图，应改用散点抖动图（Strip/Swarm）+ 中位数/均值线"
                )

    # 数值列两两相关系数与实算 p 值（严格排除常量列，#13/#18）
    active_numeric_cols = [c for c in numeric_cols if c not in constant_cols]
    active_likert_cols = [c for c in likert_cols if c not in constant_cols]
    correlations: list[dict[str, Any]] = []
    for i in range(len(active_numeric_cols)):
        for j in range(i + 1, len(active_numeric_cols)):
            c1, c2 = active_numeric_cols[i], active_numeric_cols[j]
            xs: list[float] = []
            ys: list[float] = []
            for r in rows:
                v1, v2 = _try_float(r.get(c1, "")), _try_float(r.get(c2, ""))
                if v1 is not None and v2 is not None:
                    xs.append(v1)
                    ys.append(v2)
            r_val, p_val = _pearson_with_p(xs, ys)
            if r_val is not None:
                rec_corr: dict[str, Any] = {
                    "col_a": c1,
                    "col_b": c2,
                    "n_pair": len(xs),
                    "n_total": n_rows,
                    "sample_basis": "pairwise_complete",
                    "pearson_r": r_val,
                }
                if p_val is not None:
                    rec_corr["p_value"] = p_val
                correlations.append(rec_corr)

    # 问卷量表信度（Cronbach's α / CITC）与维度均分聚合
    reliability: dict[str, Any] = {}
    scale_composites: dict[str, list[float | None]] = {}
    scale_correlations: list[dict[str, Any]] = []
    exported_dims_info: dict[str, Any] | None = None

    if parsed_scales:
        scales_out: list[dict[str, Any]] = []
        for s_name, s_item_specs in parsed_scales:
            s_res, s_means = _analyze_scale_reliability(
                s_name, s_item_specs, rows, likert_row_extractors, explicit_range=explicit_scale_range
            )
            scales_out.append(s_res)
            scale_composites[s_name] = s_means
            warnings.extend(s_res["warnings"])
        reliability["scales"] = scales_out

        # 维度均分两两 Pearson 相关与双侧 p 值（成对完整样本口径）
        s_names = [s["name"] for s in scales_out]
        for i in range(len(s_names)):
            for j in range(i + 1, len(s_names)):
                n1, n2 = s_names[i], s_names[j]
                xs, ys = [], []
                for v1, v2 in zip(scale_composites[n1], scale_composites[n2]):
                    if v1 is not None and v2 is not None:
                        xs.append(v1)
                        ys.append(v2)
                r_val, p_val = _pearson_with_p(xs, ys)
                if r_val is not None:
                    item_c: dict[str, Any] = {
                        "scale_a": n1,
                        "scale_b": n2,
                        "n_pair": len(xs),
                        "n_total": n_rows,
                        "sample_basis": "pairwise_complete",
                        "pearson_r": r_val,
                    }
                    if p_val is not None:
                        item_c["p_value"] = p_val
                    scale_correlations.append(item_c)
        if scale_correlations:
            reliability["scale_correlations"] = scale_correlations
            if any(sc["n_pair"] < n_rows for sc in scale_correlations):
                warnings.append(
                    f"【样本口径提示】维度相关采用成对完整样本（pairwise complete，部分维度含缺失行 n_pair < {n_rows}）；"
                    "绘图与正文汇报须核对相同 n 口径（可用 --export-dims 导出一致维度分直接喂给 render_chart.py）。"
                )

        if export_dims_path is not None:
            id_cols = [c["name"] for c in columns_info if c["type"] == "id_like"]
            keep_cols: list[str] = []
            for col_c in id_cols + requested_groups + [c for c in categorical_cols if c not in constant_cols]:
                if col_c in headers and col_c not in keep_cols and col_c not in s_names:
                    keep_cols.append(col_c)
            out_headers = keep_cols + s_names
            export_dims_path.parent.mkdir(parents=True, exist_ok=True)
            with export_dims_path.open("w", encoding="utf-8-sig", newline="") as f_out:
                writer = csv.writer(f_out)
                writer.writerow(out_headers)
                for row_idx, r in enumerate(rows):
                    line = [r.get(kc, "") for kc in keep_cols]
                    for sn in s_names:
                        val = scale_composites[sn][row_idx]
                        line.append("" if val is None else f"{val:.4f}")
                    writer.writerow(line)
            exported_dims_info = {
                "path": str(export_dims_path),
                "rows": n_rows,
                "id_and_group_cols": keep_cols,
                "columns": s_names,
                "basis": "listwise_complete_per_scale",
                "note": "维度均分按各维度成列完整样本（已含反向计分反转）导出；可直接传入 render_chart.py bar/scatter/heatmap 保持与正文统计口径一致。",
            }
    elif len(active_likert_cols) >= 3:
        ov_specs = [(c, False) for c in active_likert_cols]
        ov_res, _ = _analyze_scale_reliability("全体量表题(自动聚合)", ov_specs, rows, likert_row_extractors)
        reliability["overall_likert"] = ov_res
        warnings.extend(ov_res["warnings"])

    # 顾问式选图建议（不推荐元数据列、常量列，p 值仅在实算时标注）
    if date_cols and active_numeric_cols:
        recommendations.append(
            f"时间趋势（{date_cols[0]} × {active_numeric_cols[0]}）：推荐【折线图 + 95% 置信区间带】（多系列 >5 时用分面 Small Multiples，禁双 Y 轴）"
        )
    if target_groups and active_numeric_cols:
        g = target_groups[0]
        if g not in metadata_cols:
            min_n = min(group_summary.get(g, {}).values()) if group_summary.get(g) else 0
            if min_n < 10:
                recommendations.append(
                    f"小样本分组对比（{g} × {active_numeric_cols[0]}，最小 n={min_n}）：推荐【散点抖动图 + 中位数/误差棒】，避免柱状图掩盖样本分布"
                )
            else:
                recommendations.append(
                    f"分组分布对比（{g} × {active_numeric_cols[0]}）：推荐【箱线图/小提琴图叠加半透明散点】或【带误差棒柱状图】"
                )
    if active_likert_cols:
        sample_likerts = ", ".join(active_likert_cols[:4])
        recommendations.append(
            f"有序 Likert 量表分布（{sample_likerts} 等 {len(active_likert_cols)} 项）：推荐【发散堆叠条形图（Diverging Stacked Bar）或分档频数百分比表】，勿画裸均值柱"
        )
    if len(active_numeric_cols) >= 2 and correlations:
        top_corr = sorted(correlations, key=lambda x: abs(x["pearson_r"]), reverse=True)[0]
        if "p_value" in top_corr:
            p_txt = "< 0.0001" if top_corr["p_value"] < 0.0001 else f"= {top_corr['p_value']:.4f}"
            stat_note = f"r={top_corr['pearson_r']}, p {p_txt}"
            label_note = "，并在图角标注已实算的 r 与 p 值"
        else:
            stat_note = f"r={top_corr['pearson_r']}"
            label_note = "，并在图角标注相关系数 r"
        recommendations.append(
            f"双连续变量关系（{top_corr['col_a']} vs {top_corr['col_b']}，{stat_note}）：推荐【散点图 + 回归拟合线 + 95% CI】{label_note}"
        )
    if len(active_numeric_cols) >= 4 and len(correlations) >= 3:
        recommendations.append(
            f"多指标相关结构（共 {len(active_numeric_cols)} 个非常量数值变量）：推荐【下三角相关性热力图（RdBu_r 发散配色，标注数值，禁用 rainbow）】"
        )
    if not recommendations:
        recommendations.append("有效分析维度较简单（或存在大量常量/缺失列），建议优先清理无效样本后采用学术标准三线表呈现，避免为画图而画图。")

    result: dict[str, Any] = {
        "file": str(path),
        "encoding": enc,
        "rows": n_rows,
        "cols": len(headers),
        "numeric_cols": numeric_cols,
        "likert_cols": likert_cols,
        "categorical_cols": categorical_cols,
        "date_cols": date_cols,
        "metadata_cols": metadata_cols,
        "constant_cols": constant_cols,
        "columns": columns_info,
        "group_counts": group_summary,
        "correlations": correlations,
        "quality_checks": quality_checks,
        "reliability": reliability,
        "warnings": warnings,
        "recommendations": recommendations,
    }
    if sheet_name:
        result["sheet"] = sheet_name
    if exported_dims_info is not None:
        result["exported_dims"] = exported_dims_info
    return result


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="零依赖科研数据剖析、问卷信度检验与防踩坑选图顾问脚本")
    parser.add_argument("file", type=Path, help="输入 CSV / TSV / XLSX 数据文件")
    parser.add_argument("--group", action="append", default=[], help="指定分组列名（可重复传入）")
    parser.add_argument("--scale", action="append", default=[], help='定义量表维度计算 Cronbach α 与均分，支持 -Q3 或 Q3(R) 标记反向计分题，如 "满意度=Q1,Q2,-Q3"')
    parser.add_argument("--scale-range", type=str, default=None, help='可选：显式指定反向题量表上下限，如 "1-5" 或 "1-7"（默认自动推断）')
    parser.add_argument("--export-dims", type=Path, default=None, help="可选：将 --scale 计算后的逐行维度均分导出为 UTF-8-BOM CSV，供 render_chart.py 直接画图")
    parser.add_argument("--sheet", type=str, default=None, help="指定 .xlsx 工作表名称或序号（默认第 1 个工作表）")
    parser.add_argument("--out", type=Path, default=None, help="完整剖析明细落盘 JSON 路径")
    parser.add_argument("--json", action="store_true", help="直接向标准输出打印 JSON")
    args = parser.parse_args(argv)

    try:
        res = profile_csv(
            args.file,
            group_cols=args.group,
            scale_specs=args.scale,
            sheet=args.sheet,
            scale_range=args.scale_range,
            export_dims_path=args.export_dims,
        )
        if args.out is not None:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")

        if args.json:
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        sheet_tag = f", sheet={res['sheet']}" if res.get("sheet") else ""
        print(f"=== 科研数据剖析摘要: {Path(res['file']).name} ({res['rows']} 行 × {res['cols']} 列, {res['encoding']}{sheet_tag}) ===")
        for c in res["columns"]:
            if c["type"] == "numeric" and "stats" in c:
                st = c["stats"]
                print(
                    f"  [数值] {c['name']:<16} n={c['n_valid']} 缺={c['missing_count']} | "
                    f"mean={st['mean']}±{st['std']} med={st['median']} (IQR={st['iqr']}) skew={st['skewness']} out={st['outliers_iqr']}"
                )
            elif c["type"] == "likert" and "stats" in c:
                st = c["stats"]
                dist = " ".join(f"{d['value']}:{d['pct']}%" for d in c.get("distribution", []))
                print(
                    f"  [量表] {c['name']:<16} n={c['n_valid']} 缺={c['missing_count']} | "
                    f"mean={st['mean']} med={st['median']} | 分布[{dist}]"
                )
            elif c["type"] == "likert_text" and "encoded_stats" in c:
                st = c["encoded_stats"]
                dist = " ".join(f"{d['score']}({d['label']}):{d['pct']}%" for d in c.get("distribution", []))
                print(
                    f"  [文本量表] {c['name']:<14} n={c['n_valid']} 缺={c['missing_count']} | "
                    f"编码均值={st['mean']} | 分布[{dist}]"
                )
            else:
                role = f"/{c['meta_role']}" if "meta_role" in c else ""
                print(f"  [{c['type']}{role:<8}] {c['name']:<16} n={c['n_valid']} 缺={c['missing_count']} 唯一值={c['n_unique']}")

        if res["group_counts"]:
            print("\n--- 分组样本量 ---")
            for g, cnts in res["group_counts"].items():
                print(f"  {g}: {cnts}")

        rel = res.get("reliability") or {}
        if rel.get("scales") or rel.get("overall_likert"):
            print("\n--- 量表信度（Cronbach's α）与维度均分 ---")
            scale_list = rel.get("scales") or [rel["overall_likert"]]
            for s in scale_list:
                a_txt = f"{s['cronbach_alpha']:.4f}" if s["cronbach_alpha"] is not None else "N/A"
                cs = s.get("composite_stats")
                m_txt = f" | 维度均分={cs['mean']}±{cs['std']}" if cs else ""
                rev_items = s.get("reversed_items") or []
                rng = s.get("scale_range_used")
                rev_txt = (
                    f", 反向反转:{','.join(rev_items)}[{rng[0]:g}-{rng[1]:g}]"
                    if (rev_items and rng)
                    else ""
                )
                print(f"  {s['name']} ({s['n_items']}题{rev_txt}, 成列完整 n={s['n_complete']}/{res['rows']}): α={a_txt} [{s['grade']}]{m_txt}")
            for sc in rel.get("scale_correlations") or []:
                p_txt = f", p={sc['p_value']}" if "p_value" in sc else ""
                print(f"  [维度相关·成对完整口径] {sc['scale_a']} × {sc['scale_b']}: r={sc['pearson_r']}{p_txt} (n={sc['n_pair']}/{res['rows']})")
        if res.get("exported_dims"):
            ed = res["exported_dims"]
            print(f"\n--- 已导出维度均分表（供 render_chart.py 直接绘图）---\n  文件: {ed['path']} | 维度列: {ed['columns']} | 口径: {ed['basis']}")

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
