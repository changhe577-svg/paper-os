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
import operator
import re
import statistics
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Any

# Zip 解压安全上限（防 .xlsx Zip Bomb）
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_SINGLE_BYTES = 50 * 1024 * 1024
MAX_ZIP_TOTAL_BYTES = 100 * 1024 * 1024
MAX_ZIP_COMPRESSION_RATIO = 100.0

DATE_LIKE_RE = re.compile(
    r"^(\d{4})[-/年](\d{1,2})(?:[-/月](\d{1,2})日?)?(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$"
)
MISSING_TOKENS = {
    "", "na", "n/a", "n.a.", "#n/a", "nan", "null", "none", "nil",
    "-", "--", "—", "——", "缺失", "无数据", "missing", "(空)", "（空）",
    "暂无", "未填", "未填写", "不适用", "未知", "无内容", "空",
}
CONTEXTUAL_MISSING_NONE_TOKEN = "无"

# 严格数字、千分位、欧式小数与货币符号解析
THOUSAND_SEP_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$")
EURO_DECIMAL_RE = re.compile(r"^[+-]?\d+,\d+$")
EURO_THOUSAND_DEC_RE = re.compile(r"^[+-]?\d{1,3}(?:\.\d{3})+,\d+$")
CURRENCY_PREFIX_RE = re.compile(r"^(¥|￥|\$|€|£|USD|CNY|RMB|HK\$|NT\$)\s*", re.IGNORECASE)
CURRENCY_SUFFIX_RE = re.compile(r"\s*(万元|亿元|元|¥|￥|\$|€|£|USD|CNY|RMB)$", re.IGNORECASE)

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
    r"手机号?|联系电话|电话号码?|电话|手机|联系方式|phone|mobile|tel|telephone|"
    r"电子?邮箱|email|e-?mail|微信号?|wechat|wx(?:id)?|qq号?|"
    r"身份证号?|id_?card|真实姓名|受访者姓名|姓名|full_?name|user_?name|name|"
    r"家庭住址|收货地址|详细地址|地址|address)$",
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
EMAIL_VALUE_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")
CN_PHONE_VALUE_RE = re.compile(r"^(?:\+?86[- ]?)?1[3-9]\d{9}$")
CN_IDCARD_VALUE_RE = re.compile(r"^\d{17}[\dXx]$")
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

# Excel 内置日期/时间格式编号（含中文 Excel 55-58）
EXCEL_DATE_NUMFMT_IDS = set(range(14, 23)) | {27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 55, 56, 57, 58}


def _validate_zip_safety(zf: zipfile.ZipFile, label: str) -> None:
    infos = zf.infolist()
    if len(infos) > MAX_ZIP_ENTRIES:
        raise ValueError(f"安全拦截：{label} 条目数异常过多 ({len(infos)} > {MAX_ZIP_ENTRIES})，疑似 Zip Bomb")
    total_size = 0
    for info in infos:
        if info.file_size > MAX_ZIP_SINGLE_BYTES:
            raise ValueError(
                f"安全拦截：{label} 中 {info.filename} 解压体积超限 "
                f"({info.file_size / (1024 * 1024):.1f} MB > {MAX_ZIP_SINGLE_BYTES // (1024 * 1024)} MB)"
            )
        total_size += info.file_size
        if total_size > MAX_ZIP_TOTAL_BYTES:
            raise ValueError(f"安全拦截：{label} 总解压体积超限，疑似 Zip Bomb")
        if info.file_size > 5 * 1024 * 1024:
            ratio = info.file_size / max(info.compress_size, 1)
            if ratio > MAX_ZIP_COMPRESSION_RATIO:
                raise ValueError(
                    f"安全拦截：{label} 中 {info.filename} 压缩比异常 ({ratio:.0f}:1)，疑似 Zip Bomb"
                )


def _safe_zip_read(zf: zipfile.ZipFile, member: str, max_bytes: int = MAX_ZIP_SINGLE_BYTES) -> bytes:
    chunks: list[bytes] = []
    total = 0
    with zf.open(member, "r") as fp:
        while True:
            buf = fp.read(65536)
            if not buf:
                break
            total += len(buf)
            if total > max_bytes:
                raise ValueError(f"安全拦截：解压 {member} 实际字节数超出上限，疑似 Zip Bomb")
            chunks.append(buf)
    return b"".join(chunks)


def _assert_safe_output_path(
    out_path: Path | None,
    input_paths: list[Path | None],
    *,
    no_clobber: bool = False,
    warn_overwrite: bool = True,
) -> None:
    if out_path is None:
        return
    out_res = out_path.resolve()
    for inp in input_paths:
        if inp is not None and inp.resolve() == out_res:
            raise ValueError(
                f"安全拦截：禁止通过 --out / --export-dims 直接覆写输入文件（{out_path}），请指定新的输出路径。"
            )
    if out_path.exists():
        if no_clobber:
            raise ValueError(f"目标输出文件已存在且已启用 --no-clobber，拒绝覆写: {out_path}")
        if warn_overwrite:
            print(f"[提示] 将覆写已存在的输出文件: {out_path}", file=sys.stderr)


def _col_ref_to_index(cell_ref: str) -> int | None:
    m = re.match(r"^([A-Za-z]+)", cell_ref.strip())
    if not m:
        return None
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _excel_serial_to_str(serial: float, *, use_1904: bool = False) -> str:
    base = dt.datetime(1904, 1, 1) if use_1904 else dt.datetime(1899, 12, 30)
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
        root = ET.fromstring(_safe_zip_read(zf, "xl/styles.xml"))
    except ET.ParseError:
        return set()
    custom_date_ids: set[int] = set()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "numFmt":
            try:
                fid = int(el.attrib.get("numFmtId", "-1"))
            except ValueError:
                continue
            code_raw = el.attrib.get("formatCode", "")
            # 去掉方括号语言/颜色标记与引号内字面量再判定日期码
            code = re.sub(r"\[[^\]]*\]", "", code_raw)
            code = re.sub(r'"[^"]*"', "", code).lower()
            if any(c in code for c in ("$", "¥", "￥", "€", "£", "%")):
                continue
            if re.search(r"(?:yy|dd|hh:mm|年.*月|月.*日|\bm{1,4}[-/年.]d{1,2}\b|\bd{1,2}[-/.]m{1,4}\b)", code):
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


def _read_xlsx_rows(path: Path, sheet: str | None = None) -> tuple[list[list[str]], str, str, list[str]]:
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"检测到损坏的 .xlsx / 压缩包文件，无法解析，请在 Excel 中另存为 UTF-8 CSV 后重试: {path.name}") from exc

    xlsx_warnings: list[str] = []
    with zf:
        _validate_zip_safety(zf, path.name)
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError(f"文件不是有效的 .xlsx 工作簿（缺少 xl/workbook.xml），请传入 CSV/TSV/XLSX 数据表: {path.name}")

        # 1. 共享字符串表
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            try:
                ss_root = ET.fromstring(_safe_zip_read(zf, "xl/sharedStrings.xml"))
            except ET.ParseError as exc:
                raise ValueError(f".xlsx 共享字符串表损坏: {path.name}") from exc
            for si in ss_root:
                if si.tag.rsplit("}", 1)[-1] != "si":
                    continue
                parts = [t.text or "" for t in si.iter() if t.tag.rsplit("}", 1)[-1] == "t"]
                shared_strings.append("".join(parts))

        # 2. 解析工作簿日期系统（1900 vs 1904）与工作表列表（含可见状态）
        sheet_entries: list[tuple[str, str, str]] = []  # (name, target, state)
        use_1904 = False
        try:
            wb_root = ET.fromstring(_safe_zip_read(zf, "xl/workbook.xml"))
            for el in wb_root.iter():
                if el.tag.rsplit("}", 1)[-1] == "workbookPr":
                    d1904 = (el.attrib.get("date1904") or "").strip().lower()
                    if d1904 in {"1", "true"}:
                        use_1904 = True
                    break
            rels_map: dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in names:
                rels_root = ET.fromstring(_safe_zip_read(zf, "xl/_rels/workbook.xml.rels"))
                for rel in rels_root:
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels_map[rid] = tgt.lstrip("/")
            for el in wb_root.iter():
                if el.tag.rsplit("}", 1)[-1] == "sheet":
                    sname = el.attrib.get("name", "")
                    sstate = (el.attrib.get("state") or "visible").strip().lower()
                    rid = ""
                    for k, v in el.attrib.items():
                        if k.endswith("}id") or k == "r:id":
                            rid = v
                            break
                    target = rels_map.get(rid, "")
                    full_target = (target if target.startswith("xl/") else f"xl/{target}") if target else ""
                    sheet_entries.append((sname or Path(full_target or "sheet").stem, full_target, sstate))
        except ET.ParseError as exc:
            raise ValueError(f".xlsx 工作簿元数据损坏: {path.name}") from exc

        sheet_name = ""
        sheet_path = ""
        if sheet_entries:
            if sheet is None:
                visible_entries = [e for e in sheet_entries if e[2] not in {"hidden", "veryhidden"}]
                if visible_entries:
                    sheet_name, sheet_path, _ = visible_entries[0]
                    if sheet_entries[0][2] in {"hidden", "veryhidden"}:
                        xlsx_warnings.append(
                            f"检测到首个工作表 `{sheet_entries[0][0]}` 为隐藏表，已自动跳过并默认剖析首个可见工作表 `{sheet_name}`（如需剖析隐藏表请显式传 --sheet）"
                        )
                else:
                    sheet_name, sheet_path, _ = sheet_entries[0]
                    xlsx_warnings.append(f"所有工作表均处于隐藏状态，已剖析首个工作表 `{sheet_name}`")
            else:
                matched = next(((n, p, st) for n, p, st in sheet_entries if n == sheet), None)
                if matched is None and sheet.isdigit():
                    idx_1 = int(sheet)
                    if 1 <= idx_1 <= len(sheet_entries):
                        matched = sheet_entries[idx_1 - 1]
                if matched is None:
                    avail = [f"{i}:{n}" + (f"({st})" if st != "visible" else "") for i, (n, _, st) in enumerate(sheet_entries, 1)]
                    raise ValueError(f".xlsx 工作表 {sheet!r} 不存在；可用工作表: {avail}")
                sheet_name, sheet_path, _ = matched

            # P0-4: 若目标工作表 XML 缺失，严禁 fallback 拿其他工作表冒充
            if not sheet_path or sheet_path not in names:
                raise ValueError(
                    f".xlsx 工作表 `{sheet_name}` 对应的 XML（{sheet_path or '未映射'}）在压缩包中缺失，"
                    "拒绝静默回退到其他工作表冒充；请修复工作簿或重新导出 CSV。"
                )
        else:
            candidates = sorted(n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
            if not candidates:
                raise ValueError(f".xlsx 未包含任何可读工作表: {path.name}")
            sheet_path = candidates[0]
            sheet_name = Path(sheet_path).stem

        date_styles = _extract_xlsx_date_style_indices(zf)
        try:
            ws_root = ET.fromstring(_safe_zip_read(zf, sheet_path))
        except ET.ParseError as exc:
            raise ValueError(f".xlsx 工作表 XML 损坏: {path.name}") from exc

        # 检测合并单元格（P1）
        merged_refs: list[str] = []
        for el in ws_root.iter():
            if el.tag.rsplit("}", 1)[-1] == "mergeCell":
                mref = el.attrib.get("ref", "")
                if mref:
                    merged_refs.append(mref)
        if merged_refs:
            sample_m = ", ".join(merged_refs[:5])
            xlsx_warnings.append(
                f"检测到工作表 `{sheet_name}` 包含 {len(merged_refs)} 处合并单元格（如 {sample_m}），"
                "合并区域仅左上角保存原值其余为空，可能导致分组计数偏少，建议先取消合并并向下填充后再剖析"
            )

        raw_rows: list[list[str]] = []
        max_cols = 0
        formula_no_cache_count = 0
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
                f_el = next((c for c in cell if c.tag.rsplit("}", 1)[-1] == "f"), None)
                v_el = next((c for c in cell if c.tag.rsplit("}", 1)[-1] == "v"), None)
                val_text = ""
                if ctype == "s":
                    if v_el is not None and v_el.text and v_el.text.strip().isdigit():
                        s_i = int(v_el.text.strip())
                        if 0 <= s_i < len(shared_strings):
                            val_text = shared_strings[s_i]
                elif ctype == "inlineStr":
                    val_text = "".join(t.text or "" for t in cell.iter() if t.tag.rsplit("}", 1)[-1] == "t")
                elif ctype == "b":
                    val_text = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                else:
                    if v_el is not None and v_el.text is not None and v_el.text.strip() != "":
                        val_text = v_el.text.strip()
                        # P0-3: ctype 为 "" 或 "n" 均需按样式转为日期，并尊重 1904 日期系统
                        if ctype in ("", "n") and style_id.isdigit() and int(style_id) in date_styles:
                            try:
                                val_text = _excel_serial_to_str(float(val_text), use_1904=use_1904)
                            except ValueError:
                                pass
                    elif f_el is not None:
                        formula_no_cache_count += 1
                row_map[c_idx] = val_text.strip()
                if c_idx + 1 > max_cols:
                    max_cols = c_idx + 1
            if row_map:
                row_vals = [row_map.get(i, "") for i in range(max_cols)]
                if any(v != "" for v in row_vals):
                    raw_rows.append(row_vals)

        if formula_no_cache_count > 0:
            xlsx_warnings.append(
                f"检测到工作表 `{sheet_name}` 存在 {formula_no_cache_count} 个未缓存计算结果的公式单元格（<f> 无 <v>），"
                "已按空值处理；请在 Excel/WPS 中打开并重新保存一次以写入公式缓存值"
            )

        padded = [r + [""] * (max_cols - len(r)) for r in raw_rows]
        return padded, "xlsx", sheet_name, xlsx_warnings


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
    detected_delim = ","
    if raw.startswith((b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")) or suffix == ".xlsx":
        grid, used_enc, sheet_name, xlsx_warns = _read_xlsx_rows(path, sheet=sheet)
        parse_warnings.extend(xlsx_warns)
    else:
        if sheet is not None:
            parse_warnings.append(f"提示：输入为纯文本表格，已忽略 --sheet={sheet!r} 参数")
        text, used_enc = _decode_text_bytes(raw, path)
        lines = [ln for ln in text.splitlines() if ln.strip()]
        if not lines:
            raise ValueError(f"数据文件为空，无表头与有效数据: {path.name}")
        detected_delim = _detect_delimiter(lines, suffix)
        grid = [
            [cell.strip() for cell in row]
            for row in csv.reader(lines, delimiter=detected_delim)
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
    wide_rows_count = 0
    max_wide_len = len(headers)
    for r in data_rows:
        if len(r) > len(headers):
            extra_non_empty = [c for c in r[len(headers):] if c.strip()]
            if extra_non_empty:
                wide_rows_count += 1
                max_wide_len = max(max_wide_len, len(r))
        padded = r + [""] * (len(headers) - len(r))
        cleaned = {headers[i]: padded[i].strip() for i in range(len(headers))}
        if any(cleaned.values()):
            rows.append(cleaned)

    if wide_rows_count > 0:
        parse_warnings.append(
            f"检测到 {wide_rows_count} 行数据列数超出表头列数（最多 {max_wide_len} 列 vs 表头 {len(headers)} 列），"
            "超出部分未被纳入分析，请检查原文件是否存在未转义分隔符或漏写表头"
        )

    if not rows:
        raise ValueError(f"数据文件仅包含表头或空行，无有效数据: {path.name}")

    # 若为分号分隔文件且检测到欧式逗号小数（如 1,5），记录标记供 _try_float 正确解析而非放大 10 倍
    if detected_delim == ";":
        euro_hits = 0
        for r in rows[:200]:
            for v in r.values():
                s_v = CURRENCY_SUFFIX_RE.sub("", CURRENCY_PREFIX_RE.sub("", v.strip())).rstrip("%").strip()
                if (EURO_DECIMAL_RE.fullmatch(s_v) and not THOUSAND_SEP_RE.fullmatch(s_v)) or EURO_THOUSAND_DEC_RE.fullmatch(s_v):
                    euro_hits += 1
                    break
        if euro_hits > 0:
            parse_warnings.append(
                "检测到分号分隔文件含欧式逗号小数（如 1,5），已按小数点正确解析（不再无条件删逗号放大 10 倍）"
            )
    return headers, rows, used_enc, parse_warnings, sheet_name


def _parse_numeric_detail(val: str, *, allow_euro_decimal: bool = False) -> tuple[float | None, str | None, bool]:
    """解析数值字符串，返回 (float_val, currency_unit, is_percent)；严禁无条件删除逗号导致欧式小数放大 10 倍。"""
    s = val.strip()
    if not s:
        return None, None, False
    is_percent = False
    if s.endswith("%"):
        is_percent = True
        s = s[:-1].strip()

    unit: str | None = None
    # 支持负号位于货币符号前（如 -¥120）或后（如 ¥-120）
    sign = ""
    if s.startswith(("+", "-")):
        sign = s[0]
        s = s[1:].strip()

    m_pre = CURRENCY_PREFIX_RE.match(s)
    if m_pre:
        unit = m_pre.group(1).upper()
        s = s[m_pre.end():].strip()
    m_suf = CURRENCY_SUFFIX_RE.search(s)
    if m_suf:
        if unit is None:
            unit = m_suf.group(1).upper()
        s = s[:m_suf.start()].strip()

    if not sign and s.startswith(("+", "-")):
        sign = s[0]
        s = s[1:].strip()
    s_num = sign + s

    if "," in s_num:
        if THOUSAND_SEP_RE.fullmatch(s_num):
            s_num = s_num.replace(",", "")
        elif allow_euro_decimal and EURO_THOUSAND_DEC_RE.fullmatch(s_num):
            s_num = s_num.replace(".", "").replace(",", ".")
        elif allow_euro_decimal and EURO_DECIMAL_RE.fullmatch(s_num):
            s_num = s_num.replace(",", ".")
        else:
            # 非千分位且非欧式小数上下文，绝不无条件删逗号把 1,5 变成 15
            return None, unit, is_percent

    try:
        x = float(s_num)
        return (x, unit, is_percent) if math.isfinite(x) else (None, unit, is_percent)
    except ValueError:
        return None, unit, is_percent


def _try_float(val: str, *, allow_euro_decimal: bool = False) -> float | None:
    x, _, _ = _parse_numeric_detail(val, allow_euro_decimal=allow_euro_decimal)
    return x


def _is_valid_date_str(val: str) -> bool:
    """真正校验日历日期合法性，避免 2025-13-45 或 2025-02-30 误判为 date_like。"""
    m = DATE_LIKE_RE.match(val.strip())
    if not m:
        return False
    year = int(m.group(1))
    month = int(m.group(2))
    day = int(m.group(3)) if m.group(3) is not None else 1
    if not (1900 <= year <= 2150):
        return False
    try:
        dt.date(year, month, day)
    except ValueError:
        return False
    if m.group(4) is not None:
        hh = int(m.group(4))
        mm = int(m.group(5))
        ss = int(m.group(6)) if m.group(6) is not None else 0
        if not (0 <= hh <= 23 and 0 <= mm <= 59 and 0 <= ss <= 59):
            return False
    return True


def _is_missing_for_col(val: str, *, treat_wu_as_missing: bool) -> bool:
    low = val.strip().lower()
    if low in MISSING_TOKENS:
        return True
    if treat_wu_as_missing and low == CONTEXTUAL_MISSING_NONE_TOKEN:
        return True
    return False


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


def _safe_mean(vals: list[float]) -> float:
    if not vals:
        return float("nan")
    max_abs = max(abs(x) for x in vals)
    if max_abs == 0.0:
        return 0.0
    if max_abs > 1e150:
        return max_abs * (math.fsum(x / max_abs for x in vals) / len(vals))
    return statistics.fmean(vals)


def _safe_median(sorted_vals: list[float]) -> float:
    n = len(sorted_vals)
    if n == 0:
        return float("nan")
    mid = n // 2
    if n % 2 == 1:
        return sorted_vals[mid]
    a, b = sorted_vals[mid - 1], sorted_vals[mid]
    return a + (b - a) / 2.0


def _percentile(sorted_vals: list[float], p: float) -> float:
    if not sorted_vals:
        return float("nan")
    k = (len(sorted_vals) - 1) * p
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return sorted_vals[int(k)]
    return sorted_vals[f] + (sorted_vals[c] - sorted_vals[f]) * (k - f)


def _safe_stdev_and_variance(vals: list[float], mean: float) -> tuple[float, float]:
    """采用中心化缩放计算样本方差与标准差，避免 1e308 等极大值平方引发 OverflowError。"""
    n = len(vals)
    if n < 2:
        return 0.0, 0.0
    max_dev = max(abs(x - mean) for x in vals)
    if max_dev == 0.0:
        return 0.0, 0.0
    scaled_ss = math.fsum(((x - mean) / max_dev) ** 2 for x in vals)
    sd = max_dev * math.sqrt(scaled_ss / (n - 1))
    var = sd * sd if sd < 1e150 else float("inf")
    return sd, var


def _skewness(vals: list[float], mean: float, stdev: float) -> float:
    """SPSS / Excel SKEW 标准无偏调整 Fisher-Pearson 样本偏度 G1（抗 1e308 溢出）。"""
    n = len(vals)
    if n < 3 or stdev == 0.0 or not math.isfinite(stdev):
        return 0.0
    z3 = math.fsum(((x - mean) / stdev) ** 3 for x in vals)
    g1 = (n / ((n - 1) * (n - 2))) * z3
    return round(g1, 3) if math.isfinite(g1) else 0.0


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
    """计算 Pearson 相关系数 r 与双侧 p 值（C 级 map 内积加速 + 大数缩放防 1e308 溢出 + 防 1.0/0.0 误舍入）。"""
    n = len(xs)
    if n < 3 or n != len(ys):
        return None, None
    mx = _safe_mean(xs)
    my = _safe_mean(ys)
    dx_raw = [x - mx for x in xs]
    dy_raw = [y - my for y in ys]
    sx_max = max(abs(v) for v in dx_raw)
    sy_max = max(abs(v) for v in dy_raw)
    if sx_max == 0.0 or sy_max == 0.0:
        return None, None
    if sx_max > 1e100 or sx_max < 1e-100:
        inv_x = 1.0 / sx_max
        dx_raw = [v * inv_x for v in dx_raw]
    if sy_max > 1e100 or sy_max < 1e-100:
        inv_y = 1.0 / sy_max
        dy_raw = [v * inv_y for v in dy_raw]

    num = sum(map(operator.mul, dx_raw, dy_raw))
    ssx = sum(map(operator.mul, dx_raw, dx_raw))
    ssy = sum(map(operator.mul, dy_raw, dy_raw))
    denom = math.sqrt(ssx) * math.sqrt(ssy)
    if denom == 0.0 or not math.isfinite(denom):
        return None, None
    r_exact = max(-1.0, min(1.0, num / denom))

    # 避免非完全共线数据（如 0.9997）被误舍入成 1.0
    r_disp = round(r_exact, 3)
    if abs(r_disp) == 1.0 and abs(r_exact) < 1.0 - 1e-9:
        r_disp = round(r_exact, 6)
        if abs(r_disp) == 1.0:
            r_disp = math.copysign(0.999999, r_exact)

    p_val: float | None = None
    if n >= 4:
        df = n - 2
        if abs(r_exact) >= 1.0 - 1e-12:
            p_val = 0.0
        else:
            t2 = (r_exact * r_exact * df) / (1.0 - r_exact * r_exact)
            x = df / (df + t2)
            p_exact = max(0.0, min(1.0, _reg_incomplete_beta(df / 2.0, 0.5, x)))
            # 非零极小 p 值保留科学计数精度，不误舍入成精确 0.0
            if 0.0 < p_exact < 1e-6:
                p_val = float(f"{p_exact:.2e}")
            else:
                p_val = round(p_exact, 6)
    return r_disp, p_val


def _classify_metadata_role(col: str, non_missing: list[str]) -> str | None:
    if META_IP_PRIVACY_RE.match(col):
        return "ip_privacy"
    if non_missing:
        n_nm = len(non_missing)
        if sum(1 for v in non_missing if IPV4_VALUE_RE.match(v)) / n_nm >= 0.5:
            return "ip_privacy"
        if sum(1 for v in non_missing if EMAIL_VALUE_RE.match(v)) / n_nm >= 0.5:
            return "ip_privacy"
        if sum(1 for v in non_missing if CN_PHONE_VALUE_RE.match(v)) / n_nm >= 0.5:
            return "ip_privacy"
        if sum(1 for v in non_missing if CN_IDCARD_VALUE_RE.match(v)) / n_nm >= 0.5:
            return "ip_privacy"
    if META_SUBMIT_TIME_RE.match(col):
        return "submit_time"
    if META_DURATION_RE.match(col):
        return "duration"
    if META_SOURCE_RE.match(col):
        return "source"
    return None


def _basic_stats(s_nums: list[float]) -> dict[str, Any]:
    mean = _safe_mean(s_nums)
    stdev, _ = _safe_stdev_and_variance(s_nums, mean)
    med = _safe_median(s_nums)
    q1 = _percentile(s_nums, 0.25)
    q3 = _percentile(s_nums, 0.75)
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    outliers = sum(1 for x in s_nums if x < lo or x > hi)
    skew = _skewness(s_nums, mean, stdev)
    return {
        "mean": round(mean, 4) if abs(mean) < 1e15 else mean,
        "std": round(stdev, 4) if abs(stdev) < 1e15 else stdev,
        "median": round(med, 4) if abs(med) < 1e15 else med,
        "q1": round(q1, 4) if abs(q1) < 1e15 else q1,
        "q3": round(q3, 4) if abs(q3) < 1e15 else q3,
        "iqr": round(iqr, 4) if abs(iqr) < 1e15 else iqr,
        "min": round(s_nums[0], 4) if abs(s_nums[0]) < 1e15 else s_nums[0],
        "max": round(s_nums[-1], 4) if abs(s_nums[-1]) < 1e15 else s_nums[-1],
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
    """按成列完整样本计算 Cronbach's α（与 SPSS 口径一致，抗大数溢出）。matrix: N 行 × K 列。"""
    n = len(matrix)
    if n < 3 or not matrix[0]:
        return None
    k = len(matrix[0])
    if k < 2:
        return None
    # 使用统一中心化缩放计算方差比，防极大值溢出
    col_means = [_safe_mean([row[j] for row in matrix]) for j in range(k)]
    max_dev = 0.0
    for row in matrix:
        for j in range(k):
            d = abs(row[j] - col_means[j])
            if d > max_dev:
                max_dev = d
    if max_dev == 0.0:
        return None
    inv = 1.0 / max_dev
    scaled_cols = [[(row[j] - col_means[j]) * inv for row in matrix] for j in range(k)]
    col_vars = [sum(v * v for v in col) / (n - 1) for col in scaled_cols]
    totals = [sum(scaled_cols[j][i] for j in range(k)) for i in range(n)]
    total_var = sum(t * t for t in totals) / (n - 1)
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
    *,
    allow_euro_decimal: bool = False,
) -> tuple[dict[str, Any], list[float | None]]:
    """计算单维度 Cronbach's α、各题 CITC、删题后 α 及逐行维度均分（支持反向计分自动反转与越界拦截）。"""
    item_cols = [col for col, _ in item_specs]
    reversed_items = [col for col, is_rev in item_specs if is_rev]
    has_reversed = bool(reversed_items)
    rng_min, rng_max, rng_source = (
        _infer_scale_range(item_specs, rows, likert_extractors, explicit_range)
        if (has_reversed or explicit_range is not None)
        else (None, None, "none")
    )

    # P0-6: 若显式传了 --scale-range 或推断为标准量表范围，逐列校验越界值并按缺失剔除（防 99 反转成 -29）
    enforce_bounds = explicit_range is not None or (
        has_reversed and rng_source in {"text_likert_1_5", "inferred_likert_5", "inferred_likert_7", "inferred_scale_0_4"}
    )
    out_of_range_counts: Counter[str] = Counter()
    out_of_range_samples: dict[str, list[float]] = {}
    non_numeric_item_counts: Counter[str] = Counter()
    valid_item_counts: Counter[str] = Counter()

    row_means: list[float | None] = []
    complete_matrix: list[list[float]] = []

    for r in rows:
        vals: list[float] = []
        complete = True
        for col, is_rev in item_specs:
            raw_v = r.get(col, "").strip()
            if raw_v.lower() in MISSING_TOKENS or raw_v == CONTEXTUAL_MISSING_NONE_TOKEN:
                complete = False
                continue
            mp = likert_extractors.get(col)
            if mp is not None:
                if raw_v not in mp:
                    non_numeric_item_counts[col] += 1
                    complete = False
                    continue
                val = float(mp[raw_v])
            else:
                fv = _try_float(raw_v, allow_euro_decimal=allow_euro_decimal)
                if fv is None:
                    non_numeric_item_counts[col] += 1
                    complete = False
                    continue
                val = fv
            valid_item_counts[col] += 1
            if enforce_bounds and rng_min is not None and rng_max is not None:
                if val < rng_min - 1e-9 or val > rng_max + 1e-9:
                    out_of_range_counts[col] += 1
                    samples = out_of_range_samples.setdefault(col, [])
                    if len(samples) < 3:
                        samples.append(val)
                    complete = False
                    continue
            if is_rev and rng_min is not None and rng_max is not None:
                val = (rng_min + rng_max) - val
            vals.append(val)
        if complete and len(vals) == len(item_specs):
            complete_matrix.append(vals)
            row_means.append(statistics.fmean(vals))
        else:
            row_means.append(None)

    # P1: --scale 中若有纯文本/非数值列（全部或绝大部分不可解析为数值/量表），直接报错拒绝
    for col, _ in item_specs:
        v_cnt = valid_item_counts[col]
        bad_cnt = non_numeric_item_counts[col]
        if bad_cnt > 0 and v_cnt == 0:
            raise ValueError(
                f"--scale 维度 `{scale_name}` 包含非数值/非量表文本列 `{col}`（{bad_cnt} 条文本无法转为量表分值），"
                "请先移除文本列或确认该列是否为标准 Likert 文本选项。"
            )

    alpha = _compute_cronbach_alpha(complete_matrix)
    items_detail: list[dict[str, Any]] = []
    scale_warnings: list[str] = []

    if out_of_range_counts:
        oor_parts = [
            f"{col}={cnt}个(如{out_of_range_samples[col]})"
            for col, cnt in out_of_range_counts.items()
        ]
        scale_warnings.append(
            f"【量表越界拦截】维度 `{scale_name}` 存在超出量表范围 [{rng_min:g}, {rng_max:g}] 的异常值，"
            f"已按缺失剔除不参与反转/信度/均分计算：{', '.join(oor_parts)}"
        )

    for col, bad_cnt in non_numeric_item_counts.items():
        scale_warnings.append(
            f"维度 `{scale_name}` 题项 `{col}` 含 {bad_cnt} 条无法解析为数值的非缺失文本，已在成列完整口径下剔除"
        )

    if has_reversed and rng_source == "observed_minmax":
        scale_warnings.append(
            f"维度 `{scale_name}` 反向题 {reversed_items} 按观测极值 [{rng_min:g}, {rng_max:g}] 自动反转，建议用 `--scale-range MIN-MAX` 显式指定理论量表上下限"
        )

    if complete_matrix and len(item_specs) >= 2:
        for idx, (col, is_rev) in enumerate(item_specs):
            xs = [row[idx] for row in complete_matrix]
            is_const_item = len(set(xs)) <= 1
            rest_sum = [sum(row) - row[idx] for row in complete_matrix]
            citc, _ = _pearson_with_p(xs, rest_sum)
            alpha_del: float | None = None
            if len(item_specs) >= 3:
                sub_mat = [row[:idx] + row[idx + 1 :] for row in complete_matrix]
                alpha_del = _compute_cronbach_alpha(sub_mat)
            items_detail.append(
                {
                    "item": col,
                    "reversed": is_rev,
                    "is_constant": is_const_item,
                    "citc": citc,
                    "alpha_if_deleted": alpha_del,
                }
            )
            if is_const_item:
                scale_warnings.append(
                    f"维度 `{scale_name}` 题项 `{col}` 在完整样本中为零方差常量题（所有值均为 {xs[0]:g}），无法计算有效 CITC，建议核查或剔除"
                )
            elif citc is not None and citc < 0.3:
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
        "scale_range_used": [rng_min, rng_max] if (rng_min is not None and rng_max is not None) else None,
        "scale_range_source": rng_source,
        "out_of_range_counts": dict(out_of_range_counts),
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


def _split_scale_tokens(cols_str: str) -> list[str]:
    """拆分 --scale 题项列表，支持双引号包裹（如 "A,B"）或反斜杠转义（如 A\\,B）引用含逗号列名。"""
    tokens: list[str] = []
    buf: list[str] = []
    in_quote = False
    i = 0
    n = len(cols_str)
    while i < n:
        ch = cols_str[i]
        if ch == "\\" and i + 1 < n and cols_str[i + 1] in {",", "，", '"', "\\"}:
            buf.append(cols_str[i + 1])
            i += 2
            continue
        if ch == '"':
            in_quote = not in_quote
            i += 1
            continue
        if not in_quote and ch in {",", "，"}:
            tok = "".join(buf).strip()
            if tok:
                tokens.append(tok)
            buf.clear()
            i += 1
            continue
        buf.append(ch)
        i += 1
    if in_quote:
        raise ValueError(f"--scale 题项列表中存在未闭合双引号: {cols_str!r}")
    tail = "".join(buf).strip()
    if tail:
        tokens.append(tail)
    return tokens


def _parse_scale_specs(
    scale_specs: list[str] | None,
    headers: list[str],
) -> list[tuple[str, list[tuple[str, bool]]]]:
    if not scale_specs:
        return []
    header_set = set(headers)
    parsed: list[tuple[str, list[tuple[str, bool]]]] = []
    seen_scale_names: set[str] = set()
    for raw in scale_specs:
        spec = raw.strip()
        if not spec:
            raise ValueError(
                '--scale 参数不能为空（禁止静默回退自动全量表）。正确用法示例: --scale "满意度=Q1,Q2,-Q3"'
            )
        if "=" not in spec:
            raise ValueError(
                f"--scale 格式无效: {spec!r}。正确用法示例: --scale \"服务质量=Q1,Q2,-Q3\" 或 \"服务质量=Q1,Q2,Q3(R)\""
            )
        name, cols_str = spec.split("=", 1)
        name = name.strip()
        tokens = _split_scale_tokens(cols_str)
        if not name or len(tokens) < 2:
            raise ValueError(
                f"--scale 维度 `{name or '?'}` 至少需要 2 个题项列（当前: {tokens}）。示例: --scale \"服务质量=Q1,Q2,-Q3\""
            )
        # P1: 维度重名与撞原始列名校验
        if name in seen_scale_names:
            raise ValueError(f"--scale 存在重复维度名称 `{name}`，请为每个维度指定唯一名称。")
        if name in header_set:
            raise ValueError(
                f"--scale 维度名称 `{name}` 与原始数据列名冲突（会导致导出表头重复或顶替原列），请改用区分名称（如 `{name}_维度`）。"
            )
        seen_scale_names.add(name)

        resolved: list[tuple[str, bool]] = []
        seen_items: set[str] = set()
        missing: list[str] = []
        for tok in tokens:
            col_name: str | None = None
            is_rev = False
            if tok in header_set:
                col_name, is_rev = tok, False
            elif tok.startswith("-") and tok[1:].strip() in header_set:
                col_name, is_rev = tok[1:].strip(), True
            else:
                m_rev = REVERSE_SUFFIX_RE.match(tok)
                if m_rev and m_rev.group(1).strip() in header_set:
                    col_name, is_rev = m_rev.group(1).strip(), True
            if col_name is None:
                missing.append(tok)
                continue
            # P0-5: 维度内重复题项校验（防止 D=Q1,Q1 使 α 虚高到 1.0）
            if col_name in seen_items:
                raise ValueError(
                    f"--scale 维度 `{name}` 包含重复题项列 `{col_name}`（重复题项会导致 Cronbach's α 虚高），请去重后重试。"
                )
            seen_items.add(col_name)
            resolved.append((col_name, is_rev))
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
    include_items: bool = False,
    no_clobber: bool = False,
) -> dict[str, Any]:
    if export_dims_path is not None:
        _assert_safe_output_path(export_dims_path, [path], no_clobber=no_clobber)
    headers, rows, enc, parse_warnings, sheet_name = _read_table(path, sheet=sheet)
    allow_euro_decimal = any("欧式逗号小数" in w for w in parse_warnings)

    # --group / --scale / --scale-range / --export-dims 严格校验（#20 + Issue #2 #6 + Issue #4 #2 + Issue #7）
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
    parsed_numeric_cache: dict[str, list[float | None]] = {}
    warnings: list[str] = list(parse_warnings)
    recommendations: list[str] = []

    for col in headers:
        raw_vals = [r.get(col, "") for r in rows]
        # 仅当同列不含「有」（非“有/无”二分类）时，将中文「无」视作缺失词
        has_you_value = any(v.strip() == "有" for v in raw_vals)
        treat_wu_as_missing = not has_you_value
        non_missing = [v for v in raw_vals if not _is_missing_for_col(v, treat_wu_as_missing=treat_wu_as_missing)]
        n_non_missing = len(non_missing)
        missing_rate = round((n_rows - n_non_missing) / n_rows, 4) if n_rows else 0.0
        n_unique = len(set(non_missing))

        # 优先判定隐私/元数据列，避免电话号码被当成数值算均值、避免姓名/邮箱/微信原值进入 JSON
        meta_role = _classify_metadata_role(col, non_missing)

        parsed_details = [_parse_numeric_detail(v, allow_euro_decimal=allow_euro_decimal) for v in non_missing]
        nums = [d[0] for d in parsed_details if d[0] is not None]
        invalid_numeric_samples = [v for v, d in zip(non_missing, parsed_details) if d[0] is None]
        currency_units = {d[1] for d in parsed_details if d[0] is not None and d[1] is not None}
        pct_count = sum(1 for d in parsed_details if d[0] is not None and d[2])
        plain_num_count = sum(1 for d in parsed_details if d[0] is not None and not d[2])

        is_numeric = (meta_role is None) and n_non_missing > 0 and (len(nums) / n_non_missing) >= 0.9
        is_date = (meta_role is None) and (not is_numeric) and n_non_missing > 0 and (
            sum(1 for v in non_missing if _is_valid_date_str(v)) / n_non_missing >= 0.8
        )

        is_id_like = (meta_role is None) and (
            ID_COL_NAME_RE.match(col) is not None
            or (
                is_numeric
                and len(nums) >= 5
                and n_unique == n_non_missing
                and all(abs(x - round(x)) < 1e-9 for x in nums)
                and re.search(r"(?:^id$|_id$|编号|序号|code)", col, re.IGNORECASE) is not None
            )
        )

        text_likert = None if (is_numeric or is_date or meta_role or is_id_like) else _match_text_likert(non_missing)
        is_numeric_likert = (
            is_numeric
            and not is_id_like
            and not meta_role
            and not currency_units
            and pct_count == 0
            and len(nums) >= 3
            and NON_LIKERT_NAME_RE.search(col) is None
            and all(abs(x - round(x)) < 1e-9 for x in nums)
            and min(nums) >= 1
            and max(nums) <= 7
            and len(set(int(round(x)) for x in nums)) <= 7
        )

        info: dict[str, Any] = {
            "name": col,
            "type": "empty",
            "n_valid": n_non_missing,
            "missing_count": n_rows - n_non_missing,
            "missing_rate": missing_rate,
            "n_unique": n_unique,
            "is_constant": False,
        }

        if n_non_missing == 0:
            col_type = "empty"
            warnings.append(f"列 `{col}` 全部为缺失值（n_valid=0），无有效数据")
        elif meta_role is not None:
            col_type = "metadata"
            info["meta_role"] = meta_role
            metadata_cols.append(col)
            if meta_role == "duration":
                duration_cols.append(col)
            elif meta_role == "ip_privacy":
                # 隐私列绝不在 JSON 中输出任何原值样本
                warnings.append(
                    f"【隐私安全提醒】列 `{col}` 包含个人隐私/联系方式/IP 信息，已自动隔离排除出数值统计且不输出原值；严禁写入论文或公开附录，请先脱敏删除"
                )
        elif is_id_like:
            col_type = "id_like"
            metadata_cols.append(col)
        elif is_numeric_likert:
            col_type = "likert"
            likert_cols.append(col)
            likert_row_extractors[col] = None
            info["n_valid"] = len(nums)
            if invalid_numeric_samples:
                info["n_invalid_numeric"] = len(invalid_numeric_samples)
                info["invalid_samples"] = invalid_numeric_samples[:5]
                warnings.append(
                    f"【脏值提醒】量表列 `{col}` 含 {len(invalid_numeric_samples)} 个非空但无法解析的值（如 {invalid_numeric_samples[:3]}），已剔除不计入 n_valid"
                )
            s_nums = sorted(nums)
            st = _basic_stats(s_nums)
            st["outliers_iqr"] = 0  # 量表端点不视为离群点
            info["stats"] = st
            cnts = Counter(int(round(x)) for x in nums)
            info["distribution"] = [
                {"value": k, "count": cnts[k], "pct": round(cnts[k] / len(nums) * 100, 1)}
                for k in sorted(cnts)
            ]
        elif text_likert is not None:
            col_type = "likert_text"
            likert_cols.append(col)
            used_map, encoded = text_likert
            likert_row_extractors[col] = used_map
            info["n_valid"] = len(encoded)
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
            info["n_valid"] = len(nums)
            if currency_units:
                info["currency_units"] = sorted(currency_units)
                if len(currency_units) > 1:
                    warnings.append(
                        f"【量纲混用警告】列 `{col}` 混用了多种货币/量纲单位 {sorted(currency_units)}，直接求均值可能失真，请先统一单位"
                    )
            if pct_count > 0 and plain_num_count > 0:
                info["mixed_percent_plain"] = True
                warnings.append(
                    f"【百分号混排警告】列 `{col}` 同时包含带 % 值（{pct_count} 条）与纯数值（{plain_num_count} 条），存在 100 倍口径偏差风险，请先统一为同一比例或百分数格式"
                )
            if invalid_numeric_samples:
                info["n_invalid_numeric"] = len(invalid_numeric_samples)
                info["invalid_samples"] = invalid_numeric_samples[:5]
                warnings.append(
                    f"【脏值提醒】数值列 `{col}` 含 {len(invalid_numeric_samples)} 个非空但不可解析文本（如 {invalid_numeric_samples[:3]}），已从统计中剔除（真实有效 n_valid={len(nums)}）"
                )
            # 缓存逐行数值向量用于快速计算相关矩阵（避免二次循环重复解析）
            parsed_numeric_cache[col] = [
                None if _is_missing_for_col(v, treat_wu_as_missing=treat_wu_as_missing) else _try_float(v, allow_euro_decimal=allow_euro_decimal)
                for v in raw_vals
            ]
            s_nums = sorted(nums)
            st = _basic_stats(s_nums)
            info["stats"] = st
            if len(set(nums)) > 1:
                if abs(st["skewness"]) >= 1.5:
                    warnings.append(f"列 `{col}` 明显偏态（skew={st['skewness']}），建议使用中位数+IQR 或箱线图/对数坐标，勿仅汇报均值")
                if st["outliers_iqr"] > 0:
                    warnings.append(f"列 `{col}` 存在 {st['outliers_iqr']} 个 IQR 离群点，画图时须叠加原始散点展示真实分布")
        elif is_date:
            col_type = "date_like"
            date_cols.append(col)
        elif n_unique <= max(15, int(n_non_missing * 0.4)):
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
        eff_unique = len(set(nums)) if col_type in {"numeric", "likert"} else n_unique
        if col_type not in {"metadata", "id_like", "empty"} and info["n_valid"] >= 2 and eff_unique == 1:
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

    # 分组样本量统计与小样本拦截（元数据不参与自动分组；超过 12 组显式标注截断）
    group_summary: dict[str, dict[str, int]] = {}
    group_total_unique: dict[str, int] = {}
    target_groups = list(requested_groups)
    if not target_groups:
        non_const_cats = [c for c in categorical_cols if c not in constant_cols]
        if non_const_cats:
            target_groups = non_const_cats[:1]

    for gcol in target_groups:
        if gcol in metadata_cols:
            warnings.append(f"注意：手动指定的分组列 `{gcol}` 属于元数据列，请确认是否具有研究分组意义")
        counts = Counter(r.get(gcol, "") for r in rows if r.get(gcol, "").lower() not in MISSING_TOKENS)
        group_total_unique[gcol] = len(counts)
        group_summary[gcol] = dict(counts.most_common(12))
        if len(counts) > 12:
            warnings.append(
                f"分组列 `{gcol}` 共含 {len(counts)} 个唯一组别，摘要仅展示 Top 12 组（已截断 {len(counts) - 12} 组），完整分布请查阅原始列或聚合分组"
            )
        if counts:
            min_n = min(counts.values())
            if min_n < 10:
                warnings.append(
                    f"分组列 `{gcol}` 存在小样本组（最小 n={min_n} < 10）：【主动拦截】严禁仅画均值柱状图，应改用散点抖动图（Strip/Swarm）+ 中位数/均值线"
                )

    # 数值列两两相关系数与实算 p 值（使用预解析列向量 + 快速内积，彻底消除 100k×20 二次爆炸）
    active_numeric_cols = [c for c in numeric_cols if c not in constant_cols]
    active_likert_cols = [c for c in likert_cols if c not in constant_cols]
    correlations: list[dict[str, Any]] = []
    if n_rows * len(active_numeric_cols) >= 500_000:
        warnings.append(
            f"【大样本提示】当前数据集规模较大（{n_rows} 行 × {len(active_numeric_cols)} 个数值列），已启用列向量预解析与快速内积计算相关矩阵。"
        )
    col_has_none = {c: (None in parsed_numeric_cache[c]) for c in active_numeric_cols}
    # 对无缺失数值列预计算单位中心向量 z = (x - mean) / ||x - mean||，将 K*(K-1)/2 次相关降至单次 C 级 map 内积
    unit_vecs: dict[str, list[float] | None] = {}
    for c in active_numeric_cols:
        if col_has_none[c]:
            continue
        vec: list[float] = parsed_numeric_cache[c]  # type: ignore[assignment]
        mc = _safe_mean(vec)
        centered = [x - mc for x in vec]
        smax = max(abs(v) for v in centered)
        if smax == 0.0:
            unit_vecs[c] = None
            continue
        if smax > 1e100 or smax < 1e-100:
            inv_s = 1.0 / smax
            centered = [v * inv_s for v in centered]
        norm = math.sqrt(sum(map(operator.mul, centered, centered)))
        if norm == 0.0 or not math.isfinite(norm):
            unit_vecs[c] = None
            continue
        inv_norm = 1.0 / norm
        unit_vecs[c] = [v * inv_norm for v in centered]

    def _finalize_r_p(r_exact: float, n_obs: int) -> tuple[float, float | None]:
        r_clamped = max(-1.0, min(1.0, r_exact))
        r_disp = round(r_clamped, 3)
        if abs(r_disp) == 1.0 and abs(r_clamped) < 1.0 - 1e-9:
            r_disp = round(r_clamped, 6)
            if abs(r_disp) == 1.0:
                r_disp = math.copysign(0.999999, r_clamped)
        p_val_out: float | None = None
        if n_obs >= 4:
            df = n_obs - 2
            if abs(r_clamped) >= 1.0 - 1e-12:
                p_val_out = 0.0
            else:
                t2 = (r_clamped * r_clamped * df) / (1.0 - r_clamped * r_clamped)
                x_b = df / (df + t2)
                p_exact = max(0.0, min(1.0, _reg_incomplete_beta(df / 2.0, 0.5, x_b)))
                p_val_out = float(f"{p_exact:.2e}") if (0.0 < p_exact < 1e-6) else round(p_exact, 6)
        return r_disp, p_val_out

    for i in range(len(active_numeric_cols)):
        c1 = active_numeric_cols[i]
        v1_all = parsed_numeric_cache[c1]
        has_n1 = col_has_none[c1]
        for j in range(i + 1, len(active_numeric_cols)):
            c2 = active_numeric_cols[j]
            v2_all = parsed_numeric_cache[c2]
            if not has_n1 and not col_has_none[c2]:
                z1, z2 = unit_vecs.get(c1), unit_vecs.get(c2)
                if z1 is None or z2 is None:
                    r_val, p_val = None, None
                else:
                    r_val, p_val = _finalize_r_p(sum(map(operator.mul, z1, z2)), n_rows)
                n_pair = n_rows
            else:
                xs: list[float] = []
                ys: list[float] = []
                for a, b in zip(v1_all, v2_all):
                    if a is not None and b is not None:
                        xs.append(a)
                        ys.append(b)
                r_val, p_val = _pearson_with_p(xs, ys)
                n_pair = len(xs)
            if r_val is not None:
                rec_corr: dict[str, Any] = {
                    "col_a": c1,
                    "col_b": c2,
                    "n_pair": n_pair,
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
                s_name,
                s_item_specs,
                rows,
                likert_row_extractors,
                explicit_range=explicit_scale_range,
                allow_euro_decimal=allow_euro_decimal,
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
            # 已打回 B 修复：导出保留 ID 列 + 分组/分类列 + 所有非维度数值/量表分析列（如结果变量“复购意愿”/控制变量），支持直接画“维度分×结果变量”散点
            scale_item_set = {col for _, specs in parsed_scales for col, _ in specs}
            id_cols = [c["name"] for c in columns_info if c["type"] == "id_like"]
            extra_analysis_cols = [
                c["name"]
                for c in columns_info
                if c["type"] in {"numeric", "likert", "likert_text"}
                and c["name"] not in constant_cols
                and (include_items or c["name"] not in scale_item_set)
            ]
            keep_cols: list[str] = []
            for col_c in id_cols + requested_groups + [c for c in categorical_cols if c not in constant_cols] + extra_analysis_cols:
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
                "kept_non_scale_numeric_cols": extra_analysis_cols,
                "columns": s_names,
                "basis": "listwise_complete_per_scale",
                "note": "维度均分按各维度成列完整样本（已含反向计分反转）导出，并保留非维度结果/控制变量列；可直接传入 render_chart.py 绘制维度分×结果变量散点/分组/相关图。",
            }
    elif len(active_likert_cols) >= 3:
        ov_specs = [(c, False) for c in active_likert_cols]
        ov_res, _ = _analyze_scale_reliability(
            "全体量表题(自动聚合)",
            ov_specs,
            rows,
            likert_row_extractors,
            explicit_range=explicit_scale_range,
            allow_euro_decimal=allow_euro_decimal,
        )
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
        "group_total_unique": group_total_unique,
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
    parser.add_argument("--scale", action="append", default=[], help='定义量表维度计算 Cronbach α 与均分，支持 -Q3 或 Q3(R) 标记反向计分题，含逗号列名用双引号或 \\, 转义，如 "满意度=Q1,Q2,-Q3"')
    parser.add_argument("--scale-range", type=str, default=None, help='可选：显式指定反向题/越界检查量表上下限，如 "1-5" 或 "1-7"（默认自动推断）')
    parser.add_argument("--export-dims", type=Path, default=None, help="可选：将 --scale 计算后的逐行维度均分及非维度分析列导出为 UTF-8-BOM CSV，供 render_chart.py 直接画图")
    parser.add_argument("--include-items", action="store_true", help="配合 --export-dims 使用：同时保留 --scale 的原始组成题项列")
    parser.add_argument("--sheet", type=str, default=None, help="指定 .xlsx 工作表名称或序号（默认首个可见工作表）")
    parser.add_argument("--out", type=Path, default=None, help="完整剖析明细落盘 JSON 路径")
    parser.add_argument("--no-clobber", action="store_true", help="目标 --out 或 --export-dims 已存在时拒绝覆写")
    parser.add_argument("--json", action="store_true", help="直接向标准输出打印 JSON")
    args = parser.parse_args(argv)

    try:
        _assert_safe_output_path(args.out, [args.file, args.export_dims], no_clobber=args.no_clobber)
        res = profile_csv(
            args.file,
            group_cols=args.group,
            scale_specs=args.scale,
            sheet=args.sheet,
            scale_range=args.scale_range,
            export_dims_path=args.export_dims,
            include_items=args.include_items,
            no_clobber=args.no_clobber,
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
            gt_map = res.get("group_total_unique") or {}
            for g, cnts in res["group_counts"].items():
                tot_g = gt_map.get(g, len(cnts))
                trunc_note = f" ...（共 {tot_g} 组，仅示 Top {len(cnts)}）" if tot_g > len(cnts) else ""
                print(f"  {g}: {cnts}{trunc_note}")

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
