#!/usr/bin/env python3
"""
paper-os 零依赖共享底座模块（纯 Python >= 3.10 标准库）。

集中维护跨脚本基础设施，消除重复实现与口径漂移：
- Python >= 3.10 运行时守卫与 UTF-8 stdio 配置；
- Zip Bomb / 路径穿越 / XXE 防护与安全输出路径校验；
- 多编码文本自动探测与 XML 1.0 控制字符清洗；
- 统一 OOXML 段落/表格/内容控件（<w:sdt>）/文本框（<mc:AlternateContent> 去重）提取；
- 稀疏缺失零填充中心化内积相关引擎（纯标准库 O(K^2*N) C 级 map 内积 + 精确缺失差集校正）；
- 终端紧凑摘要截断输出工具（遵循 ≤40 行低上下文预算）。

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
import json
import math
import operator
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Iterator

# ======================== 安全与上限常量 ========================
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_SINGLE_BYTES = 50 * 1024 * 1024      # 单条目最大 50 MB
MAX_ZIP_TOTAL_BYTES = 100 * 1024 * 1024      # 压缩包总解压最大 100 MB
MAX_ZIP_COMPRESSION_RATIO = 100.0            # 单条目 > 5 MB 时允许的最大压缩比
MAX_TEXT_FILE_BYTES = 100 * 1024 * 1024      # 纯文本/CSV/BIB 最大 100 MB

XML_DOCTYPE_RE = re.compile(rb"<!\s*(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
# XML 1.0 非法控制字符、非字符 \ufffe/\uffff 及孤立代理字符
XML_INVALID_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff\ud800-\udfff]")

# ======================== OOXML 公共常量 ========================
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
XML_NS = "http://www.w3.org/XML/1998/namespace"

PROTECTED_LOCAL_TAGS = {
    "drawing",
    "pict",
    "oMath",
    "oMathPara",
    "fldChar",
    "instrText",
    "footnoteReference",
    "endnoteReference",
}

SECTION_NUM_PREFIX = (
    r"(?:第\s*[一二三四五六七八九十百\d]+\s*[章节部分]\s*|"
    r"(?:\d+(?:\.\d+)*|[一二三四五六七八九十]+)\s*[\.、．\s]\s*)"
)
REF_SECTION_HEADING_RE = re.compile(
    rf"^(?:{SECTION_NUM_PREFIX})?(?:参\s*考\s*文\s*献|References?|Bibliography)\s*[:：]?\s*$",
    re.IGNORECASE,
)


def configure_stdio() -> None:
    """统一配置 stdout / stderr 为 UTF-8（Windows 控制台防乱码）。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def sanitize_xml_text(text: str) -> str:
    """移除 XML 1.0 非法控制字符、非字符与孤立代理字符。"""
    return XML_INVALID_CHARS_RE.sub("", text)


# ======================== Zip / XML / 路径安全 ========================
def _is_unsafe_zip_member_path(name: str) -> bool:
    norm = name.replace("\\", "/")
    if norm.startswith("/") or re.match(r"^[A-Za-z]:", norm):
        return True
    parts = [p for p in norm.split("/") if p]
    return ".." in parts


def validate_zip_safety(zf: zipfile.ZipFile, label: str) -> None:
    """校验 Zip 条目数、路径穿越、单条目/总解压大小与压缩比，拦截 Zip Bomb。"""
    infos = zf.infolist()
    if len(infos) > MAX_ZIP_ENTRIES:
        raise ValueError(f"安全拦截：{label} 条目数异常过多 ({len(infos)} > {MAX_ZIP_ENTRIES})，疑似 Zip Bomb")
    total_size = 0
    for info in infos:
        if _is_unsafe_zip_member_path(info.filename):
            raise ValueError(f"安全拦截：{label} 包含非法路径穿越条目 ({info.filename})")
        if info.file_size > MAX_ZIP_SINGLE_BYTES:
            raise ValueError(
                f"安全拦截：{label} 中 {info.filename} 解压体积超限 "
                f"({info.file_size / (1024 * 1024):.1f} MB > {MAX_ZIP_SINGLE_BYTES // (1024 * 1024)} MB)"
            )
        total_size += info.file_size
        if total_size > MAX_ZIP_TOTAL_BYTES:
            raise ValueError(
                f"安全拦截：{label} 总解压体积超限 "
                f"(> {MAX_ZIP_TOTAL_BYTES // (1024 * 1024)} MB)，疑似 Zip Bomb"
            )
        if info.file_size > 5 * 1024 * 1024:
            ratio = info.file_size / max(info.compress_size, 1)
            if ratio > MAX_ZIP_COMPRESSION_RATIO:
                raise ValueError(
                    f"安全拦截：{label} 中 {info.filename} 压缩比异常 ({ratio:.0f}:1 > {MAX_ZIP_COMPRESSION_RATIO:.0f}:1)，疑似 Zip Bomb"
                )


def safe_zip_read(zf: zipfile.ZipFile, member: str, max_bytes: int = MAX_ZIP_SINGLE_BYTES) -> bytes:
    """流式限长读取 Zip 条目，防止伪造 Zip 头部 file_size 绕过检查。"""
    if _is_unsafe_zip_member_path(member):
        raise ValueError(f"安全拦截：拒绝读取非法 Zip 路径条目 ({member})")
    chunks: list[bytes] = []
    total = 0
    with zf.open(member, "r") as fp:
        while True:
            buf = fp.read(65536)
            if not buf:
                break
            total += len(buf)
            if total > max_bytes:
                raise ValueError(
                    f"安全拦截：解压 {member} 实际字节数超出上限 ({max_bytes // (1024 * 1024)} MB)，疑似 Zip Bomb"
                )
            chunks.append(buf)
    return b"".join(chunks)


def safe_xml_fromstring(xml_bytes: bytes, label: str = "XML") -> ET.Element:
    """解析 XML 前拦截 DOCTYPE/ENTITY（防 XXE / Billion Laughs）。"""
    if XML_DOCTYPE_RE.search(xml_bytes[:65536]):
        raise ValueError(f"安全拦截：{label} 包含禁止的 DOCTYPE/ENTITY 声明")
    return ET.fromstring(xml_bytes)


def resolve_zip_target(base_dir: str, target: str) -> str:
    """安全归一化 OOXML 内部相对 Target 路径（支持 ../ 并拒绝越界出压缩包根）。"""
    t = target.replace("\\", "/").strip()
    if t.startswith("/"):
        norm = posixpath.normpath(t.lstrip("/"))
    else:
        norm = posixpath.normpath(posixpath.join(base_dir, t))
    if norm.startswith("..") or norm == ".":
        raise ValueError(f"安全拦截：OOXML 内部相对路径越界 ({target})")
    return norm


def assert_safe_output_path(
    out_path: Path | None,
    input_paths: list[Path | None],
    *,
    no_clobber: bool = False,
    warn_overwrite: bool = True,
) -> None:
    """禁止 --out / --export-dims 覆写任何输入文件；可选 --no-clobber。"""
    if out_path is None:
        return
    out_res = out_path.resolve()
    for inp in input_paths:
        if inp is not None and inp.resolve() == out_res:
            raise ValueError(
                f"安全拦截：禁止通过 --out / --export-dims 直接覆写输入文件（{out_path}），请指定新的输出文件路径。"
            )
    if out_path.exists():
        if no_clobber:
            raise ValueError(f"目标输出文件已存在且已启用 --no-clobber，拒绝覆写: {out_path}")
        if warn_overwrite:
            print(f"[提示] 将覆写已存在的输出文件: {out_path}", file=sys.stderr)


def write_json_out(
    out_path: Path | None,
    payload: dict[str, Any],
    *,
    input_paths: list[Path | None] | None = None,
    no_clobber: bool = False,
    warn_overwrite: bool = False,
    quiet: bool = False,
) -> None:
    """安全写出格式化 JSON 报告。"""
    if out_path is None:
        return
    assert_safe_output_path(
        out_path,
        input_paths or [],
        no_clobber=no_clobber,
        warn_overwrite=warn_overwrite,
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    if not quiet:
        print(f"\n[已写入完整 JSON 报告] {out_path}")


def add_output_args(parser: argparse.ArgumentParser, *, include_json: bool = False) -> None:
    """统一注册 --out / --no-clobber（及可选 --json）。"""
    parser.add_argument("--out", type=Path, help="将完整 JSON 报告落盘保存（不修改输入文件）")
    parser.add_argument("--no-clobber", action="store_true", help="目标 --out 文件已存在时拒绝覆写")
    if include_json:
        parser.add_argument("--json", action="store_true", help="向 stdout 直接输出 JSON")


def decode_text_bytes(raw: bytes, *, strict: bool = False) -> tuple[str, str]:
    """智能解码文本字节：支持 UTF-8-SIG / UTF-8 / UTF-16 / UTF-32 / GB18030，并拦截损坏二进制。"""
    if raw.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return raw.decode("utf-32"), "utf-32"
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    if b"\x00" in raw[:4096]:
        even_nulls = sum(1 for i in range(0, min(len(raw), 4096), 2) if raw[i] == 0)
        odd_nulls = sum(1 for i in range(1, min(len(raw), 4096), 2) if raw[i] == 0)
        half = max(min(len(raw), 4096) // 2, 1)
        if odd_nulls / half > 0.3 and even_nulls / half < 0.05:
            try:
                return raw.decode("utf-16-le"), "utf-16-le"
            except UnicodeDecodeError:
                pass
        if even_nulls / half > 0.3 and odd_nulls / half < 0.05:
            try:
                return raw.decode("utf-16-be"), "utf-16-be"
            except UnicodeDecodeError:
                pass
        raise ValueError("检测到文件包含大量 NUL 字节，疑似二进制/损坏文件，请确认文件格式")
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    if strict:
        raise ValueError("无法识别文本文件编码（已尝试 utf-8-sig / utf-8 / utf-16 / gb18030）")
    return raw.decode("utf-8", errors="replace"), "utf-8-replace"


def read_text_auto_encoding(path: Path, *, strict: bool = False, max_bytes: int = MAX_TEXT_FILE_BYTES) -> str:
    """安全限长读取并自动解码文本文件。"""
    size = path.stat().st_size
    if size > max_bytes:
        raise ValueError(
            f"安全拦截：文本文件体积超限 ({size / (1024 * 1024):.1f} MB > {max_bytes // (1024 * 1024)} MB): {path}"
        )
    text, _ = decode_text_bytes(path.read_bytes(), strict=strict)
    return text


def print_truncated_lines(
    lines: list[str],
    *,
    limit: int = 12,
    label: str = "条目",
    hint: str = "使用 --out 导出完整 JSON",
) -> None:
    """按低上下文预算打印前 limit 行并提示截断数量。"""
    for line in lines[:limit]:
        print(line)
    if len(lines) > limit:
        print(f"  ...（共 {len(lines)} 条{label}，已省略其余 {len(lines) - limit} 条；{hint}）")


# ======================== 统一 OOXML 解析基元 ========================
def register_xml_namespaces(xml_bytes: bytes) -> None:
    head = xml_bytes[:65536].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        ET.register_namespace(prefix, uri)


def extract_paragraph_text(p_elem: ET.Element, *, skip_page_field_values: bool = False) -> str:
    """提取 <w:p> 文本：跳过修订删除与属性、可选跳过页码域、并对 <mc:AlternateContent> 去重。"""
    parts: list[str] = []
    in_page_field = False
    field_instr_buf: list[str] = []
    collecting_instr = False
    in_field_result = False

    def walk(node: ET.Element) -> None:
        nonlocal in_page_field, collecting_instr, in_field_result
        lname = local_name(node.tag)
        if lname in {"del", "delText", "pPr", "rPr"}:
            return
        # 关键去重：Word 文本框等 <mc:AlternateContent> 同时含 <mc:Choice> 与 <mc:Fallback>，只取其一
        if lname == "AlternateContent":
            choice = None
            fallback = None
            for child in node:
                cl = local_name(child.tag)
                if cl == "Choice" and choice is None:
                    choice = child
                elif cl == "Fallback" and fallback is None:
                    fallback = child
            chosen = choice if choice is not None else fallback
            if chosen is not None:
                walk(chosen)
            return
        if lname == "fldSimple":
            instr = node.attrib.get(f"{W}instr", "")
            if skip_page_field_values and re.search(r"\b(?:PAGE|NUMPAGES|SECTIONPAGES)\b", instr, re.IGNORECASE):
                return
            for child in node:
                walk(child)
            return
        if lname == "fldChar":
            ftype = (node.attrib.get(f"{W}fldCharType") or "").lower()
            if ftype == "begin":
                collecting_instr = True
                in_field_result = False
                in_page_field = False
                field_instr_buf.clear()
            elif ftype == "separate":
                collecting_instr = False
                in_field_result = True
                instr_text = "".join(field_instr_buf)
                if skip_page_field_values and re.search(
                    r"\b(?:PAGE|NUMPAGES|SECTIONPAGES)\b", instr_text, re.IGNORECASE
                ):
                    in_page_field = True
            elif ftype == "end":
                collecting_instr = False
                in_field_result = False
                in_page_field = False
                field_instr_buf.clear()
            return
        if lname == "instrText":
            if collecting_instr and node.text:
                field_instr_buf.append(node.text)
            return
        if lname == "t" and node.text:
            if not (skip_page_field_values and in_field_result and in_page_field):
                parts.append(node.text)
        elif lname == "tab":
            parts.append("\t")
        elif lname in {"br", "cr"}:
            parts.append("\n")
        for child in node:
            walk(child)

    walk(p_elem)
    return "".join(parts)


def _sdt_is_toc_control(sdt_elem: ET.Element) -> bool:
    sdt_pr = sdt_elem.find(f"{W}sdtPr")
    if sdt_pr is None:
        return False
    for el in sdt_pr.iter():
        ln = local_name(el.tag).lower()
        if ln in {"docpartgallery", "alias", "tag"}:
            val = (el.attrib.get(f"{W}val") or "").lower()
            if "table of contents" in val or val in {"toc", "目录"} or "目录" in val:
                return True
    return False


def iter_docx_block_elements(
    container: ET.Element,
    *,
    in_sdt: bool = False,
    sdt_is_toc: bool = False,
) -> Iterator[tuple[str, ET.Element, dict[str, bool]]]:
    """递归按文档阅读顺序遍历块级元素（<w:p> / <w:tbl>），完整穿透 <w:sdt><w:sdtContent>。"""
    for child in container:
        lname = local_name(child.tag)
        if lname == "p":
            yield ("p", child, {"in_sdt": in_sdt, "sdt_is_toc": sdt_is_toc})
        elif lname == "tbl":
            yield ("tbl", child, {"in_sdt": in_sdt, "sdt_is_toc": sdt_is_toc})
        elif lname == "sdt":
            is_toc = sdt_is_toc or _sdt_is_toc_control(child)
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                yield from iter_docx_block_elements(sdt_content, in_sdt=True, sdt_is_toc=is_toc)


def iter_table_cells_recursive(tbl_elem: ET.Element, *, skip_page_field_values: bool = False) -> Iterator[tuple[int, int, str, ET.Element]]:
    """遍历表格及任意层嵌套表格单元格，穿透单元格内 <w:sdt>，避免漏检。"""
    def _walk_tbl(tbl: ET.Element) -> Iterator[tuple[int, int, str, ET.Element]]:
        r_idx = 0
        for child in tbl:
            cl = local_name(child.tag)
            rows_to_visit: list[ET.Element] = []
            if cl == "tr":
                rows_to_visit.append(child)
            elif cl == "sdt":
                sc = child.find(f"{W}sdtContent")
                if sc is not None:
                    rows_to_visit.extend(x for x in sc if local_name(x.tag) == "tr")
            for tr in rows_to_visit:
                c_idx = 0
                for tchild in tr:
                    tcl = local_name(tchild.tag)
                    cells_to_visit: list[ET.Element] = []
                    if tcl == "tc":
                        cells_to_visit.append(tchild)
                    elif tcl == "sdt":
                        sc = tchild.find(f"{W}sdtContent")
                        if sc is not None:
                            cells_to_visit.extend(x for x in sc if local_name(x.tag) == "tc")
                    for tc in cells_to_visit:
                        p_texts: list[str] = []
                        nested_tbls: list[ET.Element] = []
                        for btype, belem, _ in iter_docx_block_elements(tc):
                            if btype == "p":
                                p_texts.append(extract_paragraph_text(belem, skip_page_field_values=skip_page_field_values).strip())
                            elif btype == "tbl":
                                nested_tbls.append(belem)
                        cell_txt = "\n".join(t for t in p_texts if t)
                        yield (r_idx, c_idx, cell_txt, tc)
                        for ntbl in nested_tbls:
                            yield from _walk_tbl(ntbl)
                        c_idx += 1
                r_idx += 1

    yield from _walk_tbl(tbl_elem)


def get_paragraph_style(p_elem: ET.Element) -> str:
    ppr = p_elem.find(f"{W}pPr")
    if ppr is None:
        return ""
    pstyle = ppr.find(f"{W}pStyle")
    if pstyle is None:
        return ""
    return pstyle.attrib.get(f"{W}val", "")


def is_heading_paragraph(p_elem: ET.Element, style_name: str) -> bool:
    low = style_name.lower()
    if any(k in low for k in ("heading", "title", "subtitle", "toc")) or "标题" in style_name:
        return True
    ppr = p_elem.find(f"{W}pPr")
    return ppr is not None and ppr.find(f"{W}outlineLvl") is not None


def detect_protected_nodes(p_elem: ET.Element) -> list[str]:
    found: set[str] = set()
    for el in p_elem.iter():
        lname = local_name(el.tag)
        if lname in PROTECTED_LOCAL_TAGS:
            found.add(lname)
    return sorted(found)


# ======================== 统一统计与稀疏缺失快速相关引擎 ========================
def betacf(a: float, b: float, x: float) -> float:
    """不完全 Beta 函数连分式展开（Lentz 算法）。"""
    eps, fpmin = 3.0e-12, 1.0e-300
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c = 1.0
    d = 1.0 / (fpmin if abs(1.0 - qab * x / qap) < fpmin else (1.0 - qab * x / qap))
    h = d
    for m in range(1, 201):
        m2 = 2 * m
        for aa in (m * (b - m) * x / ((qam + m2) * (a + m2)), -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))):
            d = 1.0 / (fpmin if abs(1.0 + aa * d) < fpmin else (1.0 + aa * d))
            c = fpmin if abs(1.0 + aa / c) < fpmin else (1.0 + aa / c)
            delta = d * c
            h *= delta
        if abs(delta - 1.0) < eps:
            break
    return h


def reg_incomplete_beta(a: float, b: float, x: float) -> float:
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    bt = math.exp(math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b) + a * math.log(x) + b * math.log(1.0 - x))
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * betacf(a, b, x) / a
    return 1.0 - bt * betacf(b, a, 1.0 - x) / b


def finalize_pearson_r_p(r_exact: float, n_obs: int) -> tuple[float, float | None]:
    """统一截断、防伪 1.000 舍入与双侧精确 t 检验 p 值计算。"""
    r_clamped = max(-1.0, min(1.0, r_exact))
    r_disp = round(r_clamped, 3)
    if abs(r_disp) == 1.0 and abs(r_clamped) < 1.0 - 1e-9:
        r_disp = round(r_clamped, 6)
        if abs(r_disp) == 1.0:
            r_disp = math.copysign(0.999999, r_clamped)
    p_val: float | None = None
    if n_obs >= 4:
        df = n_obs - 2
        if abs(r_clamped) >= 1.0 - 1e-12:
            p_val = 0.0
        else:
            t2 = (r_clamped * r_clamped * df) / (1.0 - r_clamped * r_clamped)
            x_b = df / (df + t2)
            p_exact = max(0.0, min(1.0, reg_incomplete_beta(df / 2.0, 0.5, x_b)))
            p_val = float(f"{p_exact:.2e}") if (0.0 < p_exact < 1e-6) else round(p_exact, 6)
    return r_disp, p_val


def _safe_mean_scaled(vals: list[float]) -> float:
    """缩放安全均值，防止 [-1e308, 1e308] 在 math.fsum 中触发 intermediate overflow。"""
    if not vals:
        return 0.0
    max_abs = max(abs(x) for x in vals)
    if max_abs == 0.0:
        return 0.0
    if max_abs > 1e150:
        inv = 1.0 / max_abs
        return max_abs * (math.fsum(x * inv for x in vals) / len(vals))
    return math.fsum(vals) / len(vals)


def pearson_with_p(xs: list[float], ys: list[float]) -> tuple[float | None, float | None]:
    """成对 Pearson 相关系数与双侧精确 p 值（防极端尺度 1e308 溢出）。"""
    n = len(xs)
    if n < 3:
        return None, None
    mx = _safe_mean_scaled(xs)
    my = _safe_mean_scaled(ys)
    dx = [x - mx for x in xs]
    dy = [y - my for y in ys]
    sx = max(abs(v) for v in dx)
    sy = max(abs(v) for v in dy)
    if sx == 0.0 or sy == 0.0:
        return None, None
    if sx > 1e100 or sx < 1e-100:
        inv_sx = 1.0 / sx
        dx = [v * inv_sx for v in dx]
    if sy > 1e100 or sy < 1e-100:
        inv_sy = 1.0 / sy
        dy = [v * inv_sy for v in dy]
    num = sum(map(operator.mul, dx, dy))
    den_x = sum(map(operator.mul, dx, dx))
    den_y = sum(map(operator.mul, dy, dy))
    den = math.sqrt(den_x * den_y)
    if den == 0.0 or not math.isfinite(den):
        return None, None
    return finalize_pearson_r_p(num / den, n)


def compute_pairwise_correlations_fast(
    col_names: list[str],
    col_values: dict[str, list[float | None]],
    n_rows: int,
) -> list[tuple[str, str, int, float | None, float | None]]:
    """
    统一稀疏缺失零填充中心化内积相关引擎（纯标准库，无缺失/有缺失统一走 C 级 map 内积）。

    数学恒等式：
      对列 i 有效元素减去全列均值并按极大值缩放，缺失处置 0 得到向量 z_i（全列和为 0，平方和为 SS_i）。
      对任意列对 (i, j)，令 D_ji = M_j \\ M_i，D_ij = M_i \\ M_j：
        s_xy = dot(z_i, z_j)          # 单次 C 级 sum(map(mul, ...))，零分支！
        s_x  = -sum(z_i[k] for k in D_ji)
        s_y  = -sum(z_j[k] for k in D_ij)
        S_xx = SS_i - sum(z_i[k]^2 for k in D_ji) - s_x^2 / n_pair
        S_yy = SS_j - sum(z_j[k]^2 for k in D_ij) - s_y^2 / n_pair
        r    = (s_xy - s_x * s_y / n_pair) / sqrt(S_xx * S_yy)
      高缺失率（>35%）或极端差值时自动回退精确双遍 pearson_with_p 保底数值稳定。
    """
    centered: dict[str, list[float] | None] = {}
    ss_map: dict[str, float] = {}
    miss_sets: dict[str, set[int]] = {}

    for c in col_names:
        raw_vec = col_values[c]
        miss = {idx for idx, v in enumerate(raw_vec) if v is None}
        miss_sets[c] = miss
        n_valid = n_rows - len(miss)
        if n_valid < 3:
            centered[c] = None
            ss_map[c] = 0.0
            continue
        if not miss:
            # 无缺失快速路径（使用缩放均值防 [-1e308, 1e308] 溢出）
            fvec: list[float] = raw_vec  # type: ignore[assignment]
            mu = _safe_mean_scaled(fvec)
            cvec = [v - mu for v in fvec]
        else:
            valid_vals = [v for v in raw_vec if v is not None]
            mu = _safe_mean_scaled(valid_vals)
            cvec = [0.0 if v is None else (v - mu) for v in raw_vec]
        smax = max(abs(v) for v in cvec)
        if smax == 0.0 or not math.isfinite(smax):
            centered[c] = None
            ss_map[c] = 0.0
            continue
        if smax > 1e100 or smax < 1e-100:
            inv_s = 1.0 / smax
            cvec = [v * inv_s for v in cvec]
        ss = sum(map(operator.mul, cvec, cvec))
        if ss <= 0.0 or not math.isfinite(ss):
            centered[c] = None
            ss_map[c] = 0.0
            continue
        centered[c] = cvec
        ss_map[c] = ss

    def _fallback_pair(c1: str, c2: str) -> tuple[str, str, int, float | None, float | None]:
        xs: list[float] = []
        ys: list[float] = []
        for a, b in zip(col_values[c1], col_values[c2]):
            if a is not None and b is not None:
                xs.append(a)
                ys.append(b)
        rv, pv = pearson_with_p(xs, ys)
        return (c1, c2, len(xs), rv, pv)

    results: list[tuple[str, str, int, float | None, float | None]] = []
    n_cols = len(col_names)
    for i in range(n_cols):
        c1 = col_names[i]
        z1, m1, ss1 = centered[c1], miss_sets[c1], ss_map[c1]
        if z1 is None:
            continue
        for j in range(i + 1, n_cols):
            c2 = col_names[j]
            z2 = centered[c2]
            if z2 is None:
                continue
            m2, ss2 = miss_sets[c2], ss_map[c2]
            if not m1 and not m2:
                r_val, p_val = finalize_pearson_r_p(sum(map(operator.mul, z1, z2)) / math.sqrt(ss1 * ss2), n_rows)
                results.append((c1, c2, n_rows, r_val, p_val))
                continue
            d_ji, d_ij = m2 - m1, m1 - m2
            n_pair = n_rows - len(m1) - len(d_ji)
            if n_pair < 3:
                continue
            if (len(d_ji) + len(d_ij)) > n_rows * 0.35:
                results.append(_fallback_pair(c1, c2))
                continue
            s_xy = sum(map(operator.mul, z1, z2))
            if not d_ji and not d_ij:
                r_val, p_val = finalize_pearson_r_p(s_xy / math.sqrt(ss1 * ss2), n_pair)
                results.append((c1, c2, n_pair, r_val, p_val))
                continue
            sx = -math.fsum(z1[k] for k in d_ji) if d_ji else 0.0
            sy = -math.fsum(z2[k] for k in d_ij) if d_ij else 0.0
            drop_xx = math.fsum(z1[k] * z1[k] for k in d_ji) if d_ji else 0.0
            drop_yy = math.fsum(z2[k] * z2[k] for k in d_ij) if d_ij else 0.0
            sxx = ss1 - drop_xx - (sx * sx) / n_pair
            syy = ss2 - drop_yy - (sy * sy) / n_pair
            if sxx <= ss1 * 1e-10 or syy <= ss2 * 1e-10:
                results.append(_fallback_pair(c1, c2))
                continue
            r_val, p_val = finalize_pearson_r_p((s_xy - (sx * sy) / n_pair) / math.sqrt(sxx * syy), n_pair)
            results.append((c1, c2, n_pair, r_val, p_val))
    return results
