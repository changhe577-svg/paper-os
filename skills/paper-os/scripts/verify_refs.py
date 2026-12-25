#!/usr/bin/env python3
"""
零依赖论文文献真伪核验、国标/国际格式化、知网离线题录导入与 .docx 交叉引用审计工具。

特点：
- 仅使用 Python >= 3.10 标准库（urllib / zipfile / xml.etree.ElementTree / re / json / time）；
- 绝不修改任何输入文件（仅在显式指定 --out 时写出分析结果 JSON；联网子命令仅只读查询公开学术 API，
  audit-docx / import-bib / format 100% 离线运行）；
- 支持 check-doi（Crossref 只读核验，自动合并副标题并规范 GB/T 7714 外文作者缩写）、
  search-title（OpenAlex 429/5xx 指数退避重试 + 自动降级 Crossref 书目重排，支持用户自填 --mailto 礼貌池）、
  import-bib（离线导入知网 CNKI / NoteExpress / Zotero 导出的 .bib / .ris 并审计字段与去重）、
  audit-docx（纯离线 .docx 顺序编码 [1] 与 APA 著者-出版年双制式交叉引用核查）、
  format（批量格式化，无卷号保留期号，缺字段无双标点并标注缺失项）。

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
    MAX_ZIP_COMPRESSION_RATIO,
    MAX_ZIP_ENTRIES,
    MAX_ZIP_SINGLE_BYTES,
    MAX_ZIP_TOTAL_BYTES,
    REF_SECTION_HEADING_RE,
    SECTION_NUM_PREFIX as _REF_HEADING_PREFIX,
    W,
    W_NS,
    add_output_args,
    assert_safe_output_path as _assert_safe_output_path,
    configure_stdio,
    extract_paragraph_text,
    is_heading_paragraph,
    iter_docx_block_elements,
    iter_table_cells_recursive,
    local_name as _local_name,
    print_truncated_lines,
    read_text_auto_encoding as _common_read_text_auto_encoding,
    safe_xml_fromstring,
    safe_zip_read as _safe_zip_read,
    validate_zip_safety as _validate_zip_safety,
    write_json_out,
)

import argparse
from concurrent.futures import ThreadPoolExecutor
import difflib
import ipaddress
import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from typing import Any

DEFAULT_CROSSREF_BASE = "https://api.crossref.org/works"
DEFAULT_OPENALEX_BASE = "https://api.openalex.org/works"
TRUSTED_OPENALEX_HOSTS = {"api.openalex.org", "localhost"}
SCRIPT_VERSION = "3.3.1"
REPO_URL = "https://github.com/changhe577-svg/paper-os"
USER_AGENT = f"paper-os/{SCRIPT_VERSION} ({REPO_URL})"
DOI_CACHE_TTL_SEC = 7 * 86400
DEFAULT_DOI_WORKERS = 6
SUPPORTED_STYLES = ("gbt7714", "apa7", "ieee", "bibtex")

# 识别正文中的顺序编码引用，如 [1]、[1,3]、[2-5]、[1, 3–5]（排除数组赋值 "= [1, 2]" 与字母/下划线直接下标）
INLINE_CITE_BRACKET_RE = re.compile(
    r"(?<![=\[{+\-*/])\[(\d+(?:\s*[-–—]\s*\d+)?(?:\s*[,，]\s*\d+(?:\s*[-–—]\s*\d+)?)*)\]"
)
# 识别文末参考文献行首编号，如 [1] ... 或 1. ...
REF_LINE_NUM_RE = re.compile(r"^\s*(?:\[(\d+)\]|(\d+)\.)\s+\S")
END_REF_SECTION_RE = re.compile(
    rf"^(?:{_REF_HEADING_PREFIX})?(?:致\s*谢|谢\s*辞|Acknowledgements?|附\s*录|Appendix)\s*[:：]?\s*$",
    re.IGNORECASE,
)
LOW_MATCH_THRESHOLD = 0.55
SECONDARY_WORK_TITLE_RE = re.compile(
    r"(?:\b(?:systematic\s+review|literature\s+review|scoping\s+review|meta-analysis|a\s+review|review\s+of|"
    r"erratum|corrigendum|retraction|commentary|book\s+review)\b|综述|评述|研究进展|勘误|撤稿)",
    re.IGNORECASE,
)

# APA 著者-出版年识别正则（支持复姓如 van der Linden 与 2-12 字中文机构著者）
PAREN_GROUP_RE = re.compile(r"[（(]([^()（）\n]{4,160})[)）]")
_EN_SURNAME = r"(?:(?:van|von|de|del|la|le|da|di|der|den)\s+)*[A-Z][A-Za-z'\-]+"
APA_EN_SEG_RE = re.compile(
    rf"^(?:(?:e\.g\.|see|cf\.|cited\s+in|如|见)\s*[,，]?\s*)?"
    rf"({_EN_SURNAME})(?:\s+(?:et\s+al\.?|(?:&|and)\s+{_EN_SURNAME}))?"
    r"\s*,\s*((?:19|20)\d{2}[a-z]?)(?:\s*[,:]\s*(?:pp?\.\s*)?[\d\-–]+)?$"
)
APA_ZH_SEG_RE = re.compile(
    r"^(?:(?:如|见|参见)\s*)?"
    r"([\u4e00-\u9fff]{2,12})(?:等|[、和与&][\u4e00-\u9fff]{2,12})?"
    r"\s*[,，]\s*((?:19|20)\d{2}[a-z]?)$"
)
APA_EN_NARRATIVE_RE = re.compile(
    rf"\b({_EN_SURNAME})(?:\s+et\s+al\.?|\s+(?:&|and)\s+{_EN_SURNAME})?\s*\(((?:19|20)\d{{2}}[a-z]?)\)"
)
APA_REF_EN_AUTHOR_RE = re.compile(rf"^\s*({_EN_SURNAME})(?:\s*[,.]|\s+[A-Z])")
APA_REF_ZH_AUTHOR_RE = re.compile(r"^\s*([\u4e00-\u9fff]{2,12})(?:[，,、.\s（(]|等)")
APA_REF_YEAR_RE = re.compile(r"[（(]((?:19|20)\d{2}[a-z]?)[)）]")
NON_AUTHOR_EN_WORDS = {
    "figure", "table", "fig", "tab", "section", "chapter", "model", "phase",
    "stage", "year", "years", "version", "group", "sample", "study", "data",
    "january", "february", "march", "april", "may", "june", "july",
    "august", "september", "october", "november", "december",
}


def _resolve_contact(mailto: str | None) -> str:
    return (mailto or os.environ.get("PAPER_OS_MAILTO") or "").strip()


def _build_user_agent(contact: str) -> str:
    if contact:
        return f"paper-os/{SCRIPT_VERSION} ({REPO_URL}; mailto:{contact})"
    return USER_AGENT


def _http_get_json(
    url: str,
    timeout: int = 12,
    *,
    max_retries: int = 3,
    base_delay: float = 1.0,
    service_name: str = "API",
    mailto: str | None = None,
) -> dict[str, Any]:
    contact = _resolve_contact(mailto)
    ua = _build_user_agent(contact)
    last_http_err: urllib.error.HTTPError | None = None
    last_net_err: Exception | None = None

    for attempt in range(max_retries + 1):
        req = urllib.request.Request(url, headers={"User-Agent": ua, "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8", errors="replace"))
        except urllib.error.HTTPError as exc:
            if exc.code in {429, 500, 502, 503, 504}:
                last_http_err = exc
                if attempt < max_retries:
                    retry_after = exc.headers.get("Retry-After") if exc.headers else None
                    delay = base_delay * (2**attempt)
                    if retry_after is not None:
                        try:
                            ra_val = float(retry_after)
                            if 0.0 <= ra_val <= 15.0:
                                delay = ra_val
                        except ValueError:
                            pass
                    if delay > 0:
                        time.sleep(delay)
                    continue
                if exc.code == 429:
                    raise RuntimeError(
                        f"{service_name} 请求频繁被限流（HTTP 429，已指数退避重试 {max_retries} 次仍失败）。"
                        "建议：若已知文献 DOI 请改用 `check-doi` 子命令（走 Crossref），或稍后重试并通过 `--mailto 你的邮箱` / 环境变量 `PAPER_OS_MAILTO` 进入礼貌池。"
                    ) from exc
                raise RuntimeError(
                    f"{service_name} 服务暂时不可用（HTTP {exc.code}，已重试 {max_retries} 次仍失败），请稍后重试或改用 `check-doi`。"
                ) from exc
            raise
        except (urllib.error.URLError, TimeoutError) as exc:
            last_net_err = exc
            if attempt < max_retries:
                time.sleep(base_delay * (2**attempt))
                continue
            raise RuntimeError(f"{service_name} 网络请求失败（已重试 {max_retries} 次）: {exc}") from exc

    if last_http_err is not None:
        raise last_http_err
    if last_net_err is not None:
        raise last_net_err
    raise RuntimeError(f"{service_name} 未知请求异常")


def _clean_doi(raw: str) -> str:
    s = raw.strip()
    # 清理前导引号/括号与协议前缀
    s = s.lstrip("([【《\"'“‘")
    s = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", s, flags=re.IGNORECASE)
    s = re.sub(r"^doi:\s*", "", s, flags=re.IGNORECASE)
    s = s.strip()
    # 剥离尾随中英文标点与未配对右括号（保留 DOI 内部合法配对括号如 10.1002/(SICI)...）
    trailing_punct = ".,;:!?\"'。，；：！？、】》”）’"
    while s:
        if s[-1] in trailing_punct or s[-1].isspace():
            s = s[:-1]
            continue
        if s[-1] == ")" and s.count(")") > s.count("("):
            s = s[:-1]
            continue
        if s[-1] == "]" and s.count("]") > s.count("["):
            s = s[:-1]
            continue
        if s[-1] == "}" and s.count("}") > s.count("{"):
            s = s[:-1]
            continue
        break
    return s.strip()


def _collapse_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def _merge_title_subtitle(title_list: list[str] | None, subtitle_list: list[str] | None) -> str:
    title = _collapse_ws(title_list[0]) if title_list else ""
    subs = [_collapse_ws(x) for x in (subtitle_list or []) if _collapse_ws(x)]
    if not subs:
        return title
    sub = ": ".join(subs)
    if not title:
        return sub
    if title.lower().endswith(sub.lower()):
        return title
    if title[-1] in ":：?!？！":
        return f"{title} {sub}"
    return f"{title}: {sub}"


def _given_to_initials(given: str) -> str:
    tokens = [tok for tok in re.split(r"[\s.\-]+", given.strip()) if tok]
    initials: list[str] = []
    for tok in tokens:
        m = re.search(r"[A-Za-z]", tok)
        if m:
            initials.append(m.group(0).upper())
    return " ".join(initials)


def _split_author_name(author: str, structured: dict[str, str] | None = None, *, family_first_default: bool = False) -> tuple[str | None, str, str]:
    """统一作者姓名拆解：返回 (literal_or_cjk, family, given)，消除 GB/T 7714 / APA 7 / IEEE 三处重复解析。"""
    if structured:
        if structured.get("literal"):
            return structured["literal"].strip(), "", ""
        family, given = structured.get("family", "").strip(), structured.get("given", "").strip()
        if re.search(r"[\u4e00-\u9fff]", family + given):
            return f"{family}{given}".strip(), "", ""
        return None, family, given
    raw = _collapse_ws(author)
    if not raw or re.search(r"[\u4e00-\u9fff]", raw):
        return raw, "", ""
    if "," in raw:
        fam, giv = [p.strip() for p in raw.split(",", 1)]
        return None, fam, giv
    parts = raw.split()
    if len(parts) == 1:
        return parts[0], "", ""
    if family_first_default or all(re.fullmatch(r"[A-Za-z]\.?", p) for p in parts[1:]):
        return None, parts[0].rstrip(","), " ".join(parts[1:])
    return None, parts[-1].rstrip(","), " ".join(parts[:-1])


def _format_author_gbt7714(author: str, structured: dict[str, str] | None = None) -> str:
    """按 GB/T 7714-2015 规范格式化单名作者（中文原样，外文统一为 姓 + 名首字母缩写）。"""
    lit, family, given = _split_author_name(author, structured, family_first_default=True)
    if lit is not None:
        return lit
    inits = _given_to_initials(given)
    return f"{family} {inits}".strip() if (family and inits) else (family or given)


def _format_author_apa7(author: str, structured: dict[str, str] | None = None) -> str:
    """按 APA 7.0 规范格式化单名作者（中文原样，外文规范为 Family, G. M.）。"""
    lit, family, given = _split_author_name(author, structured, family_first_default=False)
    if lit is not None:
        return lit
    inits = " ".join(f"{ch}." for ch in _given_to_initials(given).split())
    return f"{family}, {inits}".strip() if (family and inits) else (family or given)


def _format_author_ieee(author: str, structured: dict[str, str] | None = None) -> str:
    """按 IEEE 规范格式化单名作者（中文原样，外文规范为 G. M. Family）。"""
    lit, family, given = _split_author_name(author, structured, family_first_default=False)
    if lit is not None:
        return lit
    inits = " ".join(f"{ch}." for ch in _given_to_initials(given).split())
    return f"{inits} {family}".strip() if (family and inits) else (family or given)


def _normalize_authors_list(meta: dict[str, Any]) -> list[str]:
    """统一抽取作者列表，避免字符串 authors 被逐字符拆名。"""
    val = meta.get("authors")
    if val is None:
        val = meta.get("author")
    if isinstance(val, str):
        return _split_bibtex_authors(val)
    if isinstance(val, list):
        out: list[str] = []
        for item in val:
            if isinstance(item, str) and item.strip():
                out.append(_collapse_ws(item))
            elif isinstance(item, dict):
                fam = _collapse_ws(str(item.get("family") or ""))
                giv = _collapse_ws(str(item.get("given") or ""))
                lit = _collapse_ws(str(item.get("literal") or item.get("name") or ""))
                joined = f"{fam}, {giv}".strip(", ") if (fam or giv) else lit
                if joined:
                    out.append(joined)
        return out
    return []


def _parse_crossref_work(msg: dict[str, Any]) -> dict[str, Any]:
    authors: list[str] = []
    author_structured: list[dict[str, str]] = []
    for a in msg.get("author") or []:
        family = _collapse_ws(str(a.get("family") or ""))
        given = _collapse_ws(str(a.get("given") or ""))
        if family and given:
            authors.append(f"{family} {given}")
            author_structured.append({"family": family, "given": given})
        elif family or given:
            val = family or given
            authors.append(val)
            author_structured.append({"family": family, "given": given})
        elif a.get("name"):
            lit = _collapse_ws(str(a["name"]))
            authors.append(lit)
            author_structured.append({"literal": lit})

    title = _merge_title_subtitle(msg.get("title"), msg.get("subtitle"))
    journal_list = msg.get("container-title") or []
    journal = _collapse_ws(journal_list[0]) if journal_list else ""

    year = ""
    for key in ("published-print", "published-online", "issued", "created"):
        parts = (msg.get(key) or {}).get("date-parts") or []
        if parts and parts[0] and parts[0][0] is not None:
            cand = str(parts[0][0]).strip()
            if re.fullmatch(r"\d{4}", cand):
                year = cand
                break

    ctype = str(msg.get("type") or "journal-article")
    publisher = _collapse_ws(str(msg.get("publisher") or ""))
    address = _collapse_ws(str(msg.get("publisher-location") or ""))
    url_val = _collapse_ws(str(msg.get("URL") or ""))
    booktitle = journal if ctype in {"proceedings-article", "book-chapter"} else ""

    return {
        "doi": str(msg.get("DOI") or ""),
        "title": title,
        "authors": authors,
        "author_structured": author_structured,
        "journal": journal,
        "booktitle": booktitle,
        "publisher": publisher,
        "address": address,
        "school": "",
        "url": url_val,
        "year": year,
        "volume": str(msg.get("volume") or ""),
        "issue": str(msg.get("issue") or ""),
        "pages": str(msg.get("page") or ""),
        "type": ctype,
    }


def detect_missing_fields(meta: dict[str, Any]) -> list[str]:
    missing: list[str] = []
    if not (_normalize_authors_list(meta) or meta.get("author_structured")):
        missing.append("authors")
    if not str(meta.get("title") or "").strip():
        missing.append("title")

    gbt_code = _resolve_gbt_type_code(meta)
    if gbt_code == "D":
        if not (str(meta.get("school") or "").strip() or str(meta.get("institution") or "").strip() or str(meta.get("journal") or "").strip()):
            missing.append("school")
    elif gbt_code == "C":
        if not (str(meta.get("booktitle") or "").strip() or str(meta.get("journal") or "").strip()):
            missing.append("booktitle")
    elif gbt_code == "M":
        if not (str(meta.get("publisher") or "").strip() or str(meta.get("journal") or "").strip()):
            missing.append("publisher")
    elif gbt_code == "EB/OL":
        if not (str(meta.get("url") or "").strip() or str(meta.get("doi") or "").strip()):
            missing.append("url")
    else:
        if not str(meta.get("journal") or "").strip():
            missing.append("journal")

    year_val = str(meta.get("year") or "").strip()
    if not year_val or year_val.lower() == "none":
        missing.append("year")
    return missing


def _clean_double_punct(text: str) -> str:
    # 清理误拼接产生的 ". ." 或连续双句点（同时保护省略号 "..." 与 URL）
    text = re.sub(r"\.\s+\.", ".", text)
    text = re.sub(r"(?<!\.)\.\.(?!\.)", ".", text)
    text = re.sub(r"\s{2,}", " ", text)
    return text.strip()


def _resolve_gbt_type_code(meta: dict[str, Any]) -> str:
    raw = str(meta.get("ref_type") or meta.get("type") or "").strip().lower()
    if raw in {"m", "book", "monograph"}:
        return "M"
    if raw in {"d", "thesis", "phdthesis", "mastersthesis", "dissertation", "thes"}:
        return "D"
    if raw in {"c", "inproceedings", "proceedings-article", "conference", "conf", "cpaper"}:
        return "C"
    if raw in {"eb/ol", "online", "webpage", "elec", "misc"} and (meta.get("url") or raw in {"eb/ol", "online", "webpage", "elec"}):
        return "EB/OL"
    return "J"


def _escape_bibtex_value(val: str) -> str:
    """对 BibTeX 普通字段值中的未转义特殊字符进行转义（保留已有转义与外部大括号）。"""
    out = re.sub(r"(?<!\\)%", r"\%", val)
    out = re.sub(r"(?<!\\)&", r"\&", out)
    out = re.sub(r"(?<!\\)#", r"\#", out)
    return out


def _make_unique_bibtex_key(raw_authors: list[str], year: str, index: int | None, used_keys: set[str] | None) -> str:
    first_tok = raw_authors[0].split(",")[0].split()[0] if raw_authors else ""
    base_name = re.sub(r"[^A-Za-z0-9]", "", first_tok).lower()
    if not base_name:
        base_name = f"ref{index}" if index is not None else "ref"
    yr = re.sub(r"[^0-9]", "", year)[:4] or "nd"
    base_key = f"{base_name}{yr}"
    if used_keys is None:
        return base_key
    cand = base_key
    suffix_idx = 0
    while cand in used_keys:
        if suffix_idx < 26:
            cand = f"{base_key}{chr(ord('a') + suffix_idx)}"
        else:
            cand = f"{base_key}_{suffix_idx - 25}"
        suffix_idx += 1
    used_keys.add(cand)
    return cand


def format_citation(
    meta: dict[str, Any],
    style: str = "gbt7714",
    index: int | None = None,
    used_bibtex_keys: set[str] | None = None,
) -> str:
    """按 GB/T 7714-2015 / APA 7.0 / BibTeX 输出规范参考文献条目（完整保留非期刊字段）。"""
    raw_authors = _normalize_authors_list(meta)
    structured_list = list(meta.get("author_structured") or [])
    if not raw_authors and structured_list:
        raw_authors = [
            f"{a.get('family', '')} {a.get('given', '')}".strip() or a.get("literal", "")
            for a in structured_list
        ]
    if not raw_authors:
        raw_authors = ["Unknown"]

    title_raw = _collapse_ws(str(meta.get("title") or "Untitled"))
    title = title_raw.rstrip(".")
    journal_raw = _collapse_ws(str(meta.get("journal") or ""))
    journal = journal_raw.rstrip(".")
    booktitle_raw = _collapse_ws(str(meta.get("booktitle") or ""))
    booktitle = booktitle_raw.rstrip(".")
    school = _collapse_ws(str(meta.get("school") or meta.get("institution") or "")).rstrip(".")
    publisher = _collapse_ws(str(meta.get("publisher") or "")).rstrip(".")
    address = _collapse_ws(str(meta.get("address") or "")).rstrip(".")
    url_val = _collapse_ws(str(meta.get("url") or ""))
    urldate = _collapse_ws(str(meta.get("urldate") or ""))
    year_raw = _collapse_ws(str(meta.get("year") or ""))
    year = "" if year_raw.lower() == "none" else year_raw
    vol = _collapse_ws(str(meta.get("volume") or ""))
    issue = _collapse_ws(str(meta.get("issue") or ""))
    pages = _collapse_ws(str(meta.get("pages") or ""))
    doi = _collapse_ws(str(meta.get("doi") or ""))
    gbt_code = _resolve_gbt_type_code(meta)
    raw_type = str(meta.get("type") or "").strip().lower()

    if style == "gbt7714":
        prefix = f"[{index}] " if index is not None else ""
        norm_authors: list[str] = []
        for idx_a, name in enumerate(raw_authors):
            st = structured_list[idx_a] if idx_a < len(structured_list) else None
            norm_authors.append(_format_author_gbt7714(name, st))

        if len(norm_authors) > 3:
            is_cjk = any(re.search(r"[\u4e00-\u9fff]", a) for a in norm_authors[:3])
            auth_str = ", ".join(norm_authors[:3]) + (", 等" if is_cjk else ", et al")
        else:
            auth_str = ", ".join(norm_authors)

        core = f"{prefix}{auth_str}. {title}[{gbt_code}]."
        if gbt_code == "D":
            inst = school or publisher or journal
            pub_chunk = f"{address}: {inst}" if (address and inst) else (inst or address)
            tail = ", ".join(p for p in (pub_chunk, year) if p)
            if tail:
                core = f"{core} {tail}."
        elif gbt_code == "M":
            pub = publisher or journal
            pub_chunk = f"{address}: {pub}" if (address and pub) else (pub or address)
            tail = ", ".join(p for p in (pub_chunk, year) if p)
            if pages:
                tail = f"{tail}: {pages}" if tail else pages
            if tail:
                core = f"{core} {tail}."
        elif gbt_code == "C":
            proc = booktitle or journal
            pub_chunk = f"{address}: {publisher}" if (address and publisher) else (publisher or address)
            right = ", ".join(p for p in (pub_chunk, year) if p)
            if pages:
                right = f"{right}: {pages}" if right else pages
            if proc:
                core = f"{prefix}{auth_str}. {title}[C]//{proc}."
                if right:
                    core = f"{core} {right}."
            elif right:
                core = f"{core} {right}."
        elif gbt_code == "EB/OL":
            date_part = f"({year})" if year else ""
            if urldate:
                date_part = f"{date_part}[{urldate}]"
            src = publisher or journal
            pieces = [p for p in (src, date_part, url_val) if p]
            if pieces:
                core = f"{core} {'. '.join(pieces)}."
        else:
            # 期刊 [J]：无卷号有期号时输出「年(期)」；有卷号有期号时输出「年, 卷(期)」（#10）
            year_vol_issue = ""
            if vol and issue:
                year_vol_issue = f"{year}, {vol}({issue})" if year else f"{vol}({issue})"
            elif vol:
                year_vol_issue = f"{year}, {vol}" if year else vol
            elif issue:
                year_vol_issue = f"{year}({issue})" if year else f"({issue})"
            elif year:
                year_vol_issue = year

            tail_parts = [p for p in (journal, year_vol_issue) if p]
            tail = ", ".join(tail_parts)
            if pages:
                tail = f"{tail}: {pages}" if tail else pages
            if tail:
                core = f"{core} {tail}."

        if doi:
            core = f"{core} DOI: {doi}."
        return _clean_double_punct(core)

    if style == "apa7":
        year_disp = year or "n.d."
        apa_authors: list[str] = []
        for idx_a, name in enumerate(raw_authors):
            st = structured_list[idx_a] if idx_a < len(structured_list) else None
            apa_authors.append(_format_author_apa7(name, st))

        if len(apa_authors) == 1:
            auth_str = apa_authors[0]
        elif len(apa_authors) == 2:
            auth_str = f"{apa_authors[0]}, & {apa_authors[1]}"
        elif len(apa_authors) <= 20:
            auth_str = ", ".join(apa_authors[:-1]) + f", & {apa_authors[-1]}"
        else:
            auth_str = ", ".join(apa_authors[:19]) + f", ... {apa_authors[-1]}"

        core = f"{auth_str} ({year_disp}). {title}."
        if gbt_code == "D":
            inst = school or publisher or journal
            deg = "Master's thesis" if "master" in raw_type else "Doctoral dissertation"
            if inst:
                core = f"{auth_str} ({year_disp}). {title} [{deg}, {inst}]."
        elif gbt_code == "M":
            pub = publisher or journal
            if pub:
                core = f"{core} {pub}."
        elif gbt_code == "C":
            proc = booktitle or journal
            if proc:
                pp_part = f" (pp. {pages})" if pages else ""
                core = f"{core} In {proc}{pp_part}."
            if publisher:
                core = f"{core} {publisher}."
        elif gbt_code == "EB/OL":
            if publisher or journal:
                core = f"{core} {publisher or journal}."
            if url_val and not doi:
                core = f"{core} {url_val}"
        else:
            if vol and issue:
                vol_issue = f"{vol}({issue})"
            elif vol:
                vol_issue = vol
            elif issue:
                vol_issue = f"({issue})"
            else:
                vol_issue = ""
            venue_parts = [p for p in (journal, vol_issue, pages) if p]
            venue = ", ".join(venue_parts)
            if venue:
                core = f"{core} {venue}."

        if doi:
            core = f"{core} https://doi.org/{doi}"
        elif url_val and gbt_code != "EB/OL":
            core = f"{core} {url_val}"
        return _clean_double_punct(core)

    if style == "ieee":
        prefix = f"[{index}] " if index is not None else ""
        ieee_authors = [
            _format_author_ieee(name, structured_list[i] if i < len(structured_list) else None)
            for i, name in enumerate(raw_authors)
        ]
        if len(ieee_authors) == 1:
            auth_str = ieee_authors[0]
        elif len(ieee_authors) == 2:
            auth_str = f"{ieee_authors[0]} and {ieee_authors[1]}"
        elif len(ieee_authors) <= 6:
            auth_str = ", ".join(ieee_authors[:-1]) + f", and {ieee_authors[-1]}"
        else:
            auth_str = f"{ieee_authors[0]} et al."

        if gbt_code == "M":
            pub_parts = [p for p in (address, publisher or journal, year) if p]
            tail = ", ".join(pub_parts)
            core = f"{prefix}{auth_str}, {title}" + (f", {tail}" if tail else "") + "."
        elif gbt_code == "D":
            deg = "M.S. thesis" if "master" in raw_type else "Ph.D. dissertation"
            inst = school or publisher or journal
            tail = ", ".join(p for p in (deg, inst, address, year) if p)
            core = f'{prefix}{auth_str}, "{title}," {tail}.'
        elif gbt_code == "C":
            proc = booktitle or journal
            c_parts = [f"in {proc}" if proc else ""]
            if year:
                c_parts.append(year)
            if pages:
                c_parts.append(f"pp. {pages}")
            tail = ", ".join(p for p in c_parts if p)
            core = f'{prefix}{auth_str}, "{title}," {tail}.' if tail else f'{prefix}{auth_str}, "{title}."'
        elif gbt_code == "EB/OL":
            avail = f"[Online]. Available: {url_val}" if url_val else ""
            tail = ", ".join(p for p in (publisher or journal, year) if p)
            core = f'{prefix}{auth_str}, "{title},"' + (f" {tail}." if tail else ".") + (f" {avail}" if avail else "")
        else:
            j_parts = [p for p in (journal,) if p]
            if vol:
                j_parts.append(f"vol. {vol}")
            if issue:
                j_parts.append(f"no. {issue}")
            if pages:
                j_parts.append(f"pp. {pages}")
            if year:
                j_parts.append(year)
            tail = ", ".join(j_parts)
            core = f'{prefix}{auth_str}, "{title}," {tail}.' if tail else f'{prefix}{auth_str}, "{title}."'

        if doi:
            core = f"{core.rstrip('.')}, doi: {doi}."
        return _clean_double_punct(core)

    if style == "bibtex":
        bib_type_map = {
            "J": "article",
            "M": "book",
            "D": "mastersthesis" if "master" in raw_type else "phdthesis",
            "C": "inproceedings",
            "EB/OL": "misc",
        }
        bib_type = bib_type_map.get(gbt_code, "article")
        key = _make_unique_bibtex_key(raw_authors, year, index, used_bibtex_keys)
        lines = [
            f"@{bib_type}{{{key},",
            f"  author    = {{{_escape_bibtex_value(' and '.join(raw_authors))}}},",
            f"  title     = {{{_escape_bibtex_value(title)}}},",
        ]
        if bib_type == "article" and journal_raw:
            lines.append(f"  journal   = {{{_escape_bibtex_value(journal_raw)}}},")
        elif bib_type == "inproceedings":
            if booktitle_raw or journal_raw:
                lines.append(f"  booktitle = {{{_escape_bibtex_value(booktitle_raw or journal_raw)}}},")
            if publisher:
                lines.append(f"  publisher = {{{_escape_bibtex_value(publisher)}}},")
        elif bib_type in {"phdthesis", "mastersthesis"}:
            if school or journal:
                lines.append(f"  school    = {{{_escape_bibtex_value(school or journal)}}},")
        elif bib_type == "book":
            if publisher or journal:
                lines.append(f"  publisher = {{{_escape_bibtex_value(publisher or journal)}}},")
        else:
            if publisher or journal:
                lines.append(f"  howpublished = {{{_escape_bibtex_value(publisher or journal)}}},")
        if address:
            lines.append(f"  address   = {{{_escape_bibtex_value(address)}}},")
        if year:
            lines.append(f"  year      = {{{year}}},")
        if vol:
            lines.append(f"  volume    = {{{vol}}},")
        if issue:
            lines.append(f"  number    = {{{issue}}},")
        if pages:
            lines.append(f"  pages     = {{{pages}}},")
        if doi:
            lines.append(f"  doi       = {{{doi}}},")
        if url_val:
            lines.append(f"  url       = {{{url_val}}},")
        lines.append("}")
        return "\n".join(lines)

    raise ValueError(f"不支持的引用格式: {style}")


def _default_doi_cache_path() -> Path:
    env_dir = (os.environ.get("PAPER_OS_CACHE_DIR") or "").strip()
    base = Path(env_dir) if env_dir else (Path.home() / ".cache" / "paper-os")
    return base / "doi_cache.json"


def _load_doi_cache(cache_path: Path | None) -> dict[str, dict[str, Any]]:
    if cache_path is None or not cache_path.is_file():
        return {}
    try:
        data = json.loads(cache_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def _save_doi_cache(cache_path: Path | None, cache_data: dict[str, dict[str, Any]]) -> None:
    if cache_path is None:
        return
    try:
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(json.dumps(cache_data, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def verify_dois(
    dois: list[str],
    style: str,
    api_base: str = DEFAULT_CROSSREF_BASE,
    mailto: str | None = None,
    *,
    max_workers: int = DEFAULT_DOI_WORKERS,
    use_cache: bool = True,
    cache_path: Path | None = None,
) -> dict[str, Any]:
    # 去重并保持输入顺序
    unique_jobs: list[tuple[int, str, str]] = []
    seen_dois: set[str] = set()
    dedup_skipped = 0
    for raw in dois:
        doi = _clean_doi(raw)
        if not doi:
            continue
        low = doi.lower()
        if low in seen_dois:
            dedup_skipped += 1
            continue
        seen_dois.add(low)
        unique_jobs.append((len(unique_jobs) + 1, raw, doi))

    # 默认仅对官方 Crossref API 或显式传入 cache_path 启用磁盘 TTL 缓存（防止本地测试 mock 污染主目录）
    effective_cache: Path | None = None
    if use_cache:
        if cache_path is not None:
            effective_cache = cache_path
        elif api_base.rstrip("/") == DEFAULT_CROSSREF_BASE.rstrip("/"):
            effective_cache = _default_doi_cache_path()

    cache_store = _load_doi_cache(effective_cache)
    now_ts = time.time()
    cache_hits = 0
    cache_dirty = False
    base_clean = api_base.rstrip("/")

    def _fetch_one(job: tuple[int, str, str]) -> tuple[int, str, str, str, dict[str, Any] | None, str, bool]:
        idx, raw, doi = job
        ckey = f"{base_clean}|{doi.lower()}"
        cached = cache_store.get(ckey)
        if isinstance(cached, dict) and (now_ts - float(cached.get("ts", 0))) <= DOI_CACHE_TTL_SEC:
            c_meta = cached.get("meta")
            if isinstance(c_meta, dict) and (c_meta.get("title") or c_meta.get("doi")):
                return (idx, raw, doi, "VERIFIED", dict(c_meta), "", True)

        url = f"{base_clean}/{urllib.parse.quote(doi, safe='')}"
        try:
            payload = _http_get_json(url, service_name="Crossref", mailto=mailto)
            if not isinstance(payload, dict):
                raise ValueError("API 返回非 JSON 对象")
            msg = payload.get("message") if "message" in payload else payload
            if not isinstance(msg, dict) or not msg or not (msg.get("title") or msg.get("DOI")):
                return (idx, raw, doi, "INVALID_RESPONSE", None, "[待核验] API 返回空响应或缺少有效书目字段", False)
            meta = _parse_crossref_work(msg)
            if not meta.get("doi"):
                meta["doi"] = doi
            return (idx, raw, doi, "VERIFIED", meta, "", False)
        except urllib.error.HTTPError as exc:
            status = "NOT_FOUND" if exc.code == 404 else f"HTTP_{exc.code}"
            return (idx, raw, doi, status, None, "[待核验] Crossref 未匹配该 DOI", False)
        except Exception as exc:
            return (idx, raw, doi, "ERROR", None, f"[待核验] 请求异常: {exc}", False)

    workers = max(1, min(12, int(max_workers), max(len(unique_jobs), 1)))
    if workers == 1 or len(unique_jobs) <= 1:
        fetched = [_fetch_one(j) for j in unique_jobs]
    else:
        with ThreadPoolExecutor(max_workers=workers) as ex:
            fetched = list(ex.map(_fetch_one, unique_jobs))

    items: list[dict[str, Any]] = []
    verified_cnt = 0
    used_bibtex_keys: set[str] = set()
    for idx, raw, doi, status, meta, note, from_cache in fetched:
        if from_cache:
            cache_hits += 1
        if status == "VERIFIED" and meta is not None:
            if effective_cache is not None and not from_cache:
                cache_store[f"{base_clean}|{doi.lower()}"] = {"ts": now_ts, "meta": meta}
                cache_dirty = True
            formatted = format_citation(meta, style=style, index=idx, used_bibtex_keys=used_bibtex_keys)
            missing = detect_missing_fields(meta)
            verified_cnt += 1
            items.append(
                {
                    "input": raw,
                    "doi": doi,
                    "status": "VERIFIED",
                    "cached": from_cache,
                    "meta": meta,
                    "formatted": formatted,
                    "missing_fields": missing,
                }
            )
        else:
            items.append({"input": raw, "doi": doi, "status": status, "note": note})

    if cache_dirty:
        _save_doi_cache(effective_cache, cache_store)

    return {
        "style": style,
        "total": len(items),
        "verified": verified_cnt,
        "unverified": len(items) - verified_cnt,
        "deduplicated_skipped": dedup_skipped,
        "cache_hits": cache_hits,
        "items": items,
    }


def _openalex_name_to_structured(display_name: str) -> dict[str, str]:
    s = _collapse_ws(display_name)
    if not s or re.search(r"[\u4e00-\u9fff]", s):
        return {"literal": s}
    parts = s.split()
    if len(parts) == 1:
        return {"family": parts[0], "given": ""}
    return {"family": parts[-1], "given": " ".join(parts[:-1])}


def _normalize_title_for_match(text: str) -> str:
    s = re.sub(r"[:：\-–—‐,/()（）\[\].?!，。；！？\"'“”‘’]+", " ", text.lower())
    return re.sub(r"\s+", " ", s).strip()


def _tokenize_title(norm_text: str) -> list[str]:
    return re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", norm_text)


def _title_similarity(query: str, title: str) -> float:
    nq = _normalize_title_for_match(query)
    nt = _normalize_title_for_match(title)
    if not nq or not nt:
        return 0.0
    if nq == nt:
        return 1.0

    q_toks = _tokenize_title(nq)
    t_toks = _tokenize_title(nt)
    if not q_toks or not t_toks:
        return round(difflib.SequenceMatcher(None, nq, nt).ratio(), 3)

    q_set, t_set = set(q_toks), set(t_toks)
    inter = len(q_set & t_set)
    prec = inter / len(t_set)
    rec = inter / len(q_set)
    token_f1 = (2.0 * prec * rec / (prec + rec)) if (prec + rec) > 0 else 0.0
    seq_ratio = difflib.SequenceMatcher(None, nq, nt).ratio()
    score = 0.55 * token_f1 + 0.30 * seq_ratio + 0.15 * rec

    # 当用户仅输入简短主标题（如 "E-S-QUAL"）且候选完整包含该短语时给予合理保底
    if len(nq) >= 4 and (nq in nt):
        score = max(score, 0.72 + 0.25 * seq_ratio)
    return round(min(1.0, score), 3)


def _rerank_candidates(
    query: str,
    raw_candidates: list[dict[str, Any]],
    limit: int,
    style: str,
) -> tuple[list[dict[str, Any]], str, list[str]]:
    query_asks_secondary = bool(SECONDARY_WORK_TITLE_RE.search(query))
    scored: list[dict[str, Any]] = []
    for cand in raw_candidates:
        meta = cand["meta"]
        title_str = str(meta.get("title") or "")
        sim = _title_similarity(query, title_str)
        is_secondary = bool(SECONDARY_WORK_TITLE_RE.search(title_str)) and not query_asks_secondary
        # 非请求的综述/勘误/撤稿在重排中适度降权，防止高被引综述压过原始论文
        rank_score = max(0.0, round(sim - (0.08 if is_secondary and sim < 0.98 else 0.0), 3))
        scored.append(
            {
                "cited_by_count": int(cand.get("cited_by_count") or 0),
                "title_similarity": sim,
                "rank_score": rank_score,
                "is_secondary_review": is_secondary,
                "low_match": sim < LOW_MATCH_THRESHOLD,
                "meta": meta,
            }
        )

    # 以调整后匹配度为主导排序（按 0.03 分桶，相近匹配度下再以被引数破平局）
    scored.sort(
        key=lambda x: (
            int(x["rank_score"] >= 0.90),
            round(x["rank_score"] / 0.03),
            x["rank_score"],
            x["title_similarity"],
            x["cited_by_count"],
        ),
        reverse=True,
    )

    top_items: list[dict[str, Any]] = []
    used_bibtex_keys: set[str] = set()
    for idx, item in enumerate(scored[:limit], 1):
        meta = item["meta"]
        top_items.append(
            {
                "rank": idx,
                "cited_by_count": item["cited_by_count"],
                "title_similarity": item["title_similarity"],
                "is_secondary_review": item["is_secondary_review"],
                "low_match": item["low_match"],
                "meta": meta,
                "formatted": format_citation(meta, style=style, index=idx, used_bibtex_keys=used_bibtex_keys),
                "missing_fields": detect_missing_fields(meta),
            }
        )

    warning = ""
    extra_warnings: list[str] = []
    if not top_items:
        warning = "[低匹配度警告] 未检索到任何候选文献，请核对题名或改用 `check-doi`。"
    elif top_items[0]["title_similarity"] < LOW_MATCH_THRESHOLD:
        best_pct = int(round(top_items[0]["title_similarity"] * 100))
        warning = (
            f"[低匹配度警告] 候选与检索题名匹配度过低（最高仅 {best_pct}% < {int(LOW_MATCH_THRESHOLD * 100)}%），"
            "疑似非目标文献，勿直接引用；请核对完整题名或改用 `check-doi`。"
        )
    if top_items and top_items[0].get("is_secondary_review"):
        extra_warnings.append(
            "首位候选疑似综述/评述/勘误类二次文献，如您要查找原始提出论文请核对作者与最早发表年份。"
        )
    return top_items, warning, extra_warnings


def search_by_title(
    query: str,
    limit: int,
    style: str,
    api_base: str = DEFAULT_OPENALEX_BASE,
    mailto: str | None = None,
    api_key: str | None = None,
    fallback_api_base: str | None = None,
    allow_custom_api_key: bool = False,
) -> dict[str, Any]:
    if not isinstance(limit, int) or limit < 1 or limit > 50:
        raise ValueError(f"--limit 必须为 1..50 之间的正整数，当前: {limit}")
    contact = _resolve_contact(mailto)
    key = (api_key or os.environ.get("OPENALEX_API_KEY") or "").strip()
    security_warnings: list[str] = []

    parsed_host = (urllib.parse.urlparse(api_base).hostname or "").lower()
    is_trusted_host = parsed_host in TRUSTED_OPENALEX_HOSTS
    if not is_trusted_host and parsed_host:
        try:
            is_trusted_host = ipaddress.ip_address(parsed_host).is_loopback
        except ValueError:
            is_trusted_host = False
    if key and not is_trusted_host and not allow_custom_api_key:
        key = ""
        msg = (
            f"安全拦截：自定义 --api-base 指向非官方主机 ({parsed_host or api_base})，"
            "已禁止将 OpenAlex API Key 拼入 URL query 防止向第三方泄露（确需发送请显式传 --allow-custom-api-key）。"
        )
        security_warnings.append(msg)
        print(f"[安全提醒] {msg}", file=sys.stderr)

    pool_size = min(25, max(limit * 5, 15))
    q_params: dict[str, str] = {"search": query, "per-page": str(pool_size)}
    if contact:
        q_params["mailto"] = contact
    if key:
        q_params["api_key"] = key
    params = urllib.parse.urlencode(q_params)
    url = f"{api_base.rstrip('/')}?{params}"

    # 仅默认线上地址自动启用 Crossref 降级（避免离线自定义 --api-base 测试误发外网请求）
    effective_fallback = fallback_api_base
    if effective_fallback is None and api_base == DEFAULT_OPENALEX_BASE:
        effective_fallback = DEFAULT_CROSSREF_BASE

    try:
        payload = _http_get_json(url, service_name="OpenAlex", mailto=contact or None)
    except RuntimeError as openalex_exc:
        if not effective_fallback:
            raise
        # Crossref 的 query.bibliographic 同时索引 title + subtitle 等完整字段，避免副标题检索遗漏
        cr_q: dict[str, str] = {"query.bibliographic": query, "rows": str(pool_size)}
        if contact:
            cr_q["mailto"] = contact
        cr_params = urllib.parse.urlencode(cr_q)
        cr_url = f"{effective_fallback.rstrip('/')}?{cr_params}"
        try:
            cr_payload = _http_get_json(cr_url, service_name="Crossref", mailto=contact or None)
        except Exception as cr_exc:
            raise RuntimeError(
                f"{openalex_exc}；自动降级 Crossref 检索同样失败（{cr_exc}），请改用 `check-doi` 或稍后重试。"
            ) from cr_exc

        cr_items = (cr_payload.get("message") or {}).get("items") or []
        raw_cr = [
            {
                "cited_by_count": int(msg.get("is-referenced-by-count") or 0),
                "meta": _parse_crossref_work(msg),
            }
            for msg in cr_items
        ]
        reranked, low_warn, extra_warns = _rerank_candidates(query, raw_cr, limit=limit, style=style)
        out: dict[str, Any] = {
            "query": query,
            "style": style,
            "source": "crossref_fallback",
            "fallback_reason": str(openalex_exc),
            "count": len(reranked),
            "candidates": reranked,
            "warnings": security_warnings + extra_warns,
        }
        if low_warn:
            out["low_match_warning"] = low_warn
        return out

    raw_oa: list[dict[str, Any]] = []
    for w in payload.get("results", []):
        authors = [
            _collapse_ws((a.get("author") or {}).get("display_name", ""))
            for a in (w.get("authorships") or [])
            if (a.get("author") or {}).get("display_name")
        ]
        author_structured = [_openalex_name_to_structured(name) for name in authors]
        loc = w.get("primary_location") or {}
        src = loc.get("source") or {}
        bib = w.get("biblio") or {}
        pages = ""
        if bib.get("first_page") and bib.get("last_page"):
            pages = f"{bib['first_page']}-{bib['last_page']}"
        elif bib.get("first_page"):
            pages = str(bib["first_page"])
        pub_year = w.get("publication_year")
        year_str = str(pub_year) if isinstance(pub_year, int) else ""
        meta = {
            "doi": _clean_doi(str(w.get("doi") or "")),
            "title": _collapse_ws(str(w.get("display_name") or w.get("title") or "")),
            "authors": authors,
            "author_structured": author_structured,
            "journal": _collapse_ws(str(src.get("display_name") or "")),
            "year": year_str,
            "volume": str(bib.get("volume") or ""),
            "issue": str(bib.get("issue") or ""),
            "pages": pages,
        }
        raw_oa.append({"cited_by_count": int(w.get("cited_by_count") or 0), "meta": meta})

    reranked, low_warn, extra_warns = _rerank_candidates(query, raw_oa, limit=limit, style=style)
    out = {
        "query": query,
        "style": style,
        "source": "openalex",
        "count": len(reranked),
        "candidates": reranked,
        "warnings": security_warnings + extra_warns,
    }
    if low_warn:
        out["low_match_warning"] = low_warn
    return out


def _read_text_auto_encoding(path: Path) -> str:
    if not path.is_file():
        raise FileNotFoundError(f"题录文件不存在: {path}")
    text = _common_read_text_auto_encoding(path, strict=True)
    if not text.strip():
        raise ValueError(f"题录文件为空: {path.name}")
    return text


def _split_bibtex_authors(raw: str) -> list[str]:
    if not raw.strip():
        return []
    parts = re.split(r"\s+and\s+|[;；]", raw.strip(), flags=re.IGNORECASE)
    return [_collapse_ws(p) for p in parts if _collapse_ws(p)]


LATEX_ACCENT_MAP = {
    ("'", "a"): "á", ("'", "e"): "é", ("'", "i"): "í", ("'", "o"): "ó", ("'", "u"): "ú",
    ("'", "A"): "Á", ("'", "E"): "É", ("'", "I"): "Í", ("'", "O"): "Ó", ("'", "U"): "Ú",
    ("`", "a"): "à", ("`", "e"): "è", ("`", "i"): "ì", ("`", "o"): "ò", ("`", "u"): "ù",
    ('"', "a"): "ä", ('"', "e"): "ë", ('"', "i"): "ï", ('"', "o"): "ö", ('"', "u"): "ü",
    ('"', "A"): "Ä", ('"', "O"): "Ö", ('"', "U"): "Ü",
    ("~", "n"): "ñ", ("~", "a"): "ã", ("~", "o"): "õ",
    ("^", "a"): "â", ("^", "e"): "ê", ("^", "i"): "î", ("^", "o"): "ô", ("^", "u"): "û",
}


def _unescape_latex(text: str) -> str:
    """温和解码 BibTeX 常见 LaTeX 转义与重音符号，避免损坏标题与作者名。"""
    s = text
    # 常见重音：\'e / {\'e} / \' {e}
    def _rep_accent(m: re.Match[str]) -> str:
        return LATEX_ACCENT_MAP.get((m.group(1), m.group(2)), m.group(2))

    s = re.sub(r"\\(['`\"~^])\{?([A-Za-z])\}?", _rep_accent, s)
    s = re.sub(r"\\c\{([cC])\}", lambda m: "ç" if m.group(1) == "c" else "Ç", s)
    s = s.replace(r"\textendash", "-").replace(r"\textemdash", "—").replace("~", " ")
    for esc, rep in ((r"\&", "&"), (r"\%", "%"), (r"\_", "_"), (r"\$", "$"), (r"\#", "#"), (r"\{", "{"), (r"\}", "}")):
        s = s.replace(esc, rep)
    s = s.replace("{", "").replace("}", "")
    return _collapse_ws(s)


def _read_bibtex_value(body: str, start_idx: int, strings: dict[str, str]) -> tuple[str, int]:
    """解析 BibTeX 字段值（支持 {...} / "..." / @string 宏及 # 拼接）。"""
    blen = len(body)
    i = start_idx
    chunks: list[str] = []
    while i < blen:
        while i < blen and body[i] in " \t\r\n":
            i += 1
        if i >= blen:
            break
        if body[i] == "{":
            d = 0
            s_start = i + 1
            while i < blen:
                if body[i] == "{" and (i == 0 or body[i - 1] != "\\"):
                    d += 1
                elif body[i] == "}" and (i == 0 or body[i - 1] != "\\"):
                    d -= 1
                    if d == 0:
                        break
                i += 1
            chunks.append(body[s_start:i])
            if i < blen:
                i += 1
        elif body[i] == '"':
            s_start = i + 1
            i += 1
            while i < blen and not (body[i] == '"' and body[i - 1] != "\\"):
                i += 1
            chunks.append(body[s_start:i])
            if i < blen:
                i += 1
        else:
            s_start = i
            while i < blen and body[i] not in ",#\r\n}":
                i += 1
            raw_tok = body[s_start:i].strip()
            chunks.append(strings.get(raw_tok.lower(), raw_tok))
        while i < blen and body[i] in " \t\r\n":
            i += 1
        if i < blen and body[i] == "#":
            i += 1
            continue
        break
    return _unescape_latex("".join(chunks)), i


def _parse_bibtex_text(text: str) -> tuple[list[dict[str, Any]], list[str]]:
    records: list[dict[str, Any]] = []
    warnings: list[str] = []
    strings: dict[str, str] = {}
    pos = 0
    n = len(text)
    next_entry_re = re.compile(r"(?m)^@[A-Za-z]+\s*[\{(]")

    while pos < n:
        at = text.find("@", pos)
        if at == -1:
            break
        m = re.match(r"@([A-Za-z]+)\s*([\{(])", text[at:])
        if not m:
            pos = at + 1
            continue
        entry_type = m.group(1).lower()
        open_ch = m.group(2)
        close_ch = "}" if open_ch == "{" else ")"
        open_idx = at + m.start(2)

        # 查找下一个条目起点以防未闭合条目吞掉整文件
        next_m = next_entry_re.search(text, open_idx + 1)
        limit_idx = next_m.start() if next_m else n

        depth = 0
        end_idx = -1
        in_quote = False
        for i in range(open_idx, limit_idx):
            ch = text[i]
            if ch == '"' and (i == 0 or text[i - 1] != "\\"):
                in_quote = not in_quote
            if not in_quote:
                if ch == open_ch:
                    depth += 1
                elif ch == close_ch:
                    depth -= 1
                    if depth == 0:
                        end_idx = i
                        break

        if end_idx == -1:
            # 未闭合条目容错：尝试在该条目边界截断告警并继续解析后续条目
            snippet = _collapse_ws(text[at : min(at + 60, limit_idx)])
            warnings.append(f"检测到未闭合的 BibTeX 条目（已跳至下一条避免拖垮整文件）: {snippet}")
            pos = limit_idx if limit_idx > open_idx + 1 else n
            continue

        block = text[open_idx + 1 : end_idx]
        pos = end_idx + 1

        if entry_type in {"comment", "preamble"}:
            continue
        if entry_type == "string":
            sm = re.match(r"\s*([A-Za-z0-9_\-]+)\s*=\s*", block)
            if sm:
                sname = sm.group(1).lower()
                sval, _ = _read_bibtex_value(block, sm.end(), strings)
                strings[sname] = sval
            continue

        comma = block.find(",")
        body = block[comma + 1 :] if comma != -1 else ""
        fields: dict[str, str] = {}
        i = 0
        blen = len(body)
        while i < blen:
            while i < blen and body[i] in " \t\r\n,":
                i += 1
            fm = re.match(r"([A-Za-z0-9_\-]+)\s*=\s*", body[i:])
            if not fm:
                break
            fname = fm.group(1).lower()
            i += fm.end()
            if i >= blen:
                break
            fval, i = _read_bibtex_value(body, i, strings)
            fields[fname] = fval

        if fields:
            records.append(
                {
                    "doi": _clean_doi(fields.get("doi", "")),
                    "title": fields.get("title", ""),
                    "authors": _split_bibtex_authors(fields.get("author", "")),
                    "journal": fields.get("journal", ""),
                    "booktitle": fields.get("booktitle", ""),
                    "school": fields.get("school", "") or fields.get("institution", ""),
                    "publisher": fields.get("publisher", "") or fields.get("howpublished", ""),
                    "address": fields.get("address", ""),
                    "url": fields.get("url", ""),
                    "urldate": fields.get("urldate", ""),
                    "year": re.sub(r"[^0-9]", "", fields.get("year", ""))[:4],
                    "volume": fields.get("volume", ""),
                    "issue": fields.get("number", "") or fields.get("issue", ""),
                    "pages": fields.get("pages", "").replace("--", "-"),
                    "type": entry_type,
                }
            )
    return records, warnings


def _parse_ris_text(text: str) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    cur: dict[str, Any] = {}
    authors: list[str] = []

    def flush() -> None:
        nonlocal cur, authors
        if cur or authors:
            sp = cur.get("sp", "")
            ep = cur.get("ep", "")
            pages = f"{sp}-{ep}" if (sp and ep) else (sp or cur.get("pages", ""))
            ym = re.search(r"((?:19|20)\d{2})", cur.get("year", ""))
            rtype = str(cur.get("type") or "JOUR").upper()
            journal = cur.get("journal", "")
            booktitle = cur.get("booktitle", "")
            school = cur.get("school", "")
            publisher = cur.get("publisher", "")
            if rtype == "THES" and not school:
                school = publisher or journal
            elif rtype in {"CONF", "CPAPER"} and not booktitle:
                booktitle = journal
            records.append(
                {
                    "doi": _clean_doi(cur.get("doi", "")),
                    "title": cur.get("title", ""),
                    "authors": list(authors),
                    "journal": journal,
                    "booktitle": booktitle,
                    "school": school,
                    "publisher": publisher,
                    "address": cur.get("address", ""),
                    "url": cur.get("url", ""),
                    "urldate": cur.get("urldate", ""),
                    "year": ym.group(1) if ym else "",
                    "volume": cur.get("volume", ""),
                    "issue": cur.get("issue", ""),
                    "pages": pages,
                    "type": rtype,
                }
            )
        cur = {}
        authors = []

    for raw_line in text.splitlines():
        m = re.match(r"^([A-Z0-9]{2})\s*-\s*(.*)$", raw_line.strip())
        if not m:
            continue
        tag, val = m.group(1), _collapse_ws(m.group(2))
        if tag == "TY":
            if cur or authors:
                flush()
            cur["type"] = val
        elif tag == "ER":
            flush()
        elif tag in {"AU", "A1"} and val:
            authors.append(val)
        elif tag in {"TI", "T1"} and val and not cur.get("title"):
            cur["title"] = val
        elif tag in {"JO", "JF", "JA"} and val and not cur.get("journal"):
            cur["journal"] = val
        elif tag == "T2" and val:
            if not cur.get("journal"):
                cur["journal"] = val
            if not cur.get("booktitle"):
                cur["booktitle"] = val
        elif tag == "PB" and val:
            cur["publisher"] = val
            if str(cur.get("type") or "").upper() == "THES":
                cur["school"] = val
        elif tag == "CY" and val:
            cur["address"] = val
        elif tag in {"UR", "L1"} and val and not cur.get("url"):
            cur["url"] = val
        elif tag == "Y2" and val:
            cur["urldate"] = val
        elif tag in {"PY", "Y1", "DA"} and val and not cur.get("year"):
            cur["year"] = val
        elif tag == "VL" and val:
            cur["volume"] = val
        elif tag == "IS" and val:
            cur["issue"] = val
        elif tag == "SP" and val:
            cur["sp"] = val
        elif tag == "EP" and val:
            cur["ep"] = val
        elif tag == "DO" and val:
            cur["doi"] = val
    if cur or authors:
        flush()
    return records


def import_bibliography_file(path: Path, style: str = "gbt7714") -> dict[str, Any]:
    """离线导入知网 CNKI / NoteExpress / Zotero 导出的 .bib / .ris 文件并做完整性审计。"""
    text = _read_text_auto_encoding(path)
    suffix = path.suffix.lower()
    parse_warnings: list[str] = []
    if suffix == ".ris" or (suffix != ".bib" and re.search(r"(?m)^TY\s*-\s*", text)):
        fmt = "ris"
        raw_records = _parse_ris_text(text)
    elif suffix == ".bib" or "@" in text:
        fmt = "bibtex"
        raw_records, parse_warnings = _parse_bibtex_text(text)
    else:
        raise ValueError(f"无法识别的题录导出格式（仅支持 BibTeX .bib 与 RIS/NoteExpress .ris）: {path.name}")

    if not raw_records:
        raise ValueError(f"未在题录文件中解析到任何有效文献条目: {path.name}")

    items: list[dict[str, Any]] = []
    seen_keys: dict[str, int] = {}
    duplicates: list[dict[str, Any]] = []
    incomplete_count = 0
    used_bibtex_keys: set[str] = set()

    for idx, meta in enumerate(raw_records, 1):
        missing = detect_missing_fields(meta)
        if missing:
            incomplete_count += 1
        norm_key = f"{_normalize_title_for_match(meta.get('title', ''))}|{meta.get('year', '')}"
        if meta.get("title") and norm_key in seen_keys:
            duplicates.append({"index": idx, "duplicate_of": seen_keys[norm_key], "title": meta.get("title", "")})
        elif meta.get("title"):
            seen_keys[norm_key] = idx
        items.append(
            {
                "index": idx,
                "meta": meta,
                "formatted": format_citation(meta, style=style, index=idx, used_bibtex_keys=used_bibtex_keys),
                "missing_fields": missing,
                "complete": len(missing) == 0,
            }
        )

    return {
        "file": str(path),
        "input_format": fmt,
        "style": style,
        "total": len(items),
        "complete_count": len(items) - incomplete_count,
        "incomplete_count": incomplete_count,
        "duplicates": duplicates,
        "parse_warnings": parse_warnings,
        "audit_scope_notice": "本审计仅查字段完整性与去重，不核验文献真伪；中文文献真伪请在知网（CNKI）等原始数据库核对，含 DOI 外文文献请另跑 check-doi 核真。",
        "items": items,
    }


def _extract_p_text_clean(p_elem: ET.Element) -> str:
    return extract_paragraph_text(p_elem).strip()


def _extract_docx_paragraphs(path: Path) -> tuple[list[tuple[bool, str]], list[str]]:
    """只读提取 .docx 正文/内容控件(<w:sdt>)/嵌套表格段落及脚注/尾注文本（复用 _common 安全底座）。"""
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在: {path}")
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"无效或已损坏的 .docx 文件（非合法 Zip/OOXML 压缩包）: {path.name}") from exc
    with zf:
        _validate_zip_safety(zf, path.name)
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError(f"无效的 .docx 文件（缺少 word/document.xml）: {path.name}")
        root = safe_xml_fromstring(_safe_zip_read(zf, "word/document.xml"), "word/document.xml")
        note_texts: list[str] = []
        for note_part, note_tag in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
            if note_part not in names:
                continue
            try:
                nroot = safe_xml_fromstring(_safe_zip_read(zf, note_part), note_part)
            except ET.ParseError:
                continue
            for n_el in nroot:
                if _local_name(n_el.tag) != note_tag:
                    continue
                if (n_el.attrib.get(f"{W}type") or "").lower() in {"separator", "continuationseparator", "continuationnotice"}:
                    continue
                for np in n_el.findall(f".//{W}p"):
                    ntxt = _extract_p_text_clean(np)
                    if ntxt:
                        note_texts.append(ntxt)

    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("word/document.xml 缺少 w:body")

    out: list[tuple[bool, str]] = []
    for btype, child, meta in iter_docx_block_elements(body):
        if btype == "p":
            if meta.get("sdt_is_toc"):
                continue
            ppr = child.find(f"{W}pPr")
            style = ""
            if ppr is not None:
                ps = ppr.find(f"{W}pStyle")
                if ps is not None:
                    style = ps.attrib.get(f"{W}val", "")
            out.append((is_heading_paragraph(child, style), _extract_p_text_clean(child)))
        elif btype == "tbl":
            for _, _, _, tc in iter_table_cells_recursive(child):
                for bt, tp, _ in iter_docx_block_elements(tc):
                    if bt == "p":
                        txt = _extract_p_text_clean(tp)
                        if txt:
                            out.append((False, txt))
    return out, note_texts


def _expand_bracket_expr(expr: str) -> list[int]:
    nums: list[int] = []
    for part in re.split(r"[,，]", expr):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(\d+)\s*[-–—]\s*(\d+)$", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if 1 <= a <= b and (b - a) <= 50 and not (1900 <= a <= 2099):
                nums.extend(range(a, b + 1))
        elif part.isdigit():
            val = int(part)
            # 排除 [0] 与四位年份如 [2024] 误判为顺序编码引用
            if val >= 1 and not (1900 <= val <= 2099):
                nums.append(val)
    return nums


def _extract_inline_apa_keys(text: str) -> list[str]:
    keys: list[str] = []
    # 1. 括号内引用，支持分号分隔多条：(Parasuraman et al., 2005; Zhang & Li, 2024)
    for m in PAREN_GROUP_RE.finditer(text):
        inner = m.group(1)
        for seg in re.split(r"[;；]", inner):
            seg = seg.strip()
            if not seg:
                continue
            me = APA_EN_SEG_RE.match(seg)
            if me:
                auth = me.group(1).lower()
                if auth not in NON_AUTHOR_EN_WORDS:
                    keys.append(f"{auth}, {me.group(2).lower()}")
                continue
            mz = APA_ZH_SEG_RE.match(seg)
            if mz:
                keys.append(f"{mz.group(1)}, {mz.group(2).lower()}")
    # 2. 英文叙述式引用：Parasuraman et al. (2005)
    for m in APA_EN_NARRATIVE_RE.finditer(text):
        auth = m.group(1).lower()
        if auth not in NON_AUTHOR_EN_WORDS:
            keys.append(f"{auth}, {m.group(2).lower()}")
    return keys


def _parse_apa_reference_key(text: str) -> str | None:
    ym = APA_REF_YEAR_RE.search(text)
    if not ym:
        return None
    year = ym.group(1).lower()
    me = APA_REF_EN_AUTHOR_RE.match(text)
    if me:
        return f"{me.group(1).lower()}, {year}"
    mz = APA_REF_ZH_AUTHOR_RE.match(text)
    if mz:
        return f"{mz.group(1)}, {year}"
    return None


def _extract_inline_numeric_citations(text: str) -> list[int]:
    """抽取正文顺序编码引用，排除代码下标（如 x[1]、arr[2]）与年份 [2024]。"""
    found: list[int] = []
    for m in INLINE_CITE_BRACKET_RE.finditer(text):
        start = m.start()
        if start > 0:
            # 排除典型单字母/下划线编程变量下标如 a[1]、x_i[2]（保留中文/标点/多字母英文词后紧跟的引用如 studies[1]）
            prev_word = re.search(r"([A-Za-z_][A-Za-z0-9_]*)$", text[:start])
            if prev_word and (len(prev_word.group(1)) == 1 or "_" in prev_word.group(1)):
                continue
        found.extend(_expand_bracket_expr(m.group(1)))
    return found


def audit_docx_citations(path: Path) -> dict[str, Any]:
    """离线核查 .docx 顺序编码 [1]、APA 著者-出版年以及混排引用与文末参考文献一致性（含表格与脚注）。"""
    paras, note_texts = _extract_docx_paragraphs(path)
    in_refs = False
    has_ref_heading = False
    body_num_citations: Counter[int] = Counter()
    body_apa_citations: Counter[str] = Counter()
    ref_numbers: list[int] = []
    ref_apa_keys: list[str] = []
    ref_raw_lines: list[str] = []
    unverified_marks: list[str] = []

    for is_heading, text in paras:
        if not text:
            continue
        if REF_SECTION_HEADING_RE.fullmatch(text):
            in_refs = True
            has_ref_heading = True
            continue
        if in_refs and (
            (is_heading and not REF_SECTION_HEADING_RE.fullmatch(text))
            or END_REF_SECTION_RE.fullmatch(text)
        ):
            in_refs = False

        if "[待核验]" in text or "【待核验】" in text:
            unverified_marks.append(text[:60])

        if not in_refs:
            for num in _extract_inline_numeric_citations(text):
                body_num_citations[num] += 1
            for apa_key in _extract_inline_apa_keys(text):
                body_apa_citations[apa_key] += 1
        else:
            ref_raw_lines.append(text)
            m = REF_LINE_NUM_RE.match(text)
            if m:
                ref_numbers.append(int(m.group(1) or m.group(2)))
            else:
                apa_k = _parse_apa_reference_key(text)
                if apa_k:
                    ref_apa_keys.append(apa_k)

    for ntxt in note_texts:
        if "[待核验]" in ntxt or "【待核验】" in ntxt:
            unverified_marks.append(ntxt[:60])
        for num in _extract_inline_numeric_citations(ntxt):
            body_num_citations[num] += 1
        for apa_key in _extract_inline_apa_keys(ntxt):
            body_apa_citations[apa_key] += 1

    has_num = bool(body_num_citations or ref_numbers)
    has_apa = bool(body_apa_citations or ref_apa_keys)

    if not has_num and not has_apa:
        failures = [
            f"检测到参考文献节（{len(ref_raw_lines)} 行），但既不符合顺序编码制 [n] 也不符合 APA 著者-出版年制，未完成有效审计"
            if (has_ref_heading and ref_raw_lines)
            else "未检测到任何可审计的顺序编码 [n] 或 APA 著者-出版年引用与参考文献条目，禁止空转 PASS"
        ]
        if unverified_marks:
            failures.append(f"文档仍残留 {len(unverified_marks)} 处 [待核验] 标记")
        return {
            "file": str(path),
            "citation_system": "unknown",
            "passed": False,
            "summary": {
                "inline_unique_cited": 0,
                "inline_total_mentions": 0,
                "references_listed": 0,
                "dangling_citations": [],
                "uncited_references": [],
                "duplicate_ref_numbers": [],
                "missing_sequence_numbers": [],
                "unverified_markers_count": len(unverified_marks),
            },
            "failures": failures,
            "warnings": [],
        }

    # 统一双轨汇总（消除 mixed / numeric / author-year 三份重复逻辑）
    citation_system = "mixed" if (has_num and has_apa) else ("numeric" if has_num else "author-year")
    failures: list[str] = []
    warnings: list[str] = []
    dangling_all: list[Any] = []
    uncited_all: list[Any] = []
    dup_all: list[Any] = []
    missing_seq: list[int] = []

    if has_num and has_apa:
        warnings.append("检测到正文/参考文献混用了顺序编码 [n] 与著者-出版年 (Author, Year) 两种引用体制，请按目标规范统一。")

    if has_num:
        ref_counter = Counter(ref_numbers)
        ref_set, cited_set = set(ref_numbers), set(body_num_citations.keys())
        dangling_num = sorted(cited_set - ref_set)
        uncited_num = sorted(ref_set - cited_set)
        dup_num = sorted(n for n, c in ref_counter.items() if c > 1)
        missing_seq = sorted(set(range(1, max(ref_numbers) + 1)) - ref_set) if ref_numbers else []
        dangling_all.extend(dangling_num)
        uncited_all.extend(uncited_num)
        dup_all.extend(dup_num)
        if dangling_num:
            lbl = "正文顺序编码引用了" if citation_system == "mixed" else "正文引用了"
            failures.append(f"{lbl}参考文献表中不存在的编号: {dangling_num}")
        if dup_num:
            failures.append(f"参考文献表存在重复编号: {dup_num}")
        if missing_seq:
            failures.append(f"参考文献编号存在跳号: {missing_seq}")
        if uncited_num:
            warnings.append(f"顺序编码参考文献中有 {len(uncited_num)} 条未被正文显式引用（孤立文献）: {uncited_num}")

    if has_apa:
        ref_counter_apa = Counter(ref_apa_keys)
        ref_set_apa, cited_set_apa = set(ref_apa_keys), set(body_apa_citations.keys())
        dangling_apa = sorted(cited_set_apa - ref_set_apa)
        uncited_apa = sorted(ref_set_apa - cited_set_apa)
        dup_apa = sorted(k for k, c in ref_counter_apa.items() if c > 1)
        dangling_all.extend(dangling_apa)
        uncited_all.extend(uncited_apa)
        dup_all.extend(dup_apa)
        if dangling_apa:
            failures.append(f"正文引用的著者-出版年条目未在参考文献表找到: {dangling_apa}")
        if dup_apa:
            failures.append(f"参考文献表存在同著者同年份重复条目（请检查是否缺少 a/b 区分）: {dup_apa}")
        if uncited_apa:
            warnings.append(f"著者-出版年参考文献中有 {len(uncited_apa)} 条未被正文显式引用（孤立文献）: {uncited_apa}")
        if citation_system == "author-year":
            unparsed_cnt = len(ref_raw_lines) - len(ref_apa_keys)
            if unparsed_cnt > 0:
                warnings.append(f"参考文献节有 {unparsed_cnt} 行未能按标准 APA 著者-出版年格式解析，请人工复核")

    if unverified_marks:
        failures.append(f"文档仍残留 {len(unverified_marks)} 处 [待核验] 标记")

    return {
        "file": str(path),
        "citation_system": citation_system,
        "passed": len(failures) == 0,
        "summary": {
            "inline_unique_cited": len(body_num_citations) + len(body_apa_citations),
            "inline_total_mentions": sum(body_num_citations.values()) + sum(body_apa_citations.values()),
            "references_listed": len(ref_numbers) + len(ref_apa_keys),
            "dangling_citations": dangling_all,
            "uncited_references": uncited_all,
            "duplicate_ref_numbers": dup_all,
            "missing_sequence_numbers": missing_seq,
            "unverified_markers_count": len(unverified_marks),
        },
        "failures": failures,
        "warnings": warnings,
    }


def _write_out_if_requested(
    data: dict[str, Any],
    out_path: Path | None,
    input_paths: list[Path | None] | None = None,
    *,
    no_clobber: bool = False,
    warn_overwrite: bool = False,
) -> None:
    write_json_out(
        out_path,
        data,
        input_paths=input_paths,
        no_clobber=no_clobber,
        warn_overwrite=warn_overwrite,
        quiet=True,
    )


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="零依赖论文文献真伪核验、格式化与 .docx 交叉引用审计工具")
    sub = p.add_subparsers(dest="command", required=True)

    p_doi = sub.add_parser("check-doi", help="联网只读核验 DOI 真伪并生成规范参考文献（支持并发与本地 TTL 缓存）")
    p_doi.add_argument("dois", nargs="*", help="待核验的一个或多个 DOI")
    p_doi.add_argument("--file", type=Path, default=None, help="每行一个 DOI 的文本文件（自动跳过 # 注释行与重复 DOI）")
    p_doi.add_argument("--style", choices=list(SUPPORTED_STYLES), default="gbt7714")
    p_doi.add_argument("--api-base", default=DEFAULT_CROSSREF_BASE, help="自定义 Crossref API 基址（用于测试/代理）")
    p_doi.add_argument("--mailto", default=None, help="可选：传入你自己的邮箱以进入 Crossref 礼貌池（默认不发送任何个人邮箱，也可设 PAPER_OS_MAILTO）")
    p_doi.add_argument("--workers", type=int, default=DEFAULT_DOI_WORKERS, help=f"并发查询线程数（1..12，默认 {DEFAULT_DOI_WORKERS}）")
    p_doi.add_argument("--no-cache", action="store_true", help="禁用本地 7 天 DOI 元数据缓存，强制联网核验")
    p_doi.add_argument("--cache-file", type=Path, default=None, help="可选：自定义本地 DOI 缓存 JSON 文件路径")
    add_output_args(p_doi)

    p_search = sub.add_parser(
        "search-title",
        help="精确题名检索（适用已知完整论文标题核验 DOI，不适用宽泛主题关键词探索；OpenAlex 限流时自动降级 Crossref 重排）",
        description="精确题名检索：输入已知完整或近完整论文标题以反查真实 DOI 与书目字段（不适用于宽泛主题关键词探索；宽泛检索请先用布尔检索式在知网/Scholar 筛选后再导入 .bib/.ris 或运行 check-doi）。",
    )
    p_search.add_argument("title", help="论文标题关键词")
    p_search.add_argument("--limit", type=int, default=3, help="返回候选上限（1..50，默认 3）")
    p_search.add_argument("--style", choices=list(SUPPORTED_STYLES), default="gbt7714")
    p_search.add_argument("--api-base", default=DEFAULT_OPENALEX_BASE, help="自定义 OpenAlex API 基址")
    p_search.add_argument("--fallback-api-base", default=None, help="自定义降级 Crossref API 基址（测试/代理用）")
    p_search.add_argument("--no-fallback", action="store_true", help="禁用 OpenAlex 429 时的 Crossref 自动降级")
    p_search.add_argument("--mailto", default=None, help="可选：传入你自己的邮箱以进入 OpenAlex / Crossref 礼貌池（默认不发送任何个人邮箱，也可设 PAPER_OS_MAILTO）")
    p_search.add_argument("--api-key", default=None, help="可选 OpenAlex API Key（亦可设环境变量 OPENALEX_API_KEY）")
    p_search.add_argument("--allow-custom-api-key", action="store_true", help="允许向非官方自定义 --api-base 发送 api_key（默认拦截以防泄露）")
    add_output_args(p_search)

    p_aud = sub.add_parser("audit-docx", help="纯离线核查 .docx 顺序编码或 APA 著者-出版年引用一致性")
    p_aud.add_argument("file", type=Path, help="目标 .docx 文件")
    add_output_args(p_aud)

    p_fmt = sub.add_parser("format", help="离线将 JSON 文献列表格式化为 GB/T 7714 / APA 7 / IEEE / BibTeX")
    p_fmt.add_argument("json_file", type=Path, help="包含文献对象数组的 JSON 文件")
    p_fmt.add_argument("--style", choices=list(SUPPORTED_STYLES), default="gbt7714")
    add_output_args(p_fmt)

    p_imp = sub.add_parser("import-bib", help="离线导入知网 CNKI / NoteExpress / Zotero 导出的 .bib / .ris 并审计字段完整性（不核验文献真伪）")
    p_imp.add_argument("bib_file", type=Path, help="输入的 .bib 或 .ris 题录文件（支持 UTF-8 / UTF-16 / GB18030）")
    p_imp.add_argument("--style", choices=list(SUPPORTED_STYLES), default="gbt7714")
    add_output_args(p_imp)

    return p


def main(argv: list[str] | None = None) -> int:
    configure_stdio()

    args = build_parser().parse_args(argv)
    try:
        if args.command == "check-doi":
            _assert_safe_output_path(args.out, [args.file], no_clobber=args.no_clobber)
            dois = list(args.dois)
            if args.file:
                for raw_line in _read_text_auto_encoding(args.file).splitlines():
                    line = raw_line.strip()
                    if not line or line.startswith("#") or line.startswith("//"):
                        continue
                    line = re.sub(r"\s+#.*$", "", line).strip()
                    if line:
                        dois.append(line)
            if not dois:
                raise ValueError("请提供至少一个有效 DOI 或 --file")
            res = verify_dois(
                dois,
                style=args.style,
                api_base=args.api_base,
                mailto=args.mailto,
                max_workers=args.workers,
                use_cache=not args.no_cache,
                cache_path=args.cache_file,
            )
            _write_out_if_requested(res, args.out, [args.file], no_clobber=args.no_clobber)
            dedup_note = f"（已去重 {res['deduplicated_skipped']} 条）" if res.get("deduplicated_skipped") else ""
            cache_note = f" | 缓存命中 {res['cache_hits']}" if res.get("cache_hits") else ""
            print(f"=== DOI 核验摘要 ({res['style']}) | 已核验 {res['verified']}/{res['total']}{dedup_note}{cache_note} ===")
            doi_lines: list[str] = []
            for it in res["items"]:
                if it["status"] == "VERIFIED":
                    miss = it.get("missing_fields") or []
                    miss_note = f" [缺失字段: {', '.join(miss)}]" if miss else ""
                    doi_lines.append(f"  [OK] {it['formatted']}{miss_note}")
                else:
                    doi_lines.append(f"  [{it['status']}] {it['doi']} -> {it.get('note', '[待核验]')}")
            if args.style == "bibtex":
                for ln in doi_lines:
                    print(ln)
            else:
                print_truncated_lines(doi_lines, limit=20, label="核验结果")
            return 0 if res["unverified"] == 0 else 2

        if args.command == "search-title":
            _assert_safe_output_path(args.out, [], no_clobber=args.no_clobber)
            fb = "" if args.no_fallback else args.fallback_api_base
            res = search_by_title(
                args.title,
                limit=args.limit,
                style=args.style,
                api_base=args.api_base,
                mailto=args.mailto,
                api_key=args.api_key,
                fallback_api_base=fb,
                allow_custom_api_key=args.allow_custom_api_key,
            )
            _write_out_if_requested(res, args.out, [], no_clobber=args.no_clobber)
            src_label = "Crossref（OpenAlex 限流自动降级）" if res.get("source") == "crossref_fallback" else "OpenAlex"
            print(f"=== {src_label} 候选检索: \"{res['query']}\" (Top {res['count']}) ===")
            if res.get("low_match_warning"):
                print(f"  [警告 · 非精确匹配] {res['low_match_warning']}")
                print("  [提示] search-title 仅适用于精确题名反查 DOI；宽泛主题探索请先在知网/Scholar 检索筛选后导入 .bib/.ris。")
            for w in res.get("warnings") or []:
                print(f"  [提醒] {w}")
            for c in res["candidates"]:
                sim_pct = int(round(c.get("title_similarity", 0.0) * 100))
                low_tag = " [匹配度偏低·勿直接引用]" if c.get("low_match") else ""
                miss = c.get("missing_fields") or []
                miss_note = f" [缺失字段: {', '.join(miss)}]" if miss else ""
                print(f"  #{c['rank']} (匹配 {sim_pct}%, 被引 {c['cited_by_count']}) {c['formatted']}{low_tag}{miss_note}")
            return 0

        if args.command == "audit-docx":
            _assert_safe_output_path(args.out, [args.file], no_clobber=args.no_clobber)
            res = audit_docx_citations(args.file)
            _write_out_if_requested(res, args.out, [args.file], no_clobber=args.no_clobber)
            s = res["summary"]
            status = "PASS" if res["passed"] else "FAIL"
            print(f"=== DOCX 引用一致性审计 ({res['citation_system']}): {status} ({Path(res['file']).name}) ===")
            print(
                f"正文唯一引用: {s['inline_unique_cited']}（总提及 {s['inline_total_mentions']} 次）| "
                f"文末条目: {s['references_listed']} | 未核验标记: {s['unverified_markers_count']}"
            )
            print_truncated_lines([f"  [阻断] {f}" for f in res["failures"]], limit=12, label="阻断项")
            print_truncated_lines([f"  [提醒] {w}" for w in res["warnings"]], limit=10, label="提醒")
            return 0 if res["passed"] else 2

        if args.command == "format":
            _assert_safe_output_path(args.out, [args.json_file], no_clobber=args.no_clobber)
            raw_obj = json.loads(_read_text_auto_encoding(args.json_file))
            if isinstance(raw_obj, dict):
                records = raw_obj.get("items") if isinstance(raw_obj.get("items"), list) else raw_obj.get("references")
                if not isinstance(records, list):
                    raise ValueError(
                        f"输入 JSON 对象缺少有效的 items / references 数组（禁止静默空转）: {args.json_file.name}"
                    )
            elif isinstance(raw_obj, list):
                records = raw_obj
            else:
                raise ValueError(f"输入 JSON 顶层必须为文献对象数组或含 items 列表的对象: {args.json_file.name}")
            if not records:
                raise ValueError(f"输入 JSON 文献列表为空（0 条记录）: {args.json_file.name}")

            used_bibtex_keys: set[str] = set()
            out_lines: list[str] = []
            display_lines: list[str] = []
            for idx, rec in enumerate(records, 1):
                if not isinstance(rec, dict):
                    raise ValueError(f"第 {idx} 条文献记录不是合法 JSON 对象")
                meta = rec.get("meta", rec)
                formatted = format_citation(meta, style=args.style, index=idx, used_bibtex_keys=used_bibtex_keys)
                missing = detect_missing_fields(meta)
                out_lines.append(formatted)
                if args.style == "bibtex":
                    print(formatted)
                    if missing:
                        print(f"[缺失字段提醒] 第 {idx} 条缺少: {', '.join(missing)}", file=sys.stderr)
                else:
                    display_lines.append(formatted)
                    if missing:
                        display_lines.append(f"  [缺失字段提醒] 第 {idx} 条缺少: {', '.join(missing)}")
            if args.style != "bibtex":
                print_truncated_lines(display_lines, limit=30, label="格式化行", hint="使用 --out 导出完整文献表")
            if args.out is not None:
                args.out.parent.mkdir(parents=True, exist_ok=True)
                args.out.write_text("\n\n".join(out_lines) + "\n", encoding="utf-8")
            return 0

        if args.command == "import-bib":
            _assert_safe_output_path(args.out, [args.bib_file], no_clobber=args.no_clobber)
            res = import_bibliography_file(args.bib_file, style=args.style)
            _write_out_if_requested(res, args.out, [args.bib_file], no_clobber=args.no_clobber)
            print(
                f"=== 离线题录导入与完整性审计 ({res['input_format']} -> {res['style']}) | "
                f"共 {res['total']} 条（完整 {res['complete_count']} / 缺字段 {res['incomplete_count']} / 重复 {len(res['duplicates'])}）==="
            )
            print_truncated_lines(
                [f"  [解析告警] {pw}" for pw in (res.get("parse_warnings") or [])],
                limit=8,
                label="解析告警",
            )
            if args.style == "bibtex":
                for it in res["items"]:
                    print(it["formatted"])
                    if it["missing_fields"]:
                        print(f"[缺失字段提醒] 第 {it['index']} 条缺少: {', '.join(it['missing_fields'])}", file=sys.stderr)
            else:
                imp_lines = [
                    f"  {it['formatted']}" + (f" [缺失字段: {', '.join(it['missing_fields'])}]" if it["missing_fields"] else "")
                    for it in res["items"]
                ]
                print_truncated_lines(imp_lines, limit=20, label="题录条目")
            print_truncated_lines(
                [f"  [重复提醒] 第 {dup['index']} 条与第 {dup['duplicate_of']} 条疑似重复: {dup['title'][:50]}" for dup in res["duplicates"]],
                limit=8,
                label="重复提醒",
            )
            print(f"  [注意] {res['audit_scope_notice']}")
            return 0 if (res["incomplete_count"] == 0 and not res["duplicates"]) else 2

    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
