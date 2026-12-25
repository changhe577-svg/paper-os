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
    sys.stderr.write(
        f"[ERROR] paper-os 脚本需要 Python >= 3.10（当前版本: {sys.version.split()[0]}），请升级 Python 后重试。\n"
    )
    raise SystemExit(1)

import argparse
import difflib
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
from pathlib import Path
from typing import Any

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

DEFAULT_CROSSREF_BASE = "https://api.crossref.org/works"
DEFAULT_OPENALEX_BASE = "https://api.openalex.org/works"
SCRIPT_VERSION = "3.3.0"
REPO_URL = "https://github.com/changhe577-svg/paper-os"
USER_AGENT = f"paper-os/{SCRIPT_VERSION} ({REPO_URL})"

# 识别正文中的顺序编码引用，如 [1]、[1,3]、[2-5]、[1, 3–5]
INLINE_CITE_BRACKET_RE = re.compile(r"\[(\d+(?:\s*[-–—]\s*\d+)?(?:\s*[,，]\s*\d+(?:\s*[-–—]\s*\d+)?)*)\]")
# 识别文末参考文献行首编号，如 [1] ... 或 1. ...
REF_LINE_NUM_RE = re.compile(r"^\s*(?:\[(\d+)\]|(\d+)\.)\s+\S")
# 识别参考文献节标题（容忍尾随中英文冒号与中文间距）
REF_SECTION_HEADING_RE = re.compile(r"^(?:参\s*考\s*文\s*献|References?)\s*[:：]?\s*$", re.IGNORECASE)
LOW_MATCH_THRESHOLD = 0.55

# APA 著者-出版年识别正则
PAREN_GROUP_RE = re.compile(r"[（(]([^()（）\n]{4,160})[)）]")
APA_EN_SEG_RE = re.compile(
    r"^(?:(?:e\.g\.|see|cf\.|cited\s+in|如|见)\s*[,，]?\s*)?"
    r"([A-Z][A-Za-z'\-]+)(?:\s+(?:et\s+al\.?|(?:&|and)\s+[A-Z][A-Za-z'\-]+))?"
    r"\s*,\s*((?:19|20)\d{2}[a-z]?)(?:\s*[,:]\s*(?:pp?\.\s*)?[\d\-–]+)?$"
)
APA_ZH_SEG_RE = re.compile(
    r"^(?:(?:如|见|参见)\s*)?"
    r"([\u4e00-\u9fff]{2,5})(?:等|[、和与&][\u4e00-\u9fff]{2,5})?"
    r"\s*[,，]\s*((?:19|20)\d{2}[a-z]?)$"
)
APA_EN_NARRATIVE_RE = re.compile(
    r"\b([A-Z][A-Za-z'\-]+)(?:\s+et\s+al\.?|\s+(?:&|and)\s+[A-Z][A-Za-z'\-]+)?\s*\(((?:19|20)\d{2}[a-z]?)\)"
)
APA_REF_EN_AUTHOR_RE = re.compile(r"^\s*([A-Z][A-Za-z'\-]+)(?:\s*[,.]|\s+[A-Z])")
APA_REF_ZH_AUTHOR_RE = re.compile(r"^\s*([\u4e00-\u9fff]{2,5})(?:[，,、.\s（(]|等)")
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
    s = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", s, flags=re.IGNORECASE)
    s = re.sub(r"^doi:\s*", "", s, flags=re.IGNORECASE)
    return s.strip().rstrip(".")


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


def _format_author_gbt7714(author: str, structured: dict[str, str] | None = None) -> str:
    """按 GB/T 7714-2015 规范格式化单名作者（中文保留原名，外文统一为 姓 + 名首字母缩写）。"""
    if structured:
        if structured.get("literal"):
            return structured["literal"].strip()
        family = structured.get("family", "").strip()
        given = structured.get("given", "").strip()
        if re.search(r"[\u4e00-\u9fff]", family + given):
            return f"{family}{given}".strip()
        if family and given:
            inits = _given_to_initials(given)
            return f"{family} {inits}".strip() if inits else family
        return family or given

    raw = _collapse_ws(author)
    if not raw or re.search(r"[\u4e00-\u9fff]", raw):
        return raw

    # 格式：Family, Given Middle
    if "," in raw:
        family, given = [p.strip() for p in raw.split(",", 1)]
        inits = _given_to_initials(given)
        return f"{family} {inits}".strip() if inits else family

    parts = raw.split()
    if len(parts) == 1:
        return parts[0]

    # 判断顺序：若首词不含句点且后续词全为缩写或形如 Crossref "Family Given..."，则首词作姓、后词缩写
    family = parts[0].rstrip(",")
    inits = _given_to_initials(" ".join(parts[1:]))
    return f"{family} {inits}".strip() if inits else family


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
        if parts and parts[0]:
            year = str(parts[0][0])
            break

    return {
        "doi": str(msg.get("DOI") or ""),
        "title": title,
        "authors": authors,
        "author_structured": author_structured,
        "journal": journal,
        "year": year,
        "volume": str(msg.get("volume") or ""),
        "issue": str(msg.get("issue") or ""),
        "pages": str(msg.get("page") or ""),
        "type": str(msg.get("type") or "journal-article"),
    }


def detect_missing_fields(meta: dict[str, Any]) -> list[str]:
    missing: list[str] = []
    if not (meta.get("authors") or meta.get("author_structured")):
        missing.append("authors")
    if not str(meta.get("title") or "").strip():
        missing.append("title")
    if not str(meta.get("journal") or "").strip():
        missing.append("journal")
    if not str(meta.get("year") or "").strip():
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
    if raw in {"eb/ol", "online", "webpage", "elec"}:
        return "EB/OL"
    return "J"


def format_citation(meta: dict[str, Any], style: str = "gbt7714", index: int | None = None) -> str:
    """按 GB/T 7714-2015 / APA 7.0 / BibTeX 输出规范参考文献条目。"""
    raw_authors = list(meta.get("authors") or [])
    structured_list = list(meta.get("author_structured") or [])
    if not raw_authors and structured_list:
        raw_authors = [
            f"{a.get('family', '')} {a.get('given', '')}".strip() or a.get("literal", "")
            for a in structured_list
        ]
    if not raw_authors:
        raw_authors = ["Unknown"]

    title = _collapse_ws(str(meta.get("title") or "Untitled")).rstrip(".")
    journal = _collapse_ws(str(meta.get("journal") or "")).rstrip(".")
    year = _collapse_ws(str(meta.get("year") or ""))
    vol = _collapse_ws(str(meta.get("volume") or ""))
    issue = _collapse_ws(str(meta.get("issue") or ""))
    pages = _collapse_ws(str(meta.get("pages") or ""))
    doi = _collapse_ws(str(meta.get("doi") or ""))
    gbt_code = _resolve_gbt_type_code(meta)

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

        # 无卷号有期号时输出「年(期)」；有卷号有期号时输出「年, 卷(期)」（#10）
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

        core = f"{prefix}{auth_str}. {title}[{gbt_code}]."
        if tail:
            core = f"{core} {tail}."
        if doi:
            core = f"{core} DOI: {doi}."
        return _clean_double_punct(core)

    if style == "apa7":
        year_disp = year or "n.d."
        if len(raw_authors) == 1:
            auth_str = raw_authors[0]
        elif len(raw_authors) == 2:
            auth_str = f"{raw_authors[0]}, & {raw_authors[1]}"
        elif len(raw_authors) <= 20:
            auth_str = ", ".join(raw_authors[:-1]) + f", & {raw_authors[-1]}"
        else:
            auth_str = ", ".join(raw_authors[:19]) + f", ... {raw_authors[-1]}"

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
        core = f"{auth_str} ({year_disp}). {title}."
        if venue:
            core = f"{core} {venue}."
        if doi:
            core = f"{core} https://doi.org/{doi}"
        return _clean_double_punct(core)

    if style == "bibtex":
        first = re.sub(r"[^A-Za-z0-9]", "", raw_authors[0].split()[0]) or "ref"
        key = f"{first.lower()}{year or 'nd'}"
        lines = [
            f"@article{{{key},",
            f"  author  = {{{' and '.join(raw_authors)}}},",
            f"  title   = {{{title}}},",
        ]
        if journal:
            lines.append(f"  journal = {{{journal}}},")
        if year:
            lines.append(f"  year    = {{{year}}},")
        if vol:
            lines.append(f"  volume  = {{{vol}}},")
        if issue:
            lines.append(f"  number  = {{{issue}}},")
        if pages:
            lines.append(f"  pages   = {{{pages}}},")
        if doi:
            lines.append(f"  doi     = {{{doi}}},")
        lines.append("}")
        return "\n".join(lines)

    raise ValueError(f"不支持的引用格式: {style}")


def verify_dois(
    dois: list[str],
    style: str,
    api_base: str = DEFAULT_CROSSREF_BASE,
    mailto: str | None = None,
) -> dict[str, Any]:
    items: list[dict[str, Any]] = []
    verified_cnt = 0
    for idx, raw in enumerate(dois, 1):
        doi = _clean_doi(raw)
        if not doi:
            continue
        url = f"{api_base.rstrip('/')}/{urllib.parse.quote(doi, safe='')}"
        try:
            payload = _http_get_json(url, service_name="Crossref", mailto=mailto)
            msg = payload.get("message", payload)
            meta = _parse_crossref_work(msg)
            if not meta.get("doi"):
                meta["doi"] = doi
            formatted = format_citation(meta, style=style, index=idx)
            missing = detect_missing_fields(meta)
            verified_cnt += 1
            items.append(
                {
                    "input": raw,
                    "doi": doi,
                    "status": "VERIFIED",
                    "meta": meta,
                    "formatted": formatted,
                    "missing_fields": missing,
                }
            )
        except urllib.error.HTTPError as exc:
            status = "NOT_FOUND" if exc.code == 404 else f"HTTP_{exc.code}"
            items.append({"input": raw, "doi": doi, "status": status, "note": "[待核验] Crossref 未匹配该 DOI"})
        except Exception as exc:
            items.append({"input": raw, "doi": doi, "status": "ERROR", "note": f"[待核验] 请求异常: {exc}"})

    return {
        "style": style,
        "total": len(items),
        "verified": verified_cnt,
        "unverified": len(items) - verified_cnt,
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
) -> tuple[list[dict[str, Any]], str]:
    scored: list[dict[str, Any]] = []
    for cand in raw_candidates:
        meta = cand["meta"]
        sim = _title_similarity(query, str(meta.get("title") or ""))
        scored.append(
            {
                "cited_by_count": int(cand.get("cited_by_count") or 0),
                "title_similarity": sim,
                "low_match": sim < LOW_MATCH_THRESHOLD,
                "meta": meta,
            }
        )

    # 以题名相似度为主导排序（按 0.03 分桶，相近匹配度下再以被引数破平局）
    scored.sort(
        key=lambda x: (
            int(x["title_similarity"] >= 0.90),
            round(x["title_similarity"] / 0.03),
            x["title_similarity"],
            x["cited_by_count"],
        ),
        reverse=True,
    )

    top_items: list[dict[str, Any]] = []
    for idx, item in enumerate(scored[:limit], 1):
        meta = item["meta"]
        top_items.append(
            {
                "rank": idx,
                "cited_by_count": item["cited_by_count"],
                "title_similarity": item["title_similarity"],
                "low_match": item["low_match"],
                "meta": meta,
                "formatted": format_citation(meta, style=style, index=idx),
                "missing_fields": detect_missing_fields(meta),
            }
        )

    warning = ""
    if not top_items:
        warning = "[低匹配度警告] 未检索到任何候选文献，请核对题名或改用 `check-doi`。"
    elif top_items[0]["title_similarity"] < LOW_MATCH_THRESHOLD:
        best_pct = int(round(top_items[0]["title_similarity"] * 100))
        warning = (
            f"[低匹配度警告] 候选与检索题名匹配度过低（最高仅 {best_pct}% < {int(LOW_MATCH_THRESHOLD * 100)}%），"
            "疑似非目标文献，勿直接引用；请核对完整题名或改用 `check-doi`。"
        )
    return top_items, warning


def search_by_title(
    query: str,
    limit: int,
    style: str,
    api_base: str = DEFAULT_OPENALEX_BASE,
    mailto: str | None = None,
    api_key: str | None = None,
    fallback_api_base: str | None = None,
) -> dict[str, Any]:
    contact = _resolve_contact(mailto)
    key = (api_key or os.environ.get("OPENALEX_API_KEY") or "").strip()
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
        reranked, low_warn = _rerank_candidates(query, raw_cr, limit=limit, style=style)
        out: dict[str, Any] = {
            "query": query,
            "style": style,
            "source": "crossref_fallback",
            "fallback_reason": str(openalex_exc),
            "count": len(reranked),
            "candidates": reranked,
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
        meta = {
            "doi": _clean_doi(str(w.get("doi") or "")),
            "title": _collapse_ws(str(w.get("display_name") or w.get("title") or "")),
            "authors": authors,
            "author_structured": author_structured,
            "journal": _collapse_ws(str(src.get("display_name") or "")),
            "year": str(w.get("publication_year") or ""),
            "volume": str(bib.get("volume") or ""),
            "issue": str(bib.get("issue") or ""),
            "pages": pages,
        }
        raw_oa.append({"cited_by_count": int(w.get("cited_by_count") or 0), "meta": meta})

    reranked, low_warn = _rerank_candidates(query, raw_oa, limit=limit, style=style)
    out = {
        "query": query,
        "style": style,
        "source": "openalex",
        "count": len(reranked),
        "candidates": reranked,
    }
    if low_warn:
        out["low_match_warning"] = low_warn
    return out


def _read_text_auto_encoding(path: Path) -> str:
    if not path.is_file():
        raise FileNotFoundError(f"题录文件不存在: {path}")
    raw = path.read_bytes()
    if not raw.strip():
        raise ValueError(f"题录文件为空: {path.name}")
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"题录文件编码无法识别（非 UTF-8 / GB18030）: {path.name}")


def _split_bibtex_authors(raw: str) -> list[str]:
    if not raw.strip():
        return []
    parts = re.split(r"\s+and\s+|[;；]", raw.strip(), flags=re.IGNORECASE)
    return [_collapse_ws(p) for p in parts if _collapse_ws(p)]


def _parse_bibtex_text(text: str) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    pos = 0
    n = len(text)
    while pos < n:
        at = text.find("@", pos)
        if at == -1:
            break
        m = re.match(r"@([A-Za-z]+)\s*[\{(]\s*([^,\s]+)?\s*,?", text[at:])
        if not m:
            pos = at + 1
            continue
        entry_type = m.group(1).lower()
        if entry_type in {"comment", "preamble", "string"}:
            pos = at + len(m.group(0))
            continue
        open_idx = text.find("{", at)
        if open_idx == -1:
            break
        depth = 0
        end_idx = -1
        for i in range(open_idx, n):
            ch = text[i]
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    end_idx = i
                    break
        if end_idx == -1:
            break
        block = text[open_idx + 1 : end_idx]
        pos = end_idx + 1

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
            if body[i] == "{":
                d = 0
                start = i + 1
                while i < blen:
                    if body[i] == "{":
                        d += 1
                    elif body[i] == "}":
                        d -= 1
                        if d == 0:
                            break
                    i += 1
                fval = body[start:i]
                i += 1
            elif body[i] == '"':
                start = i + 1
                i += 1
                while i < blen and not (body[i] == '"' and body[i - 1] != "\\"):
                    i += 1
                fval = body[start:i]
                i += 1
            else:
                start = i
                while i < blen and body[i] not in ",\r\n}":
                    i += 1
                fval = body[start:i]
            fields[fname] = _collapse_ws(fval.replace("{", "").replace("}", ""))

        if fields:
            journal = fields.get("journal") or fields.get("booktitle") or fields.get("school") or fields.get("publisher") or ""
            records.append(
                {
                    "doi": _clean_doi(fields.get("doi", "")),
                    "title": fields.get("title", ""),
                    "authors": _split_bibtex_authors(fields.get("author", "")),
                    "journal": journal,
                    "year": re.sub(r"[^0-9]", "", fields.get("year", ""))[:4],
                    "volume": fields.get("volume", ""),
                    "issue": fields.get("number", "") or fields.get("issue", ""),
                    "pages": fields.get("pages", "").replace("--", "-"),
                    "type": entry_type,
                }
            )
    return records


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
            records.append(
                {
                    "doi": _clean_doi(cur.get("doi", "")),
                    "title": cur.get("title", ""),
                    "authors": list(authors),
                    "journal": cur.get("journal", ""),
                    "year": ym.group(1) if ym else "",
                    "volume": cur.get("volume", ""),
                    "issue": cur.get("issue", ""),
                    "pages": pages,
                    "type": cur.get("type", "JOUR"),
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
        elif tag in {"JO", "JF", "T2", "JA", "PB"} and val and not cur.get("journal"):
            cur["journal"] = val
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
    if suffix == ".ris" or (suffix != ".bib" and re.search(r"(?m)^TY\s*-\s*", text)):
        fmt = "ris"
        raw_records = _parse_ris_text(text)
    elif suffix == ".bib" or "@" in text:
        fmt = "bibtex"
        raw_records = _parse_bibtex_text(text)
    else:
        raise ValueError(f"无法识别的题录导出格式（仅支持 BibTeX .bib 与 RIS/NoteExpress .ris）: {path.name}")

    if not raw_records:
        raise ValueError(f"未在题录文件中解析到任何有效文献条目: {path.name}")

    items: list[dict[str, Any]] = []
    seen_keys: dict[str, int] = {}
    duplicates: list[dict[str, Any]] = []
    incomplete_count = 0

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
                "formatted": format_citation(meta, style=style, index=idx),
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
        "audit_scope_notice": "本审计仅查字段完整性与去重，不核验文献真伪；中文文献真伪请在知网（CNKI）等原始数据库核对，含 DOI 外文文献请另跑 check-doi 核真。",
        "items": items,
    }


def _extract_docx_paragraphs(path: Path) -> list[tuple[bool, str]]:
    """只读提取 .docx 顶层段落 (is_heading, text)，忽略 w:del 删除修订。"""
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在: {path}")
    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"无效或已损坏的 .docx 文件（非合法 Zip/OOXML 压缩包）: {path.name}") from exc
    with zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError(f"无效的 .docx 文件（缺少 word/document.xml）: {path.name}")
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("word/document.xml 缺少 w:body")

    out: list[tuple[bool, str]] = []
    for child in list(body):
        if child.tag != f"{W}p":
            continue
        ppr = child.find(f"{W}pPr")
        style = ""
        has_outline = False
        if ppr is not None:
            ps = ppr.find(f"{W}pStyle")
            if ps is not None:
                style = ps.attrib.get(f"{W}val", "")
            has_outline = ppr.find(f"{W}outlineLvl") is not None
        is_heading = (
            has_outline
            or any(k in style.lower() for k in ("heading", "title"))
            or "标题" in style
        )
        parts: list[str] = []

        def walk(node: ET.Element) -> None:
            lname = node.tag.rsplit("}", 1)[-1]
            if lname in {"del", "delText", "instrText", "pPr", "rPr"}:
                return
            if lname == "t" and node.text:
                parts.append(node.text)
            for c in node:
                walk(c)

        walk(child)
        out.append((is_heading, "".join(parts).strip()))
    return out


def _expand_bracket_expr(expr: str) -> list[int]:
    nums: list[int] = []
    for part in re.split(r"[,，]", expr):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(\d+)\s*[-–—]\s*(\d+)$", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a <= b and (b - a) <= 50:
                nums.extend(range(a, b + 1))
        elif part.isdigit():
            nums.append(int(part))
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


def audit_docx_citations(path: Path) -> dict[str, Any]:
    """离线核查 .docx 顺序编码 [1] 或 APA 著者-出版年引用与文末参考文献一致性。"""
    paras = _extract_docx_paragraphs(path)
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
        if in_refs and is_heading and not REF_SECTION_HEADING_RE.fullmatch(text):
            in_refs = False

        if "[待核验]" in text or "【待核验】" in text:
            unverified_marks.append(text[:60])

        if not in_refs:
            for m in INLINE_CITE_BRACKET_RE.finditer(text):
                for num in _expand_bracket_expr(m.group(1)):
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

    # 判定引用体制（#16：支持顺序编码与 APA 著者-出版年，禁止 0/0 静默假 PASS）
    if body_num_citations or ref_numbers:
        citation_system = "numeric"
        ref_counter = Counter(ref_numbers)
        ref_set = set(ref_numbers)
        cited_set = set(body_num_citations.keys())

        dangling = sorted(cited_set - ref_set)
        uncited = sorted(ref_set - cited_set)
        duplicates = sorted(n for n, c in ref_counter.items() if c > 1)
        missing_seq: list[int] = []
        if ref_numbers:
            expected_max = max(ref_numbers)
            missing_seq = sorted(set(range(1, expected_max + 1)) - ref_set)

        failures: list[str] = []
        if dangling:
            failures.append(f"正文引用了参考文献表中不存在的编号: {dangling}")
        if duplicates:
            failures.append(f"参考文献表存在重复编号: {duplicates}")
        if missing_seq:
            failures.append(f"参考文献编号存在跳号: {missing_seq}")
        if unverified_marks:
            failures.append(f"文档仍残留 {len(unverified_marks)} 处 [待核验] 标记")

        warnings: list[str] = []
        if uncited:
            warnings.append(f"参考文献中有 {len(uncited)} 条未在正文显式引用（孤立文献）: {uncited}")

        return {
            "file": str(path),
            "citation_system": citation_system,
            "passed": len(failures) == 0,
            "summary": {
                "inline_unique_cited": len(cited_set),
                "inline_total_mentions": sum(body_num_citations.values()),
                "references_listed": len(ref_numbers),
                "dangling_citations": dangling,
                "uncited_references": uncited,
                "duplicate_ref_numbers": duplicates,
                "missing_sequence_numbers": missing_seq,
                "unverified_markers_count": len(unverified_marks),
            },
            "failures": failures,
            "warnings": warnings,
        }

    if body_apa_citations or ref_apa_keys:
        citation_system = "author-year"
        ref_counter_apa = Counter(ref_apa_keys)
        ref_set_apa = set(ref_apa_keys)
        cited_set_apa = set(body_apa_citations.keys())

        dangling_apa = sorted(cited_set_apa - ref_set_apa)
        uncited_apa = sorted(ref_set_apa - cited_set_apa)
        dup_apa = sorted(k for k, c in ref_counter_apa.items() if c > 1)

        failures = []
        if dangling_apa:
            failures.append(f"正文引用的著者-出版年条目未在参考文献表找到: {dangling_apa}")
        if dup_apa:
            failures.append(f"参考文献表存在同著者同年份重复条目（请检查是否缺少 a/b 区分）: {dup_apa}")
        if unverified_marks:
            failures.append(f"文档仍残留 {len(unverified_marks)} 处 [待核验] 标记")

        warnings = []
        if uncited_apa:
            warnings.append(f"参考文献中有 {len(uncited_apa)} 条未在正文显式引用（孤立文献）: {uncited_apa}")
        unparsed_cnt = len(ref_raw_lines) - len(ref_apa_keys)
        if unparsed_cnt > 0:
            warnings.append(f"参考文献节有 {unparsed_cnt} 行未能按标准 APA 著者-出版年格式解析，请人工复核")

        return {
            "file": str(path),
            "citation_system": citation_system,
            "passed": len(failures) == 0,
            "summary": {
                "inline_unique_cited": len(cited_set_apa),
                "inline_total_mentions": sum(body_apa_citations.values()),
                "references_listed": len(ref_apa_keys),
                "dangling_citations": dangling_apa,
                "uncited_references": uncited_apa,
                "duplicate_ref_numbers": dup_apa,
                "missing_sequence_numbers": [],
                "unverified_markers_count": len(unverified_marks),
            },
            "failures": failures,
            "warnings": warnings,
        }

    # 既无顺序编码也无 APA 著者-出版年条目：禁止假 PASS
    failures = []
    if has_ref_heading and ref_raw_lines:
        failures.append(
            f"检测到参考文献节（{len(ref_raw_lines)} 行），但既不符合顺序编码制 [n] 也不符合 APA 著者-出版年制，未完成有效审计"
        )
    else:
        failures.append("未检测到任何可审计的顺序编码 [n] 或 APA 著者-出版年引用与参考文献条目，禁止空转 PASS")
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


def _write_out_if_requested(data: dict[str, Any], out_path: Path | None) -> None:
    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="零依赖论文文献真伪核验、格式化与 .docx 交叉引用审计工具")
    sub = p.add_subparsers(dest="command", required=True)

    p_doi = sub.add_parser("check-doi", help="联网只读核验 DOI 真伪并生成规范参考文献")
    p_doi.add_argument("dois", nargs="*", help="待核验的一个或多个 DOI")
    p_doi.add_argument("--file", type=Path, default=None, help="每行一个 DOI 的文本文件")
    p_doi.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")
    p_doi.add_argument("--api-base", default=DEFAULT_CROSSREF_BASE, help="自定义 Crossref API 基址（用于测试/代理）")
    p_doi.add_argument("--mailto", default=None, help="可选：传入你自己的邮箱以进入 Crossref 礼貌池（默认不发送任何个人邮箱，也可设 PAPER_OS_MAILTO）")
    p_doi.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_search = sub.add_parser(
        "search-title",
        help="精确题名检索（适用已知完整论文标题核验 DOI，不适用宽泛主题关键词探索；OpenAlex 限流时自动降级 Crossref 重排）",
        description="精确题名检索：输入已知完整或近完整论文标题以反查真实 DOI 与书目字段（不适用于宽泛主题关键词探索；宽泛检索请先用布尔检索式在知网/Scholar 筛选后再导入 .bib/.ris 或运行 check-doi）。",
    )
    p_search.add_argument("title", help="论文标题关键词")
    p_search.add_argument("--limit", type=int, default=3, help="返回候选上限（默认 3）")
    p_search.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")
    p_search.add_argument("--api-base", default=DEFAULT_OPENALEX_BASE, help="自定义 OpenAlex API 基址")
    p_search.add_argument("--fallback-api-base", default=None, help="自定义降级 Crossref API 基址（测试/代理用）")
    p_search.add_argument("--no-fallback", action="store_true", help="禁用 OpenAlex 429 时的 Crossref 自动降级")
    p_search.add_argument("--mailto", default=None, help="可选：传入你自己的邮箱以进入 OpenAlex / Crossref 礼貌池（默认不发送任何个人邮箱，也可设 PAPER_OS_MAILTO）")
    p_search.add_argument("--api-key", default=None, help="可选 OpenAlex API Key（亦可设环境变量 OPENALEX_API_KEY）")
    p_search.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_aud = sub.add_parser("audit-docx", help="纯离线核查 .docx 顺序编码或 APA 著者-出版年引用一致性")
    p_aud.add_argument("file", type=Path, help="目标 .docx 文件")
    p_aud.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_fmt = sub.add_parser("format", help="离线将 JSON 文献列表格式化为 GB/T 7714 / APA 7 / BibTeX")
    p_fmt.add_argument("json_file", type=Path, help="包含文献对象数组的 JSON 文件")
    p_fmt.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")

    p_imp = sub.add_parser("import-bib", help="离线导入知网 CNKI / NoteExpress / Zotero 导出的 .bib / .ris 并审计字段完整性（不核验文献真伪）")
    p_imp.add_argument("bib_file", type=Path, help="输入的 .bib 或 .ris 题录文件（支持 UTF-8 / GB18030）")
    p_imp.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")
    p_imp.add_argument("--out", type=Path, default=None, help="完整结构化题录与审计明细落盘 JSON 路径")

    return p


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

    args = build_parser().parse_args(argv)
    try:
        if args.command == "check-doi":
            dois = list(args.dois)
            if args.file:
                dois.extend(line.strip() for line in args.file.read_text(encoding="utf-8").splitlines() if line.strip())
            if not dois:
                raise ValueError("请提供至少一个 DOI 或 --file")
            res = verify_dois(dois, style=args.style, api_base=args.api_base, mailto=args.mailto)
            _write_out_if_requested(res, args.out)
            print(f"=== DOI 核验摘要 ({res['style']}) | 已核验 {res['verified']}/{res['total']} ===")
            for it in res["items"]:
                if it["status"] == "VERIFIED":
                    miss = it.get("missing_fields") or []
                    miss_note = f" [缺失字段: {', '.join(miss)}]" if miss else ""
                    print(f"  [OK] {it['formatted']}{miss_note}")
                else:
                    print(f"  [{it['status']}] {it['doi']} -> {it.get('note', '[待核验]')}")
            return 0 if res["unverified"] == 0 else 2

        if args.command == "search-title":
            fb = "" if args.no_fallback else args.fallback_api_base
            res = search_by_title(
                args.title,
                limit=args.limit,
                style=args.style,
                api_base=args.api_base,
                mailto=args.mailto,
                api_key=args.api_key,
                fallback_api_base=fb,
            )
            _write_out_if_requested(res, args.out)
            src_label = "Crossref（OpenAlex 限流自动降级）" if res.get("source") == "crossref_fallback" else "OpenAlex"
            print(f"=== {src_label} 候选检索: \"{res['query']}\" (Top {res['count']}) ===")
            if res.get("low_match_warning"):
                print(f"  [警告 · 非精确匹配] {res['low_match_warning']}")
                print("  [提示] search-title 仅适用于精确题名反查 DOI；宽泛主题探索请先在知网/Scholar 检索筛选后导入 .bib/.ris。")
            for c in res["candidates"]:
                sim_pct = int(round(c.get("title_similarity", 0.0) * 100))
                low_tag = " [匹配度偏低·勿直接引用]" if c.get("low_match") else ""
                miss = c.get("missing_fields") or []
                miss_note = f" [缺失字段: {', '.join(miss)}]" if miss else ""
                print(f"  #{c['rank']} (匹配 {sim_pct}%, 被引 {c['cited_by_count']}) {c['formatted']}{low_tag}{miss_note}")
            return 0

        if args.command == "audit-docx":
            res = audit_docx_citations(args.file)
            _write_out_if_requested(res, args.out)
            s = res["summary"]
            status = "PASS" if res["passed"] else "FAIL"
            print(f"=== DOCX 引用一致性审计 ({res['citation_system']}): {status} ({Path(res['file']).name}) ===")
            print(
                f"正文唯一引用: {s['inline_unique_cited']}（总提及 {s['inline_total_mentions']} 次）| "
                f"文末条目: {s['references_listed']} | 未核验标记: {s['unverified_markers_count']}"
            )
            for f in res["failures"]:
                print(f"  [阻断] {f}")
            for w in res["warnings"]:
                print(f"  [提醒] {w}")
            return 0 if res["passed"] else 2

        if args.command == "format":
            records = json.loads(args.json_file.read_text(encoding="utf-8"))
            if isinstance(records, dict):
                records = records.get("items", records.get("references", []))
            for idx, rec in enumerate(records, 1):
                meta = rec.get("meta", rec)
                formatted = format_citation(meta, style=args.style, index=idx)
                missing = detect_missing_fields(meta)
                print(formatted)
                if missing:
                    msg = f"[缺失字段提醒] 第 {idx} 条缺少: {', '.join(missing)}"
                    if args.style == "bibtex":
                        print(msg, file=sys.stderr)
                    else:
                        print(f"  {msg}")
            return 0

        if args.command == "import-bib":
            res = import_bibliography_file(args.bib_file, style=args.style)
            _write_out_if_requested(res, args.out)
            print(
                f"=== 离线题录导入与完整性审计 ({res['input_format']} -> {res['style']}) | "
                f"共 {res['total']} 条（完整 {res['complete_count']} / 缺字段 {res['incomplete_count']} / 重复 {len(res['duplicates'])}）==="
            )
            for it in res["items"]:
                miss = it["missing_fields"]
                if args.style == "bibtex":
                    print(it["formatted"])
                    if miss:
                        print(f"[缺失字段提醒] 第 {it['index']} 条缺少: {', '.join(miss)}", file=sys.stderr)
                else:
                    miss_tag = f" [缺失字段: {', '.join(miss)}]" if miss else ""
                    print(f"  {it['formatted']}{miss_tag}")
            for dup in res["duplicates"]:
                print(f"  [重复提醒] 第 {dup['index']} 条与第 {dup['duplicate_of']} 条疑似重复: {dup['title'][:50]}")
            print(f"  [注意] {res['audit_scope_notice']}")
            return 0 if (res["incomplete_count"] == 0 and not res["duplicates"]) else 2

    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
