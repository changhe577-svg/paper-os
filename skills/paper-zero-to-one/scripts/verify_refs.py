#!/usr/bin/env python3
"""
零依赖论文文献真伪核验、国标/国际格式化与 .docx 交叉引用审计工具。

特点：
- 仅使用 Python 3 标准库（urllib / zipfile / xml.etree.ElementTree / re / json）；
- 全程只读，默认向终端输出紧凑摘要（防上下文膨胀），完整明细支持 --out 落盘 JSON；
- 支持 check-doi（Crossref 只读核验）、search-title（OpenAlex 标题检索）、
  audit-docx（纯离线 .docx 正文 [1] 引用与文末参考文献一致性核查）、format（批量格式化）。

协议：MIT License
"""

from __future__ import annotations

import argparse
import json
import re
import sys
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
USER_AGENT = "paper-zero-to-one/3.0 (https://github.com/changhe577-svg/personal-agent-skills)"

# 识别正文中的顺序编码引用，如 [1]、[1,3]、[2-5]、[1, 3–5]
INLINE_CITE_BRACKET_RE = re.compile(r"\[(\d+(?:\s*[-–—]\s*\d+)?(?:\s*[,，]\s*\d+(?:\s*[-–—]\s*\d+)?)*)\]")
# 识别文末参考文献行首编号，如 [1] ... 或 1. ...
REF_LINE_NUM_RE = re.compile(r"^\s*(?:\[(\d+)\]|(\d+)\.)\s+\S")


def _http_get_json(url: str, timeout: int = 12) -> dict[str, Any]:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _clean_doi(raw: str) -> str:
    s = raw.strip()
    s = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", s, flags=re.IGNORECASE)
    s = re.sub(r"^doi:\s*", "", s, flags=re.IGNORECASE)
    return s.strip().rstrip(".")


def _parse_crossref_work(msg: dict[str, Any]) -> dict[str, Any]:
    authors: list[str] = []
    for a in msg.get("author") or []:
        family = (a.get("family") or "").strip()
        given = (a.get("given") or "").strip()
        if family and given:
            authors.append(f"{family} {given}")
        elif family or given:
            authors.append(family or given)
        elif a.get("name"):
            authors.append(str(a["name"]).strip())

    title_list = msg.get("title") or []
    title = title_list[0].strip() if title_list else ""
    journal_list = msg.get("container-title") or []
    journal = journal_list[0].strip() if journal_list else ""

    year = ""
    for key in ("published-print", "published-online", "issued", "created"):
        parts = (msg.get(key) or {}).get("date-parts") or []
        if parts and parts[0]:
            year = str(parts[0][0])
            break

    return {
        "doi": msg.get("DOI", ""),
        "title": title,
        "authors": authors,
        "journal": journal,
        "year": year,
        "volume": str(msg.get("volume") or ""),
        "issue": str(msg.get("issue") or ""),
        "pages": str(msg.get("page") or ""),
        "type": str(msg.get("type") or "journal-article"),
    }


def format_citation(meta: dict[str, Any], style: str = "gbt7714", index: int | None = None) -> str:
    """按 GB/T 7714-2015 / APA 7.0 / BibTeX 输出规范参考文献条目。"""
    authors = meta.get("authors") or ["Unknown"]
    title = (meta.get("title") or "Untitled").rstrip(".")
    journal = meta.get("journal") or ""
    year = str(meta.get("year") or "n.d.")
    vol = str(meta.get("volume") or "")
    issue = str(meta.get("issue") or "")
    pages = str(meta.get("pages") or "")
    doi = str(meta.get("doi") or "")

    if style == "gbt7714":
        prefix = f"[{index}] " if index is not None else ""
        if len(authors) > 3:
            is_cjk = any(re.search(r"[\u4e00-\u9fff]", a) for a in authors[:3])
            auth_str = ", ".join(authors[:3]) + (", 等" if is_cjk else ", et al")
        else:
            auth_str = ", ".join(authors)
        vol_issue = f"{vol}({issue})" if (vol and issue) else vol
        tail_parts = [p for p in [journal, year, vol_issue] if p]
        tail = ", ".join(tail_parts)
        if pages:
            tail = f"{tail}: {pages}" if tail else pages
        doi_part = f" DOI: {doi}." if doi else ""
        return f"{prefix}{auth_str}. {title}[J]. {tail}.{doi_part}".replace("..", ".")

    if style == "apa7":
        if len(authors) == 1:
            auth_str = authors[0]
        elif len(authors) == 2:
            auth_str = f"{authors[0]}, & {authors[1]}"
        elif len(authors) <= 20:
            auth_str = ", ".join(authors[:-1]) + f", & {authors[-1]}"
        else:
            auth_str = ", ".join(authors[:19]) + f", ... {authors[-1]}"
        vol_issue = f"{vol}({issue})" if (vol and issue) else vol
        venue_parts = [p for p in [journal, vol_issue, pages] if p]
        venue = ", ".join(venue_parts)
        doi_url = f" https://doi.org/{doi}" if doi else ""
        return f"{auth_str} ({year}). {title}. {venue}.{doi_url}".replace("..", ".")

    if style == "bibtex":
        first = re.sub(r"[^A-Za-z0-9]", "", authors[0].split()[0]) or "ref"
        key = f"{first.lower()}{year}"
        lines = [
            f"@article{{{key},",
            f"  author  = {{{' and '.join(authors)}}},",
            f"  title   = {{{title}}},",
            f"  journal = {{{journal}}},",
            f"  year    = {{{year}}},",
        ]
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


def verify_dois(dois: list[str], style: str, api_base: str = DEFAULT_CROSSREF_BASE) -> dict[str, Any]:
    items: list[dict[str, Any]] = []
    verified_cnt = 0
    for idx, raw in enumerate(dois, 1):
        doi = _clean_doi(raw)
        if not doi:
            continue
        url = f"{api_base.rstrip('/')}/{urllib.parse.quote(doi, safe='')}"
        try:
            payload = _http_get_json(url)
            msg = payload.get("message", payload)
            meta = _parse_crossref_work(msg)
            if not meta.get("doi"):
                meta["doi"] = doi
            formatted = format_citation(meta, style=style, index=idx)
            verified_cnt += 1
            items.append({"input": raw, "doi": doi, "status": "VERIFIED", "meta": meta, "formatted": formatted})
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


def search_by_title(query: str, limit: int, style: str, api_base: str = DEFAULT_OPENALEX_BASE) -> dict[str, Any]:
    params = urllib.parse.urlencode({"search": query, "per-page": str(limit)})
    url = f"{api_base.rstrip('/')}?{params}"
    payload = _http_get_json(url)
    results: list[dict[str, Any]] = []
    for idx, w in enumerate(payload.get("results", [])[:limit], 1):
        authors = [
            (a.get("author") or {}).get("display_name", "").strip()
            for a in (w.get("authorships") or [])
            if (a.get("author") or {}).get("display_name")
        ]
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
            "title": str(w.get("display_name") or w.get("title") or ""),
            "authors": authors,
            "journal": str(src.get("display_name") or ""),
            "year": str(w.get("publication_year") or ""),
            "volume": str(bib.get("volume") or ""),
            "issue": str(bib.get("issue") or ""),
            "pages": pages,
        }
        results.append(
            {
                "rank": idx,
                "cited_by_count": w.get("cited_by_count", 0),
                "meta": meta,
                "formatted": format_citation(meta, style=style, index=idx),
            }
        )
    return {"query": query, "style": style, "count": len(results), "candidates": results}


def _extract_docx_paragraphs(path: Path) -> list[tuple[bool, str]]:
    """只读提取 .docx 顶层段落 (is_heading, text)，忽略 w:del 删除修订。"""
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在: {path}")
    with zipfile.ZipFile(path, "r") as zf:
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


def audit_docx_citations(path: Path) -> dict[str, Any]:
    """离线核查 .docx 正文 [1] 顺序编码引用与文末参考文献的一致性。"""
    paras = _extract_docx_paragraphs(path)
    in_refs = False
    body_citations: Counter[int] = Counter()
    ref_numbers: list[int] = []
    unverified_marks: list[str] = []

    for is_heading, text in paras:
        if not text:
            continue
        if is_heading and re.fullmatch(r"(?:参考文献|References?)", text, re.IGNORECASE):
            in_refs = True
            continue
        if in_refs and is_heading and not re.search(r"参考文献", text):
            in_refs = False

        if "[待核验]" in text:
            unverified_marks.append(text[:60])

        if not in_refs:
            for m in INLINE_CITE_BRACKET_RE.finditer(text):
                for num in _expand_bracket_expr(m.group(1)):
                    body_citations[num] += 1
        else:
            m = REF_LINE_NUM_RE.match(text)
            if m:
                n = int(m.group(1) or m.group(2))
                ref_numbers.append(n)

    ref_counter = Counter(ref_numbers)
    ref_set = set(ref_numbers)
    cited_set = set(body_citations.keys())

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
        "passed": len(failures) == 0,
        "summary": {
            "inline_unique_cited": len(cited_set),
            "inline_total_mentions": sum(body_citations.values()),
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
    p_doi.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_search = sub.add_parser("search-title", help="通过 OpenAlex 按标题检索真实文献候选")
    p_search.add_argument("title", help="论文标题关键词")
    p_search.add_argument("--limit", type=int, default=3, help="返回候选上限（默认 3）")
    p_search.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")
    p_search.add_argument("--api-base", default=DEFAULT_OPENALEX_BASE, help="自定义 OpenAlex API 基址")
    p_search.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_aud = sub.add_parser("audit-docx", help="纯离线核查 .docx 正文 [1] 引用与文末参考文献一致性")
    p_aud.add_argument("file", type=Path, help="目标 .docx 文件")
    p_aud.add_argument("--out", type=Path, default=None, help="完整结果落盘 JSON 路径")

    p_fmt = sub.add_parser("format", help="离线将 JSON 文献列表格式化为 GB/T 7714 / APA 7 / BibTeX")
    p_fmt.add_argument("json_file", type=Path, help="包含文献对象数组的 JSON 文件")
    p_fmt.add_argument("--style", choices=["gbt7714", "apa7", "bibtex"], default="gbt7714")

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
            res = verify_dois(dois, style=args.style, api_base=args.api_base)
            _write_out_if_requested(res, args.out)
            print(f"=== DOI 核验摘要 ({res['style']}) | 已核验 {res['verified']}/{res['total']} ===")
            for it in res["items"]:
                if it["status"] == "VERIFIED":
                    print(f"  [OK] {it['formatted']}")
                else:
                    print(f"  [{it['status']}] {it['doi']} -> {it.get('note', '[待核验]')}")
            return 0 if res["unverified"] == 0 else 2

        if args.command == "search-title":
            res = search_by_title(args.title, limit=args.limit, style=args.style, api_base=args.api_base)
            _write_out_if_requested(res, args.out)
            print(f"=== OpenAlex 候选检索: \"{res['query']}\" (Top {res['count']}) ===")
            for c in res["candidates"]:
                print(f"  #{c['rank']} (被引 {c['cited_by_count']}) {c['formatted']}")
            return 0

        if args.command == "audit-docx":
            res = audit_docx_citations(args.file)
            _write_out_if_requested(res, args.out)
            s = res["summary"]
            status = "PASS" if res["passed"] else "FAIL"
            print(f"=== DOCX 引用一致性审计: {status} ({Path(res['file']).name}) ===")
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
                print(format_citation(meta, style=args.style, index=idx))
            return 0

    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
