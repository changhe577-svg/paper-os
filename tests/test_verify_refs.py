#!/usr/bin/env python3
"""
paper-zero-to-one 脚本 verify_refs.py 单元测试（纯标准库，100% 离线可复现）。
覆盖：本地 Mock Crossref/OpenAlex API 真伪核验、GB/T 7714-2015 & APA 7 & BibTeX 格式化、
以及离线 .docx 正文 [1] 引用与文末参考文献一致性审计。
"""

from __future__ import annotations

import http.server
import json
import shutil
import subprocess
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
VERIFY_PY = ROOT / "skills" / "paper-zero-to-one" / "scripts" / "verify_refs.py"

W_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
DOC_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def run_cli(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-B", str(VERIFY_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def make_docx(path: Path, paragraphs: list[tuple[str, str]]) -> None:
    parts = []
    for style, text in paragraphs:
        ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
        parts.append(f"<w:p>{ppr}<w:r><w:t>{text}</w:t></w:r></w:p>")
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            f"{W_HEADER}<w:document {DOC_NS}><w:body>{''.join(parts)}<w:sectPr/></w:body></w:document>",
        )


class _MockHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, format: str, *args) -> None:  # noqa: A002
        return

    def do_GET(self) -> None:
        if "10.1038%2Fs41586-021-03819-2" in self.path:
            payload = {
                "message": {
                    "DOI": "10.1038/s41586-021-03819-2",
                    "title": ["Highly accurate protein structure prediction with AlphaFold"],
                    "author": [
                        {"family": "Jumper", "given": "John"},
                        {"family": "Evans", "given": "Richard"},
                        {"family": "Pritzel", "given": "Alexander"},
                        {"family": "Green", "given": "Tim"},
                    ],
                    "container-title": ["Nature"],
                    "published-print": {"date-parts": [[2021, 8, 26]]},
                    "volume": "596",
                    "issue": "7873",
                    "page": "583-589",
                }
            }
            raw = json.dumps(payload).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(raw)
        elif self.path.startswith("/openalex"):
            payload = {
                "results": [
                    {
                        "doi": "https://doi.org/10.48550/arXiv.1706.03762",
                        "display_name": "Attention Is All You Need",
                        "publication_year": 2017,
                        "cited_by_count": 120000,
                        "authorships": [{"author": {"display_name": "Ashish Vaswani"}}],
                        "primary_location": {"source": {"display_name": "NeurIPS"}},
                        "biblio": {"volume": "30", "first_page": "5998", "last_page": "6008"},
                    }
                ]
            }
            raw = json.dumps(payload).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(raw)
        else:
            self.send_response(404)
            self.end_headers()


class TestVerifyRefs(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_verify_refs_"))
        self.server = http.server.ThreadingHTTPServer(("localhost", 0), _MockHandler)
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_check_doi_verified_and_missing_mock_api(self) -> None:
        base = f"http://localhost:{self.port}/works"
        out_json = self.tmp_dir / "verified.json"
        # 单条真 DOI -> 退出码 0，生成 GB/T 7714
        r_ok = run_cli("check-doi", "10.1038/s41586-021-03819-2", "--style", "gbt7714", "--api-base", base, "--out", str(out_json))
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
        self.assertIn("AlphaFold[J]. Nature, 2021, 596(7873): 583-589", r_ok.stdout)
        self.assertIn("et al", r_ok.stdout)

        # 含 1 条假 DOI -> 退出码 2 并标注 [待核验]
        r_bad = run_cli("check-doi", "10.1038/s41586-021-03819-2", "10.9999/fake-doi-000", "--api-base", base)
        self.assertEqual(r_bad.returncode, 2)
        self.assertIn("[待核验]", r_bad.stdout)

    def test_search_title_and_format_styles(self) -> None:
        base = f"http://localhost:{self.port}/openalex"
        r = run_cli("search-title", "Attention Is All You Need", "--style", "apa7", "--api-base", base)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("Ashish Vaswani (2017)", r.stdout)

        # 测试离线 format 输出 BibTeX
        meta_file = self.tmp_dir / "meta.json"
        meta_file.write_text(
            json.dumps([{"authors": ["张三", "李四"], "title": "测试论文", "journal": "管理世界", "year": "2025", "pages": "1-12"}]),
            encoding="utf-8",
        )
        r_bib = run_cli("format", str(meta_file), "--style", "bibtex")
        self.assertEqual(r_bib.returncode, 0, r_bib.stderr)
        self.assertIn("@article{", r_bib.stdout)

    def test_audit_docx_pass_and_fail(self) -> None:
        good = self.tmp_dir / "good.docx"
        make_docx(
            good,
            [
                ("Heading1", "1 引言"),
                ("", "已有研究[1-2]探讨了冷链履约效率，并补充了库存机制[3]。"),
                ("Heading1", "参考文献"),
                ("", "[1] 张三. 冷链履约研究[J]. 管理评论, 2024."),
                ("", "[2] 李四. 生鲜配送优化[J]. 系统工程, 2025."),
                ("", "[3] 王五. 库存周转分析[J]. 商业研究, 2025."),
            ],
        )
        r_ok = run_cli("audit-docx", str(good))
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout)

        bad = self.tmp_dir / "bad.docx"
        make_docx(
            bad,
            [
                ("Heading1", "1 引言"),
                ("", "正文引用了不存在的文献[9]，且遗漏了[3]。"),
                ("Heading1", "参考文献"),
                ("", "[1] 张三. 正常条目[J]. 管理评论, 2024."),
                ("", "[3] 王五. 跳号且未核验 [待核验]"),
            ],
        )
        out_json = self.tmp_dir / "bad_audit.json"
        r_fail = run_cli("audit-docx", str(bad), "--out", str(out_json))
        self.assertEqual(r_fail.returncode, 2)
        d = json.loads(out_json.read_text(encoding="utf-8"))
        self.assertEqual(d["summary"]["dangling_citations"], [9])
        self.assertEqual(d["summary"]["missing_sequence_numbers"], [2])
        self.assertEqual(d["summary"]["unverified_markers_count"], 1)


if __name__ == "__main__":
    unittest.main()
