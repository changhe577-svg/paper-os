#!/usr/bin/env python3
"""
paper-os 脚本 verify_refs.py 单元测试（纯标准库，100% 离线可复现）。
覆盖：Crossref 副标题合并、GB/T 7714 外文作者缩写统一、无卷号期号格式化、缺字段无双标点与提示、
OpenAlex mailto + 429 指数退避重试与耗尽提示、以及 .docx 顺序编码与 APA 著者-出版年交叉引用审计。
"""

from __future__ import annotations

import http.server
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.parse
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
VERIFY_PY = ROOT / "skills" / "paper-os" / "scripts" / "verify_refs.py"

W_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
DOC_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def run_cli(*args: str, env_overrides: dict[str, str | None] | None = None) -> subprocess.CompletedProcess[str]:
    env = dict(os.environ)
    env.pop("PAPER_OS_MAILTO", None)
    if env_overrides:
        for k, v in env_overrides.items():
            if v is None:
                env.pop(k, None)
            else:
                env[k] = v
    return subprocess.run(
        [sys.executable, "-B", str(VERIFY_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )


def make_docx(path: Path, paragraphs: list[tuple[str, str]]) -> None:
    parts = []
    for style, text in paragraphs:
        ppr = f'<w:pPr><w:pStyle w:val="{escape(style)}"/></w:pPr>' if style else ""
        parts.append(f"<w:p>{ppr}<w:r><w:t>{escape(text)}</w:t></w:r></w:p>")
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "word/document.xml",
            f"{W_HEADER}<w:document {DOC_NS}><w:body>{''.join(parts)}<w:sectPr/></w:body></w:document>",
        )


class _MockState:
    def __init__(self) -> None:
        self.flaky_hits = 0
        self.always_429_hits = 0
        self.last_openalex_query: dict[str, list[str]] = {}
        self.last_crossref_search_query: dict[str, list[str]] = {}
        self.last_user_agent: str = ""


def _make_handler(state: _MockState):
    class _MockHandler(http.server.BaseHTTPRequestHandler):
        def log_message(self, format: str, *args) -> None:  # noqa: A002
            return

        def do_GET(self) -> None:
            state.last_user_agent = self.headers.get("User-Agent", "")
            parsed = urllib.parse.urlparse(self.path)
            qs = urllib.parse.parse_qs(parsed.query)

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
                self._send_json(200, payload)
            elif "10.1177%2F1094670504271156" in self.path:
                payload = {
                    "message": {
                        "DOI": "10.1177/1094670504271156",
                        "title": ["E-S-QUAL"],
                        "subtitle": ["A Multiple-Item Scale for Assessing Electronic Service Quality"],
                        "author": [
                            {"family": "Parasuraman", "given": "A."},
                            {"family": "Zeithaml", "given": "Valarie A."},
                            {"family": "Malhotra", "given": "Arvind"},
                        ],
                        "container-title": ["Journal of Service Research"],
                        "published-print": {"date-parts": [[2005, 2]]},
                        "volume": "7",
                        "issue": "3",
                        "page": "213-233",
                    }
                }
                self._send_json(200, payload)
            elif "10.9999%2Fempty-200" in self.path:
                self._send_json(200, {})
            elif "10.9999%2Fnone-year" in self.path:
                self._send_json(
                    200,
                    {
                        "message": {
                            "DOI": "10.9999/none-year",
                            "title": ["Paper Without Valid Year"],
                            "author": [{"family": "Smith", "given": "John"}],
                            "container-title": ["Test Journal"],
                            "issued": {"date-parts": [[None]]},
                        }
                    },
                )
            elif parsed.path == "/openalex_review_vs_orig":
                self._send_json(
                    200,
                    {
                        "results": [
                            {
                                "doi": "https://doi.org/10.9999/rev-1",
                                "display_name": "E-S-QUAL: A systematic review of service quality scales",
                                "publication_year": 2022,
                                "cited_by_count": 9000,
                                "authorships": [{"author": {"display_name": "Bob Reviewer"}}],
                                "primary_location": {"source": {"display_name": "Review Journal"}},
                            },
                            {
                                "doi": "https://doi.org/10.1177/1094670504271156",
                                "display_name": "E-S-QUAL: A Multiple-Item Scale for Assessing Electronic Service Quality",
                                "publication_year": 2005,
                                "cited_by_count": 4800,
                                "authorships": [{"author": {"display_name": "A. Parasuraman"}}],
                                "primary_location": {"source": {"display_name": "Journal of Service Research"}},
                            },
                        ]
                    },
                )
            elif parsed.path == "/openalex_flaky":
                state.last_openalex_query = qs
                state.flaky_hits += 1
                if state.flaky_hits <= 2:
                    self.send_response(429)
                    self.send_header("Retry-After", "0")
                    self.send_header("Content-Length", "0")
                    self.end_headers()
                    return
                self._send_json(
                    200,
                    {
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
                    },
                )
            elif parsed.path == "/crossref_search":
                state.last_crossref_search_query = qs
                # 故意把干扰论文排在前两位、把精确匹配的 E-S-QUAL 放第 3 位，验证本地相似度重排
                self._send_json(
                    200,
                    {
                        "message": {
                            "items": [
                                {
                                    "DOI": "10.1016/j.giq.2011.08.011",
                                    "title": ["e-GovQual: A multiple-item scale for assessing e-government service quality"],
                                    "author": [{"family": "Papadomichelaki", "given": "X."}],
                                    "container-title": ["Government Information Quarterly"],
                                    "published-print": {"date-parts": [[2012, 1]]},
                                    "volume": "29",
                                    "issue": "1",
                                    "page": "98-109",
                                    "is-referenced-by-count": 600,
                                },
                                {
                                    "DOI": "10.1108/09564231211208952",
                                    "title": ["EXQ: a multiple-item scale for assessing service experience"],
                                    "author": [{"family": "Klaus", "given": "P."}],
                                    "container-title": ["Journal of Service Management"],
                                    "published-print": {"date-parts": [[2012, 3]]},
                                    "volume": "23",
                                    "issue": "1",
                                    "page": "5-33",
                                    "is-referenced-by-count": 900,
                                },
                                {
                                    "DOI": "10.1177/1094670504271156",
                                    "title": ["E-S-QUAL"],
                                    "subtitle": ["A Multiple-Item Scale for Assessing Electronic Service Quality"],
                                    "author": [
                                        {"family": "Parasuraman", "given": "A."},
                                        {"family": "Zeithaml", "given": "Valarie A."},
                                        {"family": "Malhotra", "given": "Arvind"},
                                    ],
                                    "container-title": ["Journal of Service Research"],
                                    "published-print": {"date-parts": [[2005, 2]]},
                                    "volume": "7",
                                    "issue": "3",
                                    "page": "213-233",
                                    "is-referenced-by-count": 4800,
                                },
                            ]
                        }
                    },
                )
            elif parsed.path == "/crossref_low_match":
                self._send_json(
                    200,
                    {
                        "message": {
                            "items": [
                                {
                                    "DOI": "10.9999/unrelated-1",
                                    "title": ["Completely Unrelated Quantum Mechanics Review"],
                                    "author": [{"family": "Doe", "given": "Jane"}],
                                    "container-title": ["Physics Today"],
                                    "published-print": {"date-parts": [[2020, 1]]},
                                    "is-referenced-by-count": 10,
                                }
                            ]
                        }
                    },
                )
            elif parsed.path == "/openalex_always_429":
                state.last_openalex_query = qs
                state.always_429_hits += 1
                self.send_response(429)
                self.send_header("Retry-After", "0")
                self.send_header("Content-Length", "0")
                self.end_headers()
            elif parsed.path.startswith("/openalex"):
                state.last_openalex_query = qs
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
                self._send_json(200, payload)
            else:
                self.send_response(404)
                self.send_header("Content-Length", "0")
                self.end_headers()

        def _send_json(self, status: int, payload: dict) -> None:
            raw = json.dumps(payload).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

    return _MockHandler


class TestVerifyRefs(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_verify_refs_"))
        self.state = _MockState()
        self.host = socket.gethostbyname("localhost")
        self.server = http.server.ThreadingHTTPServer((self.host, 0), _make_handler(self.state))
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_check_doi_verified_and_missing_mock_api(self) -> None:
        base = f"http://{self.host}:{self.port}/works"
        out_json = self.tmp_dir / "verified.json"
        r_ok = run_cli("check-doi", "10.1038/s41586-021-03819-2", "--style", "gbt7714", "--api-base", base, "--out", str(out_json))
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
        self.assertIn("Jumper J, Evans R, Pritzel A, et al.", r_ok.stdout)
        self.assertIn("AlphaFold[J]. Nature, 2021, 596(7873): 583-589", r_ok.stdout)

        r_bad = run_cli("check-doi", "10.1038/s41586-021-03819-2", "10.9999/fake-doi-000", "--api-base", base)
        self.assertEqual(r_bad.returncode, 2)
        self.assertIn("[待核验]", r_bad.stdout)

    # --- Issue #3: Crossref 副标题合并 + GB/T 7714 外文作者缩写统一 ---
    def test_crossref_subtitle_merge_and_uniform_gbt7714_authors(self) -> None:
        base = f"http://{self.host}:{self.port}/works"
        r = run_cli("check-doi", "10.1177/1094670504271156", "--style", "gbt7714", "--api-base", base)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn(
            "Parasuraman A, Zeithaml V A, Malhotra A.",
            r.stdout,
        )
        self.assertIn(
            "E-S-QUAL: A Multiple-Item Scale for Assessing Electronic Service Quality[J]",
            r.stdout,
        )

    # --- Issue #1 #2 & Issue #2 #2: 默认不发送作者个人邮箱，支持用户自填 --mailto / 环境变量 + 429 重试 ---
    def test_search_title_mailto_retry_and_429_guidance(self) -> None:
        # 1) 两次 429 后第 3 次成功；默认不传 --mailto 时不得附带任何 mailto 或作者邮箱
        flaky_base = f"http://{self.host}:{self.port}/openalex_flaky"
        r_ok = run_cli("search-title", "Attention Is All You Need", "--style", "apa7", "--api-base", flaky_base)
        self.assertEqual(r_ok.returncode, 0, r_ok.stderr)
        self.assertEqual(self.state.flaky_hits, 3)
        self.assertNotIn("mailto", self.state.last_openalex_query)
        self.assertNotIn("mailto:", self.state.last_user_agent)
        self.assertNotIn("@", self.state.last_user_agent)
        self.assertIn("github.com/changhe577-svg/paper-os", self.state.last_user_agent)
        self.assertIn("Vaswani, A. (2017)", r_ok.stdout)

        # 1b) 用户显式传入 --mailto 或设环境变量 PAPER_OS_MAILTO 时才附带其自填邮箱
        oa_base = f"http://{self.host}:{self.port}/openalex"
        r_flag = run_cli(
            "search-title", "Attention Is All You Need", "--api-base", oa_base, "--mailto", "alice@univ.edu"
        )
        self.assertEqual(r_flag.returncode, 0, r_flag.stderr)
        self.assertEqual(self.state.last_openalex_query.get("mailto"), ["alice@univ.edu"])
        self.assertIn("mailto:alice@univ.edu", self.state.last_user_agent)

        r_env = run_cli(
            "search-title", "Attention Is All You Need", "--api-base", oa_base,
            env_overrides={"PAPER_OS_MAILTO": "bob@lab.org"},
        )
        self.assertEqual(r_env.returncode, 0, r_env.stderr)
        self.assertEqual(self.state.last_openalex_query.get("mailto"), ["bob@lab.org"])
        self.assertIn("mailto:bob@lab.org", self.state.last_user_agent)

        # 2) 持续 429 达到重试上限且无降级时返回非零并提示改用 check-doi
        fail_base = f"http://{self.host}:{self.port}/openalex_always_429"
        r_fail = run_cli("search-title", "Rate Limited Query", "--api-base", fail_base)
        self.assertNotEqual(r_fail.returncode, 0)
        self.assertGreaterEqual(self.state.always_429_hits, 4)  # 初次 + 3 次重试
        self.assertIn("check-doi", r_fail.stderr)

        # 3) 持续 429 且配置 Crossref 降级时：走 query.bibliographic + 相似度重排把真论文排到 #1
        cr_fb = f"http://{self.host}:{self.port}/crossref_search"
        out_fb = self.tmp_dir / "cr_fb.json"
        r_fb = run_cli(
            "search-title", "E-S-QUAL A multiple-item scale for assessing electronic service quality",
            "--limit", "2", "--style", "gbt7714",
            "--api-base", fail_base, "--fallback-api-base", cr_fb, "--out", str(out_fb),
        )
        self.assertEqual(r_fb.returncode, 0, r_fb.stdout + r_fb.stderr)
        self.assertIn("Crossref", r_fb.stdout)
        self.assertIn("query.bibliographic", self.state.last_crossref_search_query)
        fb_data = json.loads(out_fb.read_text(encoding="utf-8"))
        self.assertEqual(fb_data["candidates"][0]["meta"]["doi"], "10.1177/1094670504271156")
        self.assertGreaterEqual(fb_data["candidates"][0]["title_similarity"], 0.95)

        # 4) 候选与检索题名相似度过低时必须输出低匹配度警告，防止用户误引
        cr_low = f"http://{self.host}:{self.port}/crossref_low_match"
        r_low = run_cli(
            "search-title", "E-S-QUAL A multiple-item scale for assessing electronic service quality",
            "--api-base", fail_base, "--fallback-api-base", cr_low,
        )
        self.assertEqual(r_low.returncode, 0, r_low.stderr)
        self.assertIn("低匹配度", r_low.stdout)
        self.assertIn("勿直接引用", r_low.stdout)

    def test_search_title_and_format_styles(self) -> None:
        base = f"http://{self.host}:{self.port}/openalex"
        r = run_cli("search-title", "Attention Is All You Need", "--style", "apa7", "--api-base", base)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("Vaswani, A. (2017)", r.stdout)

        meta_file = self.tmp_dir / "meta.json"
        meta_file.write_text(
            json.dumps([{"authors": ["张三", "李四"], "title": "测试论文", "journal": "管理世界", "year": "2025", "pages": "1-12"}]),
            encoding="utf-8",
        )
        r_bib = run_cli("format", str(meta_file), "--style", "bibtex")
        self.assertEqual(r_bib.returncode, 0, r_bib.stderr)
        self.assertIn("@article{", r_bib.stdout)

    # --- Issue #10 & #22: 无卷号保留期号 + 缺字段无双标点并提示 ---
    def test_format_issue_without_volume_and_missing_fields(self) -> None:
        meta_file = self.tmp_dir / "cn_issue.json"
        meta_file.write_text(
            json.dumps(
                [
                    {
                        "authors": ["王明"],
                        "title": "数字零售履约机制研究",
                        "journal": "商业研究",
                        "year": "2023",
                        "volume": "",
                        "issue": "4",
                        "pages": "45-52",
                    },
                    {
                        "authors": ["Smith J"],
                        "title": "A Study",
                    },
                ],
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        r_gbt = run_cli("format", str(meta_file), "--style", "gbt7714")
        self.assertEqual(r_gbt.returncode, 0, r_gbt.stderr)
        self.assertIn("商业研究, 2023(4): 45-52.", r_gbt.stdout)
        self.assertNotIn(". .", r_gbt.stdout)
        self.assertNotIn("..", r_gbt.stdout)
        self.assertTrue("缺失" in r_gbt.stdout or "缺失" in r_gbt.stderr)

        r_apa = run_cli("format", str(meta_file), "--style", "apa7")
        self.assertEqual(r_apa.returncode, 0, r_apa.stderr)
        self.assertNotIn(". .", r_apa.stdout)
        self.assertNotIn("..", r_apa.stdout)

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

    # --- Issue #16: APA 著者-出版年引用核对，禁止 0/0 假 PASS ---
    def test_audit_docx_apa_author_year_detection_and_validation(self) -> None:
        apa_good = self.tmp_dir / "apa_good.docx"
        make_docx(
            apa_good,
            [
                ("Heading1", "1 Introduction"),
                ("", "Service quality scales are widely adopted (Parasuraman et al., 2005; Zhang & Li, 2024)."),
                ("Heading1", "References"),
                ("", "Parasuraman, A., Zeithaml, V. A., & Malhotra, A. (2005). E-S-QUAL. Journal of Service Research, 7(3), 213-233."),
                ("", "Zhang, W., & Li, M. (2024). Cold chain logistics. Management Review, 12(1), 10-20."),
            ],
        )
        out_good = self.tmp_dir / "apa_good.json"
        r_ok = run_cli("audit-docx", str(apa_good), "--out", str(out_good))
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
        dg = json.loads(out_good.read_text(encoding="utf-8"))
        self.assertEqual(dg["citation_system"], "author-year")
        self.assertEqual(dg["summary"]["inline_unique_cited"], 2)
        self.assertEqual(dg["summary"]["references_listed"], 2)

        # APA 含悬空引用 (Missing, 2023) 必须 FAIL
        apa_bad = self.tmp_dir / "apa_bad.docx"
        make_docx(
            apa_bad,
            [
                ("Heading1", "1 Introduction"),
                ("", "Prior work shows strong effects (Parasuraman et al., 2005; Missing, 2023)."),
                ("Heading1", "References"),
                ("", "Parasuraman, A., Zeithaml, V. A., & Malhotra, A. (2005). E-S-QUAL. JSR, 7(3), 213-233."),
            ],
        )
        r_bad = run_cli("audit-docx", str(apa_bad))
        self.assertEqual(r_bad.returncode, 2, r_bad.stdout)
        self.assertIn("FAIL", r_bad.stdout)

        # 只有 APA 正文引用但没有文末参考文献 -> 禁止 0/0 假 PASS
        apa_no_refs = self.tmp_dir / "apa_no_refs.docx"
        make_docx(
            apa_no_refs,
            [
                ("Heading1", "1 引言"),
                ("", "前人研究指出履约速度很关键 (Parasuraman et al., 2005)。"),
            ],
        )
        self.assertEqual(run_cli("audit-docx", str(apa_no_refs)).returncode, 2)

        # 参考文献标题带尾随冒号「参考文献：」/「References:」（含无 Heading 样式独立行）仍能正确识别
        apa_colon = self.tmp_dir / "apa_colon.docx"
        make_docx(
            apa_colon,
            [
                ("Heading1", "1 引言"),
                ("", "服务质量评价已有成熟量表 (Parasuraman et al., 2005)。"),
                ("Heading1", "参考文献："),
                ("", "Parasuraman, A., Zeithaml, V. A., & Malhotra, A. (2005). E-S-QUAL. JSR, 7(3), 213-233."),
            ],
        )
        out_colon = self.tmp_dir / "apa_colon.json"
        r_col = run_cli("audit-docx", str(apa_colon), "--out", str(out_colon))
        self.assertEqual(r_col.returncode, 0, r_col.stdout + r_col.stderr)
        dc = json.loads(out_colon.read_text(encoding="utf-8"))
        self.assertEqual(dc["summary"]["references_listed"], 1)

        # 无 Heading 样式的独立短行「References:」也能识别
        apa_plain_heading = self.tmp_dir / "apa_plain_heading.docx"
        make_docx(
            apa_plain_heading,
            [
                ("", "服务质量研究 (Parasuraman et al., 2005)。"),
                ("", "References:"),
                ("", "Parasuraman, A. (2005). E-S-QUAL. JSR, 7(3), 213-233."),
            ],
        )
        self.assertEqual(run_cli("audit-docx", str(apa_plain_heading)).returncode, 0)

    # --- v3.1.0: 知网 CNKI / NoteExpress / Zotero .bib 与 .ris 离线导入审计 ---
    def test_import_bib_and_ris_cnki_offline_audit(self) -> None:
        bib_content = "\n".join(
            [
                "@article{zhang2024,",
                "  author = {张三 and 李四},",
                "  title = {数字供应链韧性与冷链履约效率研究},",
                "  journal = {管理世界},",
                "  year = {2024},",
                "  number = {4},",
                "  pages = {45--58}",
                "}",
                "@phdthesis{wang2023,",
                "  author = {王五},",
                "  title = {生鲜电商前置仓网络优化研究},",
                "  school = {清华大学},",
                "  year = {2023}",
                "}",
            ]
        )
        bib_path = self.tmp_dir / "cnki.bib"
        bib_path.write_text(bib_content, encoding="utf-8")
        out_bib = self.tmp_dir / "cnki_bib.json"
        r_bib = run_cli("import-bib", str(bib_path), "--style", "gbt7714", "--out", str(out_bib))
        self.assertEqual(r_bib.returncode, 0, r_bib.stdout + r_bib.stderr)
        self.assertIn("管理世界, 2024(4): 45-58.", r_bib.stdout)
        self.assertIn("[D]. 清华大学, 2023.", r_bib.stdout)
        # Issue #4 #6: import-bib 必须显式提示仅审字段完整性、不核验文献真伪
        self.assertIn("不核验文献真伪", r_bib.stdout)
        bib_data = json.loads(out_bib.read_text(encoding="utf-8"))
        self.assertIn("不核验文献真伪", bib_data.get("audit_scope_notice", ""))

        # Issue #4 #5: search-title --help 须明确其精确题名检索定位
        r_st_help = run_cli("search-title", "--help")
        self.assertEqual(r_st_help.returncode, 0)
        self.assertIn("精确题名", r_st_help.stdout)

        # RIS（GB18030 中文编码，含 1 条完整 + 1 条缺年份 + 1 条重复题录）
        ris_text = "\n".join(
            [
                "TY  - JOUR",
                "AU  - 赵六",
                "TI  - 平台算法治理与消费者信任研究",
                "JO  - 商业研究",
                "PY  - 2025",
                "IS  - 2",
                "SP  - 12",
                "EP  - 21",
                "ER  -",
                "",
                "TY  - JOUR",
                "AU  - 赵六",
                "TI  - 平台算法治理与消费者信任研究",
                "JO  - 商业研究",
                "PY  - 2025",
                "ER  -",
                "",
                "TY  - JOUR",
                "AU  - 钱七",
                "TI  - 缺失年份的测试文献",
                "ER  -",
            ]
        )
        ris_path = self.tmp_dir / "noteexpress.ris"
        ris_path.write_bytes(ris_text.encode("gb18030"))
        out_ris = self.tmp_dir / "ris_out.json"
        r_ris = run_cli("import-bib", str(ris_path), "--style", "gbt7714", "--out", str(out_ris))
        self.assertEqual(r_ris.returncode, 2, r_ris.stdout)
        dr = json.loads(out_ris.read_text(encoding="utf-8"))
        self.assertEqual(dr["total"], 3)
        self.assertEqual(dr["incomplete_count"], 1)
        self.assertEqual(len(dr["duplicates"]), 1)
        self.assertIn("商业研究, 2025(2): 12-21.", r_ris.stdout)
        self.assertIn("缺失字段", r_ris.stdout)

    # --- Issue #7: P0-1 / P1 / P2 全量回归测试 ---
    def test_issue7_check_doi_cleaning_dedup_comments_empty200_and_none_year(self) -> None:
        base = f"http://{self.host}:{self.port}/works"
        doi_file = self.tmp_dir / "dois.txt"
        doi_file.write_text(
            "# 文献列表注释行\n"
            "10.1038/s41586-021-03819-2。 # 带中文句号和行内注释\n"
            "https://doi.org/10.1038/s41586-021-03819-2，\n",
            encoding="utf-8",
        )
        # P0-1: --out 不可覆写输入文件
        r_ow = run_cli("check-doi", "--file", str(doi_file), "--api-base", base, "--out", str(doi_file))
        self.assertNotEqual(r_ow.returncode, 0)

        out_json = self.tmp_dir / "doi_res.json"
        r = run_cli("check-doi", "--file", str(doi_file), "--api-base", base, "--out", str(out_json))
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        d = json.loads(out_json.read_text(encoding="utf-8"))
        self.assertEqual(d["total"], 1)
        self.assertEqual(d["verified"], 1)
        self.assertEqual(d["deduplicated_skipped"], 1)

        # HTTP 200 空响应 {} 绝不能算 VERIFIED
        r_empty = run_cli("check-doi", "10.9999/empty-200", "--api-base", base)
        self.assertEqual(r_empty.returncode, 2, r_empty.stdout)
        self.assertIn("INVALID_RESPONSE", r_empty.stdout)

        # Crossref 年份为 None 不得把 "None" 拼进格式化条目
        r_none = run_cli("check-doi", "10.9999/none-year", "--api-base", base)
        self.assertEqual(r_none.returncode, 0, r_none.stdout + r_none.stderr)
        self.assertNotIn("None", r_none.stdout)

    def test_issue7_apa7_non_journal_fields_bibtex_resilience_and_format_guards(self) -> None:
        # 1) 非期刊类型字段保留（[D]school / [C]booktitle / [EB/OL]url / [M]publisher）、@string 展开、LaTeX 转义、未闭合容错、BibTeX 回导出类型与 key 去重
        bib_raw = "\n".join(
            [
                '@string{J_MGMT = "Management Science"}',
                "@article{broken_unclosed,",
                "  author = {Broken Author},",
                "  title = {Missing closing brace",
                "",
                "@article{smith2024a,",
                '  author = {John Smith and Jane Doe},',
                '  title = {R\\&D \\"Uber 50\\% Efficiency},',
                "  journal = J_MGMT,",
                "  year = {2024}",
                "}",
                "@phdthesis{smith2024b,",
                "  author = {John Smith},",
                "  title = {Supply Chain Resilience},",
                "  school = {Tsinghua University},",
                "  address = {Beijing},",
                "  year = {2024}",
                "}",
                "@inproceedings{li2023,",
                "  author = {Wei Li},",
                "  title = {Cold Chain Routing},",
                "  booktitle = {Proc. of ICML 2023},",
                "  publisher = {PMLR},",
                "  year = {2023},",
                "  pages = {10--20}",
                "}",
                "@misc{web2025,",
                "  author = {OpenAI},",
                "  title = {Technical Report},",
                "  url = {https://example.org/report},",
                "  year = {2025}",
                "}",
            ]
        )
        bib_file = self.tmp_dir / "mixed_types.bib"
        bib_file.write_text(bib_raw, encoding="utf-8")

        # GB/T 7714 应保留全部非期刊字段且不丢后续条目
        r_gbt = run_cli("import-bib", str(bib_file), "--style", "gbt7714")
        self.assertEqual(r_gbt.returncode, 0, r_gbt.stdout + r_gbt.stderr)
        self.assertIn("Management Science", r_gbt.stdout)
        self.assertIn("R&D Ü", r_gbt.stdout)
        self.assertIn("Tsinghua University", r_gbt.stdout)
        self.assertIn("[C]//Proc. of ICML 2023", r_gbt.stdout)
        self.assertIn("https://example.org/report", r_gbt.stdout)
        self.assertIn("未闭合", r_gbt.stdout)

        # APA 7 作者缩写与 & 符号
        r_apa = run_cli("import-bib", str(bib_file), "--style", "apa7")
        self.assertEqual(r_apa.returncode, 0, r_apa.stdout + r_apa.stderr)
        self.assertIn("Smith, J., & Doe, J. (2024)", r_apa.stdout)
        self.assertIn("Tsinghua University", r_apa.stdout)

        # BibTeX 回导出正确保留类型与唯一 key（smith2024 与 smith2024a 不撞键）
        r_bib_out = run_cli("import-bib", str(bib_file), "--style", "bibtex")
        self.assertEqual(r_bib_out.returncode, 0, r_bib_out.stdout + r_bib_out.stderr)
        self.assertIn("@phdthesis{", r_bib_out.stdout)
        self.assertIn("@inproceedings{", r_bib_out.stdout)
        self.assertIn("@misc{", r_bib_out.stdout)
        self.assertIn("school", r_bib_out.stdout)
        self.assertIn("booktitle", r_bib_out.stdout)
        self.assertIn("john2024,", r_bib_out.stdout)
        self.assertIn("john2024a,", r_bib_out.stdout)

        # format: authors 为单个字符串不逐字拆名；顶层非数组 JSON 报错而非静默空转
        str_auth = self.tmp_dir / "str_auth.json"
        str_auth.write_text(
            json.dumps([{"authors": "John Smith and Jane Doe", "title": "String Authors", "journal": "Nature", "year": "2024"}]),
            encoding="utf-8",
        )
        r_sa = run_cli("format", str(str_auth), "--style", "apa7")
        self.assertEqual(r_sa.returncode, 0, r_sa.stdout + r_sa.stderr)
        self.assertIn("Smith, J., & Doe, J. (2024)", r_sa.stdout)

        bad_json = self.tmp_dir / "not_array.json"
        bad_json.write_text('{"foo": "bar"}', encoding="utf-8")
        r_bad_fmt = run_cli("format", str(bad_json))
        self.assertNotEqual(r_bad_fmt.returncode, 0)

    def test_issue7_audit_docx_numbered_refs_mixed_tables_and_brackets(self) -> None:
        # 1) 编号式参考文献「5 参考文献」+ 表格内引用 + 正文非引用 [2024] / x[1] 不误报
        doc_tbl = self.tmp_dir / "tbl_and_num_refs.docx"
        body = (
            "<w:p><w:r><w:t>正文回顾了[2024]年数据与公式变量 x[9]，核心方法参考前人研究[1]。</w:t></w:r></w:p>"
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表格指标依据文献[2]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>5 参考文献</w:t></w:r></w:p>'
            "<w:p><w:r><w:t>[1] 张三. 研究一[J]. 管理世界, 2024.</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>[2] 李四. 研究二[J]. 商业研究, 2025.</w:t></w:r></w:p>"
            "<w:sectPr/>"
        )
        with zipfile.ZipFile(doc_tbl, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", f"{W_HEADER}<w:document {DOC_NS}><w:body>{body}</w:body></w:document>")
        r_tbl = run_cli("audit-docx", str(doc_tbl))
        self.assertEqual(r_tbl.returncode, 0, r_tbl.stdout + r_tbl.stderr)

        # 2) 数字 + APA 著者年混排：不得因存在 [1] 而忽略缺失的 (Ghost, 2023)
        mixed_doc = self.tmp_dir / "mixed_cite.docx"
        make_docx(
            mixed_doc,
            [
                ("Heading1", "1 引言"),
                ("", "已有研究[1]与后续发现 (Ghost, 2023) 均值得关注。"),
                ("Heading1", "参考文献"),
                ("", "[1] 张三. 研究一[J]. 管理世界, 2024."),
            ],
        )
        out_mix = self.tmp_dir / "mix.json"
        r_mix = run_cli("audit-docx", str(mixed_doc), "--out", str(out_mix))
        self.assertEqual(r_mix.returncode, 2, r_mix.stdout)
        md = json.loads(out_mix.read_text(encoding="utf-8"))
        self.assertEqual(md["citation_system"], "mixed")
        self.assertIn("ghost, 2023", md["summary"]["dangling_citations"])

    def test_issue7_search_title_limit_review_demotion_and_api_key_guard(self) -> None:
        base = f"http://{self.host}:{self.port}/openalex"
        # --limit -1 必须报错而非输出 Top 14
        r_neg = run_cli("search-title", "Attention Is All You Need", "--limit", "-1", "--api-base", base)
        self.assertNotEqual(r_neg.returncode, 0)

        # 综述压过原论文：原论文应排 #1（即使综述被引更高）
        rev_base = f"http://{self.host}:{self.port}/openalex_review_vs_orig"
        out_rev = self.tmp_dir / "rev.json"
        r_rev = run_cli("search-title", "E-S-QUAL: A Multiple-Item Scale for Assessing Electronic Service Quality", "--api-base", rev_base, "--out", str(out_rev))
        self.assertEqual(r_rev.returncode, 0, r_rev.stdout + r_rev.stderr)
        rd = json.loads(out_rev.read_text(encoding="utf-8"))
        self.assertEqual(rd["candidates"][0]["meta"]["doi"], "10.1177/1094670504271156")

        # 自定义非官方 --api-base 不发送 api_key 到第三方（这里使用本地不可达第三方主机名验证在发请求前已剥离警告）
        # 我们改用 mock 但构造不可信域名测试 _rerank/search 逻辑会触发安全拦截提示
        r_third = run_cli(
            "search-title", "Test", "--api-base", "http://untrusted-proxy.invalid:1/works",
            "--api-key", "secret-test-key", "--no-fallback",
        )
        self.assertIn("安全拦截", r_third.stderr)


if __name__ == "__main__":
    unittest.main()
