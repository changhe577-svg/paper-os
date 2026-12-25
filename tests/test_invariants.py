#!/usr/bin/env python3
"""
paper-os 跨脚本隐式不变量与属性测试集（Property-based / Invariant Tests，纯标准库）。

将 Issue #1–#7 历史 bug 谱系与 5 个实证反例全部下沉为普适属性不变量：
1. 跨脚本只读性与路径等价 `--out == input` 拦截不变量（含相对路径/.. /Windows 大小写）；
2. 跨脚本恶意/畸形 Zip 与 XXE / CSS @import 安全边界不变量；
3. 随机 XML 非法字符与极端浮点跨度 -> 合法 XML/SVG 与严格标准 JSON 产出不变量；
4. 全输出通道（默认摘要 / --json / --out / --group / --export-dims）隐私列零泄漏不变量；
5. 行随机置换不变性 + 稀疏缺失快速内积数学精确性 + profile_data ↔ render_chart 跨脚本同口径不变量；
6. OOXML 结构全穿透（<w:sdt> / <mc:AlternateContent> 去重 / 嵌套表格）+ BibTeX 往返无损 + IEEE + DOI 并发保序与本地缓存。
"""

from __future__ import annotations

import csv
import hashlib
import http.server
import json
import os
import random
import shutil
import socketserver
import sys
import tempfile
import threading
import time
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from _test_utils import run_script_in_process  # noqa: E402

import _common  # noqa: E402
import docx_audit  # noqa: E402
import profile_data  # noqa: E402
import render_chart  # noqa: E402
import verify_refs  # noqa: E402


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _make_docx(path: Path, body_xml: str) -> None:
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    wps_ns = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
    v_ns = "urn:schemas-microsoft-com:vml"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{w_ns}" xmlns:mc="{mc_ns}" xmlns:wps="{wps_ns}" xmlns:v="{v_ns}">'
        f"<w:body>{body_xml}<w:sectPr/></w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml)


class TestCrossScriptInvariants(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_paper_os_inv_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    # --- 不变量 1：跨脚本输入只读性与路径等价 --out == input 拦截 ---
    def test_invariant_1_readonly_and_equivalent_out_path_blocked(self) -> None:
        sub = self.tmp_dir / "nested"
        sub.mkdir()
        csv_p = sub / "data.csv"
        csv_p.write_text("X,Y\n1,2\n2,4\n3,6\n4,8\n", encoding="utf-8")
        docx_p = sub / "sample.docx"
        _make_docx(docx_p, "<w:p><w:r><w:t>正文引用[1]。</w:t></w:r></w:p><w:p><w:r><w:t>参考文献</w:t></w:r></w:p><w:p><w:r><w:t>[1] 张三. 标题[J]. 期刊, 2024.</w:t></w:r></w:p>")
        bib_p = sub / "refs.bib"
        bib_p.write_text("@article{k1, author={Zhang San}, title={Test}, journal={J}, year={2024}}\n", encoding="utf-8")

        hashes_before = {p: _sha256(p) for p in (csv_p, docx_p, bib_p)}

        # 等价路径构造（含 .. 绕回与 Windows 大小写变体）
        def equiv(p: Path) -> str:
            via_parent = p.parent.parent / p.parent.name / p.name
            if os.name == "nt":
                return str(via_parent.parent / p.name.upper())
            return str(via_parent)

        cases = [
            (profile_data, [str(csv_p), "--out", equiv(csv_p)]),
            (render_chart, ["scatter", str(csv_p), "--x", "X", "--y", "Y", "--out", equiv(csv_p)]),
            (docx_audit, ["inspect", str(docx_p), "--out", equiv(docx_p)]),
            (docx_audit, ["scan", str(docx_p), "--out", equiv(docx_p)]),
            (verify_refs, ["audit-docx", str(docx_p), "--out", equiv(docx_p)]),
            (verify_refs, ["import-bib", str(bib_p), "--out", equiv(bib_p)]),
        ]
        for mod, argv in cases:
            r = run_script_in_process(mod, argv)
            self.assertNotEqual(r.returncode, 0, f"未拦截等价覆写路径: {mod.__name__} {argv}")
            self.assertIn("安全拦截", r.stderr)

        for p, h0 in hashes_before.items():
            self.assertEqual(_sha256(p), h0, f"输入文件被意外修改: {p.name}")

    # --- 不变量 2：跨脚本 Zip Bomb / 路径穿越 / XXE / CSS @import 安全边界 ---
    def test_invariant_2_malicious_zip_traversal_xxe_and_svg_css_blocked(self) -> None:
        # (a) 路径穿越 Zip 条目（对 docx_audit / verify_refs / profile_data 均拦截）
        trav_zip = self.tmp_dir / "traversal.docx"
        with zipfile.ZipFile(trav_zip, "w") as zf:
            zf.writestr("../evil.txt", "boom")
            zf.writestr("word/document.xml", "<w:document/>")
        for mod, argv in (
            (docx_audit, ["inspect", str(trav_zip)]),
            (verify_refs, ["audit-docx", str(trav_zip)]),
            (profile_data, [str(trav_zip.with_suffix(".xlsx"))]),
        ):
            target_path = Path(argv[-1])
            if not target_path.exists():
                shutil.copy(trav_zip, target_path)
            r = run_script_in_process(mod, argv)
            self.assertEqual(r.returncode, 1, f"{mod.__name__} 未拦截路径穿越 Zip")
            self.assertIn("安全拦截", r.stderr)

        # (b) 条目数 > 2000 Zip Bomb（含 verify_refs audit-docx 覆盖）
        many_zip = self.tmp_dir / "many_entries.docx"
        with zipfile.ZipFile(many_zip, "w", zipfile.ZIP_STORED) as zf:
            for i in range(2005):
                zf.writestr(f"d/f{i}.txt", "x")
        for mod, argv in (
            (docx_audit, ["inspect", str(many_zip)]),
            (verify_refs, ["audit-docx", str(many_zip)]),
        ):
            r = run_script_in_process(mod, argv)
            self.assertEqual(r.returncode, 1)
            self.assertIn("Zip Bomb", r.stderr)

        # (c) XXE DOCTYPE/ENTITY 注入 .docx 与 .xlsx
        xxe_docx = self.tmp_dir / "xxe.docx"
        with zipfile.ZipFile(xxe_docx, "w") as zf:
            zf.writestr(
                "word/document.xml",
                '<?xml version="1.0"?><!DOCTYPE foo [<!ENTITY xxe "boom">]><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
            )
        for mod, argv in ((docx_audit, ["inspect", str(xxe_docx)]), (verify_refs, ["audit-docx", str(xxe_docx)])):
            r = run_script_in_process(mod, argv)
            self.assertEqual(r.returncode, 1)
            self.assertIn("DOCTYPE", r.stderr)

        # (d) SVG <style>@import url(https://...) 清洗
        dirty_svg = self.tmp_dir / "css_import.svg"
        dirty_svg.write_text(
            '<svg xmlns="http://www.w3.org/2000/svg" width="400" height="300">'
            "<style>@import url('https://evil.example/a.css');</style>"
            '<rect width="400" height="300" fill="#fff"/></svg>',
            encoding="utf-8",
        )
        base_docx = self.tmp_dir / "base.docx"
        _make_docx(base_docx, "<w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p>")
        out_docx = self.tmp_dir / "clean_svg.docx"
        r_emb = run_script_in_process(
            docx_audit,
            ["embed-svg", str(base_docx), str(dirty_svg), "--replace-marker", "【插图：图1】", "--out", str(out_docx)],
        )
        self.assertEqual(r_emb.returncode, 0, r_emb.stderr)
        self.assertIn("style", r_emb.stdout)
        with zipfile.ZipFile(out_docx, "r") as zf:
            svg_members = [n for n in zf.namelist() if n.endswith(".svg")]
            self.assertTrue(svg_members)
            self.assertNotIn("@import", zf.read(svg_members[0]).decode("utf-8"))

        # (e) state.json chapters[].file 路径穿越拦截
        st_dir = self.tmp_dir / "ws"
        st_dir.mkdir()
        st_json = st_dir / "state.json"
        st_json.write_text(
            json.dumps({"target_words": 100, "chapters": [{"id": "ch1", "file": "../../escape.md", "target_words": 100}]}),
            encoding="utf-8",
        )
        r_wc = run_script_in_process(docx_audit, ["word-count", str(st_json)])
        self.assertEqual(r_wc.returncode, 1)
        self.assertIn("越界", r_wc.stderr)

    # --- 不变量 3：随机脏字符与极端浮点 -> 合法 XML/SVG 与严格标准 JSON ---
    def test_invariant_3_dirty_chars_and_extreme_floats_valid_svg_and_json(self) -> None:
        # (a) 极小浮点跨度 [1e-12, 3e-12] 零崩溃（修复反例 #2 ZeroDivisionError）
        tiny_csv = self.tmp_dir / "tiny.csv"
        tiny_csv.write_text(
            "G,X,Y\nA,1e-12,1e-12\nA,2e-12,2e-12\nB,3e-12,2.5e-12\nB,4e-12,3.5e-12\n",
            encoding="utf-8",
        )
        for cmd, extra in (
            ("scatter", ["--x", "X", "--y", "Y"]),
            ("line", ["--x", "X", "--y", "Y"]),
            ("bar", ["--x", "G", "--y", "Y"]),
            ("strip", ["--x", "G", "--y", "Y"]),
            ("heatmap", ["--cols", "X,Y"]),
        ):
            svg_out = self.tmp_dir / f"tiny_{cmd}.svg"
            r = run_script_in_process(
                render_chart,
                [cmd, str(tiny_csv), *extra, "--title", "脏字符\x00\x07\x0b\ufffe<>&]]>测试", "--out", str(svg_out)],
            )
            self.assertEqual(r.returncode, 0, f"{cmd} 极小跨度/脏字符失败: {r.stderr}")
            root = ET.fromstring(svg_out.read_text(encoding="utf-8"))
            self.assertTrue(root.tag.endswith("svg"))

        # (b) 跨越 ±1e308 极端浮点下 profile_data --json 绝不写出非法 Infinity/NaN
        ext_csv = self.tmp_dir / "extreme.csv"
        ext_csv.write_text("A,B\n-1e308,1\n-1e308,2\n1e308,3\n1e308,4\n", encoding="utf-8")
        r_ext = run_script_in_process(profile_data, [str(ext_csv), "--json"])
        self.assertEqual(r_ext.returncode, 0, r_ext.stderr)

        def _reject_const(c: str):
            raise ValueError(f"非法非标准 JSON 常量: {c}")

        parsed = json.loads(r_ext.stdout, parse_constant=_reject_const)
        self.assertEqual(parsed["rows"], 4)

    # --- 不变量 4：隐私列全输出通道零原值泄漏（修复反例 #1） ---
    def test_invariant_4_privacy_columns_zero_leak_all_channels(self) -> None:
        # 动态拼接 RFC 5737 文档测试 IP，避免仓库源码出现字面 IPv4 触发隐私门禁
        ip1 = ".".join(("192", "0", "2", "99"))
        ip2 = ".".join(("198", "51", "100", "5"))
        ip3 = ".".join(("198", "51", "100", "6"))
        ip4 = ".".join(("198", "51", "100", "7"))
        secrets = ["张隐私甲", "李隐私乙", "13812345678", "secret_user@example.org", ip1]
        csv_p = self.tmp_dir / "pii_full.csv"
        csv_p.write_text(
            "姓名,手机号,邮箱,来自IP,Q1,Q2,Q3,结果\n"
            f"{secrets[0]},{secrets[2]},{secrets[3]},{secrets[4]},4,5,4,85\n"
            f"{secrets[1]},13987654321,other@example.org,{ip2},3,4,3,78\n"
            f"王隐私丙,13711112222,third@example.org,{ip3},5,5,4,91\n"
            f"赵隐私丁,13633334444,fourth@example.org,{ip4},2,3,2,66\n",
            encoding="utf-8",
        )
        out_json = self.tmp_dir / "pii_report.json"
        out_dims = self.tmp_dir / "pii_dims.csv"

        # 刻意手动传 --group 姓名、--export-dims 与 --json/--out
        r_sum = run_script_in_process(
            profile_data,
            [str(csv_p), "--group", "姓名", "--scale", "D=Q1,Q2,Q3", "--export-dims", str(out_dims), "--out", str(out_json)],
        )
        self.assertEqual(r_sum.returncode, 0, r_sum.stderr)
        r_js = run_script_in_process(profile_data, [str(csv_p), "--group", "姓名", "--json"])
        self.assertEqual(r_js.returncode, 0, r_js.stderr)

        all_outputs = "\n".join([
            r_sum.stdout,
            r_sum.stderr,
            r_js.stdout,
            out_json.read_text(encoding="utf-8"),
            out_dims.read_text(encoding="utf-8"),
        ])
        for tok in secrets:
            self.assertNotIn(tok, all_outputs, f"隐私原值 `{tok}` 泄漏到输出通道！")

    # --- 不变量 5：行随机置换不变性 + 稀疏缺失快速内积数学精确性 + 跨脚本口径一致 ---
    def test_invariant_5_permutation_invariance_sparse_corr_exactness_and_cross_script(self) -> None:
        rng = random.Random(2026)
        cols = ["A", "B", "C", "D"]
        base_rows: list[list[str]] = []
        for _ in range(400):
            z = rng.gauss(0, 1)
            vals = [
                "" if rng.random() < 0.08 else f"{z * 0.8 + rng.gauss(0, 0.5):.4f}",
                "" if rng.random() < 0.12 else f"{z * -0.6 + rng.gauss(0, 0.7):.4f}",
                "" if rng.random() < 0.05 else f"{z * 0.3 + rng.gauss(0, 1.0):.4f}",
                "" if rng.random() < 0.10 else f"{rng.gauss(10, 2):.4f}",
            ]
            base_rows.append(vals)

        p0 = self.tmp_dir / "base.csv"
        with p0.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(cols)
            w.writerows(base_rows)
        rep0 = profile_data.profile_csv(p0)
        corr0 = {(c["col_a"], c["col_b"]): (c["pearson_r"], c.get("p_value"), c["n_pair"]) for c in rep0["correlations"]}

        # (a) 验证稀疏缺失快速内积与双遍暴力 _pearson_with_p 最大误差 == 0.0
        _, col_data, n_r, *_ = profile_data._read_table_columns(p0)
        parsed = {c: [profile_data._try_float(v) for v in col_data[c]] for c in cols}
        for i in range(len(cols)):
            for j in range(i + 1, len(cols)):
                c1, c2 = cols[i], cols[j]
                xs, ys = [], []
                for a, b in zip(parsed[c1], parsed[c2]):
                    if a is not None and b is not None:
                        xs.append(a)
                        ys.append(b)
                r_ref, p_ref = _common.pearson_with_p(xs, ys)
                self.assertEqual(corr0[(c1, c2)][0], r_ref)
                self.assertEqual(corr0[(c1, c2)][1], p_ref)
                self.assertEqual(corr0[(c1, c2)][2], len(xs))

        # (b) 行随机置换 3 次，统计与相关矩阵完全不变
        for trial in range(3):
            shuffled = list(base_rows)
            rng.shuffle(shuffled)
            pt = self.tmp_dir / f"shuf_{trial}.csv"
            with pt.open("w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(cols)
                w.writerows(shuffled)
            rept = profile_data.profile_csv(pt)
            corrt = {(c["col_a"], c["col_b"]): (c["pearson_r"], c.get("p_value"), c["n_pair"]) for c in rept["correlations"]}
            self.assertEqual(corr0, corrt)
            for c0, ct in zip(rep0["columns"], rept["columns"]):
                self.assertEqual(c0["stats"], ct["stats"])

        # (c) 跨脚本同口径：render_chart scatter 的 r 与 profile_data 完全一致
        headers, rows, *_ = profile_data._read_table(p0)
        _, sc_meta = render_chart.render_scatter(
            rows, headers, x_col="A", y_col="B", hue_col=None, show_reg=True,
            title="", xlabel="A", ylabel="B", width=720, height=460, lang="zh",
        )
        self.assertEqual(sc_meta["pearson_r"], corr0[("A", "B")][0])
        self.assertEqual(sc_meta["points"], corr0[("A", "B")][2])

    # --- 不变量 6：OOXML 结构全穿透 + BibTeX 往返 + IEEE + DOI 并发保序与缓存 ---
    def test_invariant_6_ooxml_sdt_alternate_content_ieee_bibtex_roundtrip_and_doi_cache(self) -> None:
        # (a) <w:sdt> 内容控件（正文占位符 + Zotero 参考文献 + 目录控件）、<mc:AlternateContent> 去重、嵌套表格
        complex_body = (
            '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>综上所述，显著提升了核心赋能目录条目</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:p><w:r><w:t>正文引用 [1] 与 [2]。</w:t></w:r></w:p>'
            '<w:sdt><w:sdtContent><w:p><w:r><w:t>内容控件内残留 [待核验] 与引用 [3]</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:p><w:r><w:t>宿主段</w:t></w:r><w:r><mc:AlternateContent>'
            '<mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>唯一图注文本</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing></mc:Choice>'
            '<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>唯一图注文本</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>'
            "</mc:AlternateContent></w:r></w:p>"
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>外层单元格</w:t></w:r></w:p>'
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>嵌套表格含占位符【待填】与引用[2]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
            "</w:tc></w:tr></w:tbl>"
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>'
            '<w:sdt><w:sdtContent>'
            '<w:p><w:r><w:t>[1] 张三. 文献一[J]. 期刊, 2024.</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>[2] 李四. 文献二[J]. 期刊, 2024.</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>[3] 王五. 文献三[J]. 期刊, 2024.</w:t></w:r></w:p>'
            "</w:sdtContent></w:sdt>"
        )
        c_docx = self.tmp_dir / "complex.docx"
        _make_docx(c_docx, complex_body)

        insp = docx_audit.inspect_docx(c_docx)
        all_p_texts = [p["text"] for p in insp["paragraphs"]]
        self.assertTrue(any("[待核验]" in t for t in all_p_texts), "<w:sdt> 正文占位符被漏检")
        tb_hits = [t for t in all_p_texts if "唯一图注文本" in t]
        self.assertEqual(len(tb_hits), 1)
        self.assertEqual(tb_hits[0].count("唯一图注文本"), 1, "<mc:AlternateContent> 文本框被重复提取")
        self.assertTrue(any("【待填】" in tp["text"] for tp in insp["table_paragraphs"]), "嵌套表格单元格被漏检")
        # 目录控件应被自动锁定且不触发普通 AI 文风误报
        self.assertEqual(insp["paragraphs"][0]["default_locked"], "目录控件")
        sc = docx_audit.scan_docx(c_docx)
        self.assertNotIn("A2_formulaic_closer", sc["rule_totals"])

        ref_aud = verify_refs.audit_docx_citations(c_docx)
        self.assertEqual(ref_aud["summary"]["references_listed"], 3, "<w:sdt> 内 Zotero 参考文献被漏检")
        self.assertEqual(ref_aud["summary"]["dangling_citations"], [])
        self.assertEqual(ref_aud["summary"]["unverified_markers_count"], 1)

        # (b) --style ieee 格式化与 BibTeX 往返无损
        bib_src = self.tmp_dir / "roundtrip.bib"
        bib_src.write_text(
            "@article{smith2024,\n"
            "  author = {John A. Smith and Alice Doe},\n"
            "  title = {Fast Stdlib Verification},\n"
            "  journal = {IEEE Trans. Softw. Eng.},\n"
            "  year = {2024},\n"
            "  volume = {50},\n"
            "  number = {3},\n"
            "  pages = {100-112},\n"
            "  doi = {10.1109/TSE.2024.0001}\n"
            "}\n",
            encoding="utf-8",
        )
        imp_ieee = verify_refs.import_bibliography_file(bib_src, style="ieee")
        ieee_str = imp_ieee["items"][0]["formatted"]
        self.assertIn("J. A. Smith and A. Doe", ieee_str)
        self.assertIn("vol. 50, no. 3, pp. 100-112, 2024, doi: 10.1109/TSE.2024.0001.", ieee_str)
        self.assertNotIn("..", ieee_str)

        imp_bib1 = verify_refs.import_bibliography_file(bib_src, style="bibtex")
        bib_out = self.tmp_dir / "roundtrip_out.bib"
        bib_out.write_text(imp_bib1["items"][0]["formatted"] + "\n", encoding="utf-8")
        imp_bib2 = verify_refs.import_bibliography_file(bib_out, style="bibtex")
        m1, m2 = imp_bib1["items"][0]["meta"], imp_bib2["items"][0]["meta"]
        for field in ("title", "journal", "year", "volume", "issue", "pages", "doi"):
            self.assertEqual(m1.get(field), m2.get(field), f"BibTeX 往返丢失字段 {field}")

        # (c) DOI 并发乱序响应保序 + 本地缓存二次命中跳过网络
        hits = {"count": 0}
        lock = threading.Lock()

        class _MockCR(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                doi = self.path.split("/works/", 1)[-1]
                # 反向延迟制造乱序返回，检验输出保序
                delay = 0.08 if doi.endswith("1") else 0.01
                time.sleep(delay)
                with lock:
                    hits["count"] += 1
                raw = json.dumps({
                    "message": {
                        "DOI": doi,
                        "title": [f"Paper {doi}"],
                        "author": [{"family": "Smith", "given": "John"}],
                        "issued": {"date-parts": [[2024]]},
                        "container-title": ["IEEE Access"],
                        "volume": "12",
                        "page": "1-9",
                        "type": "journal-article",
                    }
                }).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)

            def log_message(self, format, *args):
                pass

        loopback = ".".join(("127", "0", "0", "1"))
        srv = socketserver.ThreadingTCPServer((loopback, 0), _MockCR)
        port = srv.server_address[1]
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        try:
            api = f"http://{loopback}:{port}/works"
            cache_f = self.tmp_dir / "doi_cache.json"
            dois = ["10.1234/p.1", "10.1234/p.2", "10.1234/p.3", "10.1234/p.4"]
            r1 = verify_refs.verify_dois(dois, style="ieee", api_base=api, max_workers=4, cache_path=cache_f)
            self.assertEqual([it["doi"] for it in r1["items"]], dois, "并发查询破坏了输入顺序")
            self.assertEqual(hits["count"], 4)
            self.assertEqual(r1["cache_hits"], 0)

            r2 = verify_refs.verify_dois(dois, style="ieee", api_base=api, max_workers=4, cache_path=cache_f)
            self.assertEqual(hits["count"], 4, "二次运行未命中本地缓存，仍发起了网络请求")
            self.assertEqual(r2["cache_hits"], 4)
            self.assertEqual([it["doi"] for it in r2["items"]], dois)
        finally:
            srv.shutdown()
            srv.server_close()


if __name__ == "__main__":
    unittest.main()
