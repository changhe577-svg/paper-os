#!/usr/bin/env python3
"""
paper-os 核心脚本 docx_audit.py 与 06-docx-and-defense.md 纯标准库原地改写回归测试集。
仅使用 Python 3 标准库（unittest / zipfile / tempfile），零第三方依赖。
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = ROOT / "skills" / "paper-os"
AUDIT_PY = SKILL_DIR / "scripts" / "docx_audit.py"
OOXML_DOC = SKILL_DIR / "references" / "06-docx-and-defense.md"

W_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
DOC_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)


def build_sample_docx(
    path: Path,
    body_xml: str,
    *,
    include_footer: bool = True,
    include_comments: bool = False,
) -> None:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            W_HEADER + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
        )
        zf.writestr(
            "word/document.xml",
            f"{W_HEADER}<w:document {DOC_NS}><w:body>{body_xml}</w:body></w:document>",
        )
        zf.writestr(
            "word/header1.xml",
            f"{W_HEADER}<w:hdr {DOC_NS}><w:p><w:r><w:t>本科毕业论文</w:t></w:r></w:p></w:hdr>",
        )
        if include_footer:
            zf.writestr(
                "word/footer1.xml",
                f'{W_HEADER}<w:ftr {DOC_NS}><w:p>'
                '<w:fldSimple w:instr=" PAGE "/>'
                "<w:r><w:instrText> NUMPAGES </w:instrText></w:r>"
                "</w:p></w:ftr>",
            )
        zf.writestr("word/media/image1.png", b"\x89PNG\r\n\x1a\nFAKEPNG")
        if include_comments:
            zf.writestr(
                "word/comments.xml",
                f'{W_HEADER}<w:comments {DOC_NS}><w:comment w:id="1">'
                "<w:p><w:r><w:t>请去除此处 AI 腔</w:t></w:r></w:p>"
                "</w:comment></w:comments>",
            )


if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from _test_utils import run_script_in_process
import docx_audit as _docx_audit_mod


def run_cli(*args: str):
    return run_script_in_process(_docx_audit_mod, args)


class TestDocxAudit(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_docx_audit_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _create_pair(self) -> tuple[Path, Path]:
        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>依据消费者感知价值理论，如图 1 所示，2025 年该品类退货率并非源于商品质量，而是冷链物流作为生鲜履约的重要载体扮演着不可或缺的桥梁角色。2025 年退货率从 8.4% 降至 5.1%，此案例充分印证了数字化赋能的至关重要性，具有重要的现实意义。</w:t></w:r><w:ins w:id="1"><w:r><w:t></w:t></w:r></w:ins><w:del w:id="2"><w:r><w:delText>废弃旧句</w:delText></w:r></w:del></w:p>
        <w:p><w:r><w:t>对于中小制造企业而言，当原材料价格在短期内剧烈波动时，指标, 显示团队完成了对工单流程的优化(详见表1)，处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。**重点结论** 希望对您的论文有所帮助。</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 工单耗时统计对比</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 基于消费者感知价值理论的生鲜物流研究[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        rev_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），指标显示处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。重点结论已整理完毕。</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 工单耗时统计对比</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 基于消费者感知价值理论的生鲜物流研究[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "orig.docx"
        rev = self.tmp_dir / "revised.docx"
        build_sample_docx(orig, orig_body, include_footer=True, include_comments=True)
        build_sample_docx(rev, rev_body, include_footer=True, include_comments=False)
        return orig, rev

    def test_inspect_structure_protected_and_captions(self) -> None:
        orig, _ = self._create_pair()
        res = run_cli("inspect", str(orig), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        s = data["summary"]
        self.assertEqual(s["sections_count"], 2)
        self.assertEqual(s["page_number_fields"], 2)
        self.assertEqual(s["tables_count"], 1)
        self.assertEqual(s["figure_captions_count"], 1)
        self.assertEqual(s["table_captions_count"], 1)
        self.assertEqual(data["figure_table_audit"]["issues"], [])
        self.assertTrue(data["paragraphs"][0]["has_sect_pr"])
        self.assertIn("drawing", data["paragraphs"][6]["protected_nodes"])

    def test_scan_rules_quote_protection_and_references_skip(self) -> None:
        orig, _ = self._create_pair()
        out_json = self.tmp_dir / "scan_out.json"
        res = run_cli("scan", str(orig), "--out", str(out_json))
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(out_json.read_text(encoding="utf-8"))

        flagged_ids = {p["id"] for p in data["flagged_paragraphs"]}
        self.assertEqual(flagged_ids, {"P2", "P3"})
        self.assertEqual(data["rule_totals"].get("C2_translation_shell"), 2)
        self.assertEqual(data["rule_totals"].get("E2_halfwidth_punct"), 2)
        self.assertGreaterEqual(data["scan_meta"]["hard_violations"].get("E2_markdown_residue", 0), 1)
        self.assertGreaterEqual(data["scan_meta"]["hard_violations"].get("E3_chatbot_residue", 0), 1)

    def test_figure_table_dangling_and_gap_detection(self) -> None:
        body = """
        <w:p><w:r><w:t>如图 1 与图 9 所示，实验数据见表 1。</w:t></w:r></w:p>
        <w:p><w:r><w:t>图 1 样本分布</w:t></w:r></w:p>
        <w:p><w:r><w:t>图 3 异常跳号图</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 汇总数据</w:t></w:r></w:p>
        <w:sectPr/>
        """
        doc = self.tmp_dir / "bad_caps.docx"
        build_sample_docx(doc, body)
        res = run_cli("inspect", str(doc), "--json")
        self.assertEqual(res.returncode, 0)
        ft = json.loads(res.stdout)["figure_table_audit"]
        joined = " ".join(ft["issues"])
        self.assertIn("2", joined)
        self.assertIn("9", joined)

    def test_verify_pass_and_fail_enforcement(self) -> None:
        orig, rev = self._create_pair()
        before_json = self.tmp_dir / "before.json"
        run_cli("scan", str(orig), "--out", str(before_json))

        ok = run_cli(
            "verify", str(orig), str(rev),
            "--before", str(before_json), "--allowed-paragraphs", "2-3", "--json",
        )
        self.assertEqual(ok.returncode, 0, ok.stdout)
        ok_data = json.loads(ok.stdout)
        self.assertTrue(ok_data["passed"])
        self.assertTrue(ok_data["checks"]["figure_table_refs_consistent"])

        broken_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 9 所示，2025 年该品类退货率由 8.4% 降至 **99.8%**，2025 年反馈良好。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。</w:t></w:r></w:p>
        <w:p><w:r><w:t>越界篡改了表题。</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 基于消费者感知价值理论的生鲜物流研究[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        broken = self.tmp_dir / "broken.docx"
        build_sample_docx(broken, broken_body, include_footer=False, include_comments=False)
        fail_res = run_cli("verify", str(orig), str(broken), "--allowed-paragraphs", "2-3", "--json")
        self.assertEqual(fail_res.returncode, 2)
        fd = json.loads(fail_res.stdout)
        self.assertFalse(fd["passed"])
        self.assertFalse(fd["checks"]["structure_zero_loss"])
        self.assertFalse(fd["checks"]["hygiene_clean"])
        self.assertFalse(fd["checks"]["number_conservation"])
        self.assertFalse(fd["checks"]["figure_table_refs_consistent"])

    # --- Issue #8: 未传 --allowed-paragraphs 时默认锁定封面/标题/参考文献/致谢 ---
    def test_default_locked_paragraphs_enforced_without_flag(self) -> None:
        orig, rev = self._create_pair()
        # 正常修改普通正文段，不传 --allowed-paragraphs 应 PASS
        ok_no_flag = run_cli("verify", str(orig), str(rev), "--json")
        self.assertEqual(ok_no_flag.returncode, 0, ok_no_flag.stdout)

        # 未传 --allowed-paragraphs 时改动封面标题（P0）和参考文献文字（P8）必须 FAIL
        tampered_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>被偷偷改过的封面题目</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），指标显示处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。重点结论已整理完毕。</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 工单耗时统计对比</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 李四. 被篡改的参考文献标题[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        tampered = self.tmp_dir / "tampered_locked.docx"
        build_sample_docx(tampered, tampered_body)
        r_fail = run_cli("verify", str(orig), str(tampered), "--json")
        self.assertEqual(r_fail.returncode, 2, r_fail.stdout)
        data = json.loads(r_fail.stdout)
        self.assertFalse(data["checks"]["structure_zero_loss"])
        joined = " ".join(data["failures"])
        self.assertIn("P0", joined)
        self.assertIn("P8", joined)

        # 参考文献标题带尾随冒号「参考文献：」同样默认锁定
        colon_orig_body = """
        <w:p><w:r><w:t>正文段落内容。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献：</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 原参考文献条目[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        colon_rev_body = """
        <w:p><w:r><w:t>正文段落内容。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献：</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 李四. 篡改参考文献条目[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        c_orig = self.tmp_dir / "colon_orig.docx"
        c_rev = self.tmp_dir / "colon_rev.docx"
        build_sample_docx(c_orig, colon_orig_body)
        build_sample_docx(c_rev, colon_rev_body)
        r_colon = run_cli("verify", str(c_orig), str(c_rev), "--json")
        self.assertEqual(r_colon.returncode, 2, r_colon.stdout)
        self.assertIn("P2", " ".join(json.loads(r_colon.stdout)["failures"]))

    # --- Issue #9: 数字守恒排除图号/表号/引用编号噪声 ---
    def test_number_conservation_excludes_figure_table_and_citation_nums(self) -> None:
        orig_body = """
        <w:p><w:r><w:t>已有研究[1, 2]表明，样本量为 120 份，如图 1 与表 1 所示。</w:t></w:r></w:p>
        <w:p><w:r><w:t>图 1 分布图</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 汇总表</w:t></w:r></w:p>
        <w:sectPr/>
        """
        rev_body = """
        <w:p><w:r><w:t>已有研究[1-3]表明，样本量为 200 份，如图 1、图 2 与表 1 所示。</w:t></w:r></w:p>
        <w:p><w:r><w:t>图 1 分布图</w:t></w:r></w:p>
        <w:p><w:r><w:t>图 2 补充图</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 汇总表</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "num_orig.docx"
        rev = self.tmp_dir / "num_rev.docx"
        build_sample_docx(orig, orig_body)
        build_sample_docx(rev, rev_body)
        r = run_cli("verify", str(orig), str(rev), "--json")
        self.assertEqual(r.returncode, 2)
        d = json.loads(r.stdout)
        # 数字差异应只包含 120 与 200，不得把图 2 或引用 [3] 混入数字差异
        self.assertEqual(d["number_diff"]["lost"], {"120": 1})
        self.assertEqual(d["number_diff"]["added"], {"200": 1})

    # --- Issue #14: 表格内容变动在报告中准确定位 ---
    def test_verify_locates_table_cell_changes(self) -> None:
        orig, _ = self._create_pair()
        rev_tbl_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2099</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），指标显示处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。重点结论已整理完毕。</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 工单耗时统计对比</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 基于消费者感知价值理论的生鲜物流研究[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        rev_tbl = self.tmp_dir / "rev_tbl.docx"
        build_sample_docx(rev_tbl, rev_tbl_body)
        r = run_cli("verify", str(orig), str(rev_tbl), "--json")
        self.assertEqual(r.returncode, 2)
        d = json.loads(r.stdout)
        self.assertIn("T0R0C0P0", d["changed_table_cells"])
        r_txt = run_cli("verify", str(orig), str(rev_tbl))
        self.assertIn("T0R0C0P0", r_txt.stdout)

    # --- Issue #15 (P0): 残留占位符【待填】/[待核验]/TODO/TBD/FIXME 必须阻断 ---
    def test_placeholder_residue_blocked_in_verify_and_scan(self) -> None:
        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>测试论文</w:t></w:r></w:p>
        <w:p><w:r><w:t>本研究共收集有效样本若干份，结论参考相关文献。</w:t></w:r></w:p>
        <w:sectPr/>
        """
        rev_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>测试论文</w:t></w:r></w:p>
        <w:p><w:r><w:t>样本量为【待填：有效问卷份数】，结论见文献[待核验]，后续补充 TODO 与 TBD。</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "ph_orig.docx"
        rev = self.tmp_dir / "ph_rev.docx"
        build_sample_docx(orig, orig_body)
        build_sample_docx(rev, rev_body)

        r_scan = run_cli("scan", str(rev), "--json")
        self.assertEqual(r_scan.returncode, 0)
        sd = json.loads(r_scan.stdout)
        self.assertGreaterEqual(sd["scan_meta"]["hard_violations"].get("E4_placeholder_residue", 0), 4)

        r_ver = run_cli("verify", str(orig), str(rev), "--json")
        self.assertEqual(r_ver.returncode, 2, r_ver.stdout)
        vd = json.loads(r_ver.stdout)
        self.assertFalse(vd["passed"])
        self.assertFalse(vd["checks"]["hygiene_clean"])
        joined = " ".join(vd["failures"])
        self.assertIn("P1", joined)
        self.assertTrue("待填" in joined or "占位" in joined)

    # --- Issue #2 #1: 匿名化 XXX 降为警告、--allow-placeholder 白名单与参考文献区 TODO/XXX 豁免 ---
    def test_placeholder_anonymization_xxx_and_references_exemption(self) -> None:
        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商履约案例研究</w:t></w:r></w:p>
        <w:p><w:r><w:t>本文以 XXX 公司京东旗舰店为案例（企业名称已匿名化处理），分析履约流程。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] Smith J. TODO: Automated Task Mining in XXX Enterprise Systems[J]. Software, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        rev_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商履约案例研究</w:t></w:r></w:p>
        <w:p><w:r><w:t>本文以 XXX 公司京东旗舰店为案例（企业名称已匿名化处理），评估履约流程。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] Smith J. TODO: Automated Task Mining in XXX Enterprise Systems[J]. Software, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "anon_orig.docx"
        rev = self.tmp_dir / "anon_rev.docx"
        build_sample_docx(orig, orig_body)
        build_sample_docx(rev, rev_body)

        # 1) scan: 匿名化 XXX 不计硬红线；参考文献中的 TODO/XXX 也不计硬红线
        r_scan = run_cli("scan", str(rev), "--json")
        self.assertEqual(r_scan.returncode, 0, r_scan.stderr)
        sd = json.loads(r_scan.stdout)
        self.assertEqual(sd["scan_meta"]["hard_violations"].get("E4_placeholder_residue", 0), 0)

        # 2) verify: 不应阻断，应 PASS，并在 warnings 中温和提醒复核 XXX
        r_ver = run_cli("verify", str(orig), str(rev), "--json")
        self.assertEqual(r_ver.returncode, 0, r_ver.stdout + r_ver.stderr)
        vd = json.loads(r_ver.stdout)
        self.assertTrue(vd["passed"])
        self.assertTrue(any("XXX" in w for w in vd["warnings"]))

        # 3) --allow-placeholder XXX 显式豁免后，scan 与 verify 均完全静默
        r_scan_allow = run_cli("scan", str(rev), "--allow-placeholder", "XXX", "--json")
        self.assertEqual(r_scan_allow.returncode, 0, r_scan_allow.stderr)
        sd_allow = json.loads(r_scan_allow.stdout)
        self.assertEqual(sd_allow["rule_totals"].get("E4_xxx_notice", 0), 0)

        r_ver_allow = run_cli("verify", str(orig), str(rev), "--allow-placeholder", "XXX", "--json")
        self.assertEqual(r_ver_allow.returncode, 0, r_ver_allow.stdout + r_ver_allow.stderr)
        vd_allow = json.loads(r_ver_allow.stdout)
        self.assertTrue(vd_allow["passed"])
        self.assertFalse(any("XXX" in w for w in vd_allow["warnings"]))

        # 4) 参考文献区若残留中文 [待核验] / 【待填】，依然必须硬阻断
        ref_unverified_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商履约案例研究</w:t></w:r></w:p>
        <w:p><w:r><w:t>本文分析履约流程。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 未核验文献[J]. [待核验]</w:t></w:r></w:p>
        <w:sectPr/>
        """
        ref_unverified = self.tmp_dir / "ref_unverified.docx"
        build_sample_docx(ref_unverified, ref_unverified_body)
        r_ref_fail = run_cli("verify", str(ref_unverified), str(ref_unverified), "--json")
        self.assertEqual(r_ref_fail.returncode, 2, r_ref_fail.stdout)
        self.assertFalse(json.loads(r_ref_fail.stdout)["checks"]["hygiene_clean"])

    # --- Issue #17: 插入/删除段落内容对齐，不误报后续全部段落变动 ---
    def test_content_alignment_insert_paragraph_no_cascade_diff(self) -> None:
        orig, rev = self._create_pair()
        # 在 rev 的 P2（正文第 1 段）前插入 1 段无数字新段落
        inserted_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>本节汇报样本的核心实证发现。</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），指标显示处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。重点结论已整理完毕。</w:t></w:r></w:p>
        <w:p><w:r><w:t>表 1 工单耗时统计对比</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 履约耗时分布</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>参考文献</w:t></w:r></w:p>
        <w:p><w:r><w:t>[1] 张三. 基于消费者感知价值理论的生鲜物流研究[J]. 管理评论, 2024.</w:t></w:r></w:p>
        <w:sectPr/>
        """
        inserted = self.tmp_dir / "inserted.docx"
        build_sample_docx(inserted, inserted_body)
        # 用 rev 作为原稿，inserted 仅插入 1 段：必须只报 1 段变动，且不误报后续 drawing 丢失
        r = run_cli("verify", str(rev), str(inserted), "--json")
        self.assertEqual(r.returncode, 0, r.stdout)
        d = json.loads(r.stdout)
        self.assertTrue(d["passed"])
        self.assertEqual(d["changed_paragraphs_count"], 1)

    # --- Issue #21: --before 缺失或损坏必须报错 ---
    def test_missing_or_corrupt_before_json_errors(self) -> None:
        orig, rev = self._create_pair()
        r_miss = run_cli("verify", str(orig), str(rev), "--before", str(self.tmp_dir / "nope.json"))
        self.assertEqual(r_miss.returncode, 1)
        self.assertIn("ERROR", r_miss.stderr)

        bad_json = self.tmp_dir / "bad.json"
        bad_json.write_text("{not valid json", encoding="utf-8")
        r_bad = run_cli("verify", str(orig), str(rev), "--before", str(bad_json))
        self.assertEqual(r_bad.returncode, 1)
        self.assertIn("ERROR", r_bad.stderr)

    # --- Issue #23: 单一正常连接词不误报高风险 A2 ---
    def test_scan_normal_academic_transition_no_false_high_risk(self) -> None:
        body = """
        <w:p><w:r><w:t>综上所述，前人研究已形成共识，后续实验将在此基础上展开检验。</w:t></w:r></w:p>
        <w:p><w:r><w:t>综上所述，该方案赋能业务并具有重要的战略意义。</w:t></w:r></w:p>
        <w:p><w:r><w:t>受访者表示：“综上所述，这一改革具有重要的战略意义。”</w:t></w:r></w:p>
        <w:sectPr/>
        """
        doc = self.tmp_dir / "transition.docx"
        build_sample_docx(doc, body)
        r = run_cli("scan", str(doc), "--json")
        self.assertEqual(r.returncode, 0)
        d = json.loads(r.stdout)
        by_id = {p["id"]: p for p in d["flagged_paragraphs"]}
        # P0 仅有单一正常连接词，不应误报为高分 A2（3.0）
        if "P0" in by_id:
            self.assertLess(by_id["P0"]["risk_score"], 2.0)
        # P1 组合命中多个 AI 痕迹，应正常检出
        self.assertIn("P1", by_id)
        self.assertGreaterEqual(by_id["P1"]["risk_score"], 4.0)
        # P2 引语内不误报
        self.assertNotIn("P2", by_id)

    # --- Issue #24: --allowed-paragraphs 非法规格给出友好用法提示 ---
    def test_invalid_allowed_paragraphs_gives_friendly_usage_error(self) -> None:
        orig, rev = self._create_pair()
        r = run_cli("verify", str(orig), str(rev), "--allowed-paragraphs", "abc")
        self.assertEqual(r.returncode, 1)
        self.assertNotIn("invalid literal for int()", r.stderr)
        self.assertTrue("示例" in r.stderr or "用法" in r.stderr or "2-15" in r.stderr)

    def test_ooxml_stdlib_recipe_from_reference_doc(self) -> None:
        doc_text = OOXML_DOC.read_text(encoding="utf-8")
        self.assertIn("docx_audit.py patch", doc_text)

        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>封面</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，团队完成了对流程的优化，耗时由 30 分钟降至 12 分钟。</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1 耗时变化</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>旧表值 12</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "stdlib_orig.docx"
        patched = self.tmp_dir / "stdlib_patched.docx"
        build_sample_docx(orig, orig_body)

        # 1. 禁止覆写输入文件
        p_self = self.tmp_dir / "patch_self.json"
        p_self.write_text(json.dumps({"1": "修改正文"}), encoding="utf-8")
        r_self = run_cli("patch", str(orig), "--patches", str(p_self), "--out", str(orig))
        self.assertEqual(r_self.returncode, 1)

        # 2. 禁止修改受保护节点段落（P2 含 drawing）
        p_prot = self.tmp_dir / "patch_prot.json"
        p_prot.write_text(json.dumps({"2": "非法覆写图片段"}), encoding="utf-8")
        r_prot = run_cli("patch", str(orig), "--patches", str(p_prot), "--out", str(patched))
        self.assertEqual(r_prot.returncode, 1)

        # 3. 默认拦截锁定封面段（P0）
        p_lock = self.tmp_dir / "patch_lock.json"
        p_lock.write_text(json.dumps({"0": "非法改动封面"}), encoding="utf-8")
        r_lock = run_cli("patch", str(orig), "--patches", str(p_lock), "--out", str(patched))
        self.assertEqual(r_lock.returncode, 1)

        # 4. 正常原地精修正文 + 表格单元格并通过 verify
        p_ok = self.tmp_dir / "patch_ok.json"
        p_ok.write_text(
            json.dumps({"1": "如图 1 所示，团队优化了流程，耗时由 30 分钟降至 12 分钟。", "T0R0C0P0": "新表值 12"}),
            encoding="utf-8",
        )
        r_ok = run_cli("patch", str(orig), "--patches", str(p_ok), "--out", str(patched))
        self.assertEqual(r_ok.returncode, 0, r_ok.stderr)
        ver = run_cli("verify", str(orig), str(patched), "--allowed-paragraphs", "1")
        self.assertEqual(ver.returncode, 0, ver.stdout)

    # --- Issue #4 #1: 纯标准库 embed-svg 将 SVG（含 svgBlip + 合法 PNG 兜底）安全嵌入 .docx ---
    def test_embed_svg_into_docx_and_verify_pass(self) -> None:
        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>实证研究示例</w:t></w:r></w:p>
        <w:p><w:r><w:t>如图 1 所示，不同渠道复购意愿存在显著差异，均值由 3.1 升至 4.1。</w:t></w:r></w:p>
        <w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "embed_orig.docx"
        build_sample_docx(orig, orig_body, include_footer=True)

        svg_path = self.tmp_dir / "chart.svg"
        svg_path.write_text(
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<svg xmlns="http://www.w3.org/2000/svg" width="720" height="460" viewBox="0 0 720 460">'
            '<rect width="720" height="460" fill="#FFFFFF"/>'
            '<rect x="100" y="100" width="200" height="260" fill="#0072B2"/>'
            "</svg>",
            encoding="utf-8",
        )
        embedded = self.tmp_dir / "with_svg.docx"
        r_emb = run_cli(
            "embed-svg", str(orig), str(svg_path),
            "--replace-marker", "【插图：图1】",
            "--caption", "图 1 不同渠道复购意愿对比",
            "--width-cm", "13.5",
            "--out", str(embedded),
        )
        self.assertEqual(r_emb.returncode, 0, r_emb.stdout + r_emb.stderr)
        self.assertTrue(embedded.is_file())

        # 检查 OOXML 完整性：SVG + 合法 PNG 头 + svgBlip + Content_Types + rels + 页眉页脚保留
        with zipfile.ZipFile(embedded, "r") as zf:
            names = set(zf.namelist())
            svgs = [n for n in names if n.startswith("word/media/") and n.endswith(".svg")]
            pngs = [n for n in names if n.startswith("word/media/") and n.endswith(".png") and n != "word/media/image1.png"]
            self.assertEqual(len(svgs), 1)
            self.assertEqual(len(pngs), 1)
            self.assertTrue(zf.read(pngs[0]).startswith(b"\x89PNG\r\n\x1a\n"))
            self.assertIn("word/header1.xml", names)
            self.assertIn("word/footer1.xml", names)
            ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
            self.assertIn("image/svg+xml", ct_xml)
            self.assertIn("image/png", ct_xml)
            rels_xml = zf.read("word/_rels/document.xml.rels").decode("utf-8")
            self.assertIn(svgs[0].replace("word/", ""), rels_xml)
            self.assertIn(pngs[0].replace("word/", ""), rels_xml)
            doc_xml = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("svgBlip", doc_xml)
            self.assertNotIn("【插图：图1】", doc_xml)

        # inspect 应识别出嵌入图形、保护节点与图题 1，且无图表异常
        r_ins = run_cli("inspect", str(embedded), "--json")
        self.assertEqual(r_ins.returncode, 0, r_ins.stderr)
        ins_d = json.loads(r_ins.stdout)
        self.assertGreaterEqual(ins_d["summary"]["embedded_drawings_count"], 1)
        self.assertEqual(ins_d["figure_table_audit"]["issues"], [])
        self.assertEqual(ins_d["figure_table_audit"]["figure_captions"], ["1"])

        # 对嵌图后的文稿做局部润色后 verify 必须 PASS
        r_ver = run_cli("verify", str(embedded), str(embedded), "--json")
        self.assertEqual(r_ver.returncode, 0, r_ver.stdout + r_ver.stderr)
        self.assertTrue(json.loads(r_ver.stdout)["passed"])

    # --- Issue #4 #4: Stage 4 state.json 分章字数配额门禁 + .docx 字数门禁 + scan 字数展示 ---
    def test_word_count_gate_for_state_json_and_docx(self) -> None:
        ws = self.tmp_dir / "paper_workspace"
        drafts = ws / "drafts"
        drafts.mkdir(parents=True)
        (drafts / "ch01.md").write_text("# 第一章 引言\n\n" + "直播电商主播互动性研究背景与问题。" * 100, encoding="utf-8")
        (drafts / "ch02.md").write_text("# 第二章 实证分析\n\n" + "数据结果表明存在显著正向影响。" * 60, encoding="utf-8")
        state_file = ws / "state.json"
        state_file.write_text(
            json.dumps(
                {
                    "title": "模拟本科论文",
                    "target_words": 8000,
                    "chapters": [
                        {"id": "ch01", "file": "drafts/ch01.md", "target_words": 2000, "words": 0},
                        {"id": "ch02", "file": "drafts/ch02.md", "target_words": 4000, "words": 0},
                    ],
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        # 总字数约 2400 << 8000（偏差 > 20%）必须返回退出码 2 并列出偏差
        r_fail = run_cli("word-count", str(state_file), "--json")
        self.assertEqual(r_fail.returncode, 2, r_fail.stdout + r_fail.stderr)
        wd = json.loads(r_fail.stdout)
        self.assertFalse(wd["passed"])
        self.assertTrue(any("ch02" in a or "总字数" in a for a in wd["alerts"]))

        # 调整目标配额到实写附近（±20% 内）则 PASS 并支持 --sync-state 回写 words
        state_ok = ws / "state_ok.json"
        state_ok.write_text(
            json.dumps(
                {
                    "title": "模拟本科论文",
                    "target_words": 2500,
                    "chapters": [
                        {"id": "ch01", "file": "drafts/ch01.md", "target_words": 1600, "words": 0},
                        {"id": "ch02", "file": "drafts/ch02.md", "target_words": 900, "words": 0},
                    ],
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        r_ok = run_cli("word-count", str(state_ok), "--sync-state", "--json")
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
        synced = json.loads(state_ok.read_text(encoding="utf-8"))
        self.assertGreater(synced["chapters"][0]["words"], 1400)

        # 直接对 .docx 跑字数门禁
        orig, _ = self._create_pair()
        r_doc_wc = run_cli("word-count", str(orig), "--target-words", "8000", "--json")
        self.assertEqual(r_doc_wc.returncode, 2, r_doc_wc.stdout + r_doc_wc.stderr)
        dd = json.loads(r_doc_wc.stdout)
        self.assertFalse(dd["passed"])
        self.assertIn("body_cjk_chars", dd)

        # scan 文本输出也包含字数信息
        r_scan_txt = run_cli("scan", str(orig))
        self.assertEqual(r_scan_txt.returncode, 0)
        self.assertIn("汉字", r_scan_txt.stdout)

    # --- Issue #7 (已打回A + P0-1/P0-2 + P1 + P2): 全量回归测试 ---
    def test_issue7_word_count_multiple_handoff_gbk_nan_and_empty_quota(self) -> None:
        # 1) 已打回A: 含多处衔接摘要注释/小节的全稿绝不能被贪婪正则清空为 0
        draft = self.tmp_dir / "full_draft.md"
        draft.write_text(
            "# 第一章 引言\n\n"
            + "本文研究冷链物流配送效率与履约优化机制。" * 20
            + "\n\n<!-- 衔接摘要：本章提出核心研究问题与背景。 -->\n\n"
            + "### 本章衔接摘要\n此处是内部衔接提示文字，不计入正式字数。\n\n"
            + "# 第二章 实证分析\n\n"
            + "实验样本验证了调度算法显著缩短配送耗时。" * 20
            + "\n\n<!-- 衔接摘要：下章展开对策讨论。 -->\n",
            encoding="utf-8",
        )
        r_ok = run_cli("word-count", str(draft), "--target-words", "700", "--json")
        self.assertEqual(r_ok.returncode, 0, r_ok.stdout + r_ok.stderr)
        wd = json.loads(r_ok.stdout)
        self.assertGreater(wd["effective_words"], 600)

        # 2) GBK 编码 Markdown 统计不为 0
        gbk_md = self.tmp_dir / "gbk_draft.md"
        gbk_md.write_bytes(("# 第一章 绪论\n\n" + "中文编码兼容性测试正文段落。" * 30).encode("gb18030"))
        r_gbk = run_cli("word-count", str(gbk_md), "--target-words", "380", "--json")
        self.assertEqual(r_gbk.returncode, 0, r_gbk.stdout + r_gbk.stderr)
        self.assertGreater(json.loads(r_gbk.stdout)["cjk_chars"], 300)

        # 3) --tolerance nan 必须报错退出（不能放行门禁失效）
        r_nan = run_cli("word-count", str(draft), "--target-words", "10000", "--tolerance", "nan")
        self.assertNotEqual(r_nan.returncode, 0)

        # 4) state.json 空配额不得假报达标
        empty_state = self.tmp_dir / "empty_quota_state.json"
        empty_state.write_text(
            json.dumps({"title": "空配额", "target_words": 0, "chapters": [{"id": "ch01", "file": "full_draft.md", "target_words": 0}]}, ensure_ascii=False),
            encoding="utf-8",
        )
        r_empty = run_cli("word-count", str(empty_state), "--json")
        self.assertEqual(r_empty.returncode, 2)
        self.assertFalse(json.loads(r_empty.stdout)["passed"])

    def test_issue7_out_overwrite_protection_and_no_clobber(self) -> None:
        orig, rev = self._create_pair()
        orig_bytes = orig.read_bytes()
        # inspect / scan / verify / word-count 的 --out 指向源文件必须被拒，原文件零字节损坏
        for cmd in (
            ("inspect", str(orig), "--out", str(orig)),
            ("scan", str(orig), "--out", str(orig)),
            ("verify", str(orig), str(rev), "--out", str(orig)),
            ("verify", str(orig), str(rev), "--out", str(rev)),
            ("word-count", str(orig), "--out", str(orig)),
        ):
            r = run_cli(*cmd)
            self.assertNotEqual(r.returncode, 0, f"未拦截覆写输入文件: {cmd}")
            self.assertEqual(orig.read_bytes(), orig_bytes)

        # --no-clobber 拒绝覆写已有非输入输出文件
        out_existing = self.tmp_dir / "existing.json"
        out_existing.write_text("keep-me", encoding="utf-8")
        r_nc = run_cli("inspect", str(orig), "--out", str(out_existing), "--no-clobber")
        self.assertNotEqual(r_nc.returncode, 0)
        self.assertEqual(out_existing.read_text(encoding="utf-8"), "keep-me")

    def test_issue7_embed_svg_safety_marker_guards_and_sanitization(self) -> None:
        svg_dirty = self.tmp_dir / "dirty.svg"
        svg_dirty.write_text(
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="400" height="300" onload="alert(1)">'
            '<script>alert("xss")</script>'
            '<image href="https://evil.example/tracker.png" width="10" height="10"/>'
            '<image xlink:href="http://evil.example/a.png" width="10" height="10"/>'
            '<rect width="400" height="300" fill="#fff" onclick="evil()"/>'
            "</svg>",
            encoding="utf-8",
        )
        # 1) P0-2: marker 夹在句中必须报错拒绝，绝不静默删正文
        inline_doc = self.tmp_dir / "inline_marker.docx"
        build_sample_docx(inline_doc, "<w:p><w:r><w:t>本节展示结果，【插图：图1】后续还有重要正文分析。</w:t></w:r></w:p><w:sectPr/>")
        r_inline = run_cli(
            "embed-svg", str(inline_doc), str(svg_dirty),
            "--replace-marker", "【插图：图1】", "--out", str(self.tmp_dir / "out1.docx"),
        )
        self.assertNotEqual(r_inline.returncode, 0, "句中 marker 未被拒绝")

        # 2) P1: 重复 marker 必须报错提示，绝不静默只替第一个
        dup_doc = self.tmp_dir / "dup_marker.docx"
        build_sample_docx(
            dup_doc,
            "<w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p><w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p><w:sectPr/>",
        )
        r_dup = run_cli(
            "embed-svg", str(dup_doc), str(svg_dirty),
            "--replace-marker", "【插图：图1】", "--out", str(self.tmp_dir / "out2.docx"),
        )
        self.assertNotEqual(r_dup.returncode, 0, "重复 marker 未被拒绝")

        # 3) P2: 双位置参数互斥 + --width-cm nan 报错
        clean_doc = self.tmp_dir / "clean_marker.docx"
        build_sample_docx(clean_doc, "<w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p><w:sectPr/>")
        r_both = run_cli(
            "embed-svg", str(clean_doc), str(svg_dirty),
            "--replace-marker", "【插图：图1】", "--after-paragraph", "P0",
            "--out", str(self.tmp_dir / "out3.docx"),
        )
        self.assertNotEqual(r_both.returncode, 0)
        r_nan_w = run_cli(
            "embed-svg", str(clean_doc), str(svg_dirty),
            "--replace-marker", "【插图：图1】", "--width-cm", "nan",
            "--out", str(self.tmp_dir / "out4.docx"),
        )
        self.assertNotEqual(r_nan_w.returncode, 0)

        # 4) P1 安全: 清洗 SVG 内 script / 外部 image / on* 事件，并拒绝 DOCTYPE/ENTITY
        out_san = self.tmp_dir / "sanitized.docx"
        r_san = run_cli(
            "embed-svg", str(clean_doc), str(svg_dirty),
            "--replace-marker", "【插图：图1】", "--out", str(out_san), "--json",
        )
        self.assertEqual(r_san.returncode, 0, r_san.stdout + r_san.stderr)
        san_d = json.loads(r_san.stdout)
        self.assertGreaterEqual(len(san_d["sanitized_warnings"]), 3)
        with zipfile.ZipFile(out_san, "r") as zf:
            svg_member = san_d["svg_member"]
            embedded_svg = zf.read(svg_member).decode("utf-8")
            self.assertNotIn("<script", embedded_svg.lower())
            self.assertNotIn("evil.example", embedded_svg.lower())
            self.assertNotIn("onload", embedded_svg.lower())
            self.assertNotIn("onclick", embedded_svg.lower())

        xxe_svg = self.tmp_dir / "xxe.svg"
        xxe_svg.write_text('<!DOCTYPE svg [<!ENTITY xxe SYSTEM "file:///etc/passwd">]><svg xmlns="http://www.w3.org/2000/svg"/>', encoding="utf-8")
        r_xxe = run_cli("embed-svg", str(clean_doc), str(xxe_svg), "--replace-marker", "【插图：图1】", "--out", str(self.tmp_dir / "out_xxe.docx"))
        self.assertNotEqual(r_xxe.returncode, 0)

    def test_issue7_placeholders_footnotes_headers_captions_numbered_refs_and_zip_bomb(self) -> None:
        # 1) 残留【插图】、脚注/页眉【待填】与编造数字、表1叙述句不误判题注、编号式参考文献「5 参考文献」、千分位 1,000 == 1000
        orig_doc = self.tmp_dir / "rich_orig.docx"
        rev_doc = self.tmp_dir / "rich_rev.docx"
        body_orig = (
            "<w:p><w:r><w:t>表1展示了各维度均值，具体见下表。样本共计 1,000 份。</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>表 1 各维度描述性统计</w:t></w:r></w:p>"
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>5 参考文献</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>[1] 王五. 原文献条目[J]. 管理世界, 2024.</w:t></w:r></w:p>"
            "<w:sectPr/>"
        )
        # rev_doc: 1,000 改写为 1000（等价守恒应通过），且表1叙述句不致重复表题
        body_rev_ok = body_orig.replace("1,000", "1000")
        build_sample_docx(orig_doc, body_orig)
        build_sample_docx(rev_doc, body_rev_ok)
        r_equiv = run_cli("verify", str(orig_doc), str(rev_doc), "--json")
        self.assertEqual(r_equiv.returncode, 0, r_equiv.stdout + r_equiv.stderr)
        eq_d = json.loads(r_equiv.stdout)
        self.assertTrue(eq_d["passed"])
        self.assertEqual(eq_d["figure_table_audit"]["table_captions"], ["1"])

        # 编号式「5 参考文献」下的条目默认锁定，篡改即 FAIL
        rev_tamper_ref = self.tmp_dir / "tamper_num_ref.docx"
        build_sample_docx(rev_tamper_ref, body_orig.replace("王五", "赵六"))
        r_ref_lock = run_cli("verify", str(orig_doc), str(rev_tamper_ref), "--json")
        self.assertEqual(r_ref_lock.returncode, 2)
        self.assertFalse(json.loads(r_ref_lock.stdout)["checks"]["structure_zero_loss"])

        # 残留【插图】占位符在 scan --strict 与 verify 均必须阻断
        fig_marker_doc = self.tmp_dir / "leftover_fig.docx"
        build_sample_docx(fig_marker_doc, "<w:p><w:r><w:t>【插图：图1】</w:t></w:r></w:p><w:sectPr/>")
        r_strict = run_cli("scan", str(fig_marker_doc), "--strict", "--json")
        self.assertEqual(r_strict.returncode, 2)
        self.assertGreaterEqual(json.loads(r_strict.stdout)["scan_meta"]["hard_violations"].get("E4_placeholder_residue", 0), 1)
        r_ver_fig = run_cli("verify", str(fig_marker_doc), str(fig_marker_doc), "--json")
        self.assertEqual(r_ver_fig.returncode, 2)

        # 脚注/页眉中藏【待填】或编造数字必须被 verify 抓获
        fn_orig = self.tmp_dir / "fn_orig.docx"
        fn_rev = self.tmp_dir / "fn_rev.docx"
        with zipfile.ZipFile(fn_orig, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", f"{W_HEADER}<w:document {DOC_NS}><w:body><w:p><w:r><w:t>正文</w:t></w:r></w:p><w:sectPr/></w:body></w:document>")
            zf.writestr("word/header1.xml", f"{W_HEADER}<w:hdr {DOC_NS}><w:p><w:r><w:t>毕业论文</w:t></w:r></w:p></w:hdr>")
            zf.writestr("word/footnotes.xml", f'{W_HEADER}<w:footnotes {DOC_NS}><w:footnote w:id="1"><w:p><w:r><w:t>样本均值 3.5</w:t></w:r></w:p></w:footnote></w:footnotes>')
        with zipfile.ZipFile(fn_rev, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", f"{W_HEADER}<w:document {DOC_NS}><w:body><w:p><w:r><w:t>正文</w:t></w:r></w:p><w:sectPr/></w:body></w:document>")
            zf.writestr("word/header1.xml", f"{W_HEADER}<w:hdr {DOC_NS}><w:p><w:r><w:t>毕业论文【待填：学院】</w:t></w:r></w:p></w:hdr>")
            zf.writestr("word/footnotes.xml", f'{W_HEADER}<w:footnotes {DOC_NS}><w:footnote w:id="1"><w:p><w:r><w:t>样本均值 9.9</w:t></w:r></w:p></w:footnote></w:footnotes>')
        r_fn = run_cli("verify", str(fn_orig), str(fn_rev), "--json")
        self.assertEqual(r_fn.returncode, 2)
        fn_d = json.loads(r_fn.stdout)
        self.assertFalse(fn_d["checks"]["hygiene_clean"])
        self.assertFalse(fn_d["checks"]["number_conservation"])

        # --paragraphs 999 越界必须报错而非假干净
        r_oob = run_cli("scan", str(orig_doc), "--paragraphs", "999")
        self.assertNotEqual(r_oob.returncode, 0)

        # scan 默认扫表格（表格里的硬红线可见）
        tbl_bad = self.tmp_dir / "tbl_bad.docx"
        build_sample_docx(tbl_bad, "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表格【待填：指标】</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>")
        r_tbl_scan = run_cli("scan", str(tbl_bad), "--json")
        self.assertEqual(r_tbl_scan.returncode, 0)
        ts_d = json.loads(r_tbl_scan.stdout)
        self.assertGreaterEqual(len(ts_d["table_hits"]), 1)
        self.assertGreaterEqual(ts_d["scan_meta"]["hard_violations"].get("E4_placeholder_residue", 0), 1)

        # P1 安全: 伪造高压缩比 Zip Bomb 必须被拒绝
        bomb = self.tmp_dir / "bomb.docx"
        with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("word/document.xml", "<w:document/>")
            zf.writestr("word/blob.xml", b"A" * (60 * 1024 * 1024))
        r_bomb = run_cli("inspect", str(bomb))
        self.assertNotEqual(r_bomb.returncode, 0)
        self.assertIn("安全拦截", r_bomb.stderr)


if __name__ == "__main__":
    unittest.main()
