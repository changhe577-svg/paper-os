#!/usr/bin/env python3
"""
zero-format-loss-docx 核心脚本 docx_audit.py 与纯标准库原地改写手册的回归测试集。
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
SKILL_DIR = ROOT / "skills" / "zero-format-loss-docx"
AUDIT_PY = SKILL_DIR / "scripts" / "docx_audit.py"
OOXML_DOC = SKILL_DIR / "references" / "ooxml-editing.md"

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


def run_cli(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-B", str(AUDIT_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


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
        <w:p><w:r><w:t>依据消费者感知价值理论，2025 年该品类退货率并非源于商品质量，而是冷链物流作为生鲜履约的重要载体扮演着不可或缺的桥梁角色。2025 年退货率从 8.4% 降至 5.1%，此案例充分印证了数字化赋能的至关重要性，具有重要的现实意义。</w:t></w:r><w:ins w:id="1"><w:r><w:t></w:t></w:r></w:ins><w:del w:id="2"><w:r><w:delText>废弃旧句</w:delText></w:r></w:del></w:p>
        <w:p><w:r><w:t>对于中小制造企业而言，当原材料价格在短期内剧烈波动时，指标, 显示团队完成了对工单流程的优化(详见表1)，处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。**重点结论** 希望对您的论文有所帮助。</w:t></w:r></w:p>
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
        <w:p><w:r><w:t>2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），指标显示处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。重点结论已整理完毕。</w:t></w:r></w:p>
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

    def test_inspect_structure_and_protected_nodes(self) -> None:
        orig, _ = self._create_pair()
        res = run_cli("inspect", str(orig), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        s = data["summary"]
        self.assertEqual(s["sections_count"], 2)
        self.assertEqual(s["page_number_fields"], 2)
        self.assertEqual(s["tables_count"], 1)
        self.assertEqual(s["media_files_count"], 1)
        self.assertEqual(s["embedded_drawings_count"], 1)
        self.assertEqual(s["comments_count"], 1)
        self.assertEqual(s["revisions_total"], 2)
        self.assertTrue(data["paragraphs"][0]["has_sect_pr"])
        self.assertIn("drawing", data["paragraphs"][5]["protected_nodes"])

    def test_scan_rules_quote_protection_and_references_skip(self) -> None:
        orig, _ = self._create_pair()
        res = run_cli("scan", str(orig), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)

        flagged_ids = {p["id"] for p in data["flagged_paragraphs"]}
        self.assertEqual(flagged_ids, {"P2", "P3"})
        # 连续翻译腔无吞字：对于…而言 + 当…时 均命中
        self.assertEqual(data["rule_totals"].get("C2_translation_shell"), 2)
        # 半角标点命中 2 处（指标, 显示 + 优化(详见表1)），不误伤 (p < 0.01)
        self.assertEqual(data["rule_totals"].get("E2_halfwidth_punct"), 2)
        # 硬红线均检出
        self.assertGreaterEqual(data["scan_meta"]["hard_violations"].get("E2_markdown_residue", 0), 1)
        self.assertGreaterEqual(data["scan_meta"]["hard_violations"].get("E3_chatbot_residue", 0), 1)

    def test_scan_repeated_opener_and_excessive_bold(self) -> None:
        body = """
        <w:p><w:r><w:t>此外，第一段持续说明样本分布情况并交代抽样来源。</w:t></w:r></w:p>
        <w:p><w:r><w:t>然而，第二段接着对比不同组别的响应速度差异。</w:t></w:r></w:p>
        <w:p><w:r><w:t>因此，第三段继续汇报问卷回收周期与有效样本率。</w:t></w:r></w:p>
        <w:p>
          <w:r><w:rPr><w:b/></w:rPr><w:t>指标一</w:t></w:r>
          <w:r><w:t>与</w:t></w:r>
          <w:r><w:rPr><w:b/></w:rPr><w:t>指标二</w:t></w:r>
          <w:r><w:t>以及</w:t></w:r>
          <w:r><w:rPr><w:b/></w:rPr><w:t>指标三</w:t></w:r>
          <w:r><w:t>均保持稳定。</w:t></w:r>
        </w:p>
        <w:sectPr/>
        """
        doc = self.tmp_dir / "streak.docx"
        build_sample_docx(doc, body)
        res = run_cli("scan", str(doc), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertEqual(data["rule_totals"].get("B3_repeated_opener"), 1)
        self.assertEqual(data["rule_totals"].get("E2_excessive_bold"), 1)

    def test_verify_pass_and_fail_enforcement(self) -> None:
        orig, rev = self._create_pair()
        before_json = self.tmp_dir / "before.json"
        before_json.write_text(run_cli("scan", str(orig), "--json").stdout, encoding="utf-8")

        # 1) 合规改写：结构零破坏 + 锁定段未动 + 洁净 + 数字守恒 -> PASS (0)
        ok = run_cli(
            "verify",
            str(orig),
            str(rev),
            "--before",
            str(before_json),
            "--allowed-paragraphs",
            "2-3",
            "--json",
        )
        self.assertEqual(ok.returncode, 0, ok.stdout)
        ok_data = json.loads(ok.stdout)
        self.assertTrue(ok_data["passed"])
        self.assertEqual(ok_data["ai_trace_comparison"]["after_total_hits"], 0)

        # 2) 负样本：删页脚 + 越界修改锁定段 P4 + 丢 5.1% 编造 99.8% + 残留 Markdown -> FAIL (2)
        broken_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>生鲜电商冷链履约优化研究</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>提交年份：2026</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1.1 实证结果分析</w:t></w:r></w:p>
        <w:p><w:r><w:t>2025 年该品类退货率由 8.4% 降至 **99.8%**，2025 年反馈良好。</w:t></w:r></w:p>
        <w:p><w:r><w:t>原材料价格短期剧烈波动时，中小制造企业优化了工单流程（详见表1），处理耗时从 48 分钟降至 19 分钟，且满足显著性检验 (p &lt; 0.01)。</w:t></w:r></w:p>
        <w:p><w:r><w:t>越界修改了锁定段落。</w:t></w:r></w:p>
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
        self.assertIn("5.1%", fd["number_diff"]["lost"])
        self.assertIn("99.8%", fd["number_diff"]["added"])

    def test_ooxml_editing_stdlib_recipe_works(self) -> None:
        """实测 references/ooxml-editing.md 中的纯标准库原地改写代码 100% 可执行且安全。"""
        doc_text = OOXML_DOC.read_text(encoding="utf-8")
        blocks = re.findall(r"```python\n(.*?)```", doc_text, re.DOTALL)
        self.assertGreaterEqual(len(blocks), 2)
        ns: dict = {}
        exec(blocks[1], ns)
        patch_stdlib = ns["patch_docx_paragraphs_stdlib"]

        orig_body = """
        <w:p><w:pPr><w:pStyle w:val="Title"/><w:sectPr/></w:pPr><w:r><w:t>封面</w:t></w:r></w:p>
        <w:p><w:r><w:t>对于企业而言，团队完成了对流程的优化，耗时由 30 分钟降至 12 分钟。</w:t></w:r></w:p>
        <w:p><w:r><w:drawing/></w:r><w:r><w:t>图 1</w:t></w:r></w:p>
        <w:sectPr/>
        """
        orig = self.tmp_dir / "stdlib_orig.docx"
        patched = self.tmp_dir / "stdlib_patched.docx"
        build_sample_docx(orig, orig_body)

        # 尝试覆写含图片段落 P2 必须抛 ValueError
        with self.assertRaises(ValueError):
            patch_stdlib(str(orig), str(patched), {2: "非法覆写"})

        # 正常原地精修 P1 并通过 verify
        patch_stdlib(str(orig), str(patched), {1: "团队优化了流程，耗时由 30 分钟降至 12 分钟。"})
        ver = run_cli("verify", str(orig), str(patched), "--allowed-paragraphs", "1")
        self.assertEqual(ver.returncode, 0, ver.stdout)


if __name__ == "__main__":
    unittest.main()
