#!/usr/bin/env python3
"""
零依赖 Word（.docx）OOXML 结构体检、分层 AI 痕迹扫描、图表编号核查与改后双验收工具。

特点：
- 仅使用 Python >= 3.10 标准库（zipfile / xml.etree.ElementTree / difflib / re / json），无需安装 python-docx；
- 绝不修改任何输入文档（仅在显式指定 --out 时写出分析结果 JSON）；
- 遵循低上下文设计：终端默认输出紧凑摘要，支持 --out 将完整明细落盘 JSON；
- 提供 inspect（结构体检 + 默认锁定区识别 + 图表题注核查）、scan（逐段 AI 痕迹与占位符预检）、
  verify（内容对齐 diff + 默认锁定封面/标题/参考文献/致谢 + 表格改动定位 + 分级占位符审核 +
  排除图/表/引用编号的精准数字守恒 + 图表引用一致性 + 基线严格校验）三大子命令。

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
import re
import shutil
import struct
import subprocess
import tempfile
import zipfile
import zlib
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
XML_NS = "http://www.w3.org/XML/1998/namespace"

# 修改段落时必须保护的特殊节点（含图片、公式、域代码、脚注等）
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

# 屏蔽直接引语（引号内文字不参与 AI 文风扫描，避免误伤引文）
DIRECT_QUOTE_RE = re.compile(r"“[^”\n]{2,}”|「[^」\n]{2,}」|\"[^\"\n]{4,}\"")

# 提取正文数字、百分比、年份、统计 p 值等关键数值 Token（用于信息守恒核验）
NUMBER_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?:p\s*[<>=≤≥]\s*0?\.\d+|\d+(?:,\d{3})*(?:\.\d+)?\s*[%‰]?)"
    r"(?![A-Za-z0-9_])",
    re.IGNORECASE,
)

SECTION_NUM_PREFIX_RE = re.compile(r"^\s*\d+(?:\.\d+)+\s+")
REF_LIST_PREFIX_RE = re.compile(r"^\s*(?:\[\d+\]|\d+\.)\s+")
# 排除正文中的顺序引用编号 [1]、[1-3]、[1, 3] 与图/表编号（#9）
INLINE_CITATION_NUM_RE = re.compile(r"\[(?:\d+(?:\s*[-–—]\s*\d+)?(?:\s*[,，]\s*\d+(?:\s*[-–—]\s*\d+)?)*)\]")
FIG_TBL_NUM_TOKEN_RE = re.compile(
    r"(?:图|表|Fig\.?|Figure|Table|Tab\.?)\s*\d+(?:[-.]\d+)?"
    r"(?:\s*(?:[-–—~～、,，]|和|与)\s*\d+(?:[-.]\d+)?)*(?!\s*[%‰])",
    re.IGNORECASE,
)

# 独立图题 / 表题识别（段首）
FIG_CAPTION_RE = re.compile(r"^\s*(?:图|Fig\.?|Figure)\s*(\d+(?:[-.]\d+)?)\b", re.IGNORECASE)
TBL_CAPTION_RE = re.compile(r"^\s*(?:表|Table)\s*(\d+(?:[-.]\d+)?)\b", re.IGNORECASE)
# 正文交叉引用识别（非题注段落中出现）
FIG_MENTION_RE = re.compile(r"(?:图|Fig\.?|Figure)\s*(\d+(?:[-.]\d+)?)(?!\s*%)", re.IGNORECASE)
TBL_MENTION_RE = re.compile(r"(?:表|Table)\s*(\d+(?:[-.]\d+)?)(?!\s*%)", re.IGNORECASE)

# 终稿残留未完成占位符 / 待核验标记分级正则（#15 + Issue #2 #1）
# 1) 中文明确未完成标记（全篇含参考文献区均硬阻断，除非显式 --allow-placeholder）
CN_HARD_PLACEHOLDER_RE = re.compile(
    r"(?:【\s*(?:待填|待补充?|待核验|待完善|待修改|待确认)[^】\n]*】|"
    r"\[\s*(?:待填|待补充?|待核验|材料稀薄|待确认)[^\]\n]*\])"
)
# 2) 英文未完成标记（正文与表格硬阻断；参考文献区豁免，避免误伤题名含 TODO 等词）
EN_HARD_PLACEHOLDER_RE = re.compile(r"(?<![A-Za-z0-9_])(?:TODO|TBD|FIXME)(?![A-Za-z0-9_])")
# 正文与表格硬阻断合集（不含常用于中文企业/机构匿名化的 XXX）
PLACEHOLDER_RESIDUE_RE = re.compile(
    f"(?:{CN_HARD_PLACEHOLDER_RE.pattern}|{EN_HARD_PLACEHOLDER_RE.pattern})"
)
# 3) XXX 降级为温和提示（中文论文常用于“以 XXX 公司为例”匿名化；不阻断 verify，可用 --allow-placeholder XXX 静默）
XXX_NOTICE_RE = re.compile(r"(?<![A-Za-z0-9_])XXX(?![A-Za-z0-9_])")

# 温和正常学术衔接词（单一出现时不误报高风险 A2，仅组合出现才计入，#23）
MILD_ACADEMIC_TRANSITION_RE = re.compile(r"(?:综上所述|总而言之|由此可见|不难看出)")

# 默认锁定章节识别（容忍尾随中英文冒号与中文间距，#8）
REF_SECTION_HEADING_RE = re.compile(r"^(?:参\s*考\s*文\s*献|References?)\s*[:：]?\s*$", re.IGNORECASE)
ACK_OR_DECL_HEADING_RE = re.compile(
    r"^(?:致\s*谢|谢\s*辞|Acknowledgements?|原创性声明|学位论文使用授权声明|版权声明|目\s*录|Contents?)\s*[:：]?\s*$",
    re.IGNORECASE,
)


@dataclass
class RuleSpec:
    code: str
    category: str
    label: str
    weight: float
    pattern: re.Pattern[str]
    hard: bool = False
    skip_quotes: bool = True


SCAN_RULES: list[RuleSpec] = [
    RuleSpec(
        code="A1_theory_opener",
        category="A.学术结构",
        label="段首理论/框架机械起笔",
        weight=3.0,
        pattern=re.compile(
            r"^\s*(?:依据|基于|根据|按照|遵循)[^，。；！？]{1,22}(?:理论|框架|视角|模型|原则|观点)"
        ),
    ),
    RuleSpec(
        code="A2_formulaic_closer",
        category="A.学术结构",
        label="段末套路总结或泛化拔高",
        weight=3.0,
        pattern=re.compile(
            r"(?:此案例(?:充分)?(?:印证|揭示|挑战|表明)了|"
            r"具有重要的(?:理论意义|现实意义|战略意义|指导意义)|前景广阔|未来可期|开辟了新方向|提供了全新思路)"
        ),
    ),
    RuleSpec(
        code="A3_passive_template",
        category="A.学术结构",
        label="被动分析空壳或模板问题句",
        weight=2.0,
        pattern=re.compile(
            r"(?:该(?:设计|处理|方法|决策|方案)(?:充分)?(?:体现了|反映了|基于)|上述选择印证了|"
            r"面临的核心问题是|核心挑战在于|主要矛盾体现在)"
        ),
    ),
    RuleSpec(
        code="A4_vague_authority",
        category="A.学术结构",
        label="模糊权威归因（缺具体出处）",
        weight=3.0,
        pattern=re.compile(
            r"(?:专家(?:普遍)?认为|业内(?:普遍)?认为|有观点认为|一些学者指出|众多研究表明|研究表明[，,:：])"
        ),
    ),
    RuleSpec(
        code="B1_strawman_contrast",
        category="B.翻案与节奏",
        label="翻案腔/虚假对立句式",
        weight=3.0,
        pattern=re.compile(
            r"(?:(?:不是|并非)[^，。；！？]{1,28}[，,]?(?:而)?是|"
            r"不仅(?:仅)?是[^，。；！？]{1,28}[，,]?(?:更|而)是|"
            r"不在于[^，。；！？]{1,28}[，,]?而在于|"
            r"与其说[^，。；！？]{1,28}[，,]?不如说|"
            r"(?:表面|看似)[^，。；！？]{1,24}[，,]?(?:实则|实际(?:上)?)|"
            r"你以为[^，。；！？]{1,24}[，,]?其实)"
        ),
    ),
    RuleSpec(
        code="B2_dense_enumeration",
        category="B.翻案与节奏",
        label="密集顿号罗列或工整三元对称",
        weight=2.0,
        pattern=re.compile(
            r"(?:[^，。；！？\n]{1,14}、[^，。；！？\n]{1,14}、[^，。；！？\n]{1,14}、[^，。；！？\n]{1,14}|"
            r"理论上[^。；]{2,30}[；;]实践上[^。；]{2,30}[；;]方法上)"
        ),
    ),
    RuleSpec(
        code="B4_staged_opener",
        category="B.翻案与节奏",
        label="起跑式空转铺垫",
        weight=2.0,
        pattern=re.compile(
            r"(?:接下来(?:我们)?(?:将)?深入(?:探讨|分析|了解)|下面将从以下几个方面(?:展开)?(?:阐述|分析|介绍)|"
            r"本文将从.{1,16}维度展开深入探讨)"
        ),
    ),
    RuleSpec(
        code="C1_long_modifier",
        category="C.中文翻译腔",
        label="过长前置定语/多重“的”字连叠",
        weight=2.0,
        pattern=re.compile(r"[^，。；！？\s]{5,}的[^，。；！？\s]{4,}的[^，。；！？\s]{2,}"),
    ),
    RuleSpec(
        code="C2_translation_shell",
        category="C.中文翻译腔",
        label="“当……时”长从句或前置话题壳",
        weight=2.0,
        pattern=re.compile(
            r"(?:(?<=^)|(?<=[，。！？；\n]))\s*"
            r"(?:当[^，。；！？]{8,40}时(?=[，,])|"
            r"(?:对于[^，。；！？]{2,18}(?:来说|而言)|"
            r"对[^，。；！？]{2,18}而言|就[^，。；！？]{2,16}而言)(?=[，,]))"
        ),
    ),
    RuleSpec(
        code="C3_zero_subject_or_restate",
        category="C.中文翻译腔",
        label="段首零主语评论或同义复述提示",
        weight=2.0,
        pattern=re.compile(
            r"(?:^\s*(?:值得注意的是|需要指出的是|不难发现|关键在于|问题在于|听起来|看起来)[，,]|"
            r"[。！？]\s*(?:这意味着|这表明|这说明|换句话说)[，,])"
        ),
    ),
    RuleSpec(
        code="D1_copula_avoidance",
        category="D.词汇与系动词",
        label="系动词回避（作为载体/扮演角色）",
        weight=3.0,
        pattern=re.compile(
            r"(?:作为[^，。；！？]{1,18}的重要载体|"
            r"扮演(?:着)?[^，。；！？]{1,16}的?(?:重要|关键|核心|桥梁)?角色|"
            r"充当(?:着)?[^，。；！？]{1,16}的?(?:桥梁|角色|功能)|"
            r"构成了[^，。；！？]{1,16}的?(?:核心)?基石)"
        ),
    ),
    RuleSpec(
        code="D2_nominalized_verb",
        category="D.词汇与系动词",
        label="名词化虚动词壳",
        weight=2.0,
        pattern=re.compile(
            r"(?:完成了对[^，。；！？]{1,18}的(?:优化|测算|调整|分析|梳理|检查|构建)|"
            r"实现了[^，。；！？]{1,18}的(?:显著|全面|大幅|有效)?(?:提升|跃升|优化|突破)|"
            r"进行了[^，。；！？]{1,18}的(?:深入)?(?:探讨|分析|研究|调整))"
        ),
    ),
    RuleSpec(
        code="D3_ai_buzzwords",
        category="D.词汇与系动词",
        label="高危 AI 空泛虚词",
        weight=1.5,
        pattern=re.compile(
            r"(?:赋能|抓手|深刻揭示|至关重要|不可或缺|全方位|无缝衔接|"
            r"犹如一把双刃剑|赋予了新的生命力|重塑生态|里程碑式)"
        ),
    ),
    RuleSpec(
        code="D4_metaphor_or_colloquial",
        category="D.词汇与系动词",
        label="拟人化理想喻体或禁用口语起手式",
        weight=3.0,
        pattern=re.compile(
            r"(?:(?:像|相当于)(?:一位|一个)[^，。；！？]{0,10}(?:导师|管家|助手|秘书|顾问|审查员)|"
            r"永不疲倦|(?:^|[。！？\n])\s*(?:说白了|说穿了|先说结论)[，,:：])"
        ),
    ),
    RuleSpec(
        code="E1_dash_or_colon_crutch",
        category="E.标点与残渣",
        label="揭晓式破折号/提示语冒号/空转引列表",
        weight=2.0,
        pattern=re.compile(
            r"(?:——|(?:"
            r"一句话总结|核心是|本质上|原因如下|具体如下|主要如下|常见场景包括|具体表现如下"
            r")[:：])"
        ),
    ),
    RuleSpec(
        code="E2_markdown_residue",
        category="E.标点与残渣",
        label="残留 Markdown 标记（硬红线）",
        weight=4.0,
        pattern=re.compile(r"(?:\*\*[^*\n]{1,40}\*\*|^\s*#{1,6}\s+\S|^\s*[-*]\s+\S)"),
        hard=True,
        skip_quotes=False,
    ),
    RuleSpec(
        code="E2_halfwidth_punct",
        category="E.标点与残渣",
        label="中文正文混入英文半角标点",
        weight=2.5,
        pattern=re.compile(
            r"(?:[\u4e00-\u9fff][,;:]\s*[\u4e00-\u9fff]|"
            r"[\u4e00-\u9fff]\([^)\n]*[\u4e00-\u9fff][^)\n]*\))"
        ),
    ),
    RuleSpec(
        code="E3_chatbot_residue",
        category="E.标点与残渣",
        label="助手对话残渣（硬红线）",
        weight=5.0,
        pattern=re.compile(
            r"(?:好的[，,]以下是|以下是为您(?:改写|润色|整理|修改)|"
            r"希望对您(?:的论文|的工作)?有所帮助|希望以上内容对你有帮助|"
            r"如需进一步(?:修改|润色|调整)|作为(?:一个)?\s*AI(?:\s*助手|语言模型)?)"
        ),
        hard=True,
        skip_quotes=False,
    ),
    RuleSpec(
        code="E4_placeholder_residue",
        category="E.标点与残渣",
        label="残留未完成占位符或待核验标记（硬红线）",
        weight=5.0,
        pattern=PLACEHOLDER_RESIDUE_RE,
        hard=True,
        skip_quotes=False,
    ),
    RuleSpec(
        code="E4_xxx_notice",
        category="E.标点与残渣",
        label="疑似匿名化或占位缩写 XXX（提醒核对，非阻断）",
        weight=1.0,
        pattern=XXX_NOTICE_RE,
        hard=False,
        skip_quotes=False,
    ),
]

OPENER_CONNECTIVE_RE = re.compile(
    r"^\s*(?:此外|然而|因此|与此同时|另外|其次|再次|最后|换言之|不仅如此)[，,]?"
)


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    parts: list[str] = []

    def walk(node: ET.Element) -> None:
        lname = _local_name(node.tag)
        if lname in {"del", "delText", "instrText", "pPr", "rPr"}:
            return
        if lname == "t" and node.text:
            parts.append(node.text)
        elif lname == "tab":
            parts.append("\t")
        elif lname in {"br", "cr"}:
            parts.append("\n")
        for child in node:
            walk(child)

    walk(p_elem)
    return "".join(parts)


def _count_bold_runs(p_elem: ET.Element) -> int:
    bold_count = 0
    for r in p_elem.findall(f".//{W}r"):
        rpr = r.find(f"{W}rPr")
        if rpr is None:
            continue
        b = rpr.find(f"{W}b")
        if b is None:
            continue
        val = (b.attrib.get(f"{W}val") or "true").lower()
        if val in {"0", "false", "off"}:
            continue
        txt = "".join((t.text or "") for t in r.findall(f"{W}t")).strip()
        if txt:
            bold_count += 1
    return bold_count


def _get_paragraph_style(p_elem: ET.Element) -> str:
    ppr = p_elem.find(f"{W}pPr")
    if ppr is None:
        return ""
    pstyle = ppr.find(f"{W}pStyle")
    if pstyle is None:
        return ""
    return pstyle.attrib.get(f"{W}val", "")


def _is_heading_paragraph(p_elem: ET.Element, style_name: str) -> bool:
    low = style_name.lower()
    if any(k in low for k in ("heading", "title", "subtitle", "toc")) or "标题" in style_name:
        return True
    ppr = p_elem.find(f"{W}pPr")
    return ppr is not None and ppr.find(f"{W}outlineLvl") is not None


def _detect_protected_nodes(p_elem: ET.Element) -> list[str]:
    found: set[str] = set()
    for el in p_elem.iter():
        lname = _local_name(el.tag)
        if lname in PROTECTED_LOCAL_TAGS:
            found.add(lname)
    return sorted(found)


def _count_page_fields_in_xml(xml_bytes: bytes) -> int:
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return 0
    count = 0
    for el in root.iter():
        lname = _local_name(el.tag)
        if lname == "fldSimple":
            instr = el.attrib.get(f"{W}instr", "")
            if re.search(r"\b(?:PAGE|NUMPAGES)\b", instr, re.IGNORECASE):
                count += 1
        elif lname == "instrText" and el.text:
            if re.search(r"\b(?:PAGE|NUMPAGES)\b", el.text, re.IGNORECASE):
                count += 1
    return count


def _check_seq_gaps(labels: list[str]) -> list[str]:
    """检查纯数字连续编号（如 1, 2, 4）是否跳号。"""
    ints = sorted({int(x) for x in labels if x.isdigit()})
    if not ints:
        return []
    return [str(i) for i in range(1, max(ints) + 1) if i not in ints]


def audit_figure_table_refs(paragraphs: list[dict[str, Any]]) -> dict[str, Any]:
    """核查全篇图/表题注编号连续性、重号与正文交叉引用一致性。"""
    fig_captions: list[str] = []
    tbl_captions: list[str] = []
    fig_mentions: set[str] = set()
    tbl_mentions: set[str] = set()

    for p in paragraphs:
        txt = p["text"].strip()
        if not txt:
            continue
        is_fig_cap = len(txt) <= 80 and FIG_CAPTION_RE.match(txt)
        is_tbl_cap = len(txt) <= 80 and TBL_CAPTION_RE.match(txt)
        if is_fig_cap:
            fig_captions.append(is_fig_cap.group(1))
        elif is_tbl_cap:
            tbl_captions.append(is_tbl_cap.group(1))
        else:
            for m in FIG_MENTION_RE.finditer(txt):
                fig_mentions.add(m.group(1))
            for m in TBL_MENTION_RE.finditer(txt):
                tbl_mentions.add(m.group(1))

    fig_set, tbl_set = set(fig_captions), set(tbl_captions)
    fig_dup = sorted(k for k, v in Counter(fig_captions).items() if v > 1)
    tbl_dup = sorted(k for k, v in Counter(tbl_captions).items() if v > 1)
    fig_gaps = _check_seq_gaps(fig_captions)
    tbl_gaps = _check_seq_gaps(tbl_captions)
    fig_dangling = sorted(fig_mentions - fig_set) if (fig_captions or fig_mentions) else []
    tbl_dangling = sorted(tbl_mentions - tbl_set) if (tbl_captions or tbl_mentions) else []
    fig_uncited = sorted(fig_set - fig_mentions)
    tbl_uncited = sorted(tbl_set - tbl_mentions)

    issues: list[str] = []
    if fig_dup:
        issues.append(f"图题注存在重复编号: {fig_dup}")
    if tbl_dup:
        issues.append(f"表题注存在重复编号: {tbl_dup}")
    if fig_gaps:
        issues.append(f"图题注编号跳号（缺失）: {fig_gaps}")
    if tbl_gaps:
        issues.append(f"表题注编号跳号（缺失）: {tbl_gaps}")
    if fig_dangling:
        issues.append(f"正文引用了不存在的图编号: {fig_dangling}")
    if tbl_dangling:
        issues.append(f"正文引用了不存在的表编号: {tbl_dangling}")

    warnings: list[str] = []
    if fig_uncited:
        warnings.append(f"存在正文未提及的孤立图题注: {fig_uncited}")
    if tbl_uncited:
        warnings.append(f"存在正文未提及的孤立表题注: {tbl_uncited}")

    return {
        "figure_captions": fig_captions,
        "table_captions": tbl_captions,
        "figure_mentions": sorted(fig_mentions),
        "table_mentions": sorted(tbl_mentions),
        "issues": issues,
        "warnings": warnings,
    }


def detect_default_locked_paragraphs(paragraphs: list[dict[str, Any]]) -> dict[int, str]:
    """自动识别默认锁定段落：封面/前置分节、标题、参考文献节、致谢/声明/目录节（#8）。"""
    locked: dict[int, str] = {}

    # 1. 文档前部的首个分节符及之前段落视为封面/前置信息区
    first_sect_idx: int | None = None
    for p in paragraphs[:20]:
        if p["has_sect_pr"]:
            first_sect_idx = p["index"]
            break
    if first_sect_idx is not None:
        for i in range(0, first_sect_idx + 1):
            locked[i] = "封面/前置节"

    # 2. 遍历识别标题、无分节符封面元数据、参考文献、致谢/声明/目录
    active_locked_section: str | None = None
    seen_body_heading = False
    cover_meta_re = re.compile(r"^(?:姓名|作者|学号|专业|学院|院系|指导教师|导师|班级|提交日期|完成日期)[:：]")
    for p in paragraphs:
        idx = p["index"]
        txt = p["text"].strip()
        style_low = (p.get("style") or "").lower()

        if any(k in style_low for k in ("title", "subtitle", "cover")) or "封面" in p.get("style", ""):
            locked.setdefault(idx, "封面/标题")
        elif not seen_body_heading and idx < 15 and len(txt) <= 45 and cover_meta_re.match(txt):
            locked.setdefault(idx, "封面信息")

        is_ref_heading = bool(txt and REF_SECTION_HEADING_RE.fullmatch(txt))
        is_ack_heading = bool(txt and ACK_OR_DECL_HEADING_RE.fullmatch(txt))

        if is_ref_heading:
            active_locked_section = "参考文献"
            locked[idx] = "标题/参考文献"
            seen_body_heading = True
            continue
        if is_ack_heading:
            active_locked_section = "致谢/声明/目录"
            locked[idx] = "标题/致谢"
            seen_body_heading = True
            continue

        if p["is_heading"]:
            active_locked_section = None
            locked.setdefault(idx, "标题")
            if not any(k in style_low for k in ("title", "subtitle", "cover")):
                seen_body_heading = True
            continue

        if active_locked_section is not None and txt:
            locked.setdefault(idx, active_locked_section)

    return locked


def parse_paragraph_selector(spec: str | None) -> set[int] | None:
    """解析段落索引白名单规格，如 '2-15' 或 '1,3,5-8'；非法输入给出友好用法提示（#24）。"""
    if spec is None:
        return None
    cleaned = spec.strip()
    if not cleaned:
        raise ValueError(
            "段落范围参数不能为空。正确用法示例: \"2-15\" 或 \"1,3,5-8\"（非负段落索引，逗号分隔，短横线表示范围）。"
        )
    indices: set[int] = set()
    for chunk in cleaned.split(","):
        chunk = chunk.strip()
        if not chunk:
            raise ValueError(
                f"段落范围参数格式无效: {spec!r}（存在空片段）。正确用法示例: \"2-15\" 或 \"1,3,5-8\"。"
            )
        m_single = re.fullmatch(r"(\d+)", chunk)
        m_range = re.fullmatch(r"(\d+)\s*-\s*(\d+)", chunk)
        if m_single:
            indices.add(int(m_single.group(1)))
        elif m_range:
            a, b = int(m_range.group(1)), int(m_range.group(2))
            if b < a:
                a, b = b, a
            indices.update(range(a, b + 1))
        else:
            raise ValueError(
                f"段落范围参数格式无效: {spec!r}（非法片段 {chunk!r}）。"
                "正确用法示例: \"2-15\" 或 \"1,3,5-8\"（仅支持非负整数及闭区间范围）。"
            )
    return indices


def extract_number_tokens(text: str) -> Counter[str]:
    """提取正文数据数值，排除章节编号、图/表编号与 [n] 引用编号（#9）。"""
    cleaned = SECTION_NUM_PREFIX_RE.sub("", text)
    cleaned = REF_LIST_PREFIX_RE.sub("", cleaned)
    cleaned = INLINE_CITATION_NUM_RE.sub(" ", cleaned)
    cleaned = FIG_TBL_NUM_TOKEN_RE.sub(" ", cleaned)
    tokens = [re.sub(r"\s+", "", m.group(0)).lower() for m in NUMBER_TOKEN_RE.finditer(cleaned)]
    return Counter(tokens)


def inspect_docx(path: Path) -> dict[str, Any]:
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在: {path}")

    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"无效或已损坏的 .docx 文件（非合法 Zip/OOXML 压缩包）: {path.name}") from exc

    with zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError(f"无效的 .docx 文件（缺少 word/document.xml）: {path}")

        doc_xml = zf.read("word/document.xml")
        root = ET.fromstring(doc_xml)
        body = root.find(f"{W}body")
        if body is None:
            raise ValueError("word/document.xml 中未找到 w:body 节点")

        headers = sorted(n for n in names if re.fullmatch(r"word/header\d*\.xml", n))
        footers = sorted(n for n in names if re.fullmatch(r"word/footer\d*\.xml", n))
        media_files = sorted(n for n in names if n.startswith("word/media/") and not n.endswith("/"))

        page_fields = _count_page_fields_in_xml(doc_xml)
        for hf in headers + footers:
            page_fields += _count_page_fields_in_xml(zf.read(hf))

        comments_count = 0
        if "word/comments.xml" in names:
            c_root = ET.fromstring(zf.read("word/comments.xml"))
            comments_count = sum(1 for el in c_root.iter() if _local_name(el.tag) == "comment")

        ins_count = sum(1 for el in root.iter() if _local_name(el.tag) == "ins")
        del_count = sum(1 for el in root.iter() if _local_name(el.tag) == "del")
        drawing_count = sum(1 for el in root.iter() if _local_name(el.tag) in {"drawing", "pict"})

        paragraphs: list[dict[str, Any]] = []
        table_paragraphs: list[dict[str, Any]] = []
        tables_count = 0
        sect_pr_in_paragraphs = 0
        headings: list[dict[str, Any]] = []

        p_idx = 0
        for child in list(body):
            lname = _local_name(child.tag)
            if lname == "p":
                text = _extract_paragraph_text(child)
                style = _get_paragraph_style(child)
                is_heading = _is_heading_paragraph(child, style)
                ppr = child.find(f"{W}pPr")
                has_sect = ppr is not None and ppr.find(f"{W}sectPr") is not None
                if has_sect:
                    sect_pr_in_paragraphs += 1
                protected = _detect_protected_nodes(child)
                bold_runs = _count_bold_runs(child)
                rec = {
                    "id": f"P{p_idx}",
                    "index": p_idx,
                    "style": style,
                    "is_heading": is_heading,
                    "has_sect_pr": has_sect,
                    "protected_nodes": protected,
                    "bold_runs": bold_runs,
                    "char_count": len(text.strip()),
                    "text": text,
                }
                paragraphs.append(rec)
                if is_heading and text.strip():
                    headings.append({"id": f"P{p_idx}", "style": style, "text": text.strip()[:80]})
                p_idx += 1
            elif lname == "tbl":
                t_idx = tables_count
                tables_count += 1
                for r_idx, tr in enumerate(child.findall(f"{W}tr")):
                    for c_idx, tc in enumerate(tr.findall(f"{W}tc")):
                        for tp_idx, tp in enumerate(tc.findall(f"{W}p")):
                            t_text = _extract_paragraph_text(tp)
                            if t_text.strip():
                                table_paragraphs.append(
                                    {
                                        "id": f"T{t_idx}R{r_idx}C{c_idx}P{tp_idx}",
                                        "text": t_text,
                                        "char_count": len(t_text.strip()),
                                    }
                                )

        default_locked = detect_default_locked_paragraphs(paragraphs)
        for p in paragraphs:
            p["default_locked"] = default_locked.get(p["index"], "")

        body_sect_pr = 1 if body.find(f"{W}sectPr") is not None else 0
        sections_count = sect_pr_in_paragraphs + body_sect_pr
        non_empty_paragraphs = sum(1 for p in paragraphs if p["char_count"] > 0)
        total_chars = sum(p["char_count"] for p in paragraphs)
        cjk_chars = sum(len(re.findall(r"[\u4e00-\u9fff]", p["text"])) for p in paragraphs)
        fig_tbl_audit = audit_figure_table_refs(paragraphs)

        return {
            "file": str(path),
            "summary": {
                "sections_count": sections_count,
                "headers": headers,
                "footers": footers,
                "page_number_fields": page_fields,
                "paragraphs_total": len(paragraphs),
                "paragraphs_non_empty": non_empty_paragraphs,
                "tables_count": tables_count,
                "table_non_empty_paragraphs": len(table_paragraphs),
                "media_files_count": len(media_files),
                "media_files": media_files,
                "embedded_drawings_count": drawing_count,
                "comments_count": comments_count,
                "revisions_ins_count": ins_count,
                "revisions_del_count": del_count,
                "revisions_total": ins_count + del_count,
                "total_chars": total_chars,
                "cjk_chars": cjk_chars,
                "figure_captions_count": len(fig_tbl_audit["figure_captions"]),
                "table_captions_count": len(fig_tbl_audit["table_captions"]),
                "default_locked_count": len(default_locked),
            },
            "figure_table_audit": fig_tbl_audit,
            "headings": headings,
            "paragraphs": paragraphs,
            "table_paragraphs": table_paragraphs,
        }


def parse_allowed_placeholders(specs: list[str] | None) -> set[str]:
    """解析 --allow-placeholder 白名单（支持重复传入或逗号分隔，大小写不敏感）。"""
    allowed: set[str] = set()
    for raw in specs or []:
        for tok in re.split(r"[,，]", raw):
            cleaned = tok.strip().upper()
            if cleaned:
                allowed.add(cleaned)
    return allowed


def _is_placeholder_allowed(token: str, allowed_placeholders: set[str]) -> bool:
    if not allowed_placeholders:
        return False
    norm = token.strip().upper()
    if norm in allowed_placeholders:
        return True
    inner = norm.strip("【】[] ")
    return any(a == inner or (len(a) >= 2 and inner.startswith(a)) for a in allowed_placeholders)


def scan_docx(
    path: Path,
    selected_indices: set[int] | None = None,
    include_tables: bool = False,
    allowed_placeholders: set[str] | None = None,
) -> dict[str, Any]:
    info = inspect_docx(path)
    allowed_ph = allowed_placeholders or set()
    rule_totals: Counter[str] = Counter()
    hard_violations: Counter[str] = Counter()
    paragraph_reports: list[dict[str, Any]] = []

    consecutive_opener_streak: list[int] = []
    scanned_count = 0
    total_risk_score = 0.0
    mild_transitions_ignored = 0
    in_references_section = False

    def flush_opener_streak() -> None:
        nonlocal total_risk_score
        if len(consecutive_opener_streak) >= 3:
            rule_totals["B3_repeated_opener"] += 1
            total_risk_score += 2.0
            for target_idx in consecutive_opener_streak:
                for rep in paragraph_reports:
                    if rep["index"] == target_idx:
                        rep["hits"].append(
                            {
                                "code": "B3_repeated_opener",
                                "category": "B.翻案与节奏",
                                "label": "连续 ≥3 段使用段首连接词路标",
                                "hard": False,
                                "count": 1,
                                "samples": [rep["preview"][:24]],
                            }
                        )
                        rep["risk_score"] = round(rep["risk_score"] + 1.0, 2)
        consecutive_opener_streak.clear()

    for p in info["paragraphs"]:
        idx = p["index"]
        text = p["text"].strip()

        if REF_SECTION_HEADING_RE.fullmatch(text):
            in_references_section = True
            flush_opener_streak()
            continue
        if in_references_section and p["is_heading"] and not REF_SECTION_HEADING_RE.fullmatch(text):
            in_references_section = False

        if selected_indices is not None and idx not in selected_indices:
            continue
        if not text:
            continue

        # 参考文献区跳过常规 AI 文风及题名中的 TODO/XXX，仅拦截中文明确未完成标记（【待填】/[待核验]）
        if in_references_section and selected_indices is None:
            ph_matches = [
                m for m in CN_HARD_PLACEHOLDER_RE.finditer(text)
                if not _is_placeholder_allowed(m.group(0), allowed_ph)
            ]
            if ph_matches:
                cnt = len(ph_matches)
                rule_totals["E4_placeholder_residue"] += cnt
                hard_violations["E4_placeholder_residue"] += cnt
                risk = 5.0 * min(cnt, 3)
                total_risk_score += risk
                paragraph_reports.append(
                    {
                        "id": p["id"],
                        "index": idx,
                        "style": p["style"],
                        "char_count": p["char_count"],
                        "protected_nodes": p["protected_nodes"],
                        "has_sect_pr": p["has_sect_pr"],
                        "risk_score": round(risk, 2),
                        "preview": text[:90] + ("…" if len(text) > 90 else ""),
                        "hits": [
                            {
                                "code": "E4_placeholder_residue",
                                "category": "E.标点与残渣",
                                "label": "残留未完成占位符或待核验标记（硬红线）",
                                "hard": True,
                                "count": cnt,
                                "samples": [m.group(0).strip()[:40] for m in ph_matches[:3]],
                            }
                        ],
                    }
                )
            continue

        scanned_count += 1
        masked_text = DIRECT_QUOTE_RE.sub("「引文」", text)
        hits: list[dict[str, Any]] = []
        risk = 0.0

        for rule in SCAN_RULES:
            if p["is_heading"] and not rule.hard:
                continue
            target_text = masked_text if rule.skip_quotes else text
            matches = list(rule.pattern.finditer(target_text))
            if rule.code in {"E4_placeholder_residue", "E4_xxx_notice"} and allowed_ph:
                matches = [m for m in matches if not _is_placeholder_allowed(m.group(0), allowed_ph)]
            if not matches:
                continue
            if rule.code == "C3_zero_subject_or_restate" and idx == 0:
                matches = [m for m in matches if not m.group(0).startswith(text[:4])]
                if not matches:
                    continue
            cnt = len(matches)
            rule_totals[rule.code] += cnt
            if rule.hard:
                hard_violations[rule.code] += cnt
            risk += rule.weight * min(cnt, 3)
            hits.append(
                {
                    "code": rule.code,
                    "category": rule.category,
                    "label": rule.label,
                    "hard": rule.hard,
                    "count": cnt,
                    "samples": [m.group(0).strip()[:40] for m in matches[:3]],
                }
            )

        # 温和学术连接词：仅在与其它规则组合命中或同段 ≥2 次时才计入，避免单一正常用语误报（#23）
        if not p["is_heading"]:
            mild_matches = list(MILD_ACADEMIC_TRANSITION_RE.finditer(masked_text))
            if mild_matches:
                if hits or len(mild_matches) >= 2:
                    cnt = len(mild_matches)
                    rule_totals["A2_formulaic_closer"] += cnt
                    risk += 1.5 * min(cnt, 2)
                    existing_a2 = next((h for h in hits if h["code"] == "A2_formulaic_closer"), None)
                    new_samples = [m.group(0).strip()[:40] for m in mild_matches[:3]]
                    if existing_a2:
                        existing_a2["count"] += cnt
                        existing_a2["samples"] = (existing_a2["samples"] + new_samples)[:3]
                    else:
                        hits.append(
                            {
                                "code": "A2_formulaic_closer",
                                "category": "A.学术结构",
                                "label": "组合套路总结/过渡词",
                                "hard": False,
                                "count": cnt,
                                "samples": new_samples,
                            }
                        )
                else:
                    mild_transitions_ignored += 1

        if not p["is_heading"] and p["bold_runs"] >= 3:
            rule_totals["E2_excessive_bold"] += 1
            risk += 2.0
            hits.append(
                {
                    "code": "E2_excessive_bold",
                    "category": "E.标点与残渣",
                    "label": f"非标题正文高频局部加粗（{p['bold_runs']} 处）",
                    "hard": False,
                    "count": p["bold_runs"],
                    "samples": [f"bold_runs={p['bold_runs']}"],
                }
            )

        if not p["is_heading"] and len(text) >= 15 and OPENER_CONNECTIVE_RE.search(text):
            consecutive_opener_streak.append(idx)
        else:
            flush_opener_streak()

        if hits or idx in consecutive_opener_streak:
            total_risk_score += risk
            paragraph_reports.append(
                {
                    "id": p["id"],
                    "index": idx,
                    "style": p["style"],
                    "char_count": p["char_count"],
                    "protected_nodes": p["protected_nodes"],
                    "has_sect_pr": p["has_sect_pr"],
                    "risk_score": round(risk, 2),
                    "preview": text[:90] + ("…" if len(text) > 90 else ""),
                    "hits": hits,
                }
            )

    flush_opener_streak()
    paragraph_reports = [r for r in paragraph_reports if r["hits"]]
    paragraph_reports.sort(key=lambda r: (-r["risk_score"], r["index"]))

    table_hits: list[dict[str, Any]] = []
    if include_tables:
        for tp in info["table_paragraphs"]:
            t_text = tp["text"].strip()
            masked = DIRECT_QUOTE_RE.sub("「引文」", t_text)
            t_found = []
            for rule in SCAN_RULES:
                target_text = masked if rule.skip_quotes else t_text
                ms = list(rule.pattern.finditer(target_text))
                if rule.code in {"E4_placeholder_residue", "E4_xxx_notice"} and allowed_ph:
                    ms = [m for m in ms if not _is_placeholder_allowed(m.group(0), allowed_ph)]
                if ms:
                    rule_totals[rule.code] += len(ms)
                    if rule.hard:
                        hard_violations[rule.code] += len(ms)
                    t_found.append({"code": rule.code, "count": len(ms), "label": rule.label})
            if t_found:
                table_hits.append({"id": tp["id"], "preview": t_text[:70], "hits": t_found})

    cjk_k = max(info["summary"]["cjk_chars"] / 1000.0, 0.1)
    high_risk_paragraphs = [r["id"] for r in paragraph_reports if r["risk_score"] >= 5.0]

    return {
        "file": str(path),
        "summary": info["summary"],
        "figure_table_audit": info["figure_table_audit"],
        "scan_meta": {
            "scanned_paragraphs": scanned_count,
            "flagged_paragraphs": len(paragraph_reports),
            "high_risk_paragraphs": high_risk_paragraphs,
            "total_hits": sum(rule_totals.values()),
            "total_risk_score": round(total_risk_score, 2),
            "hits_per_1k_cjk": round(sum(rule_totals.values()) / cjk_k, 2),
            "hard_violations": dict(hard_violations),
            "mild_transitions_ignored": mild_transitions_ignored,
            "note": "本报告仅标记可定位的字面/结构线索，不替代语义判断，不作为作者身份鉴定依据。",
        },
        "rule_totals": dict(rule_totals),
        "flagged_paragraphs": paragraph_reports,
        "table_hits": table_hits,
    }


def _align_and_diff_paragraphs(
    orig_ps: list[dict[str, Any]],
    rev_ps: list[dict[str, Any]],
    allowed_indices: set[int] | None,
    default_locked: dict[int, str],
) -> dict[str, Any]:
    """基于内容对齐（SequenceMatcher）比对原稿与终稿段落，避免增删段引发级联误报（#8, #17）。"""
    orig_texts = [p["text"] for p in orig_ps]
    rev_texts = [p["text"] for p in rev_ps]
    matcher = difflib.SequenceMatcher(None, orig_texts, rev_texts, autojunk=False)

    modified: list[str] = []
    inserted: list[str] = []
    deleted: list[str] = []
    changed_paragraphs: list[str] = []
    locked_violations: list[str] = []
    protected_node_losses: list[str] = []

    def check_orig_locked(i: int, action: str) -> None:
        pid = orig_ps[i]["id"]
        if allowed_indices is not None:
            if i not in allowed_indices:
                locked_violations.append(f"{pid}({action})")
        elif i in default_locked:
            locked_violations.append(f"{pid}({default_locked[i]}:{action})")

    def check_insert_locked(insert_pos: int, rev_id: str) -> None:
        if allowed_indices is not None:
            if insert_pos not in allowed_indices and (insert_pos - 1) not in allowed_indices:
                locked_violations.append(f"+{rev_id}(越界插入)")
        else:
            # 未传白名单时，仅阻断插入到锁定节内部（封面前/参考文献内部/致谢内部）
            if insert_pos == 0 and 0 in default_locked:
                locked_violations.append(f"+{rev_id}(插入至{default_locked[0]}前)")
            elif (
                insert_pos - 1 in default_locked
                and insert_pos in default_locked
                and default_locked[insert_pos - 1] == default_locked[insert_pos]
            ):
                locked_violations.append(f"+{rev_id}(插入至{default_locked[insert_pos]}内部)")

    def check_pair_protection(op: dict[str, Any], rp: dict[str, Any]) -> None:
        missing_nodes = set(op["protected_nodes"]) - set(rp["protected_nodes"])
        if missing_nodes:
            protected_node_losses.append(f"{op['id']} 丢失受保护节点 {sorted(missing_nodes)}")
        if op["has_sect_pr"] and not rp["has_sect_pr"]:
            protected_node_losses.append(f"{op['id']} 丢失段落内嵌分节符 w:sectPr")

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for offset in range(i2 - i1):
                check_pair_protection(orig_ps[i1 + offset], rev_ps[j1 + offset])
        elif tag == "insert":
            for j in range(j1, j2):
                rid = rev_ps[j]["id"]
                inserted.append(f"+rev:{rid}")
                changed_paragraphs.append(f"+rev:{rid}")
                check_insert_locked(i1, rid)
        elif tag == "delete":
            for i in range(i1, i2):
                op = orig_ps[i]
                deleted.append(op["id"])
                changed_paragraphs.append(op["id"])
                check_orig_locked(i, "删除")
                if op["protected_nodes"]:
                    protected_node_losses.append(f"{op['id']} 随段删除丢失受保护节点 {op['protected_nodes']}")
                if op["has_sect_pr"]:
                    protected_node_losses.append(f"{op['id']} 随段删除丢失段落内嵌分节符 w:sectPr")
        elif tag == "replace":
            o_idxs = list(range(i1, i2))
            r_idxs = list(range(j1, j2))
            if len(o_idxs) == len(r_idxs):
                for i, j in zip(o_idxs, r_idxs):
                    op, rp = orig_ps[i], rev_ps[j]
                    modified.append(op["id"])
                    changed_paragraphs.append(op["id"])
                    check_orig_locked(i, "修改")
                    check_pair_protection(op, rp)
            else:
                # 局部不等长替换：按文本相似度贪心配对，避免多出段落误连
                scores: list[tuple[float, int, int]] = []
                for i in o_idxs:
                    for j in r_idxs:
                        ratio = difflib.SequenceMatcher(None, orig_ps[i]["text"], rev_ps[j]["text"]).ratio()
                        scores.append((ratio, i, j))
                scores.sort(key=lambda x: (-x[0], x[1], x[2]))
                matched_o: set[int] = set()
                matched_r: set[int] = set()
                pairs: list[tuple[int, int]] = []
                for _, i, j in scores:
                    if i not in matched_o and j not in matched_r:
                        matched_o.add(i)
                        matched_r.add(j)
                        pairs.append((i, j))
                for i, j in sorted(pairs):
                    op, rp = orig_ps[i], rev_ps[j]
                    modified.append(op["id"])
                    changed_paragraphs.append(op["id"])
                    check_orig_locked(i, "修改")
                    check_pair_protection(op, rp)
                for i in o_idxs:
                    if i not in matched_o:
                        op = orig_ps[i]
                        deleted.append(op["id"])
                        changed_paragraphs.append(op["id"])
                        check_orig_locked(i, "删除")
                        if op["protected_nodes"]:
                            protected_node_losses.append(f"{op['id']} 随段删除丢失受保护节点 {op['protected_nodes']}")
                        if op["has_sect_pr"]:
                            protected_node_losses.append(f"{op['id']} 随段删除丢失段落内嵌分节符 w:sectPr")
                for j in r_idxs:
                    if j not in matched_r:
                        rid = rev_ps[j]["id"]
                        inserted.append(f"+rev:{rid}")
                        changed_paragraphs.append(f"+rev:{rid}")
                        check_insert_locked(i1, rid)

    return {
        "changed_paragraphs": changed_paragraphs,
        "modified": modified,
        "inserted": inserted,
        "deleted": deleted,
        "locked_violations": locked_violations,
        "protected_node_losses": protected_node_losses,
    }


def _diff_table_cells(
    orig_tps: list[dict[str, Any]],
    rev_tps: list[dict[str, Any]],
) -> list[dict[str, str]]:
    orig_map = {tp["id"]: tp["text"] for tp in orig_tps}
    rev_map = {tp["id"]: tp["text"] for tp in rev_tps}
    diffs: list[dict[str, str]] = []
    for cid in sorted(set(orig_map) | set(rev_map)):
        o_txt = orig_map.get(cid)
        r_txt = rev_map.get(cid)
        if o_txt != r_txt:
            diffs.append(
                {
                    "id": cid,
                    "before": (o_txt or "")[:60],
                    "after": (r_txt or "")[:60],
                }
            )
    return diffs


def _load_before_scan(
    before_json_path: Path | None,
    orig_path: Path,
    allowed_indices: set[int] | None,
    allowed_placeholders: set[str] | None = None,
) -> dict[str, Any]:
    """加载改前基线快照；若用户显式传入 --before 但缺失或损坏，立即报错（#21）。"""
    if before_json_path is None:
        return scan_docx(orig_path, selected_indices=allowed_indices, allowed_placeholders=allowed_placeholders)
    if not before_json_path.is_file():
        raise FileNotFoundError(f"基线快照文件不存在（--before）: {before_json_path}")
    try:
        data = json.loads(before_json_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ValueError(f"基线快照文件损坏或非合法 JSON（--before）: {before_json_path} ({exc})") from exc
    if not isinstance(data, dict) or "scan_meta" not in data or "rule_totals" not in data:
        raise ValueError(f"基线快照文件缺少 scan_meta/rule_totals 字段（--before）: {before_json_path}")
    return data


def _scan_all_placeholders(
    rev_info: dict[str, Any],
    allowed_placeholders: set[str] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """分级扫描终稿占位符：返回 (硬阻断列表, XXX 匿名化/占位软提醒列表)。参考文献区豁免英文 TODO/XXX。"""
    allowed_ph = allowed_placeholders or set()
    hard_hits: list[dict[str, Any]] = []
    soft_xxx_hits: list[dict[str, Any]] = []
    in_references_section = False

    for p in rev_info["paragraphs"]:
        txt = p["text"].strip()
        if REF_SECTION_HEADING_RE.fullmatch(txt):
            in_references_section = True
            continue
        if in_references_section and p["is_heading"] and not REF_SECTION_HEADING_RE.fullmatch(txt):
            in_references_section = False

        hard_rx = CN_HARD_PLACEHOLDER_RE if in_references_section else PLACEHOLDER_RESIDUE_RE
        ms = [m.group(0).strip() for m in hard_rx.finditer(p["text"]) if not _is_placeholder_allowed(m.group(0), allowed_ph)]
        if ms:
            hard_hits.append({"id": p["id"], "samples": ms[:5]})

        if not in_references_section:
            xs = [m.group(0).strip() for m in XXX_NOTICE_RE.finditer(p["text"]) if not _is_placeholder_allowed(m.group(0), allowed_ph)]
            if xs:
                soft_xxx_hits.append({"id": p["id"], "samples": xs[:5]})

    for tp in rev_info["table_paragraphs"]:
        ms = [
            m.group(0).strip()
            for m in PLACEHOLDER_RESIDUE_RE.finditer(tp["text"])
            if not _is_placeholder_allowed(m.group(0), allowed_ph)
        ]
        if ms:
            hard_hits.append({"id": tp["id"], "samples": ms[:5]})
        xs = [
            m.group(0).strip()
            for m in XXX_NOTICE_RE.finditer(tp["text"])
            if not _is_placeholder_allowed(m.group(0), allowed_ph)
        ]
        if xs:
            soft_xxx_hits.append({"id": tp["id"], "samples": xs[:5]})

    return hard_hits, soft_xxx_hits


def verify_docx(
    orig_path: Path,
    rev_path: Path,
    before_json_path: Path | None = None,
    allowed_indices: set[int] | None = None,
    allow_number_changes: bool = False,
    allowed_placeholders: set[str] | None = None,
) -> dict[str, Any]:
    orig_info = inspect_docx(orig_path)
    rev_info = inspect_docx(rev_path)

    before_scan = _load_before_scan(before_json_path, orig_path, allowed_indices, allowed_placeholders)
    after_scan = scan_docx(rev_path, selected_indices=allowed_indices, allowed_placeholders=allowed_placeholders)

    os_sum = orig_info["summary"]
    rv_sum = rev_info["summary"]

    structure_failures: list[str] = []
    structure_warnings: list[str] = []

    if os_sum["sections_count"] != rv_sum["sections_count"]:
        structure_failures.append(f"分节数变化: 原稿 {os_sum['sections_count']} -> 终稿 {rv_sum['sections_count']}")
    if os_sum["headers"] != rv_sum["headers"]:
        structure_failures.append(f"页眉文件集合变化: 原稿 {os_sum['headers']} -> 终稿 {rv_sum['headers']}")
    if os_sum["footers"] != rv_sum["footers"]:
        structure_failures.append(f"页脚文件集合变化: 原稿 {os_sum['footers']} -> 终稿 {rv_sum['footers']}")
    if os_sum["page_number_fields"] != rv_sum["page_number_fields"]:
        structure_failures.append(f"页码域数量变化: 原稿 {os_sum['page_number_fields']} -> 终稿 {rv_sum['page_number_fields']}")
    if os_sum["tables_count"] != rv_sum["tables_count"]:
        structure_failures.append(f"表格数量变化: 原稿 {os_sum['tables_count']} -> 终稿 {rv_sum['tables_count']}")
    if os_sum["media_files"] != rv_sum["media_files"]:
        structure_failures.append(f"媒体/图片文件集合变化: 原稿 {os_sum['media_files_count']} -> 终稿 {rv_sum['media_files_count']}")
    if os_sum["embedded_drawings_count"] != rv_sum["embedded_drawings_count"]:
        structure_failures.append(
            f"正文嵌入式图形数量变化: 原稿 {os_sum['embedded_drawings_count']} -> 终稿 {rv_sum['embedded_drawings_count']}"
        )
    if os_sum["paragraphs_total"] != rv_sum["paragraphs_total"]:
        structure_warnings.append(
            f"顶层段落总数变化: 原稿 {os_sum['paragraphs_total']} -> 终稿 {rv_sum['paragraphs_total']}"
        )

    default_locked = detect_default_locked_paragraphs(orig_info["paragraphs"])
    align_diff = _align_and_diff_paragraphs(
        orig_info["paragraphs"],
        rev_info["paragraphs"],
        allowed_indices=allowed_indices,
        default_locked=default_locked,
    )
    changed_paragraphs = align_diff["changed_paragraphs"]
    if align_diff["locked_violations"]:
        structure_failures.append(f"越界修改了锁定段落: {', '.join(align_diff['locked_violations'][:12])}")
    structure_failures.extend(align_diff["protected_node_losses"])

    # 表格单元格变更定位（#14）
    table_cell_diffs = _diff_table_cells(orig_info["table_paragraphs"], rev_info["table_paragraphs"])
    changed_table_cells = [d["id"] for d in table_cell_diffs]

    hygiene_failures: list[str] = []
    if rv_sum["comments_count"] > 0:
        hygiene_failures.append(f"终稿残留遗留批注 {rv_sum['comments_count']} 条")
    if rv_sum["revisions_total"] > 0:
        hygiene_failures.append(
            f"终稿残留修订痕迹 {rv_sum['revisions_total']} 处（ins={rv_sum['revisions_ins_count']}, del={rv_sum['revisions_del_count']}）"
        )

    # 全篇残留占位符分级审核：明确未完成标记硬拦截，XXX 匿名化缩写降级提醒（#15 + Issue #2 #1）
    placeholder_hits, placeholder_notices = _scan_all_placeholders(rev_info, allowed_placeholders=allowed_placeholders)
    for ph in placeholder_hits:
        hygiene_failures.append(f"终稿残留未完成占位符/待核验标记于 {ph['id']}: {' / '.join(ph['samples'])}")
    for pn in placeholder_notices:
        structure_warnings.append(
            f"检测到匿名化或占位缩写 XXX 于 {pn['id']}（若为企业/机构匿名化写法可忽略，或传 --allow-placeholder XXX 静默；若为未填项请替换）"
        )

    # 其他硬红线（Markdown / 对话残渣）
    for code, cnt in after_scan["scan_meta"]["hard_violations"].items():
        if code == "E4_placeholder_residue":
            continue
        if cnt > 0:
            hygiene_failures.append(f"终稿命中硬红线 {code}: {cnt} 处")

    orig_nums: Counter[str] = Counter()
    rev_nums: Counter[str] = Counter()
    for p in orig_info["paragraphs"]:
        orig_nums.update(extract_number_tokens(p["text"]))
    for tp in orig_info["table_paragraphs"]:
        orig_nums.update(extract_number_tokens(tp["text"]))
    for p in rev_info["paragraphs"]:
        rev_nums.update(extract_number_tokens(p["text"]))
    for tp in rev_info["table_paragraphs"]:
        rev_nums.update(extract_number_tokens(tp["text"]))

    lost_nums = orig_nums - rev_nums
    added_nums = rev_nums - orig_nums
    number_failures: list[str] = []
    if (lost_nums or added_nums) and not allow_number_changes:
        if lost_nums:
            number_failures.append(f"原稿数值减少/丢失: {dict(lost_nums)}")
        if added_nums:
            number_failures.append(f"终稿出现原稿不存在的新增数值（严防编造数据）: {dict(added_nums)}")

    # 图表编号与引用一致性校验
    ft_audit = rev_info["figure_table_audit"]
    caption_failures = list(ft_audit["issues"])
    structure_warnings.extend(ft_audit["warnings"])

    all_codes = sorted(set(before_scan["rule_totals"]) | set(after_scan["rule_totals"]))
    rule_diff = {
        code: {
            "before": before_scan["rule_totals"].get(code, 0),
            "after": after_scan["rule_totals"].get(code, 0),
            "delta": after_scan["rule_totals"].get(code, 0) - before_scan["rule_totals"].get(code, 0),
        }
        for code in all_codes
    }

    all_failures = structure_failures + hygiene_failures + number_failures + caption_failures
    return {
        "passed": len(all_failures) == 0,
        "original": str(orig_path),
        "revised": str(rev_path),
        "changed_paragraphs_count": len(changed_paragraphs),
        "changed_paragraphs": changed_paragraphs,
        "paragraph_diff": {
            "modified": align_diff["modified"],
            "inserted": align_diff["inserted"],
            "deleted": align_diff["deleted"],
        },
        "changed_table_cells_count": len(changed_table_cells),
        "changed_table_cells": changed_table_cells,
        "table_cell_diffs": table_cell_diffs,
        "placeholder_hits": placeholder_hits,
        "placeholder_notices": placeholder_notices,
        "checks": {
            "structure_zero_loss": len(structure_failures) == 0,
            "hygiene_clean": len(hygiene_failures) == 0,
            "number_conservation": len(number_failures) == 0,
            "figure_table_refs_consistent": len(caption_failures) == 0,
        },
        "failures": all_failures,
        "warnings": structure_warnings,
        "number_diff": {"lost": dict(lost_nums), "added": dict(added_nums)},
        "figure_table_audit": ft_audit,
        "ai_trace_comparison": {
            "before_total_hits": before_scan["scan_meta"]["total_hits"],
            "after_total_hits": after_scan["scan_meta"]["total_hits"],
            "before_risk_score": before_scan["scan_meta"]["total_risk_score"],
            "after_risk_score": after_scan["scan_meta"]["total_risk_score"],
            "before_hits_per_1k_cjk": before_scan["scan_meta"]["hits_per_1k_cjk"],
            "after_hits_per_1k_cjk": after_scan["scan_meta"]["hits_per_1k_cjk"],
            "by_rule": rule_diff,
        },
    }


def _make_minimal_png(width: int, height: int) -> bytes:
    """用纯 Python 标准库 struct+zlib 生成合法 RGB PNG（作为 OOXML svgBlip 必填兜底位图）。"""
    w = max(32, min(480, int(width)))
    h = max(32, min(360, int(height)))

    def chunk(ctype: bytes, data: bytes) -> bytes:
        body = ctype + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    # 浅灰边框 + 纯白画布，保证在不支持 svgBlip 的极老阅读器中也合法可打开
    border_row = b"\x00" + (b"\xD1\xD5\xDB" * w)
    mid_row = b"\x00" + b"\xD1\xD5\xDB" + (b"\xFF\xFF\xFF" * (w - 2)) + b"\xD1\xD5\xDB"
    raw = bytearray()
    for y in range(h):
        raw.extend(border_row if (y == 0 or y == h - 1) else mid_row)

    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    idat = zlib.compress(bytes(raw), level=6)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def _try_rasterize_svg_optional(svg_path: Path, target_w_px: int = 1200) -> tuple[bytes | None, str]:
    """可选探测本机命令行光栅化器（无强依赖）；存在则产出高清 PNG 兜底，否则返回 None 走标准库兜底。"""
    with tempfile.TemporaryDirectory(prefix="paper_os_svg_") as td:
        out_png = Path(td) / "fallback.png"
        candidates = [
            ("resvg", ["--width", str(target_w_px), str(svg_path), str(out_png)]),
            ("rsvg-convert", ["-w", str(target_w_px), "-o", str(out_png), str(svg_path)]),
            ("inkscape", [str(svg_path), "--export-type=png", f"--export-width={target_w_px}", f"--export-filename={out_png}"]),
        ]
        for exe, args in candidates:
            bin_path = shutil.which(exe)
            if not bin_path:
                continue
            try:
                proc = subprocess.run([bin_path, *args], capture_output=True, timeout=15)
                if proc.returncode == 0 and out_png.is_file():
                    raw = out_png.read_bytes()
                    if raw.startswith(b"\x89PNG\r\n\x1a\n"):
                        return raw, f"external:{exe}"
            except Exception:
                continue
    return None, "stdlib_placeholder"


def _parse_svg_dimensions(svg_bytes: bytes) -> tuple[float, float]:
    try:
        root = ET.fromstring(svg_bytes)
    except ET.ParseError as exc:
        raise ValueError(f"无效的 SVG XML 文件: {exc}") from exc
    if _local_name(root.tag).lower() != "svg":
        raise ValueError("输入文件根节点不是 <svg>，无法嵌入")

    def parse_len(raw: str | None) -> float | None:
        if not raw:
            return None
        m = re.match(r"^\s*(\d+(?:\.\d+)?)", raw)
        return float(m.group(1)) if m else None

    w = parse_len(root.attrib.get("width"))
    h = parse_len(root.attrib.get("height"))
    if w and h and w > 0 and h > 0:
        return w, h
    vb = root.attrib.get("viewBox") or root.attrib.get("viewbox")
    if vb:
        parts = [p for p in re.split(r"[\s,]+", vb.strip()) if p]
        if len(parts) == 4:
            try:
                vw, vh = float(parts[2]), float(parts[3])
                if vw > 0 and vh > 0:
                    return vw, vh
            except ValueError:
                pass
    return 720.0, 460.0


def _register_xml_namespaces(xml_bytes: bytes) -> None:
    head = xml_bytes[:8192].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        ET.register_namespace(prefix, uri)
    for prefix, uri in (
        ("w", W_NS),
        ("r", R_NS),
        ("wp", WP_NS),
        ("a", A_NS),
        ("pic", PIC_NS),
        ("asvg", ASVG_NS),
    ):
        ET.register_namespace(prefix, uri)


def _next_media_index(names: set[str]) -> int:
    max_n = 0
    for n in names:
        m = re.match(r"^word/media/image(\d+)\.", n, re.IGNORECASE)
        if m:
            max_n = max(max_n, int(m.group(1)))
    return max_n + 1


def _next_drawing_id(doc_root: ET.Element) -> int:
    max_id = 0
    for el in doc_root.iter():
        if _local_name(el.tag) in {"docPr", "cNvPr"}:
            v = el.attrib.get("id", "")
            if v.isdigit():
                max_id = max(max_id, int(v))
    return max_id + 1


def _build_svg_drawing_paragraph(
    rid_png: str,
    rid_svg: str,
    cx_emu: int,
    cy_emu: int,
    doc_pr_id: int,
    img_name: str,
    existing_sect_pr: ET.Element | None = None,
) -> ET.Element:
    p = ET.Element(f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(ppr, f"{W}jc", {f"{W}val": "center"})
    if existing_sect_pr is not None:
        ppr.append(existing_sect_pr)

    r = ET.SubElement(p, f"{W}r")
    drawing = ET.SubElement(r, f"{W}drawing")
    inline = ET.SubElement(
        drawing,
        f"{{{WP_NS}}}inline",
        {"distT": "0", "distB": "0", "distL": "0", "distR": "0"},
    )
    ET.SubElement(inline, f"{{{WP_NS}}}extent", {"cx": str(cx_emu), "cy": str(cy_emu)})
    ET.SubElement(inline, f"{{{WP_NS}}}effectExtent", {"l": "0", "t": "0", "r": "0", "b": "0"})
    ET.SubElement(inline, f"{{{WP_NS}}}docPr", {"id": str(doc_pr_id), "name": img_name})
    c_nv_gfp = ET.SubElement(inline, f"{{{WP_NS}}}cNvGraphicFramePr")
    ET.SubElement(c_nv_gfp, f"{{{A_NS}}}graphicFrameLocks", {"noChangeAspect": "1"})

    graphic = ET.SubElement(inline, f"{{{A_NS}}}graphic")
    gdata = ET.SubElement(graphic, f"{{{A_NS}}}graphicData", {"uri": PIC_NS})
    pic = ET.SubElement(gdata, f"{{{PIC_NS}}}pic")

    nv_pic = ET.SubElement(pic, f"{{{PIC_NS}}}nvPicPr")
    ET.SubElement(nv_pic, f"{{{PIC_NS}}}cNvPr", {"id": str(doc_pr_id + 1), "name": img_name})
    ET.SubElement(nv_pic, f"{{{PIC_NS}}}cNvPicPr")

    blip_fill = ET.SubElement(pic, f"{{{PIC_NS}}}blipFill")
    blip = ET.SubElement(blip_fill, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rid_png})
    ext_lst = ET.SubElement(blip, f"{{{A_NS}}}extLst")
    ext = ET.SubElement(ext_lst, f"{{{A_NS}}}ext", {"uri": "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"})
    ET.SubElement(ext, f"{{{ASVG_NS}}}svgBlip", {f"{{{R_NS}}}embed": rid_svg})
    stretch = ET.SubElement(blip_fill, f"{{{A_NS}}}stretch")
    ET.SubElement(stretch, f"{{{A_NS}}}fillRect")

    sp_pr = ET.SubElement(pic, f"{{{PIC_NS}}}spPr")
    xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": "0", "y": "0"})
    ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(cx_emu), "cy": str(cy_emu)})
    prst = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", {"prst": "rect"})
    ET.SubElement(prst, f"{{{A_NS}}}avLst")
    return p


def _build_caption_paragraph(caption: str) -> ET.Element:
    p = ET.Element(f"{W}p")
    ppr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(ppr, f"{W}jc", {f"{W}val": "center"})
    r = ET.SubElement(p, f"{W}r")
    t = ET.SubElement(r, f"{W}t")
    t.text = caption
    t.set(f"{{{XML_NS}}}space", "preserve")
    return p


def embed_svg_in_docx(
    docx_path: Path,
    svg_path: Path,
    out_path: Path,
    *,
    after_paragraph: str | None = None,
    replace_marker: str | None = None,
    caption: str | None = None,
    width_cm: float = 14.0,
    fallback_png_path: Path | None = None,
) -> dict[str, Any]:
    """以 MS-ODRAWXML svgBlip 矢量扩展 + 合法 PNG 兜底图安全将 SVG 嵌入 .docx（绝不覆写原输入文件）。"""
    if not docx_path.is_file():
        raise FileNotFoundError(f"输入 .docx 不存在: {docx_path}")
    if not svg_path.is_file():
        raise FileNotFoundError(f"输入 SVG 不存在: {svg_path}")
    if docx_path.resolve() == out_path.resolve():
        raise ValueError("禁止直接覆写输入 .docx，请通过 --out 指定新的输出文件路径")
    if width_cm <= 0.5 or width_cm > 25.0:
        raise ValueError(f"--width-cm 超出合理范围 (0.5..25.0): {width_cm}")

    svg_bytes = svg_path.read_bytes()
    svg_w, svg_h = _parse_svg_dimensions(svg_bytes)
    cx_emu = int(round(width_cm * 360000))
    cy_emu = int(round(cx_emu * svg_h / svg_w))

    if fallback_png_path is not None:
        if not fallback_png_path.is_file():
            raise FileNotFoundError(f"指定的兜底 PNG 不存在: {fallback_png_path}")
        png_bytes = fallback_png_path.read_bytes()
        if not png_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError(f"指定的兜底文件不是合法 PNG: {fallback_png_path.name}")
        fallback_source = f"user:{fallback_png_path.name}"
    else:
        opt_png, fallback_source = _try_rasterize_svg_optional(svg_path)
        png_bytes = opt_png if opt_png is not None else _make_minimal_png(320, int(round(320 * svg_h / svg_w)))

    try:
        zf = zipfile.ZipFile(docx_path, "r")
    except zipfile.BadZipFile as exc:
        raise ValueError(f"无效或已损坏的 .docx 文件: {docx_path.name}") from exc

    caption_skipped_dup = False
    with zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError(f"无效的 .docx 文件（缺少 word/document.xml）: {docx_path.name}")

        media_idx = _next_media_index(names)
        png_member = f"word/media/image{media_idx}.png"
        svg_member = f"word/media/image{media_idx}.svg"

        # 1. 更新 [Content_Types].xml
        ET.register_namespace("", CT_NS)
        if "[Content_Types].xml" in names:
            ct_root = ET.fromstring(zf.read("[Content_Types].xml"))
        else:
            ct_root = ET.Element(f"{{{CT_NS}}}Types")
        existing_exts = {
            (el.attrib.get("Extension") or "").lower()
            for el in ct_root
            if _local_name(el.tag) == "Default"
        }
        if "png" not in existing_exts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "png", "ContentType": "image/png"})
        if "svg" not in existing_exts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "svg", "ContentType": "image/svg+xml"})
        new_ct_xml = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

        # 2. 更新 word/_rels/document.xml.rels
        rels_member = "word/_rels/document.xml.rels"
        ET.register_namespace("", PKG_REL_NS)
        if rels_member in names:
            rels_root = ET.fromstring(zf.read(rels_member))
        else:
            rels_root = ET.Element(f"{{{PKG_REL_NS}}}Relationships")
        max_rid = 0
        for rel in rels_root:
            m = re.fullmatch(r"rId(\d+)", rel.attrib.get("Id", ""))
            if m:
                max_rid = max(max_rid, int(m.group(1)))
        rid_png = f"rId{max_rid + 1}"
        rid_svg = f"rId{max_rid + 2}"
        ET.SubElement(
            rels_root,
            f"{{{PKG_REL_NS}}}Relationship",
            {"Id": rid_png, "Type": IMG_REL_TYPE, "Target": f"media/image{media_idx}.png"},
        )
        ET.SubElement(
            rels_root,
            f"{{{PKG_REL_NS}}}Relationship",
            {"Id": rid_svg, "Type": IMG_REL_TYPE, "Target": f"media/image{media_idx}.svg"},
        )
        new_rels_xml = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

        # 3. 更新 word/document.xml
        doc_bytes = zf.read("word/document.xml")
        _register_xml_namespaces(doc_bytes)
        doc_root = ET.fromstring(doc_bytes)
        body = doc_root.find(f"{W}body")
        if body is None:
            raise ValueError("word/document.xml 缺少 w:body")

        doc_pr_id = _next_drawing_id(doc_root)
        children = list(body)
        top_ps = [(body_pos, el) for body_pos, el in enumerate(children) if _local_name(el.tag) == "p"]

        insert_mode = "at_end"
        insert_body_pos: int
        existing_sect_pr: ET.Element | None = None

        if replace_marker is not None:
            matched_pos = None
            matched_elem = None
            for body_pos, p_el in top_ps:
                if replace_marker in _extract_paragraph_text(p_el):
                    matched_pos = body_pos
                    matched_elem = p_el
                    break
            if matched_pos is None or matched_elem is None:
                raise ValueError(f"未在正文中找到指定的插图占位标记: {replace_marker!r}")
            ppr = matched_elem.find(f"{W}pPr")
            if ppr is not None:
                sect = ppr.find(f"{W}sectPr")
                if sect is not None:
                    existing_sect_pr = sect
            body.remove(matched_elem)
            insert_body_pos = matched_pos
            insert_mode = f"replace_marker:{replace_marker}"
        elif after_paragraph is not None:
            m_idx = re.fullmatch(r"[Pp]?(\d+)", after_paragraph.strip())
            if not m_idx:
                raise ValueError(f"--after-paragraph 参数格式无效: {after_paragraph!r}（示例: P12 或 12）")
            p_num = int(m_idx.group(1))
            if p_num < 0 or p_num >= len(top_ps):
                raise ValueError(f"--after-paragraph 索引越界: P{p_num}（文档共 {len(top_ps)} 个顶层段落）")
            insert_body_pos = top_ps[p_num][0] + 1
            insert_mode = f"after_paragraph:P{p_num}"
        else:
            # 默认插在末尾 <w:sectPr> 之前
            insert_body_pos = len(children)
            for pos_i, ch in enumerate(children):
                if _local_name(ch.tag) == "sectPr":
                    insert_body_pos = pos_i
                    break

        drawing_p = _build_svg_drawing_paragraph(
            rid_png=rid_png,
            rid_svg=rid_svg,
            cx_emu=cx_emu,
            cy_emu=cy_emu,
            doc_pr_id=doc_pr_id,
            img_name=svg_path.stem,
            existing_sect_pr=existing_sect_pr,
        )
        body.insert(insert_body_pos, drawing_p)

        if caption and caption.strip():
            cap_text = caption.strip()
            cap_m = FIG_CAPTION_RE.match(cap_text)
            next_el = body[insert_body_pos + 1] if (insert_body_pos + 1) < len(body) else None
            if cap_m and next_el is not None and _local_name(next_el.tag) == "p":
                next_txt = _extract_paragraph_text(next_el).strip()
                next_m = FIG_CAPTION_RE.match(next_txt)
                if next_m and next_m.group(1) == cap_m.group(1):
                    caption_skipped_dup = True
            if not caption_skipped_dup:
                body.insert(insert_body_pos + 1, _build_caption_paragraph(cap_text))

        new_doc_xml = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

        # 4. 打包输出新 .docx（逐字节保留所有原页眉/页脚/样式/字体/已有图片）
        out_path.parent.mkdir(parents=True, exist_ok=True)
        replaced_members = {"word/document.xml", "[Content_Types].xml", rels_member}
        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zf.infolist():
                if item.filename in replaced_members:
                    continue
                zout.writestr(item, zf.read(item.filename))
            zout.writestr("[Content_Types].xml", new_ct_xml)
            zout.writestr(rels_member, new_rels_xml)
            zout.writestr("word/document.xml", new_doc_xml)
            zout.writestr(png_member, png_bytes)
            zout.writestr(svg_member, svg_bytes)

    post_info = inspect_docx(out_path)
    return {
        "input_docx": str(docx_path),
        "input_svg": str(svg_path),
        "output_docx": str(out_path),
        "insert_mode": insert_mode,
        "width_cm": width_cm,
        "height_cm": round(width_cm * svg_h / svg_w, 2),
        "svg_member": svg_member,
        "png_fallback_member": png_member,
        "fallback_source": fallback_source,
        "caption_added": bool(caption and caption.strip() and not caption_skipped_dup),
        "caption_skipped_duplicate": caption_skipped_dup,
        "post_summary": {
            "embedded_drawings_count": post_info["summary"]["embedded_drawings_count"],
            "media_files_count": post_info["summary"]["media_files_count"],
            "figure_captions_count": post_info["summary"]["figure_captions_count"],
            "figure_table_issues": post_info["figure_table_audit"]["issues"],
        },
    }


def _count_markdown_words(text: str) -> tuple[int, int]:
    """统计 Markdown 正文有效中文汉字数与英文词数（排除代码块、语法符号与章末衔接摘要）。"""
    # 剥离章末衔接摘要注释/提示块
    cleaned = re.sub(r"(?ms)^#{1,4}\s*.*衔接摘要.*$", "", text)
    cleaned = re.sub(r"```.*?```", " ", cleaned, flags=re.DOTALL)
    cleaned = re.sub(r"`[^`\n]+`", " ", cleaned)
    cleaned = re.sub(r"!\[[^\]]*\]\([^)]+\)", " ", cleaned)
    cleaned = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", cleaned)
    cjk = len(re.findall(r"[\u4e00-\u9fff]", cleaned))
    en_words = len(re.findall(r"\b[A-Za-z][A-Za-z0-9'-]*\b", cleaned))
    return cjk, en_words


def check_word_count(
    target_path: Path,
    *,
    target_words: int | None = None,
    tolerance: float = 0.20,
    sync_state: bool = False,
) -> dict[str, Any]:
    """Stage 4/6 字数配额门禁：支持 state.json（分章配额）、.docx 与单篇 .md，偏差超阈值返回阻断预警。"""
    if not target_path.is_file():
        raise FileNotFoundError(f"目标文件不存在: {target_path}")
    if tolerance <= 0 or tolerance >= 1:
        raise ValueError(f"--tolerance 须在 (0, 1) 之间（默认 0.20），当前: {tolerance}")

    suffix = target_path.suffix.lower()
    alerts: list[str] = []

    if suffix == ".json":
        state = json.loads(target_path.read_text(encoding="utf-8"))
        if not isinstance(state, dict) or "chapters" not in state:
            raise ValueError(f"JSON 文件缺少 chapters 字段（非有效 paper_workspace/state.json）: {target_path.name}")
        base_dir = target_path.parent
        chapters_report: list[dict[str, Any]] = []
        total_cjk = 0
        total_en = 0
        total_effective = 0
        chapters_target_sum = 0

        for ch in state.get("chapters") or []:
            ch_id = str(ch.get("id") or "?")
            rel_file = str(ch.get("file") or "")
            ch_path = (base_dir / rel_file) if rel_file else None
            ch_target = ch.get("target_words")
            if isinstance(ch_target, (int, float)) and ch_target > 0:
                chapters_target_sum += int(ch_target)

            if ch_path is not None and ch_path.is_file():
                cjk, en = _count_markdown_words(ch_path.read_text(encoding="utf-8", errors="replace"))
                eff = cjk + en
                exists = True
            else:
                cjk, en, eff, exists = 0, 0, 0, False
                alerts.append(f"章节 `{ch_id}` 草稿文件缺失: {rel_file}")

            total_cjk += cjk
            total_en += en
            total_effective += eff
            if sync_state and exists:
                ch["words"] = eff

            dev_pct: float | None = None
            status = "OK"
            if isinstance(ch_target, (int, float)) and ch_target > 0:
                dev = (eff - ch_target) / ch_target
                dev_pct = round(dev * 100, 1)
                if abs(dev) > tolerance:
                    status = "ALERT"
                    alerts.append(
                        f"章节 `{ch_id}` 字数偏差超限（阈值 ±{tolerance * 100:.0f}%）：实写 {eff} 字 vs 配额 {int(ch_target)} 字（偏差 {dev_pct:+.1f}%）"
                    )
            chapters_report.append(
                {
                    "id": ch_id,
                    "file": rel_file,
                    "exists": exists,
                    "cjk_chars": cjk,
                    "en_words": en,
                    "effective_words": eff,
                    "target_words": int(ch_target) if isinstance(ch_target, (int, float)) and ch_target > 0 else None,
                    "deviation_pct": dev_pct,
                    "status": status,
                }
            )

        overall_target = target_words or (
            int(state["target_words"])
            if isinstance(state.get("target_words"), (int, float)) and state["target_words"] > 0
            else (chapters_target_sum or None)
        )
        overall_dev_pct: float | None = None
        if overall_target:
            dev_all = (total_effective - overall_target) / overall_target
            overall_dev_pct = round(dev_all * 100, 1)
            if abs(dev_all) > tolerance:
                alerts.append(
                    f"全篇总字数偏差超限（阈值 ±{tolerance * 100:.0f}%）：实写 {total_effective} 字 vs 目标 {overall_target} 字（偏差 {overall_dev_pct:+.1f}%）"
                )

        if sync_state:
            target_path.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        return {
            "mode": "state_json",
            "file": str(target_path),
            "passed": len(alerts) == 0,
            "tolerance_pct": round(tolerance * 100, 1),
            "total_cjk_chars": total_cjk,
            "total_en_words": total_en,
            "total_effective_words": total_effective,
            "target_words": overall_target,
            "deviation_pct": overall_dev_pct,
            "chapters": chapters_report,
            "alerts": alerts,
            "synced_state": sync_state,
        }

    if suffix == ".docx":
        info = inspect_docx(target_path)
        total_cjk = info["summary"]["cjk_chars"]
        body_cjk = 0
        body_en = 0
        for p in info["paragraphs"]:
            lock_reason = p.get("default_locked", "")
            if lock_reason and any(k in lock_reason for k in ("封面", "参考文献", "致谢", "目录")):
                continue
            body_cjk += len(re.findall(r"[\u4e00-\u9fff]", p["text"]))
            body_en += len(re.findall(r"\b[A-Za-z][A-Za-z0-9'-]*\b", p["text"]))
        eff = body_cjk + body_en
        dev_pct = None
        if target_words and target_words > 0:
            dev = (eff - target_words) / target_words
            dev_pct = round(dev * 100, 1)
            if abs(dev) > tolerance:
                alerts.append(
                    f"正文有效字数偏差超限（阈值 ±{tolerance * 100:.0f}%）：正文 {eff} 字（全篇汉字 {total_cjk}）vs 目标 {target_words} 字（偏差 {dev_pct:+.1f}%）"
                )
        return {
            "mode": "docx",
            "file": str(target_path),
            "passed": len(alerts) == 0,
            "tolerance_pct": round(tolerance * 100, 1),
            "total_cjk_chars": total_cjk,
            "body_cjk_chars": body_cjk,
            "body_en_words": body_en,
            "body_effective_words": eff,
            "target_words": target_words,
            "deviation_pct": dev_pct,
            "alerts": alerts,
        }

    # 默认按 Markdown/纯文本统计
    cjk, en = _count_markdown_words(target_path.read_text(encoding="utf-8", errors="replace"))
    eff = cjk + en
    dev_pct = None
    if target_words and target_words > 0:
        dev = (eff - target_words) / target_words
        dev_pct = round(dev * 100, 1)
        if abs(dev) > tolerance:
            alerts.append(
                f"文稿字数偏差超限（阈值 ±{tolerance * 100:.0f}%）：实写 {eff} 字 vs 目标 {target_words} 字（偏差 {dev_pct:+.1f}%）"
            )
    return {
        "mode": "markdown",
        "file": str(target_path),
        "passed": len(alerts) == 0,
        "tolerance_pct": round(tolerance * 100, 1),
        "cjk_chars": cjk,
        "en_words": en,
        "effective_words": eff,
        "target_words": target_words,
        "deviation_pct": dev_pct,
        "alerts": alerts,
    }


def _write_out_if_requested(data: dict[str, Any], out_path: Path | None) -> None:
    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _print_inspect_report(data: dict[str, Any], preview_limit: int) -> None:
    s = data["summary"]
    ft = data["figure_table_audit"]
    print(f"=== DOCX 只读结构体检: {Path(data['file']).name} ===")
    print(
        f"分节: {s['sections_count']} | 页眉: {len(s['headers'])} | 页脚: {len(s['footers'])} | "
        f"页码域: {s['page_number_fields']} | 默认锁定段: {s['default_locked_count']}"
    )
    print(
        f"顶层段落: {s['paragraphs_total']}（非空 {s['paragraphs_non_empty']}）| "
        f"表格: {s['tables_count']} | 图片/媒体: {s['media_files_count']} | "
        f"图题: {s['figure_captions_count']} / 表题: {s['table_captions_count']}"
    )
    print(
        f"字数: 总字符 {s['total_chars']} / 汉字 {s['cjk_chars']} | "
        f"遗留批注: {s['comments_count']} | 修订痕迹: {s['revisions_total']}"
    )
    for iss in ft["issues"]:
        print(f"  [图表异常] {iss}")
    for warn in ft["warnings"]:
        print(f"  [图表提醒] {warn}")
    if data["headings"]:
        print("\n--- 标题轮廓 ---")
        for h in data["headings"][:15]:
            print(f"  {h['id']:<5} [{h['style'] or 'Heading'}] {h['text']}")
    print(f"\n--- 顶层非空段落预览（最多 {preview_limit} 段）---")
    shown = 0
    for p in data["paragraphs"]:
        if p["char_count"] == 0:
            continue
        flags = []
        if p.get("default_locked"):
            flags.append(f"锁定:{p['default_locked']}")
        if p["has_sect_pr"]:
            flags.append("含分节符")
        if p["protected_nodes"]:
            flags.append("保护:" + ",".join(p["protected_nodes"]))
        flag_str = f" <{' | '.join(flags)}>" if flags else ""
        preview = p["text"].strip().replace("\n", " ")[:68]
        print(f"  {p['id']:<5} ({p['char_count']:>3}字){flag_str} {preview}")
        shown += 1
        if shown >= preview_limit:
            break


def _print_scan_report(data: dict[str, Any], top_n: int) -> None:
    m = data["scan_meta"]
    s = data["summary"]
    print(f"=== DOCX AI 痕迹与排版预检: {Path(data['file']).name} ===")
    print(
        f"全篇汉字: {s['cjk_chars']}（总字符 {s['total_chars']}）| 扫描段落: {m['scanned_paragraphs']} | "
        f"命中段落: {m['flagged_paragraphs']} | 总命中: {m['total_hits']} 处（{m['hits_per_1k_cjk']} 处/千汉字）| 累计风险分: {m['total_risk_score']}"
    )
    if m["hard_violations"]:
        print(f"[硬红线告警] {m['hard_violations']}")
    if m["high_risk_paragraphs"]:
        print(f"高风险段落（≥5.0）: {', '.join(m['high_risk_paragraphs'])}")
    if data["flagged_paragraphs"]:
        print(f"\n--- 高风险段落明细（Top {top_n}）---")
        for rep in data["flagged_paragraphs"][:top_n]:
            prot = f" [保护:{','.join(rep['protected_nodes'])}]" if rep["protected_nodes"] else ""
            print(f"  {rep['id']} | 风险分={rep['risk_score']} | {rep['char_count']}字{prot} | {rep['preview'][:60]}")
            for h in rep["hits"]:
                mark = "[硬红线] " if h["hard"] else ""
                print(f"    - {mark}{h['code']} (×{h['count']}): {' / '.join(h['samples'])}")
    else:
        print("未检测到规则集内的高置信度 AI 痕迹或脏符号。")
    print(f"注：{m['note']}")


def _print_verify_report(data: dict[str, Any]) -> None:
    status = "PASS（验收通过）" if data["passed"] else "FAIL（存在阻断项）"
    print(f"=== DOCX 改后双验收报告: {status} ===")
    p_line = f"实际变动段落: {data['changed_paragraphs_count']} 段 {data['changed_paragraphs'][:12]}"
    if data["changed_table_cells_count"] > 0:
        p_line += f" | 变动表格单元格: {data['changed_table_cells_count']} 处 {data['changed_table_cells'][:12]}"
    print(p_line)
    for td in data.get("table_cell_diffs", [])[:5]:
        print(f"  [表格变动] {td['id']}: {td['before']!r} -> {td['after']!r}")
    c = data["checks"]
    print(
        f"核验项 -> 结构零破坏: {'OK' if c['structure_zero_loss'] else 'FAIL'} | "
        f"终稿洁净: {'OK' if c['hygiene_clean'] else 'FAIL'} | "
        f"数字守恒: {'OK' if c['number_conservation'] else 'FAIL'} | "
        f"图表引用: {'OK' if c['figure_table_refs_consistent'] else 'FAIL'}"
    )
    for f in data["failures"]:
        print(f"  [阻断] {f}")
    for w in data["warnings"]:
        print(f"  [提醒] {w}")
    cmp = data["ai_trace_comparison"]
    print(
        f"AI 痕迹变化 -> 总命中 {cmp['before_total_hits']} -> {cmp['after_total_hits']} | "
        f"风险分 {cmp['before_risk_score']} -> {cmp['after_risk_score']}"
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="零依赖 .docx OOXML 结构体检、图表编号核查、AI 痕迹扫描与改后双验收工具"
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_ins = sub.add_parser("inspect", help="只读体检 .docx 结构、保护节点、默认锁定段、图表题注与段落索引")
    p_ins.add_argument("file", type=Path)
    p_ins.add_argument("--preview", type=int, default=20)
    p_ins.add_argument("--out", type=Path, default=None, help="完整明细落盘 JSON 路径")
    p_ins.add_argument("--json", action="store_true")

    p_scan = sub.add_parser("scan", help="逐段扫描可定位的 AI 写作痕迹、占位符与排版硬指标")
    p_scan.add_argument("file", type=Path)
    p_scan.add_argument("--paragraphs", type=str, default=None, help='段落范围白名单，如 "2-15" 或 "1,3,5-8"')
    p_scan.add_argument("--include-tables", action="store_true")
    p_scan.add_argument("--allow-placeholder", action="append", default=[], help="白名单豁免指定占位/匿名词（可重复或逗号分隔，如 XXX）")
    p_scan.add_argument("--top", type=int, default=12)
    p_scan.add_argument("--out", type=Path, default=None, help="完整快照落盘 JSON 路径")
    p_scan.add_argument("--json", action="store_true")

    p_ver = sub.add_parser("verify", help="比对原稿与终稿：内容对齐 + 锁定段 + 占位符/洁净 + 数字守恒 + 图表引用 + AI 痕迹")
    p_ver.add_argument("original", type=Path)
    p_ver.add_argument("revised", type=Path)
    p_ver.add_argument("--before", type=Path, default=None, help="改前 scan 输出 JSON 基线（缺失或损坏将报错）")
    p_ver.add_argument("--allowed-paragraphs", type=str, default=None, help='显式放行段落范围，如 "2-15" 或 "1,3,5-8"')
    p_ver.add_argument("--allow-placeholder", action="append", default=[], help="白名单豁免指定占位/匿名词（可重复或逗号分隔，如 XXX）")
    p_ver.add_argument("--allow-number-changes", action="store_true")
    p_ver.add_argument("--out", type=Path, default=None, help="完整验收报告落盘 JSON 路径")
    p_ver.add_argument("--json", action="store_true")

    p_emb = sub.add_parser("embed-svg", help="以 MS-ODRAWXML svgBlip 矢量扩展 + 合法 PNG 兜底图安全将 SVG 嵌入 .docx")
    p_emb.add_argument("file", type=Path, help="输入原 .docx 文件（绝不修改）")
    p_emb.add_argument("svg", type=Path, help="待嵌入的矢量 .svg 图表文件")
    p_emb.add_argument("--out", type=Path, required=True, help="输出含嵌入矢量图的新 .docx 路径")
    p_emb.add_argument("--after-paragraph", type=str, default=None, help="插在指定顶层段落后（如 P12 或 12）")
    p_emb.add_argument("--replace-marker", type=str, default=None, help='替换包含指定占位标记的段落（如 "【插图：图1】"）')
    p_emb.add_argument("--caption", type=str, default=None, help="可选：在图下方附加居中图题（自动避开紧邻同号重复图题）")
    p_emb.add_argument("--width-cm", type=float, default=14.0, help="图片宽度厘米数（默认 14.0 cm，适配 A4 单栏）")
    p_emb.add_argument("--fallback-png", type=Path, default=None, help="可选：自定义高清 PNG 兜底图（兼容旧版 WPS/Word 2016）")
    p_emb.add_argument("--json", action="store_true")

    p_wc = sub.add_parser("word-count", help="Stage 4/6 字数配额门禁：核查 state.json 分章配额、.docx 或 .md 字数偏差")
    p_wc.add_argument("target", type=Path, help="paper_workspace/state.json、.docx 或 .md 文件")
    p_wc.add_argument("--target-words", type=int, default=None, help="目标字数配额（state.json 中已配时可省略）")
    p_wc.add_argument("--tolerance", type=float, default=0.20, help="允许偏差比例（默认 0.20 即 ±20%%）")
    p_wc.add_argument("--sync-state", action="store_true", help="仅对 state.json 生效：将实测各章字数回写到 state.json")
    p_wc.add_argument("--out", type=Path, default=None, help="完整统计明细落盘 JSON 路径")
    p_wc.add_argument("--json", action="store_true")

    return parser


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")

    args = build_parser().parse_args(argv)
    try:
        if args.command == "inspect":
            res = inspect_docx(args.file)
            _write_out_if_requested(res, args.out)
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=2))
            else:
                _print_inspect_report(res, args.preview)
            return 0

        if args.command == "scan":
            selected = parse_paragraph_selector(args.paragraphs)
            allowed_ph = parse_allowed_placeholders(args.allow_placeholder)
            res = scan_docx(
                args.file,
                selected_indices=selected,
                include_tables=args.include_tables,
                allowed_placeholders=allowed_ph,
            )
            _write_out_if_requested(res, args.out)
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=2))
            else:
                _print_scan_report(res, args.top)
            return 0

        if args.command == "verify":
            allowed = parse_paragraph_selector(args.allowed_paragraphs)
            allowed_ph = parse_allowed_placeholders(args.allow_placeholder)
            res = verify_docx(
                args.original,
                args.revised,
                before_json_path=args.before,
                allowed_indices=allowed,
                allow_number_changes=args.allow_number_changes,
                allowed_placeholders=allowed_ph,
            )
            _write_out_if_requested(res, args.out)
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=2))
            else:
                _print_verify_report(res)
            return 0 if res["passed"] else 2

        if args.command == "embed-svg":
            res = embed_svg_in_docx(
                args.file,
                args.svg,
                args.out,
                after_paragraph=args.after_paragraph,
                replace_marker=args.replace_marker,
                caption=args.caption,
                width_cm=args.width_cm,
                fallback_png_path=args.fallback_png,
            )
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=2))
            else:
                print(f"=== SVG 矢量图已安全嵌入 DOCX: {Path(res['output_docx']).name} ===")
                print(
                    f"位置: {res['insert_mode']} | 尺寸: {res['width_cm']}cm × {res['height_cm']}cm | "
                    f"媒体: {res['svg_member']} + {res['png_fallback_member']} ({res['fallback_source']})"
                )
                if res["caption_skipped_duplicate"]:
                    print("  [提醒] 紧邻下方已存在同编号图题，已自动跳过重复插入。")
                if res["fallback_source"] == "stdlib_placeholder":
                    print(
                        "  [提示] 已以 MS-ODRAWXML svgBlip 矢量嵌入（Word 2019+/Microsoft 365/LibreOffice 直接高清矢量显示）；"
                        "如需兼容不支持 SVG 的旧版 WPS/Word 2016，可传 --fallback-png 传入 300 DPI PNG。"
                    )
            return 0

        if args.command == "word-count":
            res = check_word_count(
                args.target,
                target_words=args.target_words,
                tolerance=args.tolerance,
                sync_state=args.sync_state,
            )
            _write_out_if_requested(res, args.out)
            if args.json:
                print(json.dumps(res, ensure_ascii=False, indent=2))
            else:
                status = "PASS（字数达标）" if res["passed"] else "ALERT（存在字数偏差超限）"
                print(f"=== 字数配额门禁 ({res['mode']}): {status} ===")
                if res["mode"] == "state_json":
                    tgt_str = str(res["target_words"]) if res["target_words"] else "未设"
                    dev_str = f" ({res['deviation_pct']:+.1f}%)" if res["deviation_pct"] is not None else ""
                    print(f"全篇有效字数: {res['total_effective_words']}（汉字 {res['total_cjk_chars']} + 英文词 {res['total_en_words']}）| 目标: {tgt_str}{dev_str}")
                    for ch in res["chapters"]:
                        ct = str(ch["target_words"]) if ch["target_words"] else "-"
                        cd = f" {ch['deviation_pct']:+.1f}%" if ch["deviation_pct"] is not None else ""
                        print(f"  [{ch['status']:<5}] {ch['id']:<8} 实写={ch['effective_words']:<5} 配额={ct:<5}{cd} ({ch['file']})")
                elif res["mode"] == "docx":
                    print(
                        f"正文有效字数: {res['body_effective_words']}（正文汉字 {res['body_cjk_chars']} / 全篇汉字 {res['total_cjk_chars']}）"
                        + (f" | 目标: {res['target_words']} ({res['deviation_pct']:+.1f}%)" if res["target_words"] else "")
                    )
                else:
                    print(
                        f"文稿有效字数: {res['effective_words']}（汉字 {res['cjk_chars']} + 英文词 {res['en_words']}）"
                        + (f" | 目标: {res['target_words']} ({res['deviation_pct']:+.1f}%)" if res["target_words"] else "")
                    )
                for a in res["alerts"]:
                    print(f"  [字数预警] {a}")
            return 0 if res["passed"] else 2

    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
