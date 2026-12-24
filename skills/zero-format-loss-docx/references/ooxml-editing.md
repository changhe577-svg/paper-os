# OOXML 零格式破坏操作细则（Run 级原地精修手册）

> **核心铁律**：`.docx` 本质是一个包含正文、样式、编号、页眉页脚、关系与媒体的 ZIP 压缩包（OOXML）。任何“转 Markdown → 重写 → Pandoc 导出”的捷径都会摧毁学校/企业模板的封面表格、分节页码与自定义样式，**绝对禁止**。

---

## 一、备份与只读锁段规范

1. **强制原稿备份**：执行任何写入前，先完整复制原文件为 `<原文件名>_backup_<YYYYMMDD_HHMMSS>.docx`，备份文件全程只读不改。
2. **只读体检存档**：
   ```bash
   python scripts/docx_audit.py inspect "<原稿.docx>"
   python scripts/docx_audit.py scan "<原稿.docx>" --json > before_audit.json
   ```
3. **查重 / AIGC 检测报告 PDF 映射 SOP**：
   - 从检测报告中提取全部标红/高风险句子，去除换行、多余空格与软连字符；
   - 与 `inspect` 输出的 `P<index>`（正文段落）及 `T<t>R<r>C<c>P<p>`（表格内段落）做精确子串或高相似度匹配；
   - 生成**允许修改白名单索引表**，白名单之外的封面、原创声明、目录、致谢、参考文献与未命中段落**严禁触碰**。

---

## 二、Run 级原地精修双路径实现

### 路径 A：已安装 `python-docx` 时（首选）

原地修改段落文本时，**切勿直接对 `p.text = "..."` 粗暴赋值**——因为 `p.text = ...` 会清空段落内所有现有 `<w:r>`（包括内嵌图片、公式、脚注引用、书签与局部加粗/斜体），并重建一个丢失局部 Run 格式的新 Run。

**安全原地更新原则**：
1. 先检查段落 XML 是否包含特殊不可破坏节点：`w:drawing`（图片）、`w:pict`（旧式图形）、`m:oMath` / `m:oMathPara`（公式）、`w:fldChar` / `w:instrText`（域代码/交叉引用/页码）、`w:footnoteReference` / `w:endnoteReference`（脚注/尾注）。
2. **纯文本段落（无上述特殊节点）**：
   - 保留 `p.style` 与 `p.paragraph_format`；
   - 选取首个承载正文格式的 `run`（通常是 `p.runs[0]`，若首个为空则向后寻找带 `rPr` 的有效 `run`），将改写后的完整文本写入该 `run.text`；
   - 将其余纯文本 `run.text` 置为空字符串 `""`（不随意删除含 `w:bookmarkStart` / `w:bookmarkEnd` 的锚点），既消除碎片 Run 又 100% 继承原字体（如宋体/Times New Roman）、字号、加粗与字色。
3. **含局部强调或脚注/公式的混合段落**：
   - 按文本区间分段原地替换对应 `<w:t>`，**绕过**包含公式、图片、域代码与脚注引用的 `<w:r>`，绝不把公式或交叉引用覆盖掉。

```python
# 路径 A 安全更新纯文本段落示例（仅针对已确认无公式/图片/域代码的段落）
PROTECTED_TAGS = (
    "drawing", "pict", "oMath", "oMathPara",
    "fldChar", "instrText", "footnoteReference", "endnoteReference",
)

def has_protected_nodes(paragraph) -> bool:
    xml_str = paragraph._p.xml
    return any(f":{tag}" in xml_str for tag in PROTECTED_TAGS)

def update_plain_paragraph_in_place(paragraph, new_text: str) -> None:
    if has_protected_nodes(paragraph):
        raise ValueError("段落含图片/公式/域代码/脚注引用，必须执行分 Run 精准替换！")
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    # 选用首个非空（或首个）run 继承原有字体、字号与颜色
    target_idx = next((i for i, r in enumerate(paragraph.runs) if r.text.strip()), 0)
    for i, run in enumerate(paragraph.runs):
        run.text = new_text if i == target_idx else ""
```

---

### 路径 B：未安装 `python-docx` 时的纯标准库兜底方案

当目标机器仅安装了 Python 3 标准库（无 `python-docx`）且不希望擅自安装第三方依赖时，可直接基于 `zipfile` + `xml.etree.ElementTree` 原地更新 `word/document.xml`，压缩包内其余全部文件（`styles.xml`、`header*.xml`、`footer*.xml`、`numbering.xml`、`media/*`、`_rels/*`）**逐字节原样复制**。

**关键防翻车细节**：
1. 必须完整提取并注册原 `word/document.xml` 中的全部命名空间前缀（否则 `ElementTree` 会把 `w:` 改写成 `ns0:`，导致 Word 打开报格式损坏或样式丢失！）。
2. 写入新文本时若首尾含空格，须为 `<w:t>` 保留 `xml:space="preserve"`。
3. 同样先检测并跳过/保护含 `drawing`/`oMath`/`fldChar`/`footnoteReference` 的复杂段落。

```python
# 路径 B：纯 Python 标准库安全原地修改指定正文段落索引（0-based）
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"
PROTECTED_LOCAL = {
    "drawing", "pict", "oMath", "oMathPara",
    "fldChar", "instrText", "footnoteReference", "endnoteReference",
}

def _register_namespaces(xml_bytes: bytes) -> None:
    # 完整回填原 document.xml 声明的所有命名空间，防止前缀漂移
    head = xml_bytes[:4096].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        ET.register_namespace(prefix, uri)

def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag

def patch_docx_paragraphs_stdlib(src_docx: str, dst_docx: str, replacements: dict[int, str]) -> None:
    """replacements: {正文顶层段落索引(0-based): 新文本}"""
    with zipfile.ZipFile(src_docx, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        _register_namespaces(doc_xml)
        root = ET.fromstring(doc_xml)
        body = root.find(f"{W}body")
        if body is None:
            raise RuntimeError("未找到 w:body 节点")

        top_paragraphs = [el for el in list(body) if el.tag == f"{W}p"]
        for idx, new_text in replacements.items():
            p = top_paragraphs[idx]
            if any(_local_name(el.tag) in PROTECTED_LOCAL for el in p.iter()):
                raise ValueError(f"P{idx} 含受保护节点（图片/公式/域代码/脚注），禁止整段覆盖")
            t_nodes = list(p.findall(f".//{W}r/{W}t"))
            if not t_nodes:
                r = ET.SubElement(p, f"{W}r")
                t = ET.SubElement(r, f"{W}t")
                t.text = new_text
                t.set(f"{{{XML_NS}}}space", "preserve")
            else:
                target = next((t for t in t_nodes if (t.text or "").strip()), t_nodes[0])
                for t in t_nodes:
                    if t is target:
                        t.text = new_text
                        t.set(f"{{{XML_NS}}}space", "preserve")
                    else:
                        t.text = ""

        new_doc_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(dst_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "word/document.xml":
                    zout.writestr(item, new_doc_xml)
                else:
                    zout.writestr(item, zin.read(item.filename))
```

---

## 三、终稿洁净化与表格/分页保护

1. **批注（Comments）与修订痕迹（Track Changes）处理**：
   - 若 `inspect` 检测到存在 `word/comments.xml` 或正文中存在 `<w:commentRangeStart>` / `<w:commentRangeEnd>` / `<w:commentReference>`，应在提交终稿前清理干净（注意同步移除 `word/comments.xml`、`[Content_Types].xml` 及 `word/_rels/document.xml.rels` 中对应引用，避免 Word 打开提示修复）。
   - 若检测到 `<w:ins>` / `<w:del>` 修订痕迹：先确认用户意图是“全部接受并定稿”还是“保留审阅模式”；交付提交版终稿时，解包 `<w:ins>` 保留其内部 `<w:r>` 并删除 `<w:del>` 节点，确保无红线残留。
2. **分节符与页码域守护**：
   - 严禁删除段落属性 `<w:pPr>` 内嵌的 `<w:sectPr>`（分节符通常藏在某节最后一段的 `<w:pPr>` 中，删除该段会导致前后两节合并、封面突然冒出页眉或页码重排失败！）。
   - 严禁修改 `header*.xml`、`footer*.xml` 内的 `PAGE` / `NUMPAGES` 域代码，除非用户明确要求修复页码。
3. **跨页表格防断裂**：
   - 当表格出现跨页把单行拦腰截断，或第二页缺少表头时：
     - 为数据行 `<w:trPr>` 补充 `<w:cantSplit/>`；
     - 为表头行 `<w:trPr>` 补充 `<w:tblHeader/>`。

---

## 四、视觉版式抽查命令参考（可选增强）

完成 `scripts/docx_audit.py verify` 的结构与数字守恒自动验收后，若本机存在 LibreOffice 或 Microsoft Word，推荐导出 PDF 肉眼抽查封面、目录、页码连续性与表格溢出情况：

- **LibreOffice（跨平台无头导出）**：
  ```bash
  soffice --headless --convert-to pdf "<终稿.docx>" --outdir "<输出目录>"
  ```
- **Windows 本机检测是否可用（只读）**：
  ```powershell
  Get-Command soffice -ErrorAction SilentlyContinue
  ```
- **诚实汇报红线**：若本机无 LibreOffice 且未通过 Word 导出 PDF，必须在交付结果中明确区分：
  - **已实测通过**：OOXML 结构完整性、分节/页眉页脚/表格/图片数量、数字与年份守恒、AI 痕迹前后对比；
  - **未验证**：PDF 视觉渲染后的最终分页与行距微调效果（建议用户在 Word 中打开快速翻阅确认）。
