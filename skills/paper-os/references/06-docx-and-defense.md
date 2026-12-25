# Stage 6：OOXML 零格式破坏 Word 终稿、双验收与答辩交付

> 核心护城河：**面对学校/单位既有 `.docx` 模板，绝不用 Markdown/Pandoc 覆写重排；在原 OOXML 上做 Run 级原地精修，并跑完脚本双验收后交付终稿与答辩包。**

---

## 一、备份、体检与检测报告映射

1. **强制原稿备份**：写入前先复制 `<原名>_backup_<YYYYMMDD_HHMMSS>.docx`（校验脚本绝不修改任何输入 `.docx`）。
2. **结构体检与改前存档**：
   ```bash
   python scripts/docx_audit.py inspect "<原稿.docx>"
   python scripts/docx_audit.py scan "<原稿.docx>" --out paper_workspace/before_audit.json
   ```
3. **查重 / AIGC 报告精确锁段**：若用户提供 PaperPass / 知网 / 维普标红报告，提取命中句与 `P<index>` 建立映射白名单，**非命中段落、封面、目录、致谢与参考文献严禁触碰**。

---

## 二、Stage 4 草稿组装进学校模板规范 & SVG 矢量图嵌入

当需要将 `drafts/ch01.md..chXX.md` 组装进学校空白 `.docx` 模板（形成后续精修的 `orig.docx` 基线）时，按以下顺序与防重号规则执行：

1. **标准组装顺序**：复制模板保留封面/原创性声明/目录/页眉页脚与所有 `<w:sectPr>` → 清理示例正文（绝不删分节符）→ 写入各章正文与三线表 → 用 `docx_audit.py embed-svg` 嵌入 Stage 3 矢量图 → 写入参考文献节（独立 `Heading 1` 标题「参考文献」+ 悬挂缩进条目）与致谢节 → 立即运行 `inspect` 与 `verify_refs.py audit-docx` 确认零重号跳号。
2. **标题与样式映射**：`#` → `Heading 1`（章）、`##` → `Heading 2`（节）、`###` → `Heading 3`（小节）；正文沿用模板样式（常见宋体小四 + Times New Roman、20–22pt 行距、首行缩进 2 字符）。
3. **图题 / 表题单一真源铁律（杜绝重复编号）**：
   - 若 Markdown 草稿中**已包含** `表 3-1 ...` 或 `图 3-1 ...` 独立行，组装脚本与 `embed-svg` **禁止再传 `--caption` 或重复生成题注**；若草稿仅留 `【插图：图1】` 占位行，则统一由 `embed-svg --replace-marker "【插图：图1】" --caption "图 1 ..."` 一次落位。
   - **位置铁律**：表题置于表格上方（加 `keepNext` 防与表分离），图题置于图片下方居中。
4. **三线表转 Word 表格**：仅留顶线（`1.5pt / sz="12"`）、表头底线（`0.75pt / sz="6"`）、底线（`1.5pt / sz="12"`），全部竖线与内部横线设 `val="none"`；表头加 `<w:tblHeader/>`，数据行加 `<w:cantSplit/>`。
5. **零依赖 SVG 矢量图安全嵌入 Word（解决 `python-docx` 不支持 SVG）**：
   ```bash
   python scripts/docx_audit.py embed-svg assembled.docx paper_workspace/03_figures/fig1_bar.svg \
     --replace-marker "【插图：图1】" --caption "图 1 不同渠道复购意愿对比" --width-cm 14.0 --out assembled_with_fig1.docx
   ```
   > 内部按 MS-ODRAWXML 规范以 `asvg:svgBlip` 矢量扩展 + 合法 PNG 兜底打包（Word 2019+/Microsoft 365/LibreOffice 直接高清矢量渲染）；如需兼容不支持 SVG 的旧版 WPS/Word 2016，传入 `--fallback-png chart_300dpi.png` 即可全兼容。

---

## 三、OOXML Run 级原地精修双路径

### 路径 A：已安装 `python-docx` 时（首选）
严禁直接 `p.text = "..."`（会破坏局部字体、图片、公式、域代码与脚注引用）。必须先跳过含受保护节点（`drawing`/`pict`/`oMath`/`oMathPara`/`fldChar`/`instrText`/`footnoteReference`/`endnoteReference`）的段落，仅在纯文本段落首个有效 `run` 上原地写入：

```python
PROTECTED_TAGS = ("drawing", "pict", "oMath", "oMathPara", "fldChar", "instrText", "footnoteReference", "endnoteReference")

def update_plain_paragraph_in_place(paragraph, new_text: str) -> None:
    if any(f":{tag}" in paragraph._p.xml for tag in PROTECTED_TAGS):
        raise ValueError("段落含受保护节点（图片/公式/域代码/脚注），须分 Run 精准替换")
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    idx = next((i for i, r in enumerate(paragraph.runs) if r.text.strip()), 0)
    for i, run in enumerate(paragraph.runs):
        run.text = new_text if i == idx else ""
```

### 路径 B：未安装 `python-docx` 时的纯标准库兜底方案
仅用 Python 标准库 `zipfile` + `xml.etree.ElementTree` 原地更新 `word/document.xml`，压缩包内 `styles.xml`、`header*.xml`、`footer*.xml`、`media/*` 逐字节原样打包保留：

```python
import re, zipfile, xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"
PROTECTED_LOCAL = {"drawing", "pict", "oMath", "oMathPara", "fldChar", "instrText", "footnoteReference", "endnoteReference"}

def _register_namespaces(xml_bytes: bytes) -> None:
    head = xml_bytes[:4096].decode("utf-8", errors="ignore")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.-]+)="([^"]+)"', head):
        ET.register_namespace(prefix, uri)

def patch_docx_paragraphs_stdlib(src_docx: str, dst_docx: str, replacements: dict[int, str]) -> None:
    with zipfile.ZipFile(src_docx, "r") as zin:
        doc_xml = zin.read("word/document.xml")
        _register_namespaces(doc_xml)
        root = ET.fromstring(doc_xml)
        body = root.find(f"{W}body")
        top_ps = [el for el in list(body) if el.tag == f"{W}p"]
        for idx, new_text in replacements.items():
            p = top_ps[idx]
            if any((el.tag.rsplit("}", 1)[-1]) in PROTECTED_LOCAL for el in p.iter()):
                raise ValueError(f"P{idx} 含受保护节点（图片/公式/域代码/脚注），禁止整段覆盖")
            t_nodes = list(p.findall(f".//{W}r/{W}t"))
            if not t_nodes:
                t = ET.SubElement(ET.SubElement(p, f"{W}r"), f"{W}t")
                t.text = new_text
                t.set(f"{{{XML_NS}}}space", "preserve")
            else:
                target = next((t for t in t_nodes if (t.text or "").strip()), t_nodes[0])
                for t in t_nodes:
                    t.text = new_text if t is target else ""
                    if t is target:
                        t.set(f"{{{XML_NS}}}space", "preserve")
        new_doc_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(dst_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, new_doc_xml if item.filename == "word/document.xml" else zin.read(item.filename))
```

### 从零新建 `.docx`（无现成模板时）
参照第二节标题/三线表/图题规范排版，并运行 `docx_audit.py word-count "<终稿.docx>" --target-words <目标字数>` 核查正文有效汉字数；如宿主已装 `docx` 技能可联动生成。

---

## 四、终稿自动化双验收与视觉抽查

```bash
# 1. 结构零破坏 + 默认锁段（封面/标题/参考文献/致谢）+ 内容对齐 + 分级占位符核验 + 数字守恒 + 图表引用 + AI 痕迹前后对比
python scripts/docx_audit.py verify "<原稿.docx>" "<终稿.docx>" --before paper_workspace/before_audit.json

# 若正文按常规使用「XXX 公司」匿名化，XXX 默认仅温和提醒不阻断；传 --allow-placeholder XXX 可彻底静默
python scripts/docx_audit.py verify "<原稿.docx>" "<终稿.docx>" --before paper_workspace/before_audit.json --allow-placeholder XXX

# 2. 顺序编码 [1] 或 APA 著者-出版年引用与文末参考文献一致性离线核查
python scripts/verify_refs.py audit-docx "<终稿.docx>"
```

- 必须清理残留批注（`comments.xml`）与修订痕迹（`w:ins`/`w:del`），严禁删除藏在 `<w:pPr>` 中的分节符 `<w:sectPr>`。
- 若本机有 LibreOffice（`soffice --headless --convert-to pdf`）或 Word，导出 PDF 抽查封面、页码与表格；若无转换工具，交付时**明确标注“未做视觉 PDF 渲染抽查”**。

---

## 五、终稿交付包与答辩反制卡

标准交付四件套（对照清单与答辩卡不混入正式提交压缩包）：
1. `<论文名>_终稿可提交版.docx`（及可选高清图表目录）
2. `修改对照与核验清单.md`（逐段修改摘要、待核验文献/待补数据提示、`verify` 验收结果）
3. `答辩 PPT 10 页骨架.md`（1 封面 · 2 背景与痛点 · 3 研究缺口与 RQ · 4 理论/技术路线 · 5 数据与方法 · 6–7 核心实证与图表 · 8 讨论与对策 · 9 结论与创新 · 10 局限与致谢；宿主已装 `ppt-master`/`pptx` 时可直接生成 `.pptx`）
4. `答辩 3 分钟口述与反制卡.md`（≤ 450 字 3 分钟逐字主线 + 基于 Stage 5 魔鬼代言人产出的**评委最可能追问 5 题与标准回应要点**）。
