# Stage 1：选题聚焦、文献检索与真伪核验

> 本阶段目标：把模糊方向收敛为可落地、可验证的研究问题（RQ），建立 **100% 真伪可核验** 的文献底库，并落盘 `paper_workspace/01_topic_and_refs.md` 与更新 `state.json`。

---

## 一、苏格拉底选题聚焦（4 个必答问题）

当用户只有宽泛方向（如“想写 AI 与电商”）时，**一次问清最多 4 件事**，绝不反复挤牙膏或直接编一篇空泛全文：

1. **论文类型与字数/时间约束**：毕业论文 / 开题报告 / 期刊投稿 / 课程实训？目标字数与截稿日？
2. **真实可得的数据或案例**：手里已有问卷/CSV/企业案例/公开数据集，还是纯文献/理论综述？
3. **聚焦切片**：准备切入哪个具体对象、行业、人群或机制（避免“论中国数字经济的发展”类超大空题）？
4. **引用与模板要求**：GB/T 7714-2015（中文高校默认）/ APA 7.0 / IEEE？是否已有学校 `.docx` 模板？

---

## 二、FINER 选题可行性快检（5 维打分，满分 25）

输出 2–3 个候选题目供用户选定时，每个候选均按 FINER 快检：

| 维度 | 检验问题 | 不通过时的收缩策略 |
| :--- | :--- | :--- |
| **F（可行 Feasible）** | 现有时间与数据来源能否撑起实证或案例？ | 缩小样本范围或改用公开权威数据源 |
| **I（有价值 Interesting）** | 存在真实的反常现象、矛盾或业务痛点吗？ | 把“介绍 X 的应用”改成“解释 X 为何在 Y 场景失效/提效” |
| **N（新颖 Novel）** | 相比已有文献，新在变量、情境还是方法？ | 显式写出与最近 3 年代表作的 1 个具体差异点 |
| **E（合规 Ethical）** | 是否涉及隐私脱敏、合规边界与可复现性？ | 提前明确脱敏口径与数据边界 |
| **R（相关 Relevant）** | 对学科理论或实际管理/工程决策有明确落点吗？ | 绑定具体应用场景或可检验推论 |

---

## 三、文献检索与证据分级纪律

1. **结构化检索式**：按 `核心概念 A (中/英同义词) AND 核心概念 B AND 情境/方法` 构建检索式，优先覆盖近 5 年高被引/核心期刊（中文 CSSCI / 北大核心 / 硕博优秀论文；英文 SCI / SSCI / 顶会）+ 2–3 篇奠基经典。
2. **证据可信度分级**：
   - `T1`：同行评审顶刊/顶会、权威统计年鉴与官方年报
   - `T2`：一般同行评审期刊、正规学术专著、学位论文
   - `T3`：行业白皮书、预印本（arXiv/SSRN，须注明未同行评审）
3. **绝对红线**：绝不凭记忆默写作者、年份、卷期、页码或 DOI。任何未通过 API 核验或未由用户提供原文 PDF 的文献，必须显式标注 **`[待核验]`**。

---

## 四、零依赖文献核验脚本（`scripts/verify_refs.py`，Python ≥ 3.10）

使用纯标准库脚本对 DOI / 标题进行公开学术 API 只读核验（绝不修改输入文件，默认不发送任何个人邮箱；如需进入 OpenAlex / Crossref 礼貌池获取更稳配额，建议通过 `--mailto 你的邮箱` 或环境变量 `PAPER_OS_MAILTO` 传入你自己的联系邮箱）：

```bash
# 1. 核验单条或批量 DOI（只读查询 Crossref，输出紧凑核验摘要）
python scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style gbt7714 --mailto you@example.edu
python scripts/verify_refs.py check-doi --file refs_doi.txt --style gbt7714 --out paper_workspace/refs_verified.json

# 2. 精确题名检索（仅适用已知完整/近完整标题反查 DOI，不适用宽泛主题关键词探索；429 自动降级 Crossref 重排 + 低匹配醒目警告）
python scripts/verify_refs.py search-title "Attention Is All You Need" --style apa7 --mailto you@example.edu

# 3. 离线导入知网 CNKI / NoteExpress / Zotero 导出的 .bib / .ris 并审计字段完整性与去重（注意：仅查字段完整性，不核验文献真伪；中文真伪须在知网原文核对）
python scripts/verify_refs.py import-bib cnki_export.ris --style gbt7714 --out paper_workspace/refs_imported.json

# 4. 离线核对已有 .docx 的顺序编码 [1] 或 APA 著者-出版年引用与文末参考文献一致性（零联网）
python scripts/verify_refs.py audit-docx thesis.docx --out paper_workspace/ref_audit.json
```

---

## 五、常用引用格式速查

- **GB/T 7714-2015（顺序编码制，中文高校默认）**：
  - 期刊：`[1] 作者1, 作者2, 作者3, 等. 题名[J]. 刊名, 年, 卷(期): 起止页码.`（超过 3 人加“等”/“et al.”）
  - 专著：`[2] 作者. 书名[M]. 出版地: 出版社, 年: 引文页码.`
  - 学位论文：`[3] 作者. 题名[D]. 保存地: 保存单位, 年.`
  - 电子文献：`[4] 作者. 题名[EB/OL]. (发布日期)[引用日期]. URL.`
- **APA 7.0（著者-出版年制）**：
  - 文内：`(Author, 2024)` / `(Author & Coauthor, 2024)` / `(Author et al., 2024)`
  - 文末：`Author, A. A., & Author, B. B. (2024). Title in sentence case. Journal Name, 12(3), 45–67. https://doi.org/xxxx`
- **IEEE（顺序编码制，工科/CS 常用）**：
  - 文末：`[1] A. Author and B. Author, "Title," Abbrev. Journal, vol. 12, no. 3, pp. 45–67, Mar. 2024.`

---

## 六、本阶段落盘与确认检查点

输出 `paper_workspace/01_topic_and_refs.md`（含：最终题目与 RQ、FINER 评估、已核验文献清单 + 文献矩阵表、待补充材料清单），更新 `state.json`，**停下来请用户确认题目与文献底库后再进入 Stage 2**。
