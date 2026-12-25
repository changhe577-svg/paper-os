# 端到端实跑样例（Stage 1 → Stage 6 全链路演示）

> 以下演示完整走通 `paper-os` 的 **Stage 1 → Stage 6 全部六个阶段**，展示如何在**低上下文预算设计目标**下，通过 4 个零依赖 Python（≥ 3.10）脚本与阶段契约，把一篇论文从选题文献、论证大纲、模拟实验/问卷数据与出版级 SVG 图表推进到分章撰写、盲审去 AI 味、SVG 嵌入与零格式破坏 `.docx` 终稿验收。
>
> **全部命令均基于本仓库 [examples/data/](./data/README.md) 中真实存在的模拟演示文件**，输出均为脚本实测运行结果，可直接复制复现。

---

## Stage 1：选题聚焦、真实文献核验与国标格式化（`verify_refs.py`）

先用苏格拉底 4 问与 FINER 评估定题并登记缺口（未核验材料保留 `【待填】`），随后对关键外文理论文献跑真伪核验（中文无 DOI 文献可用 `import-bib` 离线导入知网 `.bib`/`.ris` 做字段完整性与去重审计）：

```bash
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 10.9999/fake-doi-000 --style gbt7714
```

实测摘要输出（真 DOI 输出规范 GB/T 7714-2015；假 DOI 即刻拦截标为 `[待核验]` 并返回退出码 `2`）：
```text
=== DOI 核验摘要 (gbt7714) | 已核验 1/2 ===
  [OK] [1] Jumper J, Evans R, Pritzel A, et al. Highly accurate protein structure prediction with AlphaFold[J]. Nature, 2021, 596(7873): 583-589. DOI: 10.1038/s41586-021-03819-2.
  [NOT_FOUND] 10.9999/fake-doi-000 -> [待核验] Crossref 未匹配该 DOI
```

---

## Stage 2：反防御性论证大纲与 CER 骨架（`02_outline_blueprint.md`）

在动笔前将研究主线、三级目录、分章字数配额与「论点-证据-推理（CER）× 拟配图表」落盘到 `paper_workspace/02_outline_blueprint.md`，并写入 `paper_workspace/state.json`（含 `target_words` 与各章 `target_words`），**人工确认后再推进 Stage 3**：

| 章节 | 字数配额 | 核心论点（Claim） | 实证证据（Evidence） | 拟配图表/表 |
| :--- | :---: | :--- | :--- | :--- |
| 第 1 章 引言 | 1,200 | 履约提速而非单纯降价是生鲜复购的核心杠杆 | 痛点数据 + 文献缺口（Stage 1 核验文献） | — |
| 第 2 章 理论与假设 | 1,800 | 界面体验与履约时效共同正向影响复购意愿 | 问卷维度定义（Cronbach's α > 0.80） | 技术路线图 |
| 第 3 章 实证分析 | 2,800 | 优化调度组耗时更低，界面清晰度与复购强正相关 | `experiment_small_n.csv`（n=6/组）+ `survey_demo.csv`（N=120） | 图 1 抖动图 / 图 2 散点回归 / 表 1 三线表 |
| 第 4 章 讨论与结论 | 1,200 | 明确边界与可操作改进路径（避免空喊口号） | 前文定量指标一一映射 | 对策映射表 |

---

## Stage 3：数据剖析、错误图型拦截与零依赖矢量出图（`profile_data.py` + `render_chart.py`）

### 3.1 剖析小样本实验数据（触发 `n = 6 < 10` 裸柱主动拦截）
```bash
python skills/paper-os/scripts/profile_data.py examples/data/experiment_small_n.csv --group 分组
```

实测紧凑摘要输出（精确匹配仓库文件 `examples/data/experiment_small_n.csv`）：
```text
=== 科研数据剖析摘要: experiment_small_n.csv (18 行 × 3 列, utf-8-sig) ===
  [categorical        ] 分组               n=18 缺=0 唯一值=3
  [数值] 配送耗时             n=18 缺=0 | mean=33.3611±12.4636 med=31.05 (IQR=24.675) skew=0.303 out=0
  [数值] 退货率              n=18 缺=0 | mean=6.6889±1.508 med=6.3 (IQR=2.925) skew=0.373 out=0

--- 分组样本量 ---
  分组: {'对照组': 6, '智能分单': 6, '前置仓协同': 6}

--- 主动拦截与风险提醒 ---
  [!] 分组列 `分组` 存在小样本组（最小 n=6 < 10）：【主动拦截】严禁仅画均值柱状图，应改用散点抖动图（Strip/Swarm）+ 中位数/均值线

--- 选图建议 ---
  * 小样本分组对比（分组 × 配送耗时，最小 n=6）：推荐【散点抖动图 + 中位数/误差棒】，避免柱状图掩盖样本分布
  * 双连续变量关系（配送耗时 vs 退货率，r=0.998, p < 0.0001）：推荐【散点图 + 回归拟合线 + 95% CI】，并在图角标注已实算的 r 与 p 值
```

### 3.2 剖析问卷量表信度并导出同口径维度分（`--export-dims` 保留结果变量）
```bash
python skills/paper-os/scripts/profile_data.py examples/data/survey_demo.csv \
  --group 购买渠道 --scale "界面体验=界面美观,导航清晰,-操作繁琐" \
  --export-dims paper_workspace/03_figures/dims.csv --out paper_workspace/03_figures/data_profile.json
```
> 导出的 `dims.csv` 自动保留 `购买渠道` 等分组列、`复购意愿` 等非维度结果变量以及反转后的 `界面体验` 维度均分，可直接喂给 `render_chart.py` 绘制「维度分 × 结果变量」散点回归图。

### 3.3 零依赖直出出版级矢量科研图（`render_chart.py`）
遵循 3.1 的小样本拦截建议，直接生成散点抖动图（SVG，含中位数粗横线与 IQR 须线）：
```bash
python skills/paper-os/scripts/render_chart.py strip examples/data/experiment_small_n.csv \
  --x 分组 --y 配送耗时 --ylabel "配送耗时（分钟）" \
  --title "小样本分组配送耗时分布（n=6/组 · 模拟数据演示）" \
  --out paper_workspace/03_figures/fig2_strip_small_n.svg
```

---

## Stage 4：分章切片撰写与字数配额门禁（`docx_audit.py word-count`）

按单章切片写入 `paper_workspace/drafts/ch01.md..ch04.md`（每次仅带本章提纲 + 上章 ≤ 200 字衔接摘要 + `state.json` 的 `key_stats`，不把前文万字草稿塞回输入），成稿后执行强制字数门禁（自动剥离章末衔接摘要注释、兼容 UTF-8 / GB18030，偏差超 ±20% 返回退出码 `2`）：

```bash
python skills/paper-os/scripts/docx_audit.py word-count paper_workspace/state.json --sync-state
```
> 若某一章实写字数与配额偏差超限（例如仅写 800 字 vs 配额 2,800 字），脚本立即返回退出码 `2` 并列出具体缺口章节，严禁静默带病进入 Stage 5。

---

## Stage 5：三视角模拟盲审与 18 类分层去 AI 味（严守零造假与防过改红线）

在干净会话/独立上下文以「领域评审 + 方法论评审 + 魔鬼代言人」输出 `paper_workspace/05_review_report.md`（按 CRITICAL / MAJOR / MINOR 分级），待用户确认修订方向后再执行最小必要改动去 AI 味：

- **改写前（风险分 24.5 · 命中 A1 理论起笔 / B1 翻案腔 / D1 系动词回避 / D3 高频虚词 / A2 套路收尾）**：
  > 依据消费者感知价值理论，2025 年该品类退货率并非源于商品质量，而是冷链物流作为生鲜履约的重要载体扮演着不可或缺的桥梁角色。2025 年退货率从 8.4% 降至 5.1%，此案例充分印证了数字化赋能的至关重要性，具有重要的现实意义。
- **改写后（风险分 0.0 · 学术 A 档语域 · 真实数值 100% 守恒）**：
  > 2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。
- **防过改保留示范**：
  > 受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”
  > → **原样保留**（直接引语绝对不动，`docx_audit.py` 自动跳过引号内部防止误报）。

---

## Stage 6：SVG 矢量入 Word、OOXML 双验收与引用审计（`docx_audit.py` + `verify_refs.py`）

### 6.1 纯标准库安全嵌入矢量 SVG（自动安全清洗 `<script>` / 外部引用）
```bash
python skills/paper-os/scripts/docx_audit.py embed-svg examples/data/demo_orig.docx \
  examples/figures/fig2_strip_small_n.svg --after-paragraph P2 \
  --caption "图 1 小样本分组配送耗时分布" --out paper_workspace/demo_with_fig.docx
```

### 6.2 改后双验收与引用一致性审计（拦截带病终稿）
运行仓库内置对比样本（`demo_tampered.docx` 人为删掉页脚、把 `5.1%` 改写为 `1.2%` 并残留 `【待填：有效问卷份数】`，同时正文含常规匿名化 `XXX`）：

```bash
python skills/paper-os/scripts/docx_audit.py verify examples/data/demo_orig.docx examples/data/demo_tampered.docx
python skills/paper-os/scripts/verify_refs.py audit-docx examples/data/demo_orig.docx
```

**`docx_audit.py verify` 实测拦截输出（退出码 `2`，精准区分硬阻断与匿名化软提醒）**：
```text
=== DOCX 改后双验收报告: FAIL（存在阻断项） ===
实际变动段落: 1 段 ['P2']
核验项 -> 结构零破坏: FAIL | 终稿洁净: FAIL | 数字守恒: FAIL | 图表引用: OK
  [阻断] 页脚文件集合变化: 原稿 ['word/footer1.xml'] -> 终稿 []
  [阻断] 页码域数量变化: 原稿 1 -> 终稿 0
  [阻断] 终稿残留未完成占位符/待核验标记于 P2: 【待填：有效问卷份数】
  [阻断] 原稿数值减少/丢失: {'5.1%': 1}
  [阻断] 终稿出现原稿不存在的新增数值（严防编造数据）: {'1.2%': 1}
  [提醒] 检测到匿名化或占位缩写 XXX 于 P2（若为企业/机构匿名化写法可忽略，或传 --allow-placeholder XXX 静默；若为未填项请替换）
AI 痕迹变化 -> 总命中 1 -> 2 | 风险分 1.0 -> 6.0
```

全部阻断项修复并重跑双验收与引用审计均返回 **PASS（退出码 `0`）** 后，随终稿一并交付修改对照清单、答辩 10 页 PPT 骨架与评委追问 5 题反制卡。
