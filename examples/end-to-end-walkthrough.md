# 端到端实跑样例（Stage 1 → Stage 6 全链路演示）

> 以下演示展示 `paper-os` 如何在**低上下文预算设计目标**下，通过 4 个零依赖 Python（≥ 3.10）脚本与阶段契约把一篇论文从原始选题、CSV 数据与出版级 SVG 图表一直推进到零格式破坏的 `.docx` 可提交终稿。

---

## 1. Stage 1：真实文献核验与国标格式化（`verify_refs.py`）

执行：
```bash
python skills/paper-os/scripts/verify_refs.py check-doi 10.1038/s41586-021-03819-2 --style gbt7714
```
摘要输出（已核验条目自动生成规范 GB/T 7714-2015，未匹配 DOI 自动标记 `[待核验]` 并返回退出码 `2`）：
```text
=== DOI 核验摘要 (gbt7714) | 已核验 1/1 ===
  [OK] [1] Jumper J, Evans R, Pritzel A, et al. Highly accurate protein structure prediction with AlphaFold[J]. Nature, 2021, 596(7873): 583-589. DOI: 10.1038/s41586-021-03819-2.
```

---

## 2. Stage 3：CSV 数据剖析与错误图型主动拦截（`profile_data.py`）

当实验数据包含中文表头且某实验组样本量偏小（`n = 6 < 10`）时，先剖析再画图：
```bash
python skills/paper-os/scripts/profile_data.py coldchain_exp.csv --group 分组 --out paper_workspace/03_figures/data_profile.json
```
紧凑摘要输出（完整相关矩阵与分位数已落盘 JSON，不污染对话上下文）：
```text
=== 科研数据剖析摘要: coldchain_exp.csv (12 行 × 3 列, utf-8-sig) ===
  [categorical] 分组               n=12 缺=0 唯一值=2
  [numeric    ] 退货率             n=12 缺=0 | mean=6.75±1.91 med=6.7 (IQR=3.25) skew=0.04 out=0
  [numeric    ] 配送耗时           n=12 缺=0 | mean=33.5±15.4 med=32.5 (IQR=28.0) skew=0.11 out=0

--- 分组样本量 ---
  分组: {'对照组': 6, '优化组': 6}

--- 主动拦截与风险提醒 ---
  [!] 分组列 `分组` 存在小样本组（最小 n=6 < 10）：【主动拦截】严禁仅画均值柱状图，应改用散点抖动图（Strip/Swarm）+ 中位数/均值线

--- 选图建议 ---
  * 小样本分组对比（分组 × 退货率，最小 n=6）：推荐【散点抖动图 + 中位数/误差棒】，避免柱状图掩盖样本分布
```

---

## 2.5 Stage 3：零依赖直接生成出版级科研矢量图（`render_chart.py`）

根据 `profile_data.py` 的小样本拦截提示（`n = 6 < 10`），无需安装 `matplotlib` 即可直接生成矢量 SVG 散点抖动图（含中位数粗横线与 IQR 须线）：

```bash
python skills/paper-os/scripts/render_chart.py strip coldchain_exp.csv --x 分组 --y 配送耗时 --title "两组配送耗时分布对比" --out paper_workspace/03_figures/fig1_strip.svg
```

---

## 3. Stage 5：学术去 AI 味对照（严守零造假与防过改红线）

- **原稿（风险分 24.5 · 命中 A1 理论起笔 / B1 翻案腔 / D1 系动词回避 / D3 高频虚词 / A2 套路收尾）**：
  > 依据消费者感知价值理论，2025 年该品类退货率并非源于商品质量，而是冷链物流作为生鲜履约的重要载体扮演着不可或缺的桥梁角色。2025 年退货率从 8.4% 降至 5.1%，此案例充分印证了数字化赋能的至关重要性，具有重要的现实意义。
- **改写后（风险分 0.0 · 学术 A 档语域 · 真实数值 100% 守恒）**：
  > 2025 年该品类退货率由 8.4% 降至 5.1%，主要得益于冷链履约环节的响应提速；消费者在 2025 年的售后反馈也与消费者感知价值理论的判断吻合。
- **防过改保留示范**：
  > 受访主管在访谈中明确表示：“综上所述，这套系统扮演着不可或缺的桥梁角色。”
  > → **原样保留**（直接引语绝对不动，`docx_audit.py` 自动跳过引号内部防止误报）。

---

## 4. Stage 6：OOXML 零格式破坏双验收与引用审计（`docx_audit.py` + `verify_refs.py`）

```bash
python skills/paper-os/scripts/docx_audit.py verify orig.docx final.docx --before before_audit.json --allowed-paragraphs 2-3
python skills/paper-os/scripts/verify_refs.py audit-docx final.docx
```

**验收通过输出（均返回退出码 `0`）**：
```text
=== DOCX 改后双验收报告: PASS（验收通过） ===
实际变动段落: 2 段 ['P2', 'P3']
核验项 -> 结构零破坏: OK | 终稿洁净: OK | 数字守恒: OK | 图表引用: OK
AI 痕迹变化 -> 总命中 15 -> 0 | 风险分 39.5 -> 0.0

=== DOCX 引用一致性审计: PASS (final.docx) ===
正文唯一引用: 2（总提及 2 次）| 文末条目: 2 | 未核验标记: 0
```

**若终稿意外删掉页脚、引用了不存在的“图 3”或私自把 `5.1%` 编造成 `99.8%`（自动阻断，退出码 `2`）**：
```text
=== DOCX 改后双验收报告: FAIL（存在阻断项） ===
核验项 -> 结构零破坏: FAIL | 终稿洁净: FAIL | 数字守恒: FAIL | 图表引用: FAIL
  [阻断] 页脚文件集合变化: 原稿 ['word/footer1.xml'] -> 终稿 []
  [阻断] 原稿数值减少/丢失: {'5.1%': 1}
  [阻断] 终稿出现原稿不存在的新增数值（严防编造数据）: {'99.8%': 1}
  [阻断] 正文引用了不存在的图编号: ['3']
```
