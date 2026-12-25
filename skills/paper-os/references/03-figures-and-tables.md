# Stage 3：数据剖析、出版级科研图表、技术路线图与三线表

> 核心原则：**先剖析数据与论证目标，再决定图型；主动拦截科研画图经典错误；数据图与架构示意图分轨制作。**

---

## 一、双轨分流：别用错工具画图

| 图表类型 | 适用内容 | 首选技术路径 | 产出规格 |
| :--- | :--- | :--- | :--- |
| **轨道 1：纯数据统计图** | 组间对比、趋势、分布、相关性、误差棒、多面板实证图 | 先跑 `scripts/profile_data.py` → 零依赖 `scripts/render_chart.py` 直出出版级 SVG（或进阶 `matplotlib`/`seaborn`） | 矢量 SVG/PDF + 300/600 DPI PNG |
| **轨道 2：非数据示意图** | 技术路线图、理论框架图、系统架构图、实验流程图 | Mermaid（`.mmd`）或规范矢量 SVG（本机有 `pretty-mermaid` / `svg-diagram` 可直接联动渲染） | 清晰 SVG + 高清 PNG，CJK 零乱码 |
| **轨道 3：学术三线表** | 描述性统计、回归结果、参数对照、变量定义、文献对比 | Markdown 表 / Word 原生三线表 XML（绝不用截图充当表格！） | 表题在上、底注在下、数字小数点对齐 |

---

## 二、轨道 1 必经第 1 步：先剖析数据与信度，再直接出图（Python ≥ 3.10）

拿到 `.csv` / `.tsv` / `.xlsx`（含问卷星默认导出）数据后，**禁止直接盲画**，先跑零依赖数据剖析与信度体检脚本（反向计分题支持 `-Q3` 或 `Q3(R)` 自动反转，可选 `--scale-range 1-7` 指定量表上下限）：

```bash
python scripts/profile_data.py survey.xlsx --group group_col --scale "服务质量=Q1,Q2,-Q3" --scale "满意度=Q4,Q5,Q6(R)" --out paper_workspace/03_figures/data_profile.json
```

脚本绝不修改输入文件，自动输出编码/分隔符与问卷星元数据隔离（IP 隐私告警）、秒填/直线作答/重复答卷质量检测、Likert 分布、**Cronbach's α / CITC（含反向计分自动反转）与维度相关（含实算 p 值）**，以及选图拦截建议。

### 零依赖直接出出版级矢量 SVG（`scripts/render_chart.py`，纯标准库）

无需安装 `matplotlib`，即可直接生成白底黑轴、去顶/右边框、Okabe-Ito 色盲友好配色与中文无乱码矢量 SVG（支持嵌入 Word / WPS / PPT / LaTeX）：

```bash
python scripts/render_chart.py bar     data.csv --x 分组 --y 退货率 --error sd --out paper_workspace/03_figures/fig1_bar.svg
python scripts/render_chart.py strip   data.csv --x 分组 --y 配送耗时 --out paper_workspace/03_figures/fig2_strip.svg
python scripts/render_chart.py line    trend.csv --x 时间 --y 指标 --hue 策略 --error ci95 --out paper_workspace/03_figures/fig3_line.svg
python scripts/render_chart.py scatter data.csv --x 自变量 --y 因变量 --hue 分组 --out paper_workspace/03_figures/fig4_scatter.svg
python scripts/render_chart.py heatmap survey.xlsx --cols Q1,Q2,Q3,Q4 --out paper_workspace/03_figures/fig5_corr.svg
```

> `bar` 检测到任意组 `n < 10` 时自动叠加原始样本散点；`scatter` 自动绘制 OLS 回归线 + 95% 置信区间带并标注实算 `n/r/R²/p`；`heatmap` 默认输出下三角 `RdBu_r` 发散相关矩阵并标显著性星号。如需更复杂的多子图排版或 600 DPI 位图，再选用下方 `matplotlib` 模板。

### 选图决策速查表

| 论证目标 | 推荐图型 | 绝对禁止（主动拦截并向用户说明） |
| :--- | :--- | :--- |
| 分类数值对比（≤ 8 组） | 竖/横柱状图 + 误差棒（SD/SE/95% CI） | 饼图（人眼难判角度）、3D 柱图 |
| 小样本分组对比（每组 `n < 10`） | 散点抖动图（Strip/Swarm）+ 中位数/均值线 | 只画均值柱状图（掩盖真实分布与离群点） |
| 中大样本分布对比（2–6 组） | 箱线图 + 散点 / 小提琴图（Violin + Box） | 无误差棒的裸柱状图 |
| 时间序列 / 连续变化 | 折线图 + 置信阴影带（> 5 条线改用分面 Small Multiples） | 把无序分类点强连成折线；双 Y 轴制造伪相关 |
| 两连续变量关系 | 散点图 + 回归拟合线 + 95% CI + 标注 `r` 与 `p` | 隐藏原始散点只画拟合线 |
| 多变量相关矩阵 | 下三角/全矩阵热力图（发散蓝白色红配色，标注数值） | 彩虹色图（Rainbow/Jet，非线性且色盲不友好） |

> 数据点 < 3 个或仅单个百分比时，直接写进正文或表格，不强行凑图。

---

## 三、Nature / 中文核心期刊配色与排版硬规范

1. **色盲安全配色（Okabe-Ito / Tol 分类色）**：
   - 蓝 `#0072B2` · 橙 `#E69F00` · 青绿 `#009E73` · 红橙 `#D55E00` · 紫红 `#CC79A7` · 天蓝 `#56B4E9` · 中性灰 `#7F7F7F`
   - 连续值用 `viridis` / `cividis`；相关矩阵正负发散用 `RdBu_r`（零点居中白）。
   - **冗余编码**：多组折线/散点同时用颜色 + 线型/点形区分，确保黑白打印可辨。
2. **中英文排版与防方框乱码模板（matplotlib）**：

```python
import matplotlib.pyplot as plt

def setup_academic_style(lang="zh", single_col=True):
    width_in = 3.5 if single_col else 7.2  # 89mm 单栏 / 183mm 双栏 (Nature/中文双栏通用)
    plt.rcParams.update({
        "figure.figsize": (width_in, width_in * 0.72),
        "figure.dpi": 300,
        "savefig.dpi": 600,
        "savefig.bbox": "tight",
        "font.family": "sans-serif",
        "font.sans-serif": ["SimSun", "Microsoft YaHei", "Noto Sans CJK SC", "Times New Roman", "Arial"]
                           if lang == "zh" else ["Arial", "Helvetica", "DejaVu Sans"],
        "axes.unicode_minus": False,  # 关键：修复中文环境下负号变成方框 □
        "font.size": 9,
        "axes.labelsize": 9.5,
        "xtick.labelsize": 8.5,
        "ytick.labelsize": 8.5,
        "legend.fontsize": 8.5,
        "legend.frameon": False,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.linewidth": 0.8,
        "pdf.fonttype": 42,           # 确保导出矢量 PDF 字体可编辑不乱码
    })
```

3. **出图必做视觉复查**：导出 PNG 后必须检查是否存在文字截断、刻度重叠、图例遮挡数据点、Y 轴不当截断或中文字变成 `□□□`；发现即回改重渲。

---

## 四、技术路线图与学术标准三线表铁律

- **技术路线图 / 框架图**：流程方向统一自上而下（`flowchart TD`）或自左向右（`flowchart LR`）；节点文字简洁（≤ 12 汉字），禁用花哨渐变和深红绿高饱和色；如本机装有 `pretty-mermaid` 或 `svg-diagram`，优先调用导出高清矢量图。
- **标准学术三线表**：
  - 仅保留 3 条横线：**顶线（1.5 pt）**、**栏目线（0.75 pt）**、**底线（1.5 pt）**，**绝不加竖线**；
  - **表题置于表上方，图题置于图下方**；全篇按章节或全文统一连续编号（如 `表 1` / `表 3-1`），且正文必须逐一引用；
  - 同列小数位数严格统一，显著性统一表底注：`注：*、**、*** 分别表示在 10%、5%、1% 水平上显著，括号内为标准误。`

---

## 五、本阶段落盘

将绘图脚本、高清成图（`.png` + `.svg`/`.pdf`）、三线表 Markdown 与图表总清单保存至 `paper_workspace/03_figures/`，更新 `state.json` 后进入 Stage 4。
