# Paper OS 示例数据集（全部为模拟数据演示）

> **声明**：本目录下全部数据与 `.docx` 文件均为程序构造的**模拟演示数据（Synthetic Demo Data）**，仅供复现 README 中的脚本剖析、科研图表绘制与 `.docx` 验收演示，不代表任何真实企业或实证研究结论。

| 文件 | 用途 | 核心字段 / 构造特征 |
| :--- | :--- | :--- |
| `survey_demo.csv` / `survey_demo.xlsx` | `profile_data.py` + `render_chart.py`（`bar` / `scatter` / `heatmap`） | 120 份模拟问卷；含问卷星元数据（序号/提交时间/所用时间/来源）、研究分组 `购买渠道`、4 份秒填、直线作答与 1 道反向题 `操作繁琐` |
| `experiment_small_n.csv` | `profile_data.py` + `render_chart.py`（`strip`） | 18 条小样本对照实验（每组 `n = 6 < 10`），演示小样本抖动图与均值柱拦截 |
| `trend_demo.csv` | `render_chart.py`（`line`） | 6 个月 × 2 策略 × 每点 8 次观测，演示多系列折线图、95% 置信带与冗余编码 |
| `demo_orig.docx` / `demo_tampered.docx` | `docx_audit.py verify` | 演示页脚丢失、篡改数值（`5.1% -> 1.2%`）与残留 `【待填】` 硬阻断，以及匿名化 `XXX` 温和提醒 |
