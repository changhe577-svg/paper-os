#!/usr/bin/env python3
"""
paper-os 零依赖出版级科研图表生成脚本 render_chart.py 单元测试（纯标准库）。
覆盖：bar（含误差线与小样本自动叠加散点）、strip（小样本抖动+中位数线）、
line（多系列冗余编码+误差线）、scatter（OLS 回归线+95% CI+实算 r/p 标注）、
heatmap（下三角 RdBu_r 发散相关矩阵+显著性星号），以及 GB18030 CSV / XLSX 与非法参数拦截。
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CHART_PY = ROOT / "skills" / "paper-os" / "scripts" / "render_chart.py"


if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from _test_utils import run_script_in_process
import render_chart as _render_chart_mod


def run_cli(*args: str):
    return run_script_in_process(_render_chart_mod, args)


def assert_valid_svg(tc: unittest.TestCase, svg_path: Path) -> ET.Element:
    tc.assertTrue(svg_path.is_file(), f"未生成 SVG 文件: {svg_path}")
    text = svg_path.read_text(encoding="utf-8")
    tc.assertIn("<svg", text)
    root = ET.fromstring(text)
    tc.assertTrue(root.tag.endswith("svg"))
    return root


class TestRenderChart(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_render_chart_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_bar_and_strip_from_gbk_csv_with_small_n_guardrail(self) -> None:
        csv_text = "\n".join(
            [
                "分组,退货率,配送耗时",
                "对照组,8.4,48",
                "对照组,8.1,45",
                "对照组,8.7,50",
                "对照组,8.3,47",
                "对照组,8.5,46",
                "优化组,5.1,19",
                "优化组,4.9,21",
                "优化组,5.3,18",
                "优化组,5.0,20",
                "优化组,5.2,22",
            ]
        )
        csv_path = self.tmp_dir / "exp_gbk.csv"
        csv_path.write_bytes(csv_text.encode("gb18030"))

        bar_svg = self.tmp_dir / "bar.svg"
        r_bar = run_cli(
            "bar", str(csv_path),
            "--x", "分组", "--y", "退货率",
            "--error", "sd", "--title", "两组退货率对比（含误差棒）",
            "--out", str(bar_svg),
        )
        self.assertEqual(r_bar.returncode, 0, r_bar.stdout + r_bar.stderr)
        assert_valid_svg(self, bar_svg)
        bar_txt = bar_svg.read_text(encoding="utf-8")
        self.assertIn("对照组", bar_txt)
        self.assertIn("优化组", bar_txt)
        # 小样本 n=5 < 10 自动叠加原始散点并提醒
        self.assertIn("<circle", bar_txt)
        self.assertTrue("散点" in r_bar.stdout or "小样本" in r_bar.stdout)

        strip_svg = self.tmp_dir / "strip.svg"
        r_strip = run_cli(
            "strip", str(csv_path),
            "--x", "分组", "--y", "配送耗时",
            "--title", "配送耗时分布（小样本抖动图）",
            "--out", str(strip_svg),
        )
        self.assertEqual(r_strip.returncode, 0, r_strip.stdout + r_strip.stderr)
        assert_valid_svg(self, strip_svg)
        self.assertIn("<circle", strip_svg.read_text(encoding="utf-8"))

    def test_line_multiseries_and_scatter_regression_ci(self) -> None:
        rows = ["时间,策略,指标,自变量,因变量"]
        for t in range(1, 7):
            rows.append(f"T{t},基线,{50 + t * 2},{t * 10},{20 + t * 4.5 + (t % 2)}")
            rows.append(f"T{t},基线,{51 + t * 2},{t * 10 + 2},{21 + t * 4.5}")
            rows.append(f"T{t},优化,{55 + t * 4},{t * 10 + 5},{24 + t * 4.6}")
            rows.append(f"T{t},优化,{56 + t * 4},{t * 10 + 7},{25 + t * 4.4}")
        csv_path = self.tmp_dir / "trend.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        line_svg = self.tmp_dir / "line.svg"
        r_line = run_cli(
            "line", str(csv_path),
            "--x", "时间", "--y", "指标", "--hue", "策略", "--error", "ci95",
            "--out", str(line_svg),
        )
        self.assertEqual(r_line.returncode, 0, r_line.stdout + r_line.stderr)
        assert_valid_svg(self, line_svg)
        line_txt = line_svg.read_text(encoding="utf-8")
        self.assertIn("基线", line_txt)
        self.assertIn("优化", line_txt)
        self.assertIn("stroke-dasharray", line_txt)  # 多系列冗余线型编码

        scat_svg = self.tmp_dir / "scatter.svg"
        r_scat = run_cli(
            "scatter", str(csv_path),
            "--x", "自变量", "--y", "因变量", "--hue", "策略",
            "--out", str(scat_svg),
        )
        self.assertEqual(r_scat.returncode, 0, r_scat.stdout + r_scat.stderr)
        assert_valid_svg(self, scat_svg)
        scat_txt = scat_svg.read_text(encoding="utf-8")
        self.assertIn("r =", scat_txt)
        self.assertIn("p", scat_txt)

    def test_heatmap_and_invalid_column_rejection(self) -> None:
        rows = ["Q1,Q2,Q3,Q4"]
        base = [1, 2, 2, 3, 3, 4, 4, 5, 5, 2, 3, 4, 5, 1, 4, 3]
        for i, v in enumerate(base):
            rows.append(f"{v},{min(5, v + (i % 2))},{6 - v},{max(1, v - (i % 2))}")
        csv_path = self.tmp_dir / "corr.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        hm_svg = self.tmp_dir / "heatmap.svg"
        r_hm = run_cli("heatmap", str(csv_path), "--cols", "Q1,Q2,Q3,Q4", "--out", str(hm_svg))
        self.assertEqual(r_hm.returncode, 0, r_hm.stdout + r_hm.stderr)
        assert_valid_svg(self, hm_svg)
        hm_txt = hm_svg.read_text(encoding="utf-8")
        self.assertIn("Q1", hm_txt)
        self.assertIn("Q4", hm_txt)
        self.assertIn("-1.00", hm_txt)

        # 不传 --cols 时自动排除序号与问卷星元数据列
        meta_rows = ["序号,所用时间,Q1,Q2,Q3"]
        for i, v in enumerate(base, 1):
            meta_rows.append(f"{i},{60 + i}秒,{v},{min(5, v + (i % 2))},{6 - v}")
        meta_csv = self.tmp_dir / "corr_meta.csv"
        meta_csv.write_text("\n".join(meta_rows), encoding="utf-8")
        auto_hm = self.tmp_dir / "auto_hm.svg"
        r_auto = run_cli("heatmap", str(meta_csv), "--out", str(auto_hm))
        self.assertEqual(r_auto.returncode, 0, r_auto.stdout + r_auto.stderr)
        assert_valid_svg(self, auto_hm)
        auto_txt = auto_hm.read_text(encoding="utf-8")
        self.assertNotIn(">序号<", auto_txt)
        self.assertNotIn(">所用时间<", auto_txt)
        self.assertIn(">Q1<", auto_txt)

        # 不存在的列名报错并列出可用列
        bad = run_cli("bar", str(csv_path), "--x", "NO_COL", "--y", "Q1", "--out", str(self.tmp_dir / "bad.svg"))
        self.assertNotEqual(bad.returncode, 0)
        self.assertIn("NO_COL", bad.stderr)
        self.assertIn("Q1", bad.stderr)

    # --- Issue #3 & #6: 验证仓库内置模拟数据集、5 图可复现、4 张苹果风终端演示卡与双语同步 ---
    def test_readme_showcase_commands_reproducible_and_svgs_valid(self) -> None:
        data_dir = ROOT / "examples" / "data"
        fig_dir = ROOT / "examples" / "figures"
        apple_term_cards = [
            "term_profile_data.svg",
            "term_verify_refs.svg",
            "term_docx_audit.svg",
            "term_render_chart.svg",
        ]
        expected_svgs = [
            "fig1_bar_ci95.svg",
            "fig2_strip_small_n.svg",
            "fig3_line_trend.svg",
            "fig4_scatter_ols.svg",
            "fig5_heatmap_corr.svg",
            *apple_term_cards,
            "deai_before_after.svg",
        ]
        for name in expected_svgs:
            root = assert_valid_svg(self, fig_dir / name)
            if name in apple_term_cards:
                self.assertEqual(root.attrib.get("width"), "960", f"{name} 宽须为 960")
                self.assertEqual(root.attrib.get("height"), "660", f"{name} 高须为 660")
                card_txt = (fig_dir / name).read_text(encoding="utf-8")
                self.assertIn("#f5f5f7", card_txt)
                self.assertIn("#1d1d1f", card_txt)
                self.assertIn("#0066cc", card_txt)
                self.assertIn("模拟数据演示 · 输出为脚本真实运行结果 · paper-os", card_txt)

        # 验证中英 README 均嵌入同一套 Showcase 图并明确标注模拟数据
        readme_zh = (ROOT / "README.md").read_text(encoding="utf-8")
        readme_en = (ROOT / "README.en.md").read_text(encoding="utf-8")
        # de-AI 对比卡在 README 中使用 PNG 版（SVG 源文件仍做合法性校验）
        readme_figs = [
            "deai_before_after.png" if name == "deai_before_after.svg" else name
            for name in expected_svgs
        ]
        for name in readme_figs:
            self.assertIn(f"./examples/figures/{name}", readme_zh, f"README.md 缺少展示图 {name}")
            self.assertIn(f"./examples/figures/{name}", readme_en, f"README.en.md 缺少展示图 {name}")
        self.assertIn("模拟数据演示", readme_zh)
        self.assertIn("synthetic demo", readme_en.lower())

        # 在临时输出路径真实复现全部 5 条图表命令
        repro_cases = [
            ("bar", str(data_dir / "survey_demo.csv"), ["--x", "购买渠道", "--y", "复购意愿", "--error", "ci95"]),
            ("strip", str(data_dir / "experiment_small_n.csv"), ["--x", "分组", "--y", "配送耗时"]),
            ("line", str(data_dir / "trend_demo.csv"), ["--x", "月份", "--y", "准时履约率", "--hue", "策略", "--error", "ci95"]),
            ("scatter", str(data_dir / "survey_demo.csv"), ["--x", "页面清晰度", "--y", "复购意愿", "--hue", "购买渠道"]),
            ("heatmap", str(data_dir / "survey_demo.xlsx"), ["--cols", "界面美观,导航清晰,操作繁琐,履约时效,复购意愿"]),
        ]
        for idx, (cmd, src, extra) in enumerate(repro_cases, 1):
            out_svg = self.tmp_dir / f"repro_{idx}.svg"
            r = run_cli(cmd, src, *extra, "--out", str(out_svg))
            self.assertEqual(r.returncode, 0, f"复现 {cmd} 失败: {r.stdout}\n{r.stderr}")
            assert_valid_svg(self, out_svg)

    # --- Issue #7: P0-1 / P1 / P2 全量回归测试 ---
    def test_issue7_overwrite_canvas_validation_ctrl_chars_and_dup_heatmap_cols(self) -> None:
        csv_path = self.tmp_dir / "ctrl.csv"
        csv_path.write_text("分组,指标A,指标B\n甲\x07组,10,20\n甲\x07组,12,24\n乙\x0b组,15,30\n乙\x0b组,18,35\n", encoding="utf-8")
        orig_bytes = csv_path.read_bytes()

        # P0-1: --out 不可覆写输入文件
        r_ow = run_cli("bar", str(csv_path), "--x", "分组", "--y", "指标A", "--out", str(csv_path))
        self.assertNotEqual(r_ow.returncode, 0)
        self.assertEqual(csv_path.read_bytes(), orig_bytes)

        # P1: 画布负尺寸或过小尺寸必须报错拒绝（防止负 viewBox）
        self.assertNotEqual(
            run_cli("bar", str(csv_path), "--x", "分组", "--y", "指标A", "--width", "-100", "--out", str(self.tmp_dir / "neg.svg")).returncode,
            0,
        )
        self.assertNotEqual(
            run_cli("bar", str(csv_path), "--x", "分组", "--y", "指标A", "--width", "50", "--height", "50", "--out", str(self.tmp_dir / "tiny.svg")).returncode,
            0,
        )

        # P1: 含非法 XML 控制字符（\x07 / \x0b / \x0c）的数据与标题必须生成合法 SVG XML
        out_ctrl = self.tmp_dir / "ctrl_ok.svg"
        r_ctrl = run_cli(
            "bar", str(csv_path), "--x", "分组", "--y", "指标A",
            "--title", "标题含\x0c控制\x07字符", "--out", str(out_ctrl),
        )
        self.assertEqual(r_ctrl.returncode, 0, r_ctrl.stdout + r_ctrl.stderr)
        assert_valid_svg(self, out_ctrl)

        # P2: heatmap --cols 重复列名（a,a）必须报错拒绝
        r_dup = run_cli("heatmap", str(csv_path), "--cols", "指标A,指标A", "--out", str(self.tmp_dir / "dup.svg"))
        self.assertNotEqual(r_dup.returncode, 0)

    def test_issue7_line_sorting_gap_break_scatter_clippath_and_layout_warnings(self) -> None:
        # 1) P1: line 横轴乱序自动排序（10月/1月/2月/3月）+ 缺口断开不直连（系列B缺2月）
        line_csv = self.tmp_dir / "unsorted_gap.csv"
        line_csv.write_text(
            "月份,策略,值\n"
            "10月,A,80\n1月,A,50\n2月,A,60\n3月,A,70\n"
            "1月,B,40\n3月,B,65\n10月,B,85\n",
            encoding="utf-8",
        )
        out_line = self.tmp_dir / "line_sorted_gap.svg"
        r_line = run_cli("line", str(line_csv), "--x", "月份", "--y", "值", "--hue", "策略", "--out", str(out_line))
        self.assertEqual(r_line.returncode, 0, r_line.stdout + r_line.stderr)
        svg_line = out_line.read_text(encoding="utf-8")
        assert_valid_svg(self, out_line)
        # 1月 必须在 2月 与 10月 之前出现，且系列 B 断开成两段（总 polyline 数量至少为 2：A 一段 + B 的 3月-10月 一段，且报缺口提醒）
        self.assertLess(svg_line.index(">1月<"), svg_line.index(">2月<"))
        self.assertLess(svg_line.index(">2月<"), svg_line.index(">10月<"))
        self.assertIn("缺失断点", r_line.stdout)
        self.assertIn('clip-path="url(#plot-clip)"', svg_line)

        # 2) P1: scatter 回归线与 95% CI 必须受 clipPath 裁剪；60字超长标题自动折行预警；hue=12 多行图例预警；超长标签截断不重名
        rows = ["类别,分组,X,Y"]
        for i in range(1, 25):
            lbl = "非常长的实验条件前缀名称相同部分_后缀A" if i % 2 == 0 else "非常长的实验条件前缀名称相同部分_后缀B"
            hue = f"组别{((i - 1) % 12) + 1}"
            rows.append(f"{lbl},{hue},{i},{i * 2.1 + (i % 3)}")
        rich_csv = self.tmp_dir / "layout_stress.csv"
        rich_csv.write_text("\n".join(rows), encoding="utf-8")

        long_title = "这是一个超过六十个中文字符的超级冗长学术图表标题用于验证自动折行机制以及布局溢出警告功能是否能够正常工作避免文字冲出左右画布边界"
        out_scat = self.tmp_dir / "scat_clip.svg"
        r_scat = run_cli(
            "scatter", str(rich_csv), "--x", "X", "--y", "Y", "--hue", "分组",
            "--title", long_title, "--out", str(out_scat),
        )
        self.assertEqual(r_scat.returncode, 0, r_scat.stdout + r_scat.stderr)
        assert_valid_svg(self, out_scat)
        scat_txt = out_scat.read_text(encoding="utf-8")
        self.assertIn('<clipPath id="plot-clip">', scat_txt)
        self.assertIn('clip-path="url(#plot-clip)"', scat_txt)
        self.assertIn("图例含 12 个", r_scat.stdout)
        self.assertIn("标题", r_scat.stdout)

        out_bar = self.tmp_dir / "bar_disambig.svg"
        r_bar = run_cli("bar", str(rich_csv), "--x", "类别", "--y", "Y", "--out", str(out_bar))
        self.assertEqual(r_bar.returncode, 0, r_bar.stdout + r_bar.stderr)
        assert_valid_svg(self, out_bar)
        self.assertIn("重名", r_bar.stdout)
        bar_txt = out_bar.read_text(encoding="utf-8")
        self.assertIn("后缀A", bar_txt)
        self.assertIn("后缀B", bar_txt)

        # 3) P1: heatmap 20 列布局拥挤告警且保持合法不冲出画布
        hm_headers = [f"V{i}" for i in range(1, 21)]
        hm_rows = [",".join(hm_headers)]
        for r_i in range(1, 16):
            hm_rows.append(",".join(str((r_i * c_i) % 7 + 1) for c_i in range(1, 21)))
        hm_csv = self.tmp_dir / "hm20.csv"
        hm_csv.write_text("\n".join(hm_rows), encoding="utf-8")
        out_hm = self.tmp_dir / "hm20.svg"
        r_hm = run_cli("heatmap", str(hm_csv), "--out", str(out_hm))
        self.assertEqual(r_hm.returncode, 0, r_hm.stdout + r_hm.stderr)
        assert_valid_svg(self, out_hm)
        self.assertIn("布局提醒", r_hm.stdout)

        # 4) P2: 大样本散点（6000 点）默认自动等步抽样至 5000 点（全量算 n），显式 --max-points 0 触发全量体积预警
        big_csv = self.tmp_dir / "big_scatter.csv"
        big_lines = ["X,Y"] + [f"{i},{i * 0.5 + (i % 5)}" for i in range(1, 6001)]
        big_csv.write_text("\n".join(big_lines), encoding="utf-8")
        out_big_auto = self.tmp_dir / "big_auto.svg"
        r_auto = run_cli("scatter", str(big_csv), "--x", "X", "--y", "Y", "--out", str(out_big_auto))
        self.assertEqual(r_auto.returncode, 0, r_auto.stdout + r_auto.stderr)
        self.assertIn("抽样绘制", r_auto.stdout)
        self.assertIn("n = 6000", out_big_auto.read_text(encoding="utf-8"))

        out_big_warn = self.tmp_dir / "big_warn.svg"
        r_bw = run_cli("scatter", str(big_csv), "--x", "X", "--y", "Y", "--max-points", "0", "--out", str(out_big_warn))
        self.assertEqual(r_bw.returncode, 0, r_bw.stdout + r_bw.stderr)
        self.assertIn("大体积 SVG 预警", r_bw.stdout)

        out_big_samp = self.tmp_dir / "big_samp.svg"
        r_bs = run_cli("scatter", str(big_csv), "--x", "X", "--y", "Y", "--max-points", "300", "--out", str(out_big_samp))
        self.assertEqual(r_bs.returncode, 0, r_bs.stdout + r_bs.stderr)
        assert_valid_svg(self, out_big_samp)
        self.assertIn("n = 6000", out_big_samp.read_text(encoding="utf-8"))
        self.assertLess(out_big_samp.stat().st_size, 80_000)


if __name__ == "__main__":
    unittest.main()
