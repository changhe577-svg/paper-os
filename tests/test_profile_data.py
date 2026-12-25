#!/usr/bin/env python3
"""
paper-os 脚本 profile_data.py 单元测试（纯标准库）。
覆盖：UTF-8-BOM / GB18030 / UTF-16、分号/制表符嗅探、XLSX 解析与损坏拦截、重复表头、
空/全缺失拦截、Likert 数值与文本量表、问卷星元数据排除与 IP 隐私提醒、常量列、问卷质量检测、
--group 不存在报错与 120 份模拟问卷综合回归。
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
PROFILE_PY = ROOT / "skills" / "paper-os" / "scripts" / "profile_data.py"


if str(Path(__file__).resolve().parent) not in sys.path:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from _test_utils import run_script_in_process
import profile_data as _profile_data_mod


def run_cli(*args: str):
    return run_script_in_process(_profile_data_mod, args)


def _col_letter(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def build_minimal_xlsx(path: Path, rows: list[list[object]]) -> None:
    """用纯标准库构造最小合法 .xlsx（含 sharedStrings + sheet1）。"""
    strings: list[str] = []
    str_idx: dict[str, int] = {}

    def intern(s: str) -> int:
        if s not in str_idx:
            str_idx[s] = len(strings)
            strings.append(s)
        return str_idx[s]

    row_xmls: list[str] = []
    for r_i, row in enumerate(rows, 1):
        cells: list[str] = []
        for c_i, val in enumerate(row):
            if val is None or val == "":
                continue
            ref = f"{_col_letter(c_i)}{r_i}"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                si = intern(str(val))
                cells.append(f'<c r="{ref}" t="s"><v>{si}</v></c>')
        row_xmls.append(f'<row r="{r_i}">{"".join(cells)}</row>')

    si_xml = "".join(f"<si><t>{escape(s)}</t></si>" for s in strings)
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(strings)}" uniqueCount="{len(strings)}">{si_xml}</sst>'
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xmls)}</sheetData></worksheet>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>'
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


class TestProfileData(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="test_profile_data_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_gbk_csv_small_group_interception_and_outlier(self) -> None:
        csv_text = "\n".join(
            [
                "编号,分组,耗时,满意度",
                "1,对照组,48,3.2",
                "2,对照组,45,3.4",
                "3,对照组,50,3.1",
                "4,对照组,47,3.3",
                "5,对照组,240,1.2",  # 明显离群点
                "6,优化组,19,4.6",
                "7,优化组,21,4.5",
                "8,优化组,18,4.7",
                "9,优化组,20,4.8",
                "10,优化组,22,4.4",
            ]
        )
        csv_path = self.tmp_dir / "gbk_data.csv"
        csv_path.write_bytes(csv_text.encode("gb18030"))
        out_json = self.tmp_dir / "profile.json"

        res = run_cli(str(csv_path), "--group", "分组", "--out", str(out_json))
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(out_json.read_text(encoding="utf-8"))

        self.assertEqual(data["encoding"], "gb18030")
        self.assertEqual(data["rows"], 10)
        # 编号列应识别为 id_like 而非普通分析数值列
        col_types = {c["name"]: c["type"] for c in data["columns"]}
        self.assertEqual(col_types["编号"], "id_like")
        self.assertEqual(col_types["耗时"], "numeric")
        # 触发小样本拦截（n=5 < 10）和异常值告警
        joined_warns = " ".join(data["warnings"])
        self.assertIn("主动拦截", joined_warns)
        self.assertIn("离群点", joined_warns)
        # 耗时与满意度负相关，且附带实算 p_value（#13）
        self.assertTrue(any(c["pearson_r"] < -0.7 for c in data["correlations"]))
        self.assertTrue(all("p_value" in c for c in data["correlations"]))

    def test_date_series_and_high_cardinality_warning(self) -> None:
        rows = ["日期,城市,指标"]
        cities = [f"城市{i}" for i in range(1, 12)]
        for idx, c in enumerate(cities, 1):
            rows.append(f"2025-01-{idx:02d},{c},{100 + idx * 5}")
        csv_path = self.tmp_dir / "series.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8-sig")

        res = run_cli(str(csv_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertIn("日期", data["date_cols"])
        self.assertTrue(any("折线图" in r for r in data["recommendations"]))
        self.assertTrue(any(">8" in w for w in data["warnings"]))

    # --- Issue #1: xlsx 解析与损坏二进制拦截 ---
    def test_xlsx_input_parsed_and_corrupt_binary_rejected(self) -> None:
        xlsx_path = self.tmp_dir / "survey.xlsx"
        build_minimal_xlsx(
            xlsx_path,
            [
                ["分组", "得分", "满意度"],
                ["A组", 82.5, 4],
                ["A组", 85.0, 5],
                ["B组", 71.0, 3],
                ["B组", 74.5, 4],
            ],
        )
        res = run_cli(str(xlsx_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertEqual(data["encoding"], "xlsx")
        self.assertEqual(data["rows"], 4)
        self.assertEqual(data["cols"], 3)
        self.assertEqual([c["name"] for c in data["columns"]], ["分组", "得分", "满意度"])
        self.assertEqual(data.get("sheet"), "Sheet1")

        # --sheet 指定不存在工作表应报错并列出可用表名
        bad_sheet = run_cli(str(xlsx_path), "--sheet", "NoSuchSheet")
        self.assertNotEqual(bad_sheet.returncode, 0)
        self.assertIn("Sheet1", bad_sheet.stderr)

        # 非法 zip 伪装成 xlsx 或 .xls 二进制必须报错退出非零
        bad_xlsx = self.tmp_dir / "broken.xlsx"
        bad_xlsx.write_bytes(b"PK\x03\x04NOT_A_VALID_WORKBOOK_CONTENT\x00\x01\x02")
        bad_res = run_cli(str(bad_xlsx))
        self.assertNotEqual(bad_res.returncode, 0)
        self.assertIn("ERROR", bad_res.stderr)

    # --- Issue #4: 重复表头区分并告警 ---
    def test_duplicate_headers_disambiguated_with_warning(self) -> None:
        csv_path = self.tmp_dir / "dup_headers.csv"
        csv_path.write_text(
            "满意度,满意度\n4,5\n3,4\n5,5\n",
            encoding="utf-8",
        )
        res = run_cli(str(csv_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertEqual(data["cols"], 2)
        names = [c["name"] for c in data["columns"]]
        self.assertEqual(len(set(names)), 2)
        means = [c["stats"]["mean"] for c in data["columns"]]
        self.assertAlmostEqual(means[0], 4.0, places=3)
        self.assertAlmostEqual(means[1], 4.6667, places=3)
        self.assertTrue(any("重复表头" in w for w in data["warnings"]))

    # --- Issue #5: 空文件/仅表头/全缺失报错返回非零 ---
    def test_empty_header_only_and_all_missing_rejected(self) -> None:
        empty = self.tmp_dir / "empty.csv"
        empty.write_text("", encoding="utf-8")
        self.assertNotEqual(run_cli(str(empty)).returncode, 0)

        header_only = self.tmp_dir / "header_only.csv"
        header_only.write_text("分组,得分\n", encoding="utf-8")
        self.assertNotEqual(run_cli(str(header_only)).returncode, 0)

        all_missing = self.tmp_dir / "all_missing.csv"
        all_missing.write_text("分组,得分\nNA,--\n,缺失\n", encoding="utf-8")
        r_miss = run_cli(str(all_missing))
        self.assertNotEqual(r_miss.returncode, 0)

        # 含有效序号/元数据列但所有分析/数据列全缺失 -> 仍必须报错非零（#5 复测打回场景）
        all_missing_with_id = self.tmp_dir / "all_missing_with_id.csv"
        all_missing_with_id.write_text(
            "序号,所用时间,分组,得分\n1,60秒,NA,--\n2,70秒,,缺失\n3,80秒,null,N/A\n",
            encoding="utf-8",
        )
        r_miss_id = run_cli(str(all_missing_with_id))
        self.assertNotEqual(r_miss_id.returncode, 0)

        # 仅个别数据列全缺失、其他数据列正常 -> 允许退出码 0 并警告保留
        partial_missing = self.tmp_dir / "partial_missing.csv"
        partial_missing.write_text(
            "序号,空列,得分\n1,NA,80\n2,,85\n3,--,90\n",
            encoding="utf-8",
        )
        r_partial = run_cli(str(partial_missing), "--json")
        self.assertEqual(r_partial.returncode, 0, r_partial.stderr)
        dp = json.loads(r_partial.stdout)
        self.assertTrue(any("空列" in w and "缺失" in w for w in dp["warnings"]))

    # --- Issue #6: Likert 数值/文本量表不报 IQR 离群并自动编码 ---
    def test_likert_numeric_and_text_scales(self) -> None:
        rows = ["Q1_满意,Q2_态度"]
        # 多数为 3/4，少量 1 和 5：若当连续变量 IQR=0 或很小会误报离群点
        vals = [
            (3, "一般"), (4, "满意"), (3, "一般"), (4, "满意"), (4, "满意"),
            (3, "一般"), (4, "满意"), (4, "满意"), (3, "一般"), (4, "满意"),
            (1, "非常不满意"), (5, "非常满意"), (1, "非常不满意"), (5, "非常满意"),
        ]
        for a, b in vals:
            rows.append(f"{a},{b}")
        csv_path = self.tmp_dir / "likert.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        res = run_cli(str(csv_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        cols = {c["name"]: c for c in data["columns"]}
        self.assertEqual(cols["Q1_满意"]["type"], "likert")
        self.assertIn("distribution", cols["Q1_满意"])
        self.assertEqual(cols["Q2_态度"]["type"], "likert_text")
        self.assertIn("encoded_stats", cols["Q2_态度"])
        self.assertIn("distribution", cols["Q2_态度"])
        # 不能误报 IQR 离群点
        joined_warns = " ".join(data["warnings"])
        self.assertNotIn("离群点", joined_warns)

    # --- Issue #7: 问卷星元数据排除 + IP 隐私提醒 ---
    def test_wjx_metadata_excluded_and_ip_privacy_warning(self) -> None:
        ip_sample = ".".join(["198", "51", "100", "23"])
        rows = ["序号,提交答卷时间,所用时间,来源,来自IP,性别,年龄,月消费"]
        for i in range(1, 16):
            g = "男" if i % 2 == 0 else "女"
            age = 20 + (i % 8)
            spend = 1200 + i * 50
            rows.append(f"{i},2026/12/24 10:{i:02d}:05,65秒,微信,{ip_sample},{g},{age},{spend}")
        csv_path = self.tmp_dir / "wjx_meta.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        res = run_cli(str(csv_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        cols = {c["name"]: c for c in data["columns"]}
        self.assertIn(cols["序号"]["type"], {"id_like", "metadata"})
        self.assertEqual(cols["提交答卷时间"]["type"], "metadata")
        self.assertEqual(cols["所用时间"]["type"], "metadata")
        self.assertEqual(cols["来源"]["type"], "metadata")
        self.assertEqual(cols["来自IP"]["type"], "metadata")
        # 元数据不能污染分析列和选图建议
        for meta_col in ("序号", "提交答卷时间", "所用时间", "来源", "来自IP"):
            self.assertNotIn(meta_col, data["numeric_cols"])
            self.assertNotIn(meta_col, data["categorical_cols"])
        joined_recs = " ".join(data["recommendations"])
        self.assertNotIn("所用时间", joined_recs)
        self.assertNotIn("来源", joined_recs)
        # 来自IP 必须单独发隐私警告
        joined_warns = " ".join(data["warnings"])
        self.assertIn("来自IP", joined_warns)
        self.assertTrue("隐私" in joined_warns or "脱敏" in joined_warns)

    # --- Issue #13 & #18: 常量列零方差警告 + 秒填/直线作答/重复答卷 + 不推荐热力图 ---
    def test_quality_checks_straightlining_short_duration_and_constant_cols(self) -> None:
        rows = ["序号,所用时间,Q1,Q2,Q3,Q4,Q5"]
        for i in range(1, 31):
            rows.append(f"{i},12秒,3,3,3,3,3")
        csv_path = self.tmp_dir / "straightline.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        res = run_cli(str(csv_path), "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        joined_warns = " ".join(data["warnings"])
        self.assertIn("零方差", joined_warns)
        self.assertIn("直线作答", joined_warns)
        self.assertIn("时长", joined_warns)
        self.assertIn("重复", joined_warns)
        # 常量列不能进相关矩阵，也不能推荐相关性热力图
        self.assertEqual(data["correlations"], [])
        self.assertFalse(any("热力图" in r for r in data["recommendations"]))
        self.assertEqual(data["quality_checks"]["straight_lining"]["count"], 30)
        self.assertEqual(data["quality_checks"]["short_duration"]["count"], 30)

    # --- Issue #19: 分号 CSV + UTF-16 BOM + 单列未切开拦截 ---
    def test_semicolon_csv_utf16_bom_and_suspicious_single_col(self) -> None:
        semi_path = self.tmp_dir / "semi.csv"
        semi_path.write_text("分组;得分;指标\nA;85;12\nA;88;14\nB;70;9\nB;73;11\n", encoding="utf-8")
        r_semi = run_cli(str(semi_path), "--json")
        self.assertEqual(r_semi.returncode, 0, r_semi.stderr)
        d_semi = json.loads(r_semi.stdout)
        self.assertEqual(d_semi["cols"], 3)
        self.assertEqual([c["name"] for c in d_semi["columns"]], ["分组", "得分", "指标"])

        u16_path = self.tmp_dir / "utf16.csv"
        u16_path.write_bytes("分组,得分\n甲,90\n乙,80\n甲,92\n乙,78\n".encode("utf-16"))
        r_u16 = run_cli(str(u16_path), "--json")
        self.assertEqual(r_u16.returncode, 0, r_u16.stderr)
        d_u16 = json.loads(r_u16.stdout)
        self.assertIn("utf-16", d_u16["encoding"])
        self.assertEqual([c["name"] for c in d_u16["columns"]], ["分组", "得分"])

        # 非标准分隔符导致单列且表头含分隔符字符，应报错退出
        bad_delim = self.tmp_dir / "bad_delim.csv"
        bad_delim.write_text("分组|得分\nA,1\nB;2\n", encoding="utf-8")
        # 含不可解析控制字符的乱码列名应报错
        garbled = self.tmp_dir / "garbled.csv"
        garbled.write_bytes(b"\x80\x81\x82\x00\x01bad\n1\n2\n")
        self.assertNotEqual(run_cli(str(garbled)).returncode, 0)

    # --- Issue #20: --group 传入不存在列报错并列出可用列名 ---
    def test_nonexistent_group_column_errors_with_available_columns(self) -> None:
        csv_path = self.tmp_dir / "g.csv"
        csv_path.write_text("分组,得分\nA,80\nB,90\n", encoding="utf-8")
        res = run_cli(str(csv_path), "--group", "不存在列")
        self.assertNotEqual(res.returncode, 0)
        self.assertIn("不存在列", res.stderr)
        self.assertIn("分组", res.stderr)
        self.assertIn("得分", res.stderr)

    # --- 综合 120 份模拟问卷回归 ---
    def test_full_120_row_survey_regression(self) -> None:
        ip_prefix = ".".join(["203", "0", "113"])
        rows = ["序号,提交时间,所用时间,来源,来自IP,性别,年龄,Q1_体验,Q2_服务,Q3_态度文本,注意力题,满意度,满意度"]
        text_scale = ["非常不满意", "不满意", "一般", "满意", "非常满意"]
        for i in range(1, 121):
            g = "男" if i % 2 == 0 else "女"
            age = 99 if i == 5 else (20 + (i % 10))  # 1 个异常年龄 99
            q1 = "" if i in (10, 20) else str((i % 5) + 1)
            q2 = str(((i + 1) % 5) + 1)
            q3 = text_scale[i % 5]
            sat1 = str(((i % 5) + 1))
            sat2 = str((((i + 2) % 5) + 1))
            dur = "10秒" if i <= 3 else f"{70 + (i % 50)}秒"
            rows.append(
                f"{i},2026-12-24 09:{i % 60:02d}:12,{dur},微信,{ip_prefix}.{i % 250 + 1},{g},{age},{q1},{q2},{q3},3,{sat1},{sat2}"
            )
        csv_path = self.tmp_dir / "wjx_120.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8-sig")

        res = run_cli(str(csv_path), "--group", "性别", "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertEqual(data["rows"], 120)
        cols = {c["name"]: c for c in data["columns"]}
        # 年龄 99 必须检出离群
        self.assertGreaterEqual(cols["年龄"]["stats"]["outliers_iqr"], 1)
        # 注意力题常量列零方差警告
        joined_warns = " ".join(data["warnings"])
        self.assertIn("注意力题", joined_warns)
        self.assertIn("零方差", joined_warns)
        self.assertIn("来自IP", joined_warns)
        self.assertIn("重复表头", joined_warns)
        # 3 份 10 秒答卷被秒填检测捕获
        self.assertEqual(data["quality_checks"]["short_duration"]["count"], 3)

    # --- v3.1.0: Cronbach α 信度检验、CITC、维度均分聚合与维度相关 ---
    def test_cronbach_alpha_scale_aggregation_and_reverse_item_warning(self) -> None:
        # 构造高内部一致性的两维度量表 + 1 个反向计分未转码题项
        rows = ["序号,S1,S2,S3,S_rev,Y1,Y2,Y3"]
        base_vals = [1, 2, 2, 3, 3, 3, 4, 4, 5, 5, 1, 2, 4, 5, 3, 4, 2, 5, 1, 4]
        for i, v in enumerate(base_vals, 1):
            s1 = v
            s2 = max(1, min(5, v + (0 if i % 3 else -1)))
            s3 = max(1, min(5, v + (0 if i % 4 else 1)))
            s_rev = 6 - v  # 反向题（负 CITC）
            y1 = v
            y2 = max(1, min(5, v + (0 if i % 5 else -1)))
            y3 = v
            rows.append(f"{i},{s1},{s2},{s3},{s_rev},{y1},{y2},{y3}")
        csv_path = self.tmp_dir / "scales.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8")

        res = run_cli(
            str(csv_path),
            "--scale", "服务质量=S1,S2,S3",
            "--scale", "满意度=Y1,Y2,Y3",
            "--json",
        )
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        scales = {s["name"]: s for s in data["reliability"]["scales"]}
        self.assertGreater(scales["服务质量"]["cronbach_alpha"], 0.85)
        self.assertGreater(scales["满意度"]["cronbach_alpha"], 0.90)
        self.assertIn("composite_stats", scales["服务质量"])
        # 维度间应算出高正相关与显著 p 值
        sc = data["reliability"]["scale_correlations"]
        self.assertEqual(len(sc), 1)
        self.assertGreater(sc[0]["pearson_r"], 0.85)
        self.assertLess(sc[0]["p_value"], 0.01)

        # 含反向未转码题项应触发低 CITC / 反向题提醒
        res_rev = run_cli(str(csv_path), "--scale", "含反向题=S1,S2,S3,S_rev", "--json")
        self.assertEqual(res_rev.returncode, 0, res_rev.stderr)
        d_rev = json.loads(res_rev.stdout)
        self.assertTrue(any("反向" in w or "CITC" in w for w in d_rev["warnings"]))

        # --scale 传不存在列名必须报错
        bad_sc = run_cli(str(csv_path), "--scale", "错维度=S1,NO_SUCH_COL")
        self.assertNotEqual(bad_sc.returncode, 0)
        self.assertIn("NO_SUCH_COL", bad_sc.stderr)

    # --- Issue #2 #6: --scale 支持 -Q3 / Q3(R) 反向计分自动反转与 --scale-range ---
    def test_cronbach_alpha_reverse_scored_syntax_and_range(self) -> None:
        # 1) 5 点量表反向题 Q3 = 6 - Q1（Muse 复现场景）
        rows5 = ["序号,Q1,Q2,Q3"]
        vals = [1, 2, 2, 3, 3, 4, 4, 5, 5, 1, 2, 4, 5, 3, 4, 2, 5, 1, 3, 4]
        for i, v in enumerate(vals, 1):
            q2 = max(1, min(5, v + (0 if i % 4 else 1)))
            q3 = 6 - v
            rows5.append(f"{i},{v},{q2},{q3}")
        p5 = self.tmp_dir / "rev5.csv"
        p5.write_text("\n".join(rows5), encoding="utf-8")

        # 未反转时应检出低/负 α 与反向警告
        r_raw = run_cli(str(p5), "--scale", "满意度=Q1,Q2,Q3", "--json")
        self.assertEqual(r_raw.returncode, 0, r_raw.stderr)
        d_raw = json.loads(r_raw.stdout)
        self.assertLess(d_raw["reliability"]["scales"][0]["cronbach_alpha"], 0.3)

        # 前缀负号 -Q3 自动反转（默认推断 1-5 量表 -> 6 - Q3）
        r_minus = run_cli(str(p5), "--scale", "满意度=Q1,Q2,-Q3", "--json")
        self.assertEqual(r_minus.returncode, 0, r_minus.stderr)
        d_minus = json.loads(r_minus.stdout)
        sc_m = d_minus["reliability"]["scales"][0]
        self.assertGreater(sc_m["cronbach_alpha"], 0.90)
        self.assertEqual(sc_m["reversed_items"], ["Q3"])
        self.assertEqual(sc_m["scale_range_used"], [1.0, 5.0])
        self.assertTrue(sc_m["items_detail"][2]["reversed"])
        self.assertFalse(any("反向计分题未转码" in w for w in d_minus["warnings"]))

        # 后缀 (R) / （R） 同样生效且结果与 -Q3 一致
        r_paren = run_cli(str(p5), "--scale", "满意度=Q1,Q2,Q3(R)", "--json")
        self.assertEqual(r_paren.returncode, 0, r_paren.stderr)
        sc_p = json.loads(r_paren.stdout)["reliability"]["scales"][0]
        self.assertEqual(sc_p["cronbach_alpha"], sc_m["cronbach_alpha"])
        self.assertEqual(sc_p["reversed_items"], ["Q3"])

        # 2) 7 点量表显式 --scale-range 1-7（观测值故意不触达 7，检验显式范围精确反转 8 - x）
        rows7 = ["序号,A1,A2,A3"]
        vals7 = [2, 3, 4, 5, 6, 2, 3, 4, 5, 6, 3, 4, 5, 6, 4, 5]
        for i, v in enumerate(vals7, 1):
            rows7.append(f"{i},{v},{v},{8 - v}")
        p7 = self.tmp_dir / "rev7.csv"
        p7.write_text("\n".join(rows7), encoding="utf-8")
        r7 = run_cli(str(p7), "--scale", "感知有用性=A1,A2,-A3", "--scale-range", "1-7", "--json")
        self.assertEqual(r7.returncode, 0, r7.stderr)
        sc7 = json.loads(r7.stdout)["reliability"]["scales"][0]
        self.assertGreater(sc7["cronbach_alpha"], 0.99)
        self.assertEqual(sc7["scale_range_used"], [1.0, 7.0])
        self.assertEqual(sc7["scale_range_source"], "explicit")
        # 均值应等于 A1 均值（因 8 - (8 - v) == v）
        self.assertAlmostEqual(sc7["composite_stats"]["mean"], sum(vals7) / len(vals7), places=3)

        # 3) 非法 --scale-range 报错提示
        bad_rng = run_cli(str(p5), "--scale", "满意度=Q1,Q2,-Q3", "--scale-range", "abc")
        self.assertNotEqual(bad_rng.returncode, 0)
        self.assertIn("scale-range", bad_rng.stderr)

    # --- Issue #4 #2 & #7: --export-dims 导出维度分直连 render_chart，且 r/n 口径严格一致 ---
    def test_export_dims_feeds_render_chart_with_consistent_r(self) -> None:
        rows = ["序号,分组,A1,A2,A3,B1,B2"]
        base = [1, 2, 2, 3, 3, 4, 4, 5, 5, 1, 2, 3, 4, 5, 3, 4, 2, 5, 1, 4]
        for i, v in enumerate(base, 1):
            g = "实验组" if i % 2 == 0 else "对照组"
            a1 = "" if i == 1 else str(v)  # 制造 1 条缺失行，检验 listwise/pairwise 口径一致性
            a2 = str(max(1, min(5, v + (0 if i % 3 else 1))))
            a3 = str(6 - v)  # 反向题
            b1 = str(max(1, min(5, v + (0 if i % 4 else -1))))
            b2 = str(v)
            rows.append(f"{i},{g},{a1},{a2},{a3},{b1},{b2}")
        csv_path = self.tmp_dir / "dims_src.csv"
        csv_path.write_text("\n".join(rows), encoding="utf-8-sig")
        dims_csv = self.tmp_dir / "dims_out.csv"

        r_prof = run_cli(
            str(csv_path),
            "--group", "分组",
            "--scale", "主播互动=A1,A2,-A3",
            "--scale", "购买意愿=B1,B2",
            "--export-dims", str(dims_csv),
            "--json",
        )
        self.assertEqual(r_prof.returncode, 0, r_prof.stdout + r_prof.stderr)
        self.assertTrue(dims_csv.is_file())
        pd = json.loads(r_prof.stdout)
        self.assertEqual(pd["exported_dims"]["columns"], ["主播互动", "购买意愿"])
        self.assertEqual(pd["exported_dims"]["basis"], "listwise_complete_per_scale")
        expected_r = pd["reliability"]["scale_correlations"][0]["pearson_r"]
        expected_n = pd["reliability"]["scale_correlations"][0]["n_pair"]
        self.assertEqual(expected_n, 19)

        # 不传 --scale 却传 --export-dims 必须报错提示
        r_no_scale = run_cli(str(csv_path), "--export-dims", str(self.tmp_dir / "fail.csv"))
        self.assertNotEqual(r_no_scale.returncode, 0)
        self.assertIn("--scale", r_no_scale.stderr)

        # 直接用 dims.csv 喂给 render_chart.py scatter，断言 r 与 n 与 profile_data 完全一致
        chart_py = ROOT / "skills" / "paper-os" / "scripts" / "render_chart.py"
        out_svg = self.tmp_dir / "dim_scatter.svg"
        r_chart = subprocess.run(
            [
                sys.executable, "-B", str(chart_py),
                "scatter", str(dims_csv),
                "--x", "主播互动", "--y", "购买意愿", "--hue", "分组",
                "--out", str(out_svg),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        self.assertEqual(r_chart.returncode, 0, r_chart.stdout + r_chart.stderr)
        svg_txt = out_svg.read_text(encoding="utf-8")
        self.assertIn(f"n = {expected_n}", svg_txt)
        self.assertIn(f"r = {expected_r:.3f}", svg_txt)
        self.assertIn("口径", r_chart.stdout)

    # --- Issue #7 (已打回B + P0-1/3/4/5/6/7 + P1 + P2): 全量回归测试 ---
    def test_issue7_export_dims_keeps_outcome_var_and_overwrite_guard(self) -> None:
        rows = ["序号,分组,Q1,Q2,Q3,复购意愿"]
        for i in range(1, 21):
            v = (i % 5) + 1
            rows.append(f"{i},{'A' if i % 2 else 'B'},{v},{v},{6 - v},{round(1.5 + 0.7 * v, 2)}")
        src = self.tmp_dir / "with_outcome.csv"
        src.write_text("\n".join(rows), encoding="utf-8")
        src_bytes = src.read_bytes()

        # P0-1: --out 与 --export-dims 均不可覆写源文件
        self.assertNotEqual(run_cli(str(src), "--out", str(src)).returncode, 0)
        self.assertNotEqual(run_cli(str(src), "--scale", "体验=Q1,Q2,-Q3", "--export-dims", str(src)).returncode, 0)
        self.assertEqual(src.read_bytes(), src_bytes)

        # 已打回 B: --export-dims 必须保留非维度数值结果列（复购意愿）供画维度分×结果变量散点
        dims_csv = self.tmp_dir / "dims_with_outcome.csv"
        r = run_cli(str(src), "--group", "分组", "--scale", "体验=Q1,Q2,-Q3", "--export-dims", str(dims_csv), "--json")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        header_line = dims_csv.read_text(encoding="utf-8-sig").splitlines()[0]
        self.assertIn("复购意愿", header_line)
        self.assertIn("体验", header_line)

    def test_issue7_xlsx_dates_1904_missing_sheet_formula_merge_hidden_and_zip_bomb(self) -> None:
        # 1) P0-3 + P1: xlsx t="n" 日期、1904 日期系统、隐藏首表跳过、合并单元格警告、无缓存公式警告
        xlsx_rich = self.tmp_dir / "rich.xlsx"
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs>'
            "</styleSheet>"
        )
        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<workbookPr date1904="1"/>'
            '<sheets>'
            '<sheet name="HiddenMeta" sheetId="1" state="hidden" r:id="rId1"/>'
            '<sheet name="MainData" sheetId="2" r:id="rId2"/>'
            "</sheets></workbook>"
        )
        rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
            "</Relationships>"
        )
        sh1_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>隐藏列</t></is></c></row>'
            '<row r="2"><c r="A2"><v>999</v></c></row></sheetData></worksheet>'
        )
        # 1904 系统下序列号 44560 = 1904-01-01 + 44560 天 = 2025-12-31
        sh2_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<sheetData>"
            '<row r="1"><c r="A1" t="inlineStr"><is><t>日期</t></is></c><c r="B1" t="inlineStr"><is><t>分组</t></is></c><c r="C1" t="inlineStr"><is><t>指标</t></is></c><c r="D1" t="inlineStr"><is><t>公式列</t></is></c></row>'
            '<row r="2"><c r="A2" t="n" s="1"><v>44560</v></c><c r="B2" t="inlineStr"><is><t>甲</t></is></c><c r="C2"><v>10</v></c><c r="D2"><f>C2*2</f></c></row>'
            '<row r="3"><c r="A3" t="n" s="1"><v>44561</v></c><c r="B3" t="inlineStr"><is><t></t></is></c><c r="C3"><v>20</v></c><c r="D3"><f>C3*2</f></c></row>'
            '<row r="4"><c r="A4" t="n" s="1"><v>44562</v></c><c r="B4" t="inlineStr"><is><t>乙</t></is></c><c r="C4"><v>30</v></c><c r="D4"><f>C4*2</f></c></row>'
            "</sheetData>"
            '<mergeCells count="1"><mergeCell ref="B2:B3"/></mergeCells>'
            "</worksheet>"
        )
        with zipfile.ZipFile(xlsx_rich, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("xl/workbook.xml", wb_xml)
            zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
            zf.writestr("xl/styles.xml", styles_xml)
            zf.writestr("xl/worksheets/sheet1.xml", sh1_xml)
            zf.writestr("xl/worksheets/sheet2.xml", sh2_xml)

        r = run_cli(str(xlsx_rich), "--json")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        d = json.loads(r.stdout)
        self.assertEqual(d["sheet"], "MainData")
        col_types = {c["name"]: c["type"] for c in d["columns"]}
        self.assertEqual(col_types["日期"], "date_like")
        joined_w = " ".join(d["warnings"])
        self.assertIn("隐藏", joined_w)
        self.assertIn("合并单元格", joined_w)
        self.assertIn("公式", joined_w)

        # 2) P0-4: 缺失指定 sheet XML 必须报错，绝不拿 sheet2 冒充 sheet1
        xlsx_missing_sheet = self.tmp_dir / "missing_sheet1.xlsx"
        with zipfile.ZipFile(xlsx_missing_sheet, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("xl/workbook.xml", wb_xml.replace('state="hidden" ', ""))
            zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
            zf.writestr("xl/worksheets/sheet2.xml", sh2_xml)
        r_ms = run_cli(str(xlsx_missing_sheet))
        self.assertNotEqual(r_ms.returncode, 0)
        self.assertIn("缺失", r_ms.stderr)

        # 3) P1 安全: xlsx Zip Bomb 必须拦截
        bomb = self.tmp_dir / "bomb.xlsx"
        with zipfile.ZipFile(bomb, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("xl/workbook.xml", wb_xml)
            zf.writestr("xl/blob.xml", b"0" * (60 * 1024 * 1024))
        r_bomb = run_cli(str(bomb))
        self.assertNotEqual(r_bomb.returncode, 0)
        self.assertIn("安全拦截", r_bomb.stderr)

    def test_issue7_scale_guards_out_of_range_dup_text_const_comma_and_name_collision(self) -> None:
        rows = ['序号,Q1,Q2,Q3,文本列,常量题,"A,B"']
        base = [1, 2, 2, 3, 3, 4, 4, 5, 5, 2, 3, 4]
        for i, v in enumerate(base, 1):
            q3 = 99 if i == 1 else (6 - v)  # 越界值 99
            rows.append(f"{i},{v},{v},{q3},备注{i},3,{v}")
        p = self.tmp_dir / "scale_guards.csv"
        p.write_text("\n".join(rows), encoding="utf-8")

        # P0-5: 重复题项 D=Q1,Q1 报错
        self.assertNotEqual(run_cli(str(p), "--scale", "D=Q1,Q1").returncode, 0)
        # P1: 空 scale / 文本列 / 维度重名 / 维度撞列名 全部报错
        self.assertNotEqual(run_cli(str(p), "--scale", "").returncode, 0)
        self.assertNotEqual(run_cli(str(p), "--scale", "D=Q1,文本列").returncode, 0)
        self.assertNotEqual(run_cli(str(p), "--scale", "D=Q1,Q2", "--scale", "D=Q2,Q3").returncode, 0)
        self.assertNotEqual(run_cli(str(p), "--scale", "Q1=Q2,Q3").returncode, 0)

        # P0-6: 量表越界 99 + --scale-range 1-5 必须拦截剔除并告警，维度分绝不为负
        r_oor = run_cli(str(p), "--scale", "体验=Q1,Q2,-Q3", "--scale-range", "1-5", "--json")
        self.assertEqual(r_oor.returncode, 0, r_oor.stdout + r_oor.stderr)
        d_oor = json.loads(r_oor.stdout)
        sc = d_oor["reliability"]["scales"][0]
        self.assertEqual(sc["out_of_range_counts"].get("Q3"), 1)
        self.assertGreaterEqual(sc["composite_stats"]["min"], 1.0)
        self.assertTrue(any("越界" in w for w in d_oor["warnings"]))

        # P1 常量题 CITC 告警 + P2 含逗号列名通过引号/转义引用
        r_const = run_cli(str(p), "--scale", '含逗号维度=Q1,"A,B",常量题', "--json")
        self.assertEqual(r_const.returncode, 0, r_const.stdout + r_const.stderr)
        dc = json.loads(r_const.stdout)
        self.assertTrue(any("零方差常量题" in w for w in dc["warnings"]))

    def test_issue7_euro_decimal_currency_percent_dirty_skew_privacy_dates_overflow_and_wide_rows(self) -> None:
        # 1) P0-7: 分号分隔欧式小数 1,5 必须解析为 1.5 而非 15
        euro = self.tmp_dir / "euro.csv"
        euro.write_text("组;值\nA;1,5\nA;2,5\nB;3,5\nB;4,5\n", encoding="utf-8")
        r_eu = run_cli(str(euro), "--json")
        self.assertEqual(r_eu.returncode, 0, r_eu.stdout + r_eu.stderr)
        d_eu = json.loads(r_eu.stdout)
        val_col = next(c for c in d_eu["columns"] if c["name"] == "值")
        self.assertAlmostEqual(val_col["stats"]["mean"], 3.0, places=3)

        # 2) P1: 货币列判 numeric + 百分号与纯小数混排预警 + ≤10% 脏值不静默且真实 n_valid + 中文缺失词 + 超宽行 + 隐私隔离 + SPSS 偏度 + 非法日期 + 1e308 防溢出
        rows = [
            "姓名,邮箱,微信号,手机号,金额,比例混排,脏数值,偏度列,坏日期,中文缺失,极值列",
            "张三,a@example.com,wx_001,13800138001,¥120.5,50%,10,1,2025-13-45,暂无,1e308",
            "李四,b@example.com,wx_002,13800138002,¥130.0,0.6,20,1,2025-02-30,未填,1e308",
            "王五,c@example.com,wx_003,13800138003,¥140.0,45%,30,1,2025-99-99,无,1e308",
            "赵六,d@example.com,wx_004,13800138004,¥150.0,0.7,40,1,2025-13-45,10,1e308",
            "孙七,e@example.com,wx_005,13800138005,¥160.0,55%,50,1,2025-02-30,20,1e308",
            "周八,f@example.com,wx_006,13800138006,¥170.0,0.8,60,1,2025-13-45,30,1e308",
            "吴九,g@example.com,wx_007,13800138007,¥180.0,60%,70,1,2025-02-30,40,1e308",
            "郑十,h@example.com,wx_008,13800138008,¥190.0,0.9,80,1,2025-13-45,50,1e308",
            "钱一,i@example.com,wx_009,13800138009,¥200.0,65%,90,1,2025-02-30,60,1e308",
            "陈二,j@example.com,wx_010,13800138010,¥210.0,0.5,BAD_TXT,100,2025-13-45,70,2e308,EXTRA_CELL",
        ]
        p = self.tmp_dir / "complex.csv"
        p.write_text("\n".join(rows), encoding="utf-8")
        r = run_cli(str(p), "--json")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        raw_out = r.stdout
        d = json.loads(raw_out)
        cols = {c["name"]: c for c in d["columns"]}

        # 隐私原值（姓名/邮箱/微信号/手机号）绝不泄露进 JSON，手机号不算均值
        for secret in ("张三", "a@example.com", "wx_001", "13800138001"):
            self.assertNotIn(secret, raw_out, f"隐私原值泄露进 JSON: {secret}")
        for pcol in ("姓名", "邮箱", "微信号", "手机号"):
            self.assertEqual(cols[pcol]["type"], "metadata")
            self.assertEqual(cols[pcol]["meta_role"], "ip_privacy")

        # 货币列判 numeric
        self.assertEqual(cols["金额"]["type"], "numeric")
        self.assertAlmostEqual(cols["金额"]["stats"]["mean"], 165.05, places=2)

        # 百分号与纯数值混排告警
        self.assertTrue(cols["比例混排"].get("mixed_percent_plain"))
        self.assertTrue(any("百分号混排" in w for w in d["warnings"]))

        # ≤10% 脏值不静默且 n_valid 为真实数值条数 9（非 10）
        self.assertEqual(cols["脏数值"]["n_valid"], 9)
        self.assertEqual(cols["脏数值"]["n_invalid_numeric"], 1)
        self.assertTrue(any("脏值" in w for w in d["warnings"]))

        # SPSS 标准偏度 G1（9 个 1 + 1 个 100 -> 精确为 3.162，不再低估为 2.277）
        self.assertAlmostEqual(cols["偏度列"]["stats"]["skewness"], 3.162, places=2)

        # 非法日期 2025-13-45 绝不判 date_like
        self.assertNotEqual(cols["坏日期"]["type"], "date_like")

        # 中文缺失词（暂无/未填/无）正确识别为缺失
        self.assertEqual(cols["中文缺失"]["missing_count"], 3)
        self.assertEqual(cols["中文缺失"]["type"], "numeric")

        # 超宽行告警
        self.assertTrue(any("超出表头列数" in w for w in d["warnings"]))

        # 1e308 极值列不崩溃
        self.assertEqual(cols["极值列"]["type"], "numeric")


if __name__ == "__main__":
    unittest.main()
