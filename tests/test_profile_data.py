#!/usr/bin/env python3
"""
paper-zero-to-one 脚本 profile_data.py 单元测试（纯标准库）。
覆盖：UTF-8-BOM 与 GB18030 中文 CSV 读取、描述统计/异常值/相关性、小样本拦截、高分类数告警与 --out 落盘。
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PROFILE_PY = ROOT / "skills" / "paper-zero-to-one" / "scripts" / "profile_data.py"


def run_cli(*args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-B", str(PROFILE_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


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
        # 耗时与满意度负相关
        self.assertTrue(any(c["pearson_r"] < -0.7 for c in data["correlations"]))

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


if __name__ == "__main__":
    unittest.main()
