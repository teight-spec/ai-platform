import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

KIT = Path(__file__).resolve().parents[1] / "kit"
sys.path.insert(0, str(KIT))
import weekly


def dump(path, value):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=1), encoding="utf-8")


def write_csv(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        csv.writer(f).writerows(rows)


def fixture(root):
    def metric(name, how="求和", col="件数", **opts):
        return {"名称": name, "数据源": "仓库", "计算": how, "列": col, "小数": 0, "单位": "件", "出图": False, **opts}
    raw = root / "01_原始数据"
    head = ["日期", "分组", "件数", "员工", "不合格列", "部分缺失"]
    write_csv(raw / "仓库.csv", [head, ["2026-09-07", "A", 40, "u1", "", 1],
              ["2026-09-08", "B", 40, "u2", "", 1], ["2026-09-14", "A", 100, "u2", "", 2],
              ["2026-09-15", "B", 10, "u2", "", ""], ["2026-09-16", "B", 30, "u3", "", "坏值"],
              ["2026-09-17", "C", 5, "u2", "", 3]])
    write_csv(raw / "财务.csv", [head, ["2026-09-07", "A", 7, "u4", "", 1]])
    write_csv(root / weekly.HISTORY_REL, [["周次", "指标", "值", "单位", "生成时间"],
              ["2026-W38", "开票", 888, "元", "old"], ["2026-W36", "开票", 71, "元", "old"]])
    cfg = {"标题": "合成周报", "部门": "测试部", "趋势周数": 3, "关注指标": ["出库", "开票"],
           "数据源": {x: {"文件": f"01_原始数据/{x}.csv", "日期列": "日期"} for x in ("仓库","财务")},
           "指标": [metric("出库", 出图=True), metric("均值", "平均", 小数=1), metric("人数", "去重计数", "员工", 单位="人"),
                  metric("开票", 数据源="财务", 单位="元", 目标=20), metric("空列", col="不合格列"),
                  metric("部分", col="部分缺失"), metric("无匹配", 筛选={"分组":"X"}),
                  metric("新组", 筛选={"分组":"C"}), {"名称":"四倍","公式":"二倍 * 2","出图":False},
                  {"名称":"二倍","公式":"出库 * 2","出图":False}],
           "分组对比":[{"名称":n, "指标":n, "分组列":"分组","前N":1} for n in ("均值","人数","开票")]}
    dump(root / weekly.CONFIG_REL, cfg)
    return cfg


class Computation(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.cfg = fixture(self.root)

    def facts(self):
        return weekly.compute(weekly.load_config(self.root), self.root, "2026-W38")

    def test_missing_vs_zero_vs_real(self):
        facts = self.facts()
        ms = {m["名称"]:m for m in facts["指标"]}
        self.assertIsNone(ms["开票"]["本周"])
        self.assertEqual(ms["开票"]["趋势"]["值"], [71,7,None])
        self.assertEqual(ms["开票"]["判定"], "不可比较")
        self.assertIsNone(ms["开票"]["达标"])
        self.assertIsNone(ms["空列"]["本周"])
        self.assertEqual(ms["无匹配"]["本周"], 0)
        self.assertEqual(ms["无匹配"]["判定"], "持平")
        self.assertEqual(ms["新组"]["判定"], "好转")
        self.assertIsNone(ms["新组"]["变化率"])
        self.assertEqual(ms["部分"]["本周"], 5)
        self.assertTrue(any("部分" in issue and "2" in issue for issue in facts["数据质量"]))
        self.assertEqual(ms["出库"]["本周"], 145)
        self.assertEqual(ms["出库"]["上周"], 80)

    def test_nonadditive_topn(self):
        groups = {g["名称"]:g for g in self.facts()["分组"]}
        self.assertEqual(groups["均值"]["其他"]["本周"], 15)
        self.assertEqual(groups["人数"]["其他"]["本周"], 1)
        self.assertIsNone(groups["开票"]["明细"][0]["本周"])
        self.assertIsNone(groups["开票"]["明细"][0]["变化"])

    def test_formulas_order_and_cycle(self):
        ms = self.facts()["指标"]
        self.assertEqual([m["名称"] for m in ms[-2:]], ["四倍","二倍"])
        self.assertEqual(ms[-2]["本周"], 580)
        self.cfg["指标"][-1]["公式"] = "四倍"
        dump(self.root / weekly.CONFIG_REL, self.cfg)
        with self.assertRaisesRegex(weekly.ConfigError, "循环"):
            weekly.load_config(self.root)

    def test_missing_entire_source_is_not_a_measured_zero(self):
        (self.root / self.cfg["数据源"]["财务"]["文件"]).unlink()
        facts = self.facts()
        ms = {m["名称"]:m for m in facts["指标"]}
        self.assertIsNone(ms["开票"]["本周"])
        self.assertEqual(ms["出库"]["本周"], 145)
        self.assertTrue(any(x["日期范围"] == "无源文件" for x in facts["数据来源"]))
        with self.assertRaisesRegex(weekly.ConfigError, "找不到文件"):
            weekly.load_sources(weekly.load_config(self.root), self.root)

    def test_invalid_dates_explains_no_report(self):
        for src in self.cfg["数据源"].values():
            write_csv(self.root / src["文件"], [["日期","分组","件数"],["坏日期","A",3]])
        with self.assertRaisesRegex(weekly.ConfigError, "有效日期"):
            self.facts()

    def test_filter_ignores_nan_phantom_and_draft_reads_gbk(self):
        import pandas as pd
        df = pd.DataFrame({"分组": ["A", None, "nan"], "件数": [1, 2, 3]})
        self.assertEqual(len(weekly.apply_filter(df, {"分组": {"包含": "nan"}}, "test")), 1)
        self.assertEqual(len(weekly.apply_filter(df, {"分组": {"不等于": " A "}}, "test")), 2)
        gbk_csv = self.root / "01_原始数据/gbk_样本.csv"
        gbk_csv.write_text("日期,部门,金额\n2026-09-14,资材,100\n2026-09-15,财务,200\n", encoding="gbk")
        r = subprocess.run([sys.executable, "-B", str(KIT / "weekly.py"), "draft",
                            "--dept-dir", str(self.root), "--file", "01_原始数据/gbk_样本.csv"],
                           capture_output=True, text=True, timeout=60)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("日期列：日期", r.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
