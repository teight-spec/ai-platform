"""Full operational path for late/source corrections using synthetic data only."""
import json
import os
from pathlib import Path
from types import SimpleNamespace
import shutil
import tempfile
import unittest
from unittest.mock import patch

from test_weekly_evidence import fixture, dump
from test_weekly_handoff import invoke
import weekly
import weekly_state as state


class SnapshotCases(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        cfg = fixture(self.root)
        cfg["分组对比"] = []
        for m in cfg["指标"]:
            m["出图"] = False
        dump(self.root / weekly.CONFIG_REL, cfg)
        self.week = "2026-W38"
        self.work = self.root / "03_周报" / self.week
        self.warehouse = self.root / cfg["数据源"]["仓库"]["文件"]

    def revise_warehouse(self):
        before = self.warehouse.stat()
        body = self.warehouse.read_bytes()
        self.assertEqual(body.count(b",100,"), 1)
        self.warehouse.write_bytes(body.replace(b",100,", b",105,"))
        os.utime(self.warehouse, ns=(before.st_atime_ns, before.st_mtime_ns))

    def preview(self):
        return json.loads(invoke(self.root, "review", "--json", "--require-bound"))

    def test_uses_captured_bytes_not_later_live_edits(self):
        cfg = weekly.load_config(self.root)
        hist = weekly.live_history(cfg, self.root, self.week)
        with state.captured(cfg, self.root, hist, weekly.find_files) as snap:
            self.revise_warehouse()
            facts = weekly.compute(cfg, self.root, self.week, snapshot=snap, history=hist)
            self.assertEqual(facts["指标"][0]["本周"], 145)
            just_now = state.Inventory(cfg, self.root, hist, weekly.find_files).manifest
            changed, files = state.compare(snap.manifest, just_now)
            self.assertEqual(changed, [])
            self.assertEqual([(f["动作"], f["数据源"]) for f in files], [("改版", "仓库")])
            clone = snap.groups["仓库"][0]["副本"]
        self.assertFalse(clone.exists())

    def test_reconcile_no_writes_handles_missing_and_recovers(self):
        cfg = weekly.load_config(self.root)
        finance = self.root / cfg["数据源"]["财务"]["文件"]
        before_mtime = self.warehouse.stat().st_mtime_ns
        history = self.root / weekly.HISTORY_REL
        prior = history.read_bytes()
        invoke(self.root, "prepare")
        facts = (self.work / "facts.json").read_bytes()
        self.assertEqual(history.read_bytes(), prior)
        self.revise_warehouse()
        self.assertEqual(self.warehouse.stat().st_mtime_ns, before_mtime)
        finance.unlink()
        rec = json.loads(invoke(self.root, "reconcile", "--json"))
        self.assertEqual(rec["状态"], "有差异")
        self.assertEqual({(x["动作"], x["数据源"]) for x in rec["源文件差异"]}, {("移除", "财务"), ("改版", "仓库")})
        volume = next(x for x in rec["指标差异"] if x["指标"] == "出库")
        self.assertEqual((volume["原本周"], volume["新本周"]), ("145件", "150件"))
        self.assertEqual((self.work / "facts.json").read_bytes(), facts)
        self.assertEqual(history.read_bytes(), prior)
        self.warehouse.unlink()
        rec = json.loads(invoke(self.root,"reconcile","--json"))
        self.assertTrue(rec["试算限制"])
        self.assertEqual(rec["指标差异"], [])
        self.assertEqual(len(rec["源文件差异"]), 2)
        self.assertEqual((self.work / "facts.json").read_bytes(), facts)

    def test_source_receipt_stays_stable_after_touch_and_preview(self):
        invoke(self.root, "prepare")
        one = self.preview()["预审编号"]
        before = self.warehouse.stat()
        os.utime(self.warehouse, ns=(before.st_atime_ns, before.st_mtime_ns - 10_000_000_000))
        rec = json.loads(invoke(self.root,"reconcile","--json"))
        self.assertEqual(rec["状态"], "一致")
        invoke(self.root, "prepare")
        two = self.preview()["预审编号"]
        self.assertEqual(one, two)
        hist = (self.root / weekly.HISTORY_REL).read_bytes()
        invoke(self.root, "render", "--no-pdf", "--expect-review", two)
        self.assertFalse((self.work / state.PUBLISHED).exists())
        self.assertEqual((self.root / weekly.HISTORY_REL).read_bytes(), hist)

    def test_edit_to_workbook_does_not_leak_into_report(self):
        invoke(self.root,"prepare")
        ref = self.preview()["预审编号"]
        target = next(self.work.glob("*.xlsx"))
        with target.open("ab") as f:
            f.write(b"unsaved working copy")
        result = invoke(self.root,"render","--expect-review",ref,result=2)
        self.assertIn("与事实快照不一致",result)
        self.assertFalse(any((self.work / state.PUBLISHED).glob(ref)))

    def test_same_scope_rejects_unsupported_file_location(self):
        # Ordinary configuration mistake: a file was configured in the neighboring department.
        with tempfile.TemporaryDirectory() as neighboring:
            table = Path(neighboring)/"登记.xlsx"
            cfg = weekly.load_config(self.root)
            cfg["数据源"]["财务"]["文件"] = str(table)
            dump(self.root / weekly.CONFIG_REL, cfg)
            msg = invoke(self.root, "prepare", result=2)
            self.assertIn("数据源文件范围须在所选部门内", msg)

    def test_config_and_history_corrections_visible_without_live_mutation(self):
        invoke(self.root, "prepare")
        chosen = self.root / weekly.CONFIG_REL
        cfg = json.loads(chosen.read_text(encoding="utf-8"))
        cfg["指标"][0]["小数"] = 1
        dump(chosen, cfg)
        history = self.root / weekly.HISTORY_REL
        history.write_bytes(history.read_bytes().replace(b"71,", b"72,"))
        rec = json.loads(invoke(self.root,"reconcile","--json"))
        self.assertEqual(set(rec["其他差异"]), {"周报配置不同", "有关期间的历史台账不同"})
        self.assertEqual(rec["源文件差异"], [])
        self.assertIn("小数", next(x for x in rec["指标差异"] if x["指标"] == "出库")["变动字段"])

    def test_multiple_sources_paginate_below_footer(self):
        from pptx import Presentation
        from pptx.util import Inches
        invoke(self.root,"prepare")
        facts = json.loads((self.work / "facts.json").read_text())
        row = facts["数据来源"][0]
        facts["数据来源"] = [{**row, "文件":f"账本{i:02}.csv"} for i in range(20)]
        path = weekly.render_deck(facts, ["测试"], {}, [], self.work)
        deck = Presentation(path)
        tables = [shape for slide in deck.slides for shape in slide.shapes if shape.has_table]
        source = [shape for shape in tables if shape.table.cell(0, 0).text == "数据源"]
        self.assertEqual(len(source), 3)
        self.assertEqual(sum(len(shape.table.rows) - 1 for shape in source), 20)
        self.assertTrue(any("账本19.csv" in cell.text for cell in source[-1].table.iter_cells()))
        self.assertTrue(all(shape.top + shape.height < Inches(7.0) for shape in source))

    def test_reconcile_reports_corrupt_input_without_replacing_the_draft(self):
        invoke(self.root, "prepare")
        before = (self.work / "facts.json").read_bytes()
        self.warehouse.write_bytes(b"")
        rec = json.loads(invoke(self.root, "reconcile", "--json"))
        self.assertEqual(rec["状态"], "有差异")
        self.assertIn("无法读取", rec["试算限制"])
        self.assertEqual(rec["源文件差异"][0]["动作"], "改版")
        self.assertEqual((self.work / "facts.json").read_bytes(), before)

    def test_mid_conversion_edit_leaves_no_revision(self):
        invoke(self.root, "prepare")
        review_id = self.preview()["预审编号"]
        a = SimpleNamespace(dept_dir=str(self.root), week=self.week, config=None, require_bound=True,
                            expect_review=review_id, no_pdf=False)

        def during_conversion(draft):
            self.revise_warehouse()
            pdf = Path(draft).with_suffix(".pdf")
            pdf.write_bytes(b"test staging placeholder; must not reach delivery")
            return pdf

        with patch.object(weekly, "convert_weekly", side_effect=during_conversion):
            with self.assertRaisesRegex(state.StateError, "输入已变更"):
                weekly.cmd_render(a)
        self.assertFalse(list((self.work / state.PUBLISHED).iterdir()))
        self.assertFalse(list(self.work.glob("*.pdf")))

    @unittest.skipUnless(shutil.which("soffice") and shutil.which("pdftotext"), "needs LibreOffice and Poppler")
    def test_actual_late_xlsx_and_same_mtime_change_keep_two_coherent_deliveries(self):
        from openpyxl import Workbook, load_workbook
        from pypdf import PdfReader
        cfg = weekly.load_config(self.root)
        raw = self.root / "01_原始数据/财务.xlsx"
        cfg["数据源"]["财务"]["文件"] = raw.relative_to(self.root).as_posix()
        dump(self.root / weekly.CONFIG_REL, cfg)
        (self.root / weekly.HISTORY_REL).unlink()
        invoke(self.root, "prepare")
        self.assertFalse((self.root / weekly.HISTORY_REL).exists())
        first = self.preview()["预审编号"]
        invoke(self.root, "render", "--expect-review", first, "--require-bound")
        doc1 = json.loads(invoke(self.root,"verify","--review-id",first,"--json"))
        primary = self.work / state.PUBLISHED / first
        reg = weekly.read_history(self.root)
        self.assertEqual(reg[(self.week, "出库")], 145)
        self.assertNotIn((self.week, "开票"), reg)
        self.assertIn("复用已交付", invoke(self.root,"render","--expect-review",first))
        self.assertEqual(doc1,json.loads(invoke(self.root,"verify","--review-id",first,"--json")))
        printout = primary / next(f["文件"] for f in doc1["文件"] if f["类型"] == "报告")
        first_pdf = printout.read_bytes()
        compat = self.work / printout.name
        self.assertEqual(compat.read_bytes(), first_pdf)
        self.revise_warehouse()
        book = Workbook()
        book.active.append(["日期", "分组", "件数"])
        book.active.append(["2026-09-16", "A", 31])
        book.save(raw)
        rec = json.loads(invoke(self.root,"reconcile","--json"))
        self.assertEqual({(r["动作"],r["数据源"]) for r in rec["源文件差异"]}, {("改版","仓库"),("新增","财务")})
        new_finance = next(r for r in rec["源文件差异"] if r["数据源"] == "财务")
        self.assertIsNone(new_finance["原本周行数"])
        self.assertEqual(new_finance["新本周行数"], 1)
        finance = next(r for r in rec["指标差异"] if r["指标"] == "开票")
        self.assertEqual((finance["原本周"],finance["新本周"]),("—","31元"))
        self.assertIn("输入已变更",invoke(self.root,"render","--expect-review",first,result=2))
        self.assertEqual(compat.read_bytes(),first_pdf)
        invoke(self.root,"prepare")
        now = self.preview()["预审编号"]
        self.assertNotEqual(first, now)
        self.assertIn("未生成文件",invoke(self.root,"render","--expect-review",first,result=2))
        a = SimpleNamespace(dept_dir=str(self.root), week=self.week, config=None, require_bound=True,
                            expect_review=now, no_pdf=False)
        with patch.object(weekly, "convert_weekly", side_effect=weekly.ConfigError("模拟：转换失败")):
            with self.assertRaisesRegex(weekly.ConfigError, "转换失败"):
                weekly.cmd_render(a)
        self.assertEqual(compat.read_bytes(),first_pdf)
        self.assertEqual(weekly.read_history(self.root),reg)
        self.assertFalse((self.work / state.PUBLISHED / now).exists())
        final = invoke(self.root,"render","--expect-review",now)
        second = self.work / state.PUBLISHED / now
        self.assertIn(str(second),final)
        doc2 = json.loads(invoke(self.root,"verify","--review-id",now,"--json"))
        self.assertNotEqual(doc1["输入摘要"], doc2["输入摘要"])
        self.assertEqual(len(list((self.work/state.PUBLISHED).iterdir())),2)
        self.assertEqual(printout.read_bytes(),first_pdf)
        xlsx = second / next(f["文件"] for f in doc2["文件"] if f["类型"] == "数据")
        wb = load_workbook(xlsx, data_only=True)
        rows = list(wb["指标汇总"].values)
        col = next(row.index("本周") for row in rows if "本周" in row)
        self.assertEqual(next(row[col] for row in rows if row[0] == "出库"),150)
        self.assertEqual(next(row[col] for row in rows if row[0] == "开票"),31)
        wb.close()
        pdf = second / next(f["文件"] for f in doc2["文件"] if f["类型"] == "报告")
        self.assertTrue(any("150" in page.extract_text() for page in PdfReader(pdf).pages))
        self.assertEqual(weekly.read_history(self.root)[(self.week, "开票")],31)
        with xlsx.open("ab") as f:
            f.write(b"changed after filing")
        self.assertIn("与交付回执不一致",invoke(self.root,"verify","--review-id",now,result=2))
        self.assertEqual(doc1,json.loads(invoke(self.root,"verify","--review-id",first,"--json")))


if __name__ == "__main__":
    unittest.main(verbosity=2)
