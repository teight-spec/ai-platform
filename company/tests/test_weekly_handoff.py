"""Evidence review and delivery: use the real CLI in a temporary, synthetic department."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from test_weekly_evidence import KIT, dump, fixture
import weekly


def invoke(root, name, *options, result=0):
    cmd = [sys.executable, "-B", str(KIT / "weekly.py"), name, "--dept-dir", str(root), "--week", "2026-W38", *options]
    proc = subprocess.run(cmd, text=True, capture_output=True, timeout=220,
                          env={**os.environ, "MPLCONFIGDIR": str(root / ".matplotlib")})
    if proc.returncode != result:
        raise AssertionError(f"{name}: {proc.returncode} != {result}\n{proc.stdout}\n{proc.stderr}")
    return proc.stdout


class Review(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        fixture(self.root)
        self.facts = weekly.compute(weekly.load_config(self.root), self.root, "2026-W38")
        self.out = self.root / "03_周报/2026-W38"
        dump(self.out / "facts.json", self.facts)

    def review(self, refs, **kwargs):
        dump(self.out / "结论.json", {"核心结论":refs, "下周关注":[], "异常说明":{}, **kwargs})
        return weekly.read_review(self.out, self.facts)

    def test_same_digits_belong_to_the_period_and_metric(self):
        result = self.review([{"指标":"出库","比较":"环比"},{"指标":"开票","比较":"目标"},{"指标":"新组","比较":"环比"}])
        rows = result["核心结论"]
        self.assertEqual(rows[0]["文本"], "出库本周 145件；上周 80件，环比 +81.2%")
        self.assertEqual(rows[0]["本周来源"], "源表：仓库")
        self.assertEqual(rows[1]["文本"], "开票本周缺数，达标情况待核实")
        self.assertIn("变化 +5件（不计算增长率）", rows[2]["文本"])

    def test_percentage_points_not_growth_rate(self):
        m = {"名称":"良率","显示":"百分比","本周":0.94,"上周":0.98,"变化":-0.04,"目标":0.99,"达标":False}
        claim = weekly.describe_claim({"指标":"良率","比较":"环比"}, {"良率":m})
        self.assertEqual(claim["文本"], "良率本周 94.0%；较上周 -4.0个百分点")

    def test_invalid_reference_explains_first_line(self):
        for ref, detail in [({"指标":"拼错","比较":"环比"},"找不到引用"), ({"指标":"出库","比较":"目标"},"未配置目标"),
                            ({"指标":"出库","比较":"自创"},"比较方式"), ({"指标":"出库","比较":"本周","数字":80},"仅含")]:
            with self.subTest(ref=ref), self.assertRaisesRegex(weekly.ConfigError, "第 1 条.*"+detail):
                self.review([ref])

    def test_free_text_is_not_claimed_as_verified(self):
        result = self.review(["出库本周80件"])  # 这个数字只属于上周；自由文字并不能验证其归属。
        self.assertEqual(result["核心结论"][0]["依据"], "人工文字")
        self.assertIn("不核实指标归属", result["人工文字说明"])
        with self.assertRaisesRegex(weekly.ConfigError, "找不到"):
            self.review(["出库本周98765件"])

    def test_strict_mode_rejects_reused_numbers_before_editing_files(self):
        self.review(["出库本周80件"])
        for name in ("review", "render"):
            flags = ["--no-pdf"] if name == "render" else []
            msg = invoke(self.root, name, "--require-bound", *flags, result=2)
            self.assertIn("第 1 条人工文字", msg)
        self.assertFalse(list(self.out.glob("*.pptx")))
        self.review([{"指标":"出库","比较":"本周"}], 异常说明={"出库":"原因待确认"})
        self.assertIn("指标引用", invoke(self.root,"review","--require-bound"))

    def test_invalid_snapshot_explains_how_to_recover(self):
        self.review([{"指标":"出库","比较":"本周"}])
        (self.out / "facts.json").write_text("{")
        self.assertIn("重跑 prepare",invoke(self.root,"review",result=2))
        f = self.facts.copy()
        f["周次"] = "2026-W37"
        dump(self.out/"facts.json", f)
        self.assertIn("重跑 prepare",invoke(self.root,"review",result=2))

    def test_reviewer_is_readonly_and_id_guards_handoff(self):
        old = self.review([{"指标":"出库","比较":"本周"}])
        orig = {p:p.stat().st_mtime_ns for p in self.out.glob("*")}
        for _ in range(2):
            self.assertEqual(json.loads(invoke(self.root,"review","--json")), old)
        self.assertEqual({p:p.stat().st_mtime_ns for p in self.out.glob("*")},orig)
        self.review([{"指标":"出库","比较":"本周"}], 下周关注=["核对入账明细"])
        msg = invoke(self.root, "render", "--no-pdf", "--expect-review", old["预审编号"], result=2)
        self.assertIn("未生成文件",msg)
        self.assertFalse(list(self.out.glob("*.pptx")))
        now = weekly.read_review(self.out, self.facts)
        self.facts["指标"][0]["本周"] = 146
        self.assertNotEqual(weekly.read_review(self.out, self.facts)["预审编号"], now["预审编号"])


class Delivery(unittest.TestCase):
    def test_real_prepare_review_and_files(self):
        from openpyxl import load_workbook
        from pptx import Presentation
        from PIL import Image
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixture(root)
            self.assertIn("试算", invoke(root, "check"))
            self.assertIn("图表", invoke(root, "prepare"))
            out = root / "03_周报/2026-W38"
            facts = json.loads((out / "facts.json").read_text())
            self.assertEqual(len(list((out/"图").glob("*.png"))), 4)
            for png in (out / "图").glob("*.png"):
                with Image.open(png) as img:
                    img.verify()
            workbook = load_workbook(next(out.glob("*.xlsx")),data_only=True)
            data = list(workbook["指标汇总"].values)
            head = next(i for i,r in enumerate(data) if "是否达标" in r)
            rows = {r[0]:dict(zip(data[head],r)) for r in data[head+1:]}
            self.assertEqual(rows["出库"]["本周"],145)
            self.assertIsNone(rows["开票"]["本周"])
            self.assertEqual(rows["开票"]["是否达标"],"待核实")
            self.assertIn("该周无源数据", rows["开票"]["本周来源"])
            workbook.close()
            md = (out / "facts.md").read_text()
            self.assertIn("目标 20元（待核实）", md)
            self.assertNotIn("目标 20元（未达标）", md)
            # Existing author edits survive re-preparing; default creates real, bound observations.
            manual = json.loads((out/"结论.json").read_text())
            self.assertIsInstance(manual["核心结论"][0],dict)
            manual["下周关注"] = ["核对延迟报送"]
            dump(out/"结论.json", manual)
            before = (out/"结论.json").read_bytes()
            invoke(root, "prepare")
            self.assertEqual((out/"结论.json").read_bytes(),before)
            preview = json.loads(invoke(root, "review", "--json"))
            self.assertTrue(all(r["依据"]=="指标引用" for r in preview["核心结论"]))
            invoke(root, "render", "--no-pdf", "--expect-review",preview["预审编号"])
            deck = Presentation(next(out.glob("*.pptx")))
            texts = "\n".join(shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame)
            for row in preview["核心结论"]:
                self.assertIn(row["文本"],texts)
            self.assertIn("待核实",texts)
            self.assertIn("核对延迟报送",texts)
            self.assertGreaterEqual(len(deck.slides),7)
            self.assertEqual(facts["周次"], preview["周次"])

    @unittest.skipUnless(shutil.which("soffice") and shutil.which("pdftotext"), "needs LibreOffice and Poppler")
    def test_pdf_in_an_existing_department_directory(self):
        from pypdf import PdfReader
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fixture(root)
            invoke(root, "prepare")
            out=root/"03_周报/2026-W38"
            neighbor = out/"用户附件.html"
            neighbor.write_text("<html>untouched</html>")
            review = json.loads(invoke(root,"review","--json"))
            result = invoke(root,"render","--expect-review",review["预审编号"])
            self.assertIn("完成：",result)
            self.assertEqual(neighbor.read_text(),"<html>untouched</html>")
            self.assertFalse(list(out.glob("*.pptx")))
            self.assertEqual(len(list((out/"底稿").glob("*.pptx"))),1)
            report = next(out.glob("*.pdf"))
            pdf = PdfReader(str(report))
            self.assertGreaterEqual(len(pdf.pages),7)
            # PDF 文本可抽取并不等于中文真的可见：无字体时会导出方框。
            page_fonts = pdf.pages[1]["/Resources"]["/Font"].get_object()
            self.assertTrue(any("WenQuanYi" in str(f.get_object().get("/BaseFont")) for f in page_fonts.values()))
            pages = subprocess.check_output(["pdftotext","-layout",str(report),"-"],text=True).split("\f")
            self.assertIn("145", pages[1])
            self.assertIn("80", pages[1])
            compact = ["".join(page.split()).replace(",","，") for page in pages if page.strip()]
            self.assertEqual(len(compact),len(pdf.pages))
            self.assertTrue(all("内部文件，禁止外传" in page for page in compact))


if __name__ == "__main__":
    unittest.main(verbosity=2)
