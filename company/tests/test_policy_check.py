# -*- coding: utf-8 -*-
"""公司硬性规定的可执行检查。每条测试先构造违反旧说明的样本，再确认检查失败。"""
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
COMPANY = os.path.dirname(HERE)
KIT = os.path.join(COMPANY, "kit")
SCRIPTS = os.path.join(COMPANY, "skills", "minimax-xlsx", "scripts")
sys.path.insert(0, KIT)
sys.path.insert(0, SCRIPTS)

from policy_check import check_delivery, install_hits  # noqa: E402


def load_module(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def broken_formula_xlsx(path):
    """原表还在，但公式指向不存在的工作表。formula_check 不重算也能抓住。"""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = 145
    ws["B2"] = "=NoSuchSheet!A1"
    wb.save(path)


class PolicyMechanisms(unittest.TestCase):
    def test_install_command_is_rejected_and_a_quoted_mention_is_not(self):
        # 旧 INDEX 只要求模型「看到 pip install 就跳过」。现在命令本身会被判定。
        self.assertTrue(install_hits("pip install pandas"))
        self.assertTrue(install_hits("sudo apt-get install -y libreoffice"))
        self.assertTrue(install_hits("npm install -g pptxgenjs"))
        self.assertTrue(install_hits("uv pip install python-docx"))
        self.assertTrue(install_hits("python3 -m pip install pypdf"))
        self.assertTrue(install_hits("brew install poppler"))
        self.assertFalse(install_hits('grep -n "pip install" SKILL.md'))
        self.assertFalse(install_hits("python3 /opt/company/kit/peek.py 数据.xlsx"))
        cli = subprocess.run(
            [sys.executable, os.path.join(KIT, "policy_check.py"), "--command", "pip install pandas"],
            capture_output=True, text=True,
        )
        self.assertEqual(cli.returncode, 1, cli.stdout + cli.stderr)
        self.assertIn("拒绝安装命令", cli.stdout)

    def test_term_guard_selects_the_install_process(self):
        guard = load_module(os.path.join(COMPANY, "term_guard.py"), "term_guard_policy")
        table = {
            10: (1, 10, 0.0, ["open-terminal", "run"]),
            11: (10, 11, 1.0, ["/bin/sh", "-c", "pip install pandas"]),
            12: (10, 12, 1.0, ["/bin/sh", "-c", "python3 /opt/company/kit/peek.py a.xlsx"]),
            13: (10, 13, 1.0, ["/bin/bash"]),  # 交互式 shell，不按 -c 处理
        }
        hits = guard._policy().install_commands(table, 10)
        self.assertEqual([pid for pid, _cmd in hits], [11])

    def test_unstamped_xlsx_is_rejected(self):
        from openpyxl import Workbook
        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "汇总.xlsx")
            wb = Workbook()
            wb.active["A1"] = "标题"
            wb.save(path)
            errors = check_delivery(tmp)
            self.assertTrue(any("缺少内部标注" in item for item in errors), errors)
        finally:
            shutil.rmtree(tmp)

    def test_pptx_outside_draft_is_rejected(self):
        from pptx import Presentation
        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "汇报.pptx")
            prs = Presentation()
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.save(path)
            errors = check_delivery(tmp)
            self.assertTrue(any("不在底稿" in item for item in errors), errors)
        finally:
            shutil.rmtree(tmp)

    def test_script_without_summary_is_rejected(self):
        tmp = tempfile.mkdtemp()
        try:
            with open(os.path.join(tmp, "script.py"), "w", encoding="utf-8") as f:
                f.write("total = 1\nprint(total)\n")
            errors = check_delivery(tmp)
            self.assertTrue(any("save_summary" in item for item in errors), errors)
            with open(os.path.join(tmp, "script.py"), "w", encoding="utf-8") as f:
                f.write("from runio import save_summary\nsave_summary({'n': 1})\n")
            errors = check_delivery(tmp)
            self.assertTrue(any("结果摘要.json" in item for item in errors), errors)
        finally:
            shutil.rmtree(tmp)

    def test_formula_error_is_rejected(self):
        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "坏公式.xlsx")
            broken_formula_xlsx(path)
            stamp = load_module(os.path.join(COMPANY, "stamp_internal.py"), "stamp_for_formula")
            stamp.stamp_xlsx(path, stamp.MARK)
            errors = check_delivery(tmp)
            self.assertTrue(any("公式检查未通过" in item for item in errors), errors)
        finally:
            shutil.rmtree(tmp)

    def test_palette_outside_theme_is_rejected(self):
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Inches
        tmp = tempfile.mkdtemp()
        try:
            draft = os.path.join(tmp, "底稿")
            os.makedirs(draft)
            path = os.path.join(draft, "汇报.pptx")
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(1), Inches(1))
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(0xFF, 0xD7, 0x00)
            prs.save(path)
            stamp = load_module(os.path.join(COMPANY, "stamp_internal.py"), "stamp_for_palette")
            stamp.stamp_pptx(path, stamp.MARK)
            errors = check_delivery(tmp)
            self.assertTrue(any("theme.json 以外的颜色" in item and "FFD700" in item for item in errors), errors)
        finally:
            shutil.rmtree(tmp)

    def test_clean_directory_passes(self):
        from openpyxl import Workbook
        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "汇总.xlsx")
            wb = Workbook()
            wb.active["A1"] = "标题"
            wb.save(path)
            with open(os.path.join(tmp, "script.py"), "w", encoding="utf-8") as f:
                f.write("from runio import save_summary\nsave_summary({'n': 1})\n")
            with open(os.path.join(tmp, "结果摘要.json"), "w", encoding="utf-8") as f:
                json.dump({"n": 1}, f)
            stamp = load_module(os.path.join(COMPANY, "stamp_internal.py"), "stamp_for_clean")
            stamp.stamp_xlsx(path, stamp.MARK)
            self.assertEqual(check_delivery(tmp), [])
        finally:
            shutil.rmtree(tmp)

    def test_theme_file_matches_chart_and_weekly_constants(self):
        import charts
        import weekly
        with open(os.path.join(KIT, "theme.json"), encoding="utf-8") as f:
            theme = json.load(f)
        self.assertEqual(charts.BLUE, "#" + theme["primary"])
        self.assertEqual(charts.GREEN, "#" + theme["secondary"])
        self.assertEqual(charts.ORANGE, "#" + theme["accent"])
        self.assertEqual(charts.GRAY, "#" + theme["light"])
        self.assertEqual(charts.DARK, "#" + theme["dark"])
        self.assertEqual(weekly.BLUE, theme["primary"])
        self.assertEqual(weekly.GREEN, theme["secondary"])
        self.assertEqual(weekly.ORANGE, theme["accent"])
        self.assertEqual(weekly.GRAY, theme["light"])
        self.assertEqual(weekly.DARK, theme["dark"])
        self.assertEqual(weekly.LIGHT, theme["surface"])
        self.assertEqual(theme["pptx_theme"]["primary"], theme["primary"])
        for extra in theme["chart_extra"]:
            self.assertIn("#" + extra, charts.PALETTE)

    def test_skills_do_not_teach_an_installer_or_the_wrong_green(self):
        import style_audit
        self.assertEqual(style_audit.GREEN_RGB, "00008000")
        skill = os.path.join(COMPANY, "skills", "minimax-xlsx", "SKILL.md")
        if os.path.isfile(skill):
            with open(skill, encoding="utf-8") as f:
                self.assertNotIn("00B050", f.read())
        offenders = []
        for root, _dirs, files in os.walk(os.path.join(COMPANY, "skills")):
            for name in files:
                if not name.endswith(".md"):
                    continue
                path = os.path.join(root, name)
                with open(path, encoding="utf-8") as f:
                    hits = install_hits(f.read())
                if hits:
                    offenders.append((path, hits))
        self.assertEqual(offenders, [])

    def test_weekly_help_carries_the_judgment_and_sources_do_not_call_out(self):
        proc = subprocess.run([sys.executable, os.path.join(KIT, "weekly.py"), "--help"], capture_output=True, text=True)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("不是电子签名", proc.stdout)
        self.assertIn("不要填 0", proc.stdout)
        banned = ("httpx", "requests", "openai", "urllib.request", "zhipu")
        for name in ("weekly.py", "weekly_state.py"):
            with open(os.path.join(KIT, name), encoding="utf-8") as f:
                src = f.read()
            for token in banned:
                self.assertNotIn(token, src, name)


if __name__ == "__main__":
    unittest.main()
