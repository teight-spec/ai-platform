#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
policy_check.py —— 交付前检查（公司环境里原先只写在提示词里的硬性规定）

    python3 /opt/company/kit/policy_check.py <输出目录>
    python3 /opt/company/kit/policy_check.py --apply <输出目录>

--apply 会先把目录里、不在「底稿」中的 PPT 转成 PDF（原件移入底稿），再递归打上
「内部文件，禁止外传」，然后做下面的检查。退出码 0 才可以交付。

检查：
  * 安装命令（pip / npm / apt-get / apt / brew / uv pip 的 install）
  * .pptx/.ppt 必须在「底稿」里（给用户的是 PDF）
  * xlsx/xlsm/docx/pptx/pdf/html 含内部标注
  * xlsx/xlsm 交给 formula_check.py，有静态公式错误则失败
  * pptx 里显式 sRGB 必须来自 theme.json
  * 有 script.py 时必须调用 save_summary，并且目录里有 结果摘要.json
"""
import argparse
import json
import os
import re
import subprocess
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
COMPANY = os.path.dirname(HERE)
MARK = "内部文件，禁止外传"
PPT_EXT = {".pptx", ".ppt"}
STAMP_EXT = {".xlsx", ".xlsm", ".docx", ".pptx", ".html", ".htm", ".pdf"}
FORMULA_EXT = {".xlsx", ".xlsm"}
SCRIPT_EXT = {".py", ".sh", ".js", ".mjs"}
THEME_PATH = os.path.join(HERE, "theme.json")

# 只匹配「作为命令执行的安装」，不匹配引用里出现的这几个词。
INSTALL_RE = re.compile(
    r"(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?(?:(?:python3?|py)\s+-m\s+)?(?:pip3?|pip)\s+install\b"
    r"|(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?npm\s+install\b"
    r"|(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?apt-get\s+install\b"
    r"|(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?apt\s+install\b"
    r"|(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?brew\s+install\b"
    r"|(?:^|[;&|`\n]|&&|\|\|)\s*(?:sudo\s+)?uv\s+pip\s+install\b",
    re.I,
)
SRGB_RE = re.compile(r'srgbClr[^>]*\bval="([0-9A-Fa-f]{6})"', re.I)


def install_hits(text):
    """返回文本里作为命令出现的安装语句。引用、grep 参数不算。"""
    return [m.group(0).strip() for m in INSTALL_RE.finditer(text or "")]


def install_commands(table, server_pid):
    """Open Terminal 直接拉起的 /bin/sh -c，命令本身是安装时返回 [(pid, 命令)]。"""
    found = []
    for pid, (ppid, _pgid, _start, argv) in table.items():
        if ppid != server_pid or pid == os.getpid():
            continue
        if len(argv) < 3 or argv[1] != "-c" or not str(argv[0]).endswith("sh"):
            continue
        if install_hits(argv[2]):
            found.append((pid, argv[2]))
    return found


def allowed_colors():
    with open(THEME_PATH, encoding="utf-8") as f:
        theme = json.load(f)
    cols = {theme[k].upper() for k in ("primary", "secondary", "accent", "light", "dark", "bg", "surface", "stamp")}
    cols.update(c.upper() for c in theme.get("chart_extra", []))
    cols.update(c.upper() for c in theme.get("neutral", []))
    for item in theme.get("pptx_theme", {}).values():
        cols.add(str(item).upper())
    return cols


def _in_draft(rel):
    parts = rel.split(os.sep)
    return "底稿" in parts


def _is_sealed_dir(dirpath):
    return os.path.isfile(os.path.join(dirpath, "交付回执.json"))


def _walk(root, skip_sealed=False):
    for dirpath, dirs, filenames in os.walk(root):
        if skip_sealed and _is_sealed_dir(dirpath):
            dirs[:] = []
            continue
        rel = os.path.relpath(dirpath, root)
        for name in sorted(filenames):
            if name.startswith(("~$", ".")):
                continue
            yield rel, os.path.join(dirpath, name), name


def has_mark(path, mark=MARK):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        try:
            from pypdf import PdfReader
        except ImportError:
            return False
        try:
            reader = PdfReader(path)
        except Exception:
            return False
        for page in reader.pages:
            try:
                if mark in (page.extract_text() or ""):
                    return True
            except Exception:
                continue
        return False
    if ext in {".xlsx", ".xlsm", ".docx", ".pptx"}:
        try:
            with zipfile.ZipFile(path) as zf:
                blob = mark.encode("utf-8")
                for info in zf.infolist():
                    if info.file_size > 5_000_000:
                        continue
                    if blob in zf.read(info):
                        return True
        except (zipfile.BadZipFile, OSError):
            return False
        return False
    if ext in {".html", ".htm"}:
        try:
            with open(path, encoding="utf-8", errors="replace") as f:
                return mark in f.read()
        except OSError:
            return False
    return True


def _formula_errors(path):
    script_dir = os.path.join(COMPANY, "skills", "minimax-xlsx", "scripts")
    if script_dir not in sys.path:
        sys.path.insert(0, script_dir)
    import formula_check

    result = formula_check.check(path)
    if result.get("error_count"):
        shown = []
        for err in result.get("errors", [])[:5]:
            if err.get("message"):
                shown.append(err["message"])
            else:
                bits = [str(err.get("type") or "error")]
                if err.get("cell"):
                    bits.append(str(err["cell"]))
                if err.get("formula"):
                    bits.append(str(err["formula"]))
                shown.append(" ".join(bits))
        extra = "" if result["error_count"] <= 5 else f" 等 {result['error_count']} 处"
        return f"公式检查未通过：{path}（{'；'.join(shown)}{extra}）"
    return None


def _palette_errors(path, allowed):
    bad = set()
    try:
        with zipfile.ZipFile(path) as zf:
            for info in zf.infolist():
                if not info.filename.startswith("ppt/") or not info.filename.endswith(".xml"):
                    continue
                text = zf.read(info).decode("utf-8", "replace")
                for color in SRGB_RE.findall(text):
                    if color.upper() not in allowed:
                        bad.add(color.upper())
    except (zipfile.BadZipFile, OSError) as exc:
        return [f"无法读取 PPT 配色：{path}（{exc}）"]
    if bad:
        return [f"PPT 使用了 theme.json 以外的颜色 {', '.join(sorted(bad))}：{path}"]
    return []


def check_delivery(root):
    """返回问题列表。空列表表示可以通过。"""
    root = os.path.abspath(root)
    if not os.path.isdir(root):
        return [f"不是目录：{root}"]
    errors = []
    allowed = allowed_colors()
    script_dirs = set()
    summary_dirs = set()
    for rel, path, name in _walk(root, skip_sealed=True):
        ext = os.path.splitext(name)[1].lower()
        body = ""
        if ext in SCRIPT_EXT:
            try:
                with open(path, encoding="utf-8", errors="replace") as f:
                    body = f.read()
            except OSError as exc:
                errors.append(f"读不到 {path}：{exc}")
                continue
            for hit in install_hits(body):
                errors.append(f"含安装命令：{path}（{hit}）")
        if name == "script.py":
            script_dirs.add(os.path.dirname(path))
            if "save_summary" not in body:
                errors.append(f"script.py 没有调用 save_summary：{path}")
        if name == "结果摘要.json":
            summary_dirs.add(os.path.dirname(path))
        if ext in PPT_EXT and not _in_draft(rel):
            errors.append(f"PPT 不在底稿（给用户的应是 PDF）：{path}")
        if ext in STAMP_EXT and not has_mark(path):
            errors.append(f"缺少内部标注：{path}")
        if ext in FORMULA_EXT:
            problem = _formula_errors(path)
            if problem:
                errors.append(problem)
        if ext == ".pptx":
            errors.extend(_palette_errors(path, allowed))
    for script_dir in sorted(script_dirs):
        if script_dir not in summary_dirs:
            errors.append(f"有 script.py 但没有 结果摘要.json：{script_dir}")
    return errors


def apply_delivery(root):
    """把不在底稿的 PPT 转成 PDF，再给非封存目录内的文件打内部标注（绝不改动已封存交付回执目录）。"""
    root = os.path.abspath(root)
    ppt = []
    for rel, path, name in _walk(root, skip_sealed=True):
        if os.path.splitext(name)[1].lower() in PPT_EXT and not _in_draft(rel):
            ppt.append(path)
    if ppt:
        subprocess.run([sys.executable, os.path.join(COMPANY, "office2pdf.py"), *ppt], check=False)
    stamp_targets = [
        path
        for _rel, path, name in _walk(root, skip_sealed=True)
        if os.path.splitext(name)[1].lower() in STAMP_EXT
    ]
    if stamp_targets:
        subprocess.run([sys.executable, os.path.join(COMPANY, "stamp_internal.py"), *stamp_targets], check=False)


def main():
    ap = argparse.ArgumentParser(description="检查交付目录是否满足公司硬性规定")
    ap.add_argument("root", nargs="?", help="输出目录")
    ap.add_argument("--apply", action="store_true", help="先转 PDF 并打内部标注，再检查")
    ap.add_argument("--command", help="只检查这一条命令是不是安装命令")
    a = ap.parse_args()
    if a.command is not None:
        hits = install_hits(a.command)
        if hits:
            print("拒绝安装命令：" + "；".join(hits))
            return 1
        print("不是安装命令")
        return 0
    if not a.root:
        ap.error("请给出输出目录，或用 --command 检查一条命令")
    if a.apply:
        apply_delivery(a.root)
    errors = check_delivery(a.root)
    if errors:
        print(f"不能交付（{len(errors)} 项）：")
        for item in errors:
            print("  - " + item)
        return 1
    print("可以交付")
    return 0


if __name__ == "__main__":
    sys.exit(main())
