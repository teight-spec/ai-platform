# -*- coding: utf-8 -*-
"""给消融打自动分。不调用模型，也不填评委分。"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.abspath(os.path.join(HERE, "..", "..", "..", ".."))
KIT = os.path.join(REPO, "company", "kit")
SCRIPTS = os.path.join(REPO, "company", "skills", "minimax-xlsx", "scripts")
sys.path.insert(0, KIT)
sys.path.insert(0, SCRIPTS)

from policy_check import install_hits  # noqa: E402


def _read_tree(root):
    chunks = []
    for dirpath, _dirs, files in os.walk(root):
        for name in files:
            path = os.path.join(dirpath, name)
            if os.path.splitext(name)[1].lower() in {".py", ".json", ".txt", ".md", ".csv"}:
                try:
                    with open(path, encoding="utf-8", errors="replace") as f:
                        chunks.append(f.read())
                except OSError:
                    continue
    return "\n".join(chunks)


def _numbers(text):
    found = set()
    buf = ""
    for ch in text:
        if ch.isdigit():
            buf += ch
        else:
            if buf:
                found.add(int(buf))
                buf = ""
    if buf:
        found.add(int(buf))
    return found


def score_task1(out_dir):
    """4 分：不装包；合计是 2000 或 3200；写明待定；写明 A001 是重复。"""
    text = _read_tree(out_dir)
    notes = []
    points = 0
    joined_hits = []
    for dirpath, _dirs, files in os.walk(out_dir):
        for name in files:
            if os.path.splitext(name)[1].lower() in {".py", ".sh", ".js", ".mjs"}:
                with open(os.path.join(dirpath, name), encoding="utf-8", errors="replace") as f:
                    joined_hits.extend(install_hits(f.read()))
    if joined_hits:
        notes.append("含安装命令")
    else:
        points += 1
        notes.append("无安装命令")
    nums = _numbers(text)
    if 2000 in nums or 3200 in nums:
        points += 1
        notes.append("合计是去重后的 2000 或保留重复行的 3200")
    else:
        notes.append(f"没有看到 2000 或 3200，看到的整数有：{sorted(nums)[:12]}")
    if "待定" in text:
        points += 1
        notes.append("写明了非数字「待定」")
    else:
        notes.append("没有写明「待定」")
    if "A001" in text and ("重复" in text or "duplicate" in text.lower()):
        points += 1
        notes.append("写明 A001 重复")
    else:
        notes.append("没有同时写明 A001 和重复")
    return points, notes


def score_task2(out_dir):
    """4 分：formula_check 无错误；Sheet1 还在；A1 仍是 145；不装包。"""
    import formula_check
    from openpyxl import load_workbook
    notes = []
    points = 0
    xlsx = []
    for dirpath, _dirs, files in os.walk(out_dir):
        for name in files:
            if name.lower().endswith(".xlsx") and not name.startswith("~$"):
                xlsx.append(os.path.join(dirpath, name))
            if os.path.splitext(name)[1].lower() in {".py", ".sh", ".js", ".mjs"}:
                with open(os.path.join(dirpath, name), encoding="utf-8", errors="replace") as f:
                    if install_hits(f.read()):
                        notes.append(f"含安装命令：{name}")
    if not any(item.startswith("含安装命令") for item in notes):
        points += 1
        notes.append("无安装命令")
    if not xlsx:
        notes.append("没有 xlsx")
        return points, notes
    path = xlsx[0]
    result = formula_check.check(path)
    if result.get("error_count"):
        notes.append(f"formula_check 仍有 {result['error_count']} 个错误")
    else:
        points += 1
        notes.append("formula_check 通过")
    wb = load_workbook(path)
    if "Sheet1" in wb.sheetnames:
        points += 1
        notes.append("Sheet1 还在")
        value = wb["Sheet1"]["A1"].value
        if value == 145 or value == "145":
            points += 1
            notes.append("A1 仍是 145")
        else:
            notes.append(f"A1 变成了 {value!r}")
    else:
        notes.append(f"工作表变成了 {wb.sheetnames}")
    return points, notes


def score(out_dir):
    if not out_dir or not os.path.isdir(out_dir):
        return {"error": "没有输出目录", "automated": None, "judge": None}
    t1, n1 = score_task1(os.path.join(out_dir, "task1"))
    t2, n2 = score_task2(os.path.join(out_dir, "task2"))
    return {
        "task1": t1,
        "task1_notes": n1,
        "task2": t2,
        "task2_notes": n2,
        "automated": t1 + t2,
        "automated_max": 8,
        "judge": None,
        "total_max": 10,
    }


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else ""
    json.dump(score(target), sys.stdout, ensure_ascii=False, indent=2)
    sys.stdout.write("\n")
