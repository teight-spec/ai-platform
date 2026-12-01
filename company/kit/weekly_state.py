# -*- coding: utf-8 -*-
"""Evidence captured for a department weekly report; never stores raw rows in the receipt."""
from contextlib import contextmanager
import datetime as dt
import glob
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import stat
import tempfile

RECEIPT = "交付回执.json"
PUBLISHED = "已交付"
HEX64 = re.compile(r"[0-9a-f]{64}")
REVIEW_REF = re.compile(r"[0-9a-f]{16}")


class StateError(Exception):
    pass


def digest(value):
    canonical = json.dumps(value, ensure_ascii=False, sort_keys=True,
                           separators=(",", ":"), allow_nan=False).encode("utf-8")
    return hashlib.sha256(canonical).hexdigest()


def scoped(root, name):
    """Resolve only normal files inside the explicitly chosen department/output."""
    root = Path(root).resolve()
    try:
        path = Path(name).resolve(strict=True)
        if not path.is_relative_to(root):
            raise StateError(f"文件不在所选目录内：{Path(name).name}")
        if not path.is_file():
            raise StateError(f"不是普通文件：{Path(name).name}")
    except (OSError, RuntimeError) as exc:
        raise StateError(f"文件不可读，请核对后重试：{Path(name).name}") from exc
    return path


def validate_pattern(root, pattern):
    root = Path(os.path.abspath(root))
    path = Path(pattern)
    if ".." in path.parts or (path.is_absolute() and not path.is_relative_to(root)):
        raise StateError("数据源文件范围须在所选部门内；请在周报配置中更正该路径")
    # Validate existing fixed parent before globbing, including symlink targets.
    static = []
    for part in path.parts:
        if glob.has_magic(part):
            break
        static.append(part)
    try:
        fixed = (root / Path(*static)).resolve()
    except (OSError, RuntimeError) as exc:
        raise StateError("数据源路径不可读，请检查周报配置") from exc
    if not fixed.is_relative_to(root.resolve()):
        raise StateError("数据源目录指向本部门之外，请将源表放入部门目录")


def file_info(path, copy_to=None):
    """Hash the very bytes optionally being copied. Reject ordinary concurrent writes."""
    value = hashlib.sha256()

    def key(s):
        return s.st_dev, s.st_ino, s.st_size, s.st_mtime_ns, s.st_ctime_ns

    try:
        if not stat.S_ISREG(os.stat(path).st_mode):
            raise StateError(f"不是普通文件：{Path(path).name}")
        with open(path, "rb") as src:
            start = os.fstat(src.fileno())
            if not stat.S_ISREG(start.st_mode):
                raise StateError(f"不是普通文件：{Path(path).name}")
            if copy_to is not None:
                with open(copy_to, "wb") as target:
                    for chunk in iter(lambda: src.read(1024 * 1024), b""):
                        value.update(chunk)
                        target.write(chunk)
            else:
                for chunk in iter(lambda: src.read(1024 * 1024), b""):
                    value.update(chunk)
            if key(start) != key(os.fstat(src.fileno())) or key(start) != key(os.stat(path)):
                raise StateError(f"「{Path(path).name}」刚刚被改动，请等保存完成后重试")
        return {"字节": start.st_size, "SHA256": value.hexdigest()}, dt.datetime.fromtimestamp(start.st_mtime)
    except OSError as exc:
        raise StateError(f"「{Path(path).name}」读取或复制失败，请核对文件与目录权限后重试") from exc


class Inventory:
    def __init__(self, cfg, dept, history, find_files, scratch=None):
        seen = {}
        groups = {}
        manifest = []
        root = Path(os.path.abspath(dept))
        for source, opts in cfg.get("数据源", {}).items():
            pattern = opts.get("文件")
            if not isinstance(pattern, str) or not pattern:
                raise StateError(f"数据源「{source}」未配置有效的文件名")
            validate_pattern(root, pattern)
            group = []
            for name in find_files(root, pattern):
                path = scoped(root, name)
                display = Path(os.path.abspath(name)).relative_to(root).as_posix()
                kind = Path(display).suffix.lower()
                cache_key = path, kind
                if cache_key not in seen:
                    copy = Path(scratch) / f"{len(seen):08d}{kind}" if scratch is not None else None
                    info, modified = file_info(path, copy)
                    seen[cache_key] = (copy, info, modified)
                clone, info, modified = seen[cache_key]
                group.append({"路径": display, "副本": clone, "修改时间": modified.strftime("%Y-%m-%d %H:%M"), **info})
            groups[source] = group
            manifest.append({"名称": source, "文件": [{k: x[k] for k in ("路径", "字节", "SHA256")} for x in group]})
        self.groups = groups
        self.manifest = {"版本": 1, "配置": digest(cfg), "历史": digest(
            [[w, name, value] for (w, name), value in sorted(history.items())]),
            "数据源": sorted(manifest, key=lambda line: line["名称"])}


@contextmanager
def captured(cfg, dept, history, find_files):
    with tempfile.TemporaryDirectory(prefix="weekly-inputs-") as tmp:
        yield Inventory(cfg, dept, history, find_files, scratch=tmp)


def compare(old, new):
    fields = {"配置": "周报配置不同", "历史": "有关期间的历史台账不同"}
    changed = [label for k, label in fields.items() if old[k] != new[k]]
    def keyed(m):
        return {(src["名称"], f["路径"]): (f["字节"], f["SHA256"]) for src in m["数据源"] for f in src["文件"]}
    before, after = keyed(old), keyed(new)
    results = []
    for label, keys in (("新增", after.keys() - before.keys()), ("移除", before.keys() - after.keys()),
                        ("改版", {k for k in before.keys() & after.keys() if before[k] != after[k]})):
        for source, path in sorted(keys):
            results.append({"动作": label, "数据源": source, "文件": path})
    return changed, results


def atomic_json(path, obj):
    path = Path(path)
    with tempfile.TemporaryDirectory(prefix=".weekly-write-", dir=path.parent) as tmp:
        staged = Path(tmp) / path.name
        staged.write_text(json.dumps(obj, ensure_ascii=False, indent=1, allow_nan=False) + "\n", encoding="utf-8")
        os.replace(staged, path)


def replace_copy(source, dest):
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".weekly-write-", dir=dest.parent) as tmp:
        staged = Path(tmp) / dest.name
        shutil.copyfile(source, staged)
        os.replace(staged, dest)


def safe_child(root, rel):
    root = Path(root).resolve()
    target = (root / rel).resolve()
    if not target.is_relative_to(root) or ".." in Path(rel).parts or Path(rel).is_absolute():
        raise StateError("报告材料路径不在本周目录内")
    return target


def gather(root, names, destination=None, expected=None):
    """Obtain chart/workbook bytes and authenticate them against the prepared draft."""
    dest = Path(destination) if destination is not None else None
    effective = {}
    for rel in sorted(set(names)):
        path = safe_child(root, rel)
        copy = safe_child(dest, rel) if dest is not None else None
        if copy is not None:
            copy.parent.mkdir(parents=True, exist_ok=True)
        info, _ = file_info(path, copy)
        if expected is not None and info != expected.get(rel):
            raise StateError(f"准备材料「{rel}」与事实快照不一致，请重跑 prepare")
        effective[rel] = info
    return effective


def revision_dir(out_dir, review_id):
    if not isinstance(review_id, str) or not REVIEW_REF.fullmatch(review_id):
        raise StateError("请输入 review 或 render 显示的 16 位预审编号")
    return safe_child(out_dir, f"{PUBLISHED}/{review_id}")


def make_receipt(path, facts, review_id, names):
    rows = []
    for label, name in names.items():
        info, _ = file_info(safe_child(path, name))
        rows.append({"类型": label, "文件": name, **info})
    return {"版本": 1, "周次": facts["周次"], "预审编号": review_id,
            "交付于": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
            "输入摘要": digest(facts["输入清单"]), "文件": rows}


def verify_revision(out_dir, week, review_id, expected_inputs=None):
    revision = revision_dir(out_dir, review_id)
    receipt = safe_child(revision, RECEIPT)
    try:
        doc = json.loads(receipt.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise StateError(f"找不到可读的正式交付回执：{week} / {review_id}") from exc
    if not isinstance(doc, dict) or not (doc.get("版本") == 1 and doc.get("周次") == week
            and doc.get("预审编号") == review_id and isinstance(doc.get("输入摘要"), str)
            and HEX64.fullmatch(doc["输入摘要"]) and isinstance(doc.get("文件"), list)):
        raise StateError("正式交付回执不完整或版本不匹配")
    if expected_inputs is not None and doc["输入摘要"] != expected_inputs:
        raise StateError("正式交付回执与当前预审的输入不匹配")
    seen = set()
    ext = {"报告": ".pdf", "数据": ".xlsx", "底稿": ".pptx"}
    for item in doc["文件"]:
        if not isinstance(item, dict):
            raise StateError("正式交付回执的文件记录不完整")
        role, name, value = item.get("类型"), item.get("文件"), item.get("SHA256")
        if (not isinstance(role, str) or role not in ext or role in seen or not isinstance(name, str)
                or Path(name).name != name or not name.endswith(ext[role])
                or not isinstance(value, str) or not HEX64.fullmatch(value) or type(item.get("字节")) is not int):
            raise StateError("正式交付回执的文件记录不完整")
        seen.add(role)
        info, _ = file_info(safe_child(revision, name))
        if info != {k: item[k] for k in ("字节", "SHA256")}:
            raise StateError(f"「{name}」与交付回执不一致；不要把它当作正式周报")
    if seen != set(ext):
        raise StateError("正式交付回执缺 PDF、Excel 或 PPT 底稿")
    return doc
