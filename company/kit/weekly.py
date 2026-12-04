#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
weekly.py —— 数字表格型周报的固定出数工具（可选）

原则：数字、图表、PPT 版式全部由本脚本按配置固定生成；AI 只负责写「结论」这几句话，
      指标引用由事实快照生成。自由文本只能做数字范围检查，原因由业务确认。

一次性准备（每个部门做一次）：
    python3 /opt/company/kit/weekly.py draft  --dept-dir ~/资材 --file 01_原始数据/出入库.xlsx
        → 根据样本文件生成配置草稿 05_模板/周报配置.json（和用户逐项确认后再用）
    python3 /opt/company/kit/weekly.py check  --dept-dir ~/资材
        → 检查配置：文件找不找得到、列名对不对、每周有多少行

每周三步：
    ① python3 /opt/company/kit/weekly.py prepare --dept-dir ~/资材 [--week 2026-W38]
        → 03_周报/2026-W38/：数据.xlsx、图表、facts.md（给 AI 看的数字摘要）、结论.json（待填）
    ② AI 读 facts.md，只改写 结论.json（核心结论 1~3 条、异常说明、下周关注）
    ③ python3 /opt/company/kit/weekly.py render  --dept-dir ~/资材 --week 2026-W38
        → 用 review 可预审；加 --expect-review <编号> 锁定该版本 → 生成 PPT → 转 PDF（PPT 移到「底稿」）→ 加内部标注
        → 交付：已交付/<预审编号>/ 内同版 PDF、Excel 与回执（旧路径仍有兼容副本）

源表补齐或更正时：先 reconcile 对账，再 prepare/review；正式版可用 verify --review-id 核对。

不写 --week 时：周五、周六、周日默认本周，周一到周四默认上周。
"""
import argparse
import ast
import datetime as dt
import glob
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import BadZipFile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import weekly_state as state  # noqa: E402

CONFIG_REL = os.path.join("05_模板", "周报配置.json")
HISTORY_REL = os.path.join("03_周报", "指标历史.csv")
MARK = "内部文件，禁止外传"
AGGS = {"求和", "计数", "去重计数", "平均", "最大", "最小"}
BLUE, GREEN, ORANGE, GRAY, DARK, LIGHT = "2F6FB0", "3A9A5B", "D9822B", "8C8C8C", "262626", "F5F7FA"


class ConfigError(Exception):
    pass


# ============================================================ 周次
def week_of(d):
    y, w, _ = d.isocalendar()
    return f"{y}-W{w:02d}"


def week_range(week):
    m = re.fullmatch(r"(\d{4})-?W(\d{1,2})", week.strip().upper())
    if not m:
        raise ConfigError(f"周次格式不对：{week}（应为 2026-W38）")
    try:
        mon = dt.date.fromisocalendar(int(m.group(1)), int(m.group(2)), 1)
    except ValueError as exc:
        raise ConfigError(f"无效的 ISO 周次：{week}") from exc
    return mon, mon + dt.timedelta(days=6)


def norm_week(week):
    mon, _ = week_range(week)
    return week_of(mon)


def default_week(today=None):
    today = today or dt.date.today()
    d = today if today.weekday() >= 4 else today - dt.timedelta(days=7)
    return week_of(d)


def weeks_back(week, n):
    mon, _ = week_range(week)
    return [week_of(mon - dt.timedelta(weeks=i)) for i in range(n - 1, -1, -1)]


# ============================================================ 配置
def load_config(dept_dir, path=None):
    path = path or os.path.join(dept_dir, CONFIG_REL)
    if not os.path.isfile(path):
        raise ConfigError(f"找不到周报配置：{path}\n先运行 draft 生成配置草稿，和用户确认后保存到这个位置。")
    try:
        with open(path, encoding="utf-8") as f:
            cfg = json.load(f)
    except json.JSONDecodeError as e:
        raise ConfigError(f"周报配置不是合法 JSON（第 {e.lineno} 行第 {e.colno} 列）：{e.msg}")
    errs = []
    for k in ("标题", "数据源", "指标"):
        if k not in cfg:
            errs.append(f"缺少「{k}」")
    srcs = cfg.get("数据源") or {}
    names = set()
    for m in cfg.get("指标") or []:
        n = m.get("名称")
        if not n:
            errs.append(f"有指标没写「名称」：{m}")
            continue
        if n in names:
            errs.append(f"指标名称重复：{n}")
        names.add(n)
        if "公式" in m:
            continue
        if m.get("数据源") not in srcs:
            errs.append(f"指标「{n}」的数据源「{m.get('数据源')}」不在「数据源」里")
        if m.get("计算") not in AGGS:
            errs.append(f"指标「{n}」的计算方式「{m.get('计算')}」不支持（可用：{'、'.join(sorted(AGGS))}）")
        if m.get("计算") != "计数" and not m.get("列"):
            errs.append(f"指标「{n}」要写「列」（计算方式为计数时可不写）")
    for m in cfg.get("指标") or []:
        if "公式" in m:
            try:
                refs = formula_names(m["公式"])
            except ConfigError as e:
                errs.append(f"指标「{m.get('名称')}」：{e}")
                continue
            miss = [r for r in refs if r not in names]
            if miss:
                errs.append(f"指标「{m.get('名称')}」的公式引用了不存在的指标：{'、'.join(miss)}")
    for g in cfg.get("分组对比") or []:
        base = next((m for m in cfg.get("指标") or [] if m.get("名称") == g.get("指标")), None)
        if not base:
            errs.append(f"分组对比「{g.get('名称')}」的指标「{g.get('指标')}」不存在")
        elif "公式" in base:
            errs.append(f"分组对比「{g.get('名称')}」不能用公式指标，请用直接来自源表的指标")
        if type(g.get("前N", 8)) is not int or g.get("前N", 8) < 1:
            errs.append(f"分组对比「{g.get('名称')}」的前N必须是正整数")
        if not g.get("分组列"):
            errs.append(f"分组对比「{g.get('名称')}」缺少「分组列」")
    if not cfg.get("指标"):
        errs.append("至少配置一个指标")
    if errs:
        raise ConfigError("周报配置有问题：\n  - " + "\n  - ".join(errs))
    calculation_order(cfg["指标"])
    cfg.setdefault("趋势周数", 8)
    cfg.setdefault("异常阈值", 0.2)
    cfg.setdefault("部门", os.path.basename(os.path.normpath(dept_dir)))
    if not isinstance(cfg["部门"], str) or not cfg["部门"].strip() or any(x in cfg["部门"] for x in ("/", "\\", "\0")):
        raise ConfigError("部门名称须为普通名称，不能包含目录分隔符")
    return cfg


def formula_names(expr):
    try:
        tree = ast.parse(expr, mode="eval")
    except (SyntaxError, TypeError, ValueError):
        raise ConfigError(f"公式写法不对：{expr}")
    out = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and (type(node.value) not in (int, float) or not math.isfinite(node.value)):
            raise ConfigError(f"公式只接受有限数值常量：{expr}")
        if isinstance(node, ast.Name):
            out.append(node.id)
        elif not isinstance(node, (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Constant, ast.Load,
                                   ast.Add, ast.Sub, ast.Mult, ast.Div, ast.USub, ast.UAdd)):
            raise ConfigError(f"公式只能用 + - * / 和括号：{expr}")
    return out


def calculation_order(metrics):
    """计算按依赖次序；对用户的展示仍保持配置中的次序。"""
    from graphlib import CycleError, TopologicalSorter
    by_name = {m["名称"]: m for m in metrics}
    deps = {n: tuple(dict.fromkeys(formula_names(m["公式"]))) if "公式" in m else ()
            for n, m in by_name.items()}
    try:
        return [by_name[n] for n in TopologicalSorter(deps).static_order()]
    except CycleError as exc:
        raise ConfigError("指标公式存在循环：" + " → ".join(exc.args[1])) from exc


def eval_formula(expr, values):
    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant):
            return float(node.value)
        if isinstance(node, ast.Name):
            v = values.get(node.id)
            if v is None:
                raise ZeroDivisionError
            return float(v)
        if isinstance(node, ast.UnaryOp):
            v = ev(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp):
            a, b = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return a + b
            if isinstance(node.op, ast.Sub):
                return a - b
            if isinstance(node.op, ast.Mult):
                return a * b
            if b == 0:
                raise ZeroDivisionError
            return a / b
        raise ZeroDivisionError
    try:
        value = ev(ast.parse(expr, mode="eval"))
        return value if math.isfinite(value) else None
    except (ZeroDivisionError, OverflowError):
        return None


# ============================================================ 读数据
def find_files(dept_dir, pattern):
    state.validate_pattern(dept_dir, pattern)
    pat = pattern if os.path.isabs(pattern) else os.path.join(dept_dir, pattern)
    files = sorted(set(glob.glob(pat, recursive=True)))
    return [f for f in files if os.path.isfile(f) and not os.path.basename(f).startswith(("~$", "."))
            and "03_周报" not in os.path.relpath(f, dept_dir).split(os.sep)[:1]]


def to_num(s):
    import pandas as pd
    # 空白、不可转换项和无穷大都不应参与有限数值的汇总。
    t = s.astype("string").str.strip().str.replace(",", "", regex=False).str.replace("，", "", regex=False)
    num = pd.to_numeric(t, errors="coerce").astype(float).replace([float("inf"), -float("inf")], float("nan"))
    return num, int(num.isna().sum())


def _read_csv(path, header, label=None):
    import pandas as pd
    for enc in ("utf-8-sig", "gbk", "gb18030"):
        try:
            return pd.read_csv(path, header=header, encoding=enc, dtype=object)
        except UnicodeDecodeError:
            continue
    raise ConfigError(f"「{label or Path(path).name}」编码无法识别")


def load_sources(cfg, dept_dir, allow_missing=False, snapshot=None):
    import pandas as pd
    out, meta, issues = {}, [], []
    for name, src in cfg["数据源"].items():
        pattern = src.get("文件")
        if not isinstance(pattern, str) or not pattern:
            raise ConfigError(f"数据源「{name}」缺少「文件」")
        if snapshot is not None:
            sources = [(f["副本"], f["路径"], f["修改时间"]) for f in snapshot.groups[name]]
        else:
            sources = []
            for f in find_files(dept_dir, pattern):
                p = state.scoped(dept_dir, f)
                sources.append((p, Path(os.path.relpath(f, dept_dir)).as_posix(),
                                dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M")))
        hdr = int(src.get("表头行", 1)) - 1
        sheet = src.get("sheet", 0)
        date_col = src.get("日期列")
        if not date_col:
            raise ConfigError(f"数据源「{name}」缺少「日期列」（周报要按日期分周）")
        if not sources:
            msg = f"数据源「{name}」找不到文件：{pattern}"
            if not allow_missing:
                raise ConfigError(f"{msg}（相对于 {dept_dir}）")
            # 源文件根本没到。只建立计算用的空结构，不为任何周声明有数据。
            ms = [m for m in cfg["指标"] if m.get("数据源") == name]
            names = {m["名称"] for m in ms}
            cols = dict.fromkeys([date_col, "_文件", "_日期", "_周"] +
                                 [m["列"] for m in ms if m.get("列")] +
                                 [k for m in ms for k in (m.get("筛选") or {})] +
                                 [g["分组列"] for g in (cfg.get("分组对比") or []) if g["指标"] in names])
            out[name] = pd.DataFrame(columns=list(cols))
            issues.append(msg + "；该源本期指标待核实")
            meta.append({"数据源": name, "文件": f"未收到：{pattern}", "有效行数": 0,
                         "日期范围": "无源文件", "修改时间": ""})
            continue
        frames = []
        for f, rel, _ in sources:
            ext = os.path.splitext(rel)[1].lower()
            try:
                if ext in (".csv", ".txt"):
                    df = _read_csv(f, hdr, rel)
                else:
                    df = pd.read_excel(f, sheet_name=sheet, header=hdr, dtype=object,
                                       engine="xlrd" if ext == ".xls" else None)
            except (ValueError, BadZipFile, OSError, ImportError) as e:
                if "Worksheet" in str(e) or "sheet" in str(e).lower():
                    raise ConfigError(f"数据源「{name}」：文件 {os.path.basename(rel)} 里没有 sheet「{sheet}」") from e
                raise ConfigError(f"数据源「{name}」的「{rel}」无法读取（{type(e).__name__}），请核对表格式或重新导出。") from e
            df.columns = [str(c).strip() for c in df.columns]
            df = df.dropna(how="all")
            if date_col not in df.columns:
                raise ConfigError(f"数据源「{name}」：文件 {os.path.basename(rel)} 没有日期列「{date_col}」。"
                                  f"现有列：{'、'.join(list(df.columns)[:20])}")
            df["_文件"] = rel
            frames.append(df)
        df = pd.concat(frames, ignore_index=True)
        dates = pd.to_datetime(df[date_col], errors="coerce")
        bad_dates = int(dates.isna().sum())
        if bad_dates:
            issues.append(f"数据源「{name}」有 {bad_dates} 行日期无法识别，已排除（列「{date_col}」）")
        df = df[dates.notna()].copy()
        df["_日期"] = dates[dates.notna()].dt.date
        df["_周"] = [week_of(d) for d in df["_日期"]]
        cols = [c for c in df.columns if not c.startswith("_")]
        dup = int(df.duplicated(subset=cols).sum())
        if dup and len(sources) > 1:
            issues.append(f"数据源「{name}」在不同文件之间有 {dup} 行完全相同，可能重复放了文件（未自动去重，请核对）")
        elif dup:
            issues.append(f"数据源「{name}」有 {dup} 行完全相同（未自动去重，请核对是否为重复录入）")
        out[name] = df
        for _, rel, modified in sources:
            sub = df[df["_文件"] == rel]
            meta.append({"数据源": name, "文件": rel, "有效行数": int(len(sub)),
                         "日期范围": f"{sub['_日期'].min()} ~ {sub['_日期'].max()}" if len(sub) else "无有效日期",
                         "修改时间": modified})
    return out, meta, issues


def apply_filter(df, flt, label):
    if not flt:
        return df
    mask = None
    for col, cond in flt.items():
        if col not in df.columns:
            raise ConfigError(f"{label} 的筛选列「{col}」不存在")
        s = df[col].astype("string").fillna("").str.strip()
        if isinstance(cond, dict):
            if "包含" in cond:
                m = s.str.contains(str(cond["包含"]), regex=False)
            elif "不等于" in cond:
                v = cond["不等于"]
                m = ~s.isin([str(x).strip() for x in (v if isinstance(v, list) else [v])])
            else:
                raise ConfigError(f"{label} 的筛选写法不支持：{cond}（可用：值、[值…]、{{\"包含\": …}}、{{\"不等于\": …}}）")
        else:
            m = s.isin([str(x).strip() for x in (cond if isinstance(cond, list) else [cond])])
        mask = m if mask is None else (mask & m)
    return df[mask]


def aggregate(df, m, label):
    how = m["计算"]
    if how == "计数":
        return float(len(df)), 0
    col = m["列"]
    if col not in df.columns:
        raise ConfigError(f"{label}：列「{col}」不存在。现有列：{'、'.join(c for c in df.columns if not c.startswith('_'))}")
    if how == "去重计数":
        s = df[col].astype("string").str.strip()
        valid = s[s.notna() & (s != "")]
        return (float(valid.nunique()) if len(valid) or df.empty else None), len(s) - len(valid)
    num, bad = to_num(df[col])
    if len(num.dropna()) == 0:
        return (0.0 if how == "求和" and df.empty else None), bad
    v = {"求和": num.sum, "平均": num.mean, "最大": num.max, "最小": num.min}[how]()
    return float(v), bad


def scale(m, v):
    if v is None:
        return None
    k = m.get("换算") or 1
    v = v / k
    if m.get("显示") == "百分比":
        return round(v, 6)
    return round(v, int(m.get("小数", 2)))


# ============================================================ 计算
def read_history(dept_dir):
    import csv
    p = state.safe_child(dept_dir, HISTORY_REL)
    h = {}
    if os.path.isfile(p):
        with open(p, encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                try:
                    value = float(r["值"])
                    if math.isfinite(value):
                        h[(r["周次"], r["指标"])] = value
                except (KeyError, TypeError, ValueError):
                    pass
    return h


def write_history(dept_dir, week, metrics):
    import csv
    try:
        import fcntl
    except ImportError as exc:
        raise state.StateError("当前系统不支持台账锁，请用部门容器更新正式周报历史") from exc
    p = state.safe_child(dept_dir, HISTORY_REL)
    p.parent.mkdir(parents=True, exist_ok=True)
    lock = state.safe_child(p.parent, ".history.lock")
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    with lock.open("a", encoding="utf-8") as fd:
        fcntl.flock(fd, fcntl.LOCK_EX)
        previous = []
        if p.is_file():
            with p.open(encoding="utf-8-sig") as f:
                previous = list(csv.DictReader(f))
        rows = [r for r in previous if r.get("周次") != week]
        confirmed = [{"周次": week, "指标": m["名称"], "值": m["本周"], "单位": m["单位"], "生成时间": now}
                     for m in metrics if m["本周"] is not None]
        current = {r["指标"]: (str(r["值"]), r["单位"]) for r in confirmed}
        old = {r.get("指标"): (r.get("值"), r.get("单位")) for r in previous if r.get("周次") == week}
        if current == old:
            return
        rows.extend(confirmed)
        rows.sort(key=lambda r: (r["周次"], r["指标"]))
        with tempfile.TemporaryDirectory(prefix=".历史-", dir=p.parent) as tmp:
            staged = Path(tmp) / p.name
            with staged.open("w", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(f, fieldnames=["周次", "指标", "值", "单位", "生成时间"], extrasaction="ignore")
                w.writeheader()
                w.writerows(rows)
            os.replace(staged, p)


def compute(cfg, dept_dir, week, snapshot=None, history=None):
    sources, meta, issues = load_sources(cfg, dept_dir, allow_missing=True, snapshot=snapshot)
    n = max(2, int(cfg["趋势周数"]))
    weeks = weeks_back(week, n)
    prev = weeks[-2]
    mon, sun = week_range(week)
    counted = {name: df.loc[df["_周"].isin([week, prev])].groupby(["_文件", "_周"]).size().to_dict()
               for name, df in sources.items()}
    for item in meta:
        counts = counted.get(item["数据源"], {})
        item["本周行数"] = int(counts.get((item["文件"], week), 0))
        item["上周行数"] = int(counts.get((item["文件"], prev), 0))
    history = read_history(dept_dir) if history is None else history
    coverage = {name: set(df["_周"]) for name, df in sources.items()}
    for name, df in sources.items():
        wk = df[df["_周"] == week]
        if len(wk) == 0:
            issues.append(f"数据源「{name}」本周（{week}）没有任何数据行，请确认文件是否已放入")
        else:
            days_now = wk["_日期"].nunique()
            before = [df[df["_周"] == w]["_日期"].nunique() for w in weeks_back(week, 5)[:-1]]
            before = sorted(x for x in before if x)
            typical = before[len(before) // 2] if before else 0
            if typical and days_now < typical:
                issues.append(f"数据源「{name}」本周只有 {days_now} 天有数据（往常每周 {typical} 天，最后一天 {max(wk['_日期'])}），"
                              f"本周可能不完整")

    if all((df["_周"] == week).sum() == 0 for df in sources.values()):
        last = max((max(df["_周"]) for df in sources.values() if len(df)), default=None)
        if last is None:
            raise ConfigError(f"{week} 没有任何有效日期，请核对源文件的日期列及格式。")
        raise ConfigError(f"{week}（{mon} ~ {sun}）在所有数据源里都没有数据。请先把本周的文件放进 01_原始数据；"
                          f"现有数据最新到 {last}。")
    per_week = {}   # 指标名 -> {周: 值(已换算、按小数位取整)}
    raw_week = {}   # 指标名 -> {周: 未换算的原值}（公式指标用它算，避免取整误差）
    origins = {}
    used_hist = []
    bad_nums = {}
    for m in cfg["指标"]:
        if "公式" in m:
            continue
        name, src = m["名称"], m["数据源"]
        df = apply_filter(sources[src], m.get("筛选"), f"指标「{name}」")
        vals, raws, provenance = {}, {}, {}
        for w in weeks:
            if w in coverage[src]:
                v, bad = aggregate(df[df["_周"] == w], m, f"指标「{name}」")
                if bad and w == week:
                    bad_nums[name] = bad
                vals[w], raws[w] = scale(m, v), v
                provenance[w] = ("源表缺有效值" if v is None else "源表") + f"：{src}"
            elif w != week and (w, name) in history:
                provenance[w] = "历史台账"
                vals[w] = history[(w, name)]
                raws[w] = vals[w] * (m.get("换算") or 1)
                used_hist.append(f"{name}·{w}")
            else:
                vals[w] = raws[w] = None
                provenance[w] = f"该周无源数据：{src}"
        per_week[name], raw_week[name], origins[name] = vals, raws, provenance
    for m in calculation_order(cfg["指标"]):
        if "公式" not in m:
            continue
        refs = formula_names(m["公式"])
        vals, raws, provenance = {}, {}, {}
        for w in weeks:
            v = eval_formula(m["公式"], {r: raw_week.get(r, {}).get(w) for r in refs})
            vals[w], raws[w] = scale(m, v), v
            dep = [origins[r][w] for r in refs]
            provenance[w] = "公式不可计算" if v is None else ("公式·含历史台账" if any("历史台账" in s for s in dep) else "公式")
        per_week[m["名称"]], raw_week[m["名称"]], origins[m["名称"]] = vals, raws, provenance
    for name, bad in bad_nums.items():
        issues.append(f"指标「{name}」本周有 {bad} 个值缺失或无效，已排除（请核对原始数据）")
    if used_hist:
        issues.append("以下数值来自以往周报的历史记录（原始数据里已没有这些周）：" + "、".join(used_hist[:10])
                      + ("等" if len(used_hist) > 10 else ""))

    thr = float(cfg["异常阈值"])
    thr_pp = float(cfg.get("百分点阈值", 5)) / 100
    metrics, anomalies = [], []
    for m in cfg["指标"]:
        name = m["名称"]
        cur, last = per_week[name][week], per_week[name][prev]
        chg = None if cur is None or last is None else cur - last
        rate = None if chg is None or not last else chg / abs(last)
        direction = m.get("方向", "越大越好")
        target = m.get("目标")
        judge = "不可比较" if chg is None else "持平"
        moved = (chg is not None and abs(chg) >= 0.0005) if m.get("显示") == "百分比" else (chg is not None and (chg != 0 if last == 0 else abs(rate) >= 0.005))
        if moved:
            up = chg > 0
            judge = ("好转" if up else "变差") if direction == "越大越好" else \
                    ("变差" if up else "好转") if direction == "越小越好" else ("上升" if up else "下降")
        hit = None
        if target is not None and cur is not None:
            hit = cur >= target if direction != "越小越好" else cur <= target
        item = {"名称": name, "单位": m.get("单位", ""), "显示": m.get("显示", "数值"), "小数": int(m.get("小数", 2)),
                "方向": direction, "本周": cur, "上周": last, "变化": None if chg is None else round(chg, 6),
                "变化率": None if rate is None else round(rate, 6), "目标": target, "达标": hit, "判定": judge,
                "本周来源": origins[name][week], "上周来源": origins[name][prev],
                "口径": describe(m), "出图": m.get("出图", True), "趋势": {"周": weeks, "值": [per_week[name][w] for w in weeks]}}
        metrics.append(item)
        if item["显示"] == "百分比":
            if chg is not None and abs(chg) >= thr_pp:
                anomalies.append({"指标": name, "类型": "波动",
                                  "说明": f"较上周 {chg * 100:+.1f}个百分点（阈值 ±{thr_pp * 100:.0f}个百分点）"})
        elif rate is not None and abs(rate) >= thr:
            anomalies.append({"指标": name, "类型": "波动", "说明": f"较上周 {rate * 100:+.1f}%（阈值 ±{thr * 100:.0f}%）"})
        if hit is False:
            anomalies.append({"指标": name, "类型": "未达标",
                              "说明": f"本周 {show(item, cur)}，目标 {show(item, target)}"})
        if cur is None:
            anomalies.append({"指标": name, "类型": "无数据", "说明": "本周没有数据"})

    groups = []
    for g in cfg.get("分组对比") or []:
        m = next(x for x in cfg["指标"] if x["名称"] == g["指标"])
        df = apply_filter(sources[m["数据源"]], m.get("筛选"), f"分组对比「{g.get('名称')}」")
        col = g["分组列"]
        if col not in df.columns:
            raise ConfigError(f"分组对比「{g.get('名称')}」的分组列「{col}」不存在")
        period_rows = df.loc[df["_周"].isin([week, prev])]
        labels = period_rows[col].astype("string").str.strip().replace("", "（空）").fillna("（空）")

        def by_group(key, subset, m=m):
            def value(w):
                if w not in coverage[m["数据源"]]:
                    return None
                return scale(m, aggregate(subset[subset["_周"] == w], m, "分组")[0])
            c, p = value(week), value(prev)
            d = None if c is None or p is None else round(c - p, 6)
            return {"项": key, "本周": c, "上周": p, "变化": d,
                    "变化率": None if d is None or not p else round(d / abs(p), 6)}

        rows = [by_group(key, rows) for key, rows in period_rows.groupby(labels, sort=False)]
        rows.sort(key=lambda r: (r["本周"] is None, -(r["本周"] or 0), r["项"]))
        top = int(g.get("前N", 8))
        shown, rest = rows[:top], rows[top:]
        other = None
        if rest:
            excluded = {r["项"] for r in rest}
            other = by_group(f"其他（{len(rest)} 项）", period_rows[labels.isin(excluded)])
        movers = sorted([r for r in rows if r["变化"] is not None], key=lambda r: -abs(r["变化"]))[:3]
        groups.append({"名称": g.get("名称") or f"按{col}的{m['名称']}", "分组列": col, "指标": m["名称"],
                       "单位": m.get("单位", ""), "小数": int(m.get("小数", 2)), "显示": m.get("显示", "数值"),
                       "明细": shown, "其他": other, "变化最大": movers})

    return {
        "标题": cfg["标题"], "部门": cfg["部门"], "汇报对象": cfg.get("汇报对象", ""),
        "周次": week, "上周": prev, "日期范围": f"{mon} ~ {sun}",
        "生成时间": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "指标": metrics, "分组": groups, "异常": anomalies, "数据质量": issues, "数据来源": meta,
        "异常阈值": thr, "关注指标": cfg.get("关注指标") or [m["名称"] for m in metrics][:6],
    }


def describe(m):
    if "公式" in m:
        s = f"公式：{m['公式']}"
    else:
        s = f"{m['数据源']}·{m['计算']}" + (f"「{m['列']}」" if m.get("列") else "")
    if m.get("筛选"):
        s += "，筛选 " + "；".join(f"{k}={v}" for k, v in m["筛选"].items())
    if (m.get("换算") or 1) != 1:
        s += f"，÷{m['换算']}"
    return s


def show(item, v, signed=False):
    """按指标的单位/小数显示数值"""
    if v is None:
        return "—"
    if item.get("显示") == "百分比":
        return f"{v * 100:+.1f}%" if signed else f"{v * 100:.1f}%"
    d = int(item.get("小数", 2))
    s = f"{v:+,.{d}f}" if signed else f"{v:,.{d}f}"
    return s + (item.get("单位") or "")


def show_rate(r):
    return "—" if r is None else f"{r * 100:+.1f}%"


def show_change(item):
    """较上周变化：百分比类指标用「个百分点」，其余用变化率"""
    if item.get("显示") == "百分比":
        return "—" if item.get("变化") is None else f"{item['变化'] * 100:+.1f}个百分点"
    if item.get("上周") == 0 and item.get("变化") not in (0, None):
        return show(item, item["变化"], signed=True)  # 零基数不能计算增长率
    return show_rate(item.get("变化率"))


def target_status(m):
    return "" if m["目标"] is None else {True: "达标", False: "未达标", None: "待核实"}[m["达标"]]


# ============================================================ prepare 输出
def make_charts(facts, out_dir):
    from charts import bar_compare, line
    img = os.path.join(out_dir, "图")
    os.makedirs(img, exist_ok=True)
    paths = {"趋势": {}, "分组": {}}
    for i, m in enumerate(facts["指标"], 1):
        vals = m["趋势"]["值"]
        if all(v is None for v in vals) or m.get("出图") is False:
            continue
        weeks = [w.split("-")[1] for w in m["趋势"]["周"]]
        pctmode = m["显示"] == "百分比"
        series = [None if v is None else (v * 100 if pctmode else v) for v in vals]
        unit = "%" if pctmode else m["单位"]
        p = os.path.join(img, f"趋势_{i:02d}.png")
        line(weeks, {m["名称"]: series}, f"{m['名称']} · 近{len(weeks)}周", unit, p,
             decimals=1 if pctmode else m["小数"], size=(6.4, 4.6),
             target=None if m["目标"] is None else (m["目标"] * 100 if pctmode else m["目标"]))
        paths["趋势"][m["名称"]] = os.path.relpath(p, out_dir)
    for i, g in enumerate(facts["分组"], 1):
        rows = g["明细"] + ([g["其他"]] if g["其他"] else [])
        if not rows:
            continue
        pctmode = g["显示"] == "百分比"
        k = 100 if pctmode else 1
        p = os.path.join(img, f"分组_{i:02d}.png")
        bar_compare([r["项"] for r in rows],
                    {f"上周 {facts['上周'].split('-')[1]}": [None if r["上周"] is None else r["上周"] * k for r in rows],
                     f"本周 {facts['周次'].split('-')[1]}": [None if r["本周"] is None else r["本周"] * k for r in rows]},
                    f"{g['名称']} · 本周 vs 上周", "%" if pctmode else g["单位"], p,
                    decimals=1 if pctmode else g["小数"], size=(8.6, 4.4))
        paths["分组"][g["名称"]] = os.path.relpath(p, out_dir)
    facts["图表"] = paths


def write_workbook(facts, out_dir):
    import pandas as pd
    from tables import save_excel
    ms = facts["指标"]
    summary = pd.DataFrame([{"指标": m["名称"], "单位": "%" if m["显示"] == "百分比" else m["单位"],
                             "本周": None if m["本周"] is None else (m["本周"] * 100 if m["显示"] == "百分比" else m["本周"]),
                             "上周": None if m["上周"] is None else (m["上周"] * 100 if m["显示"] == "百分比" else m["上周"]),
                             "变化率": None if m["显示"] == "百分比" else m["变化率"],
                             "变化(个百分点)": (None if m["变化"] is None else round(m["变化"] * 100, 2)) if m["显示"] == "百分比" else None,
                             "判定": m["判定"],
                             "目标": None if m["目标"] is None else (m["目标"] * 100 if m["显示"] == "百分比" else m["目标"]),
                             "是否达标": target_status(m),
                             "本周来源": m["本周来源"], "上周来源": m["上周来源"], "口径": m["口径"]} for m in ms])
    weeks = ms[0]["趋势"]["周"] if ms else []
    trend = pd.DataFrame([{"指标": m["名称"], **{w: v for w, v in zip(m["趋势"]["周"], m["趋势"]["值"])}} for m in ms],
                         columns=["指标"] + weeks)
    grows = []
    for g in facts["分组"]:
        for r in g["明细"] + ([g["其他"]] if g["其他"] else []):
            grows.append({"分组": g["名称"], "项": r["项"], "本周": r["本周"], "上周": r["上周"], "变化": r["变化"], "变化率": r["变化率"]})
    sheets = {"指标汇总": summary, "近期趋势": trend,
              "分组对比": pd.DataFrame(grows, columns=["分组", "项", "本周", "上周", "变化", "变化率"]),
              "异常": pd.DataFrame(facts["异常"], columns=["指标", "类型", "说明"]),
              "数据质量": pd.DataFrame({"事项": facts["数据质量"] or ["未发现问题"]}),
              "数据来源": pd.DataFrame(facts["数据来源"])}
    path = os.path.join(out_dir, f"数据_{facts['部门']}_{facts['周次']}.xlsx")
    save_excel(path, sheets, titles={"指标汇总": f"{facts['标题']} · {facts['周次']}（{facts['日期范围']}）"},
               notes={"指标汇总": [f"生成时间 {facts['生成时间']}；百分比类指标的本周/上周已乘 100。本表由 weekly.py 按配置自动计算，可追溯到「数据来源」。"]},
               pct_cols=["变化率"])
    return path


def write_facts_md(facts, out_dir):
    L = [f"# {facts['标题']} · {facts['周次']}（{facts['日期范围']}）数字摘要",
         "", "写结论只能用本文件里的数字；数字照抄（含单位），不要自己换算或估算。",
         "百分比类指标的变化用「个百分点」表示。", "", "## 指标（本周 / 上周 / 较上周 / 判定）"]
    for m in facts["指标"]:
        t = f"，目标 {show(m, m['目标'])}（{target_status(m)}）" if m["目标"] is not None else ""
        L.append(f"- {m['名称']}：{show(m, m['本周'])} / {show(m, m['上周'])} / {show_change(m)} / {m['判定']}{t}"
                 f"；本周来源 {m['本周来源']}；上周来源 {m['上周来源']}")
    L.append("\n## 近期趋势")
    for m in facts["指标"]:
        L.append(f"- {m['名称']}：" + "，".join(f"{w.split('-')[1]} {show(m, v)}" for w, v in zip(m["趋势"]["周"], m["趋势"]["值"])))
    for g in facts["分组"]:
        L.append(f"\n## {g['名称']}（本周 / 上周 / 变化率）")
        for r in g["明细"] + ([g["其他"]] if g["其他"] else []):
            L.append(f"- {r['项']}：{show(g, r['本周'])} / {show(g, r['上周'])} / {show_rate(r['变化率'])}")
        if g["变化最大"]:
            L.append("- 变化最大：" + "；".join(f"{r['项']} {show(g, r['变化'], True)}" for r in g["变化最大"]))
    L.append("\n## 异常（需要在 结论.json 的「异常说明」里逐条写原因推测）")
    L += [f"- {a['指标']}【{a['类型']}】{a['说明']}" for a in facts["异常"]] or ["- 无"]
    L.append("\n## 数据质量（会原样放进 PPT 的「数据说明」页）")
    L += [f"- {x}" for x in facts["数据质量"]] or ["- 未发现问题"]
    L.append("\n## 数据来源")
    L += [f"- {s['数据源']}：{s['文件']}，本周 {s['本周行数']} 行 / 上周 {s['上周行数']} 行；"
          f"全部 {s['有效行数']} 行，{s['日期范围']}" for s in facts["数据来源"]]
    L += ["", "## 下一步", "编辑同目录的 结论.json：", "- 核心结论：保留或替换 1~3 个指标引用，比较方式为 本周、环比 或 目标。程序从当前事实快照组成句子，不用抄数字；旧的自由文本仅校验数字范围，不证明归属。",
          "- 异常说明：上面每个异常指标写一句原因推测，不确定就写「原因待确认」；",
          "- 下周关注：不超过 3 条。", "改完运行 review；需要锁定预审内容时用 render --expect-review <预审编号>。"]
    p = os.path.join(out_dir, "facts.md")
    with open(p, "w", encoding="utf-8") as f:
        f.write("\n".join(L) + "\n")
    return p


def report_dir(dept, week):
    return state.safe_child(dept, f"03_周报/{week}")


def live_history(cfg, dept, week):
    relevant = set(weeks_back(week, max(2, int(cfg["趋势周数"])))) - {week}
    names = {m["名称"] for m in cfg["指标"] if "公式" not in m}
    return {(w, n): v for (w, n), v in read_history(dept).items() if w in relevant and n in names}


def measured(cfg, dept, week):
    history = live_history(cfg, dept, week)
    with state.captured(cfg, dept, history, find_files) as snap:
        try:
            facts = compute(cfg, dept, week, snapshot=snap, history=history)
        except ConfigError as exc:
            return snap.manifest, None, str(exc)
    facts["输入清单"] = snap.manifest
    return snap.manifest, facts, None


def prepared_assets(facts):
    mats = facts.get("准备文件")
    if not isinstance(mats, dict) or not isinstance(mats.get("数据"), str) or not isinstance(mats.get("文件"), dict):
        raise state.StateError("这份旧稿没有文件核对清单，请重跑 prepare")
    xlsx = mats["数据"]
    if Path(xlsx).name != xlsx or not xlsx.endswith(".xlsx"):
        raise state.StateError("准备稿数据表的文件名不对，请重跑 prepare")
    charts = [p for group in facts["图表"].values() for p in group.values()]
    return xlsx, [xlsx, *charts], mats["文件"]


def cmd_prepare(a):
    week = norm_week(a.week) if a.week else default_week()
    cfg = load_config(a.dept_dir, a.config)
    _, facts, problem = measured(cfg, a.dept_dir, week)
    if facts is None:
        raise ConfigError(problem)
    out_dir = report_dir(a.dept_dir, week)
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".准备-", dir=out_dir) as tmp:
        stage = Path(tmp)
        make_charts(facts, stage)
        xlsx = Path(write_workbook(facts, stage)).name
        names = [xlsx] + [p for group in facts["图表"].values() for p in group.values()]
        facts["准备文件"] = {"数据": xlsx, "文件": state.gather(stage, names)}
        write_facts_md(facts, stage)
        state.atomic_json(stage / "配置快照.json", cfg)
        state.atomic_json(stage / "facts.json", facts)
        for name in [*names, "facts.md", "配置快照.json", "facts.json"]:
            dst = state.safe_child(out_dir, name)
            dst.parent.mkdir(parents=True, exist_ok=True)
            os.replace(stage / name, dst)
    concl = out_dir / "结论.json"
    if not concl.exists() or a.reset:
        tpl = {"核心结论": suggested_claims(facts),
               "异常说明": {x["指标"]: "原因待确认" for x in facts["异常"]},
               "下周关注": [""]}
        state.atomic_json(concl, tpl)
    print(f"周次：{week}（{facts['日期范围']}），对比上周 {facts['上周']}")
    print(f"输出目录：{out_dir}")
    print(f"  数据表：{xlsx}；图表 {len(names) - 1} 张")
    print(f"  异常 {len(facts['异常'])} 项；数据质量提示 {len(facts['数据质量'])} 项")
    print(f"下一步：读 {out_dir / 'facts.md'}，必要时改写结论，再用 review 预审。此工作稿尚未交付。")


def metric_changes(old, current):
    prev = {m["名称"]: m for m in old["指标"]}
    now = {m["名称"]: m for m in current["指标"]}
    result = []
    for n in dict.fromkeys([*prev, *now]):
        a, b = prev.get(n), now.get(n)
        fields = [k for k in ("本周", "上周", "单位", "显示", "小数", "口径", "目标", "方向")
                  if a is not None and b is not None and a.get(k) != b.get(k)]
        if a is None or b is None or fields:
            result.append({"指标": n, "状态": "新增" if a is None else "移除" if b is None else "变更",
                           "变动字段": fields,
                           "原本周": show(a, a["本周"]) if a is not None else None,
                           "新本周": show(b, b["本周"]) if b is not None else None,
                           "原上周": show(a, a["上周"]) if a is not None else None,
                           "新上周": show(b, b["上周"]) if b is not None else None})
    return result


def cmd_reconcile(a):
    _, old = prepared(a)
    expected = old.get("输入清单")
    if not expected:
        raise state.StateError("旧稿没有输入清单，请先重新 prepare；不影响已交付的旧文件")
    cfg = load_config(a.dept_dir, a.config)
    manifest, current, problem = measured(cfg, a.dept_dir, old["周次"])
    changed, files = state.compare(expected, manifest)
    before = {(x["数据源"], x["文件"]): x for x in old["数据来源"]}
    after = {(x["数据源"], x["文件"]): x for x in current["数据来源"]} if current is not None else {}
    for item in files:
        key = item["数据源"], item["文件"]
        item["原本周行数"] = before.get(key, {}).get("本周行数")
        item["新本周行数"] = after.get(key, {}).get("本周行数")
    report = {"周次": old["周次"], "状态": "有差异" if changed or files or problem else "一致",
              "其他差异": changed, "源文件差异": files,
              "指标差异": metric_changes(old, current) if current is not None else [], "试算限制": problem}
    if a.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return
    print(f"{old['周次']} · 当前输入与准备稿：{report['状态']}")
    for record in report["源文件差异"]:
        before, after = (record[x] for x in ("原本周行数","新本周行数"))
        changes = f"（本周行数 {before if before is not None else '—'} → {after if after is not None else '—'}）"
        print(f"  {record['动作']}：{record['数据源']} · {record['文件']}{changes}")
    for detail in changed:
        print(f"  {detail}")
    for item in report["指标差异"]:
        print(f"  {item['状态']} {item['指标']}：本周 {item['原本周'] or '—'} → {item['新本周'] or '—'}；"
              f"上周 {item['原上周'] or '—'} → {item['新上周'] or '—'}"
              + ("（" + "、".join(item["变动字段"]) + "）" if item["变动字段"] else ""))
    if problem:
        print(f"  暂不能试算：{problem}")
    if report["状态"] == "有差异":
        print("没有修改工作稿。确认新表后先 prepare，再 review 和 render。")


def require_current(a, facts):
    expected = facts.get("输入清单")
    if not expected:
        raise state.StateError("这份旧稿没有输入清单，正式交付前请重新 prepare")
    cfg = load_config(a.dept_dir, a.config)
    history = live_history(cfg, a.dept_dir, facts["周次"])
    latest = state.Inventory(cfg, a.dept_dir, history, find_files).manifest
    changed, files = state.compare(expected, latest)
    if changed or files:
        tips = changed + [f"{r['动作']}「{r['文件']}」" for r in files]
        raise state.StateError("输入已变更，未交付。"
                               "先运行 reconcile 查看差异，再重新 prepare 和 review："
                               + "；".join(tips[:5]))


# ============================================================ render：校验
_SKIP = [r"\d{4}\s*-\s*W\d{1,2}", r"\bW\d{1,2}\b", r"\d{4}[-/年.]\d{1,2}[-/月.]\d{1,2}日?", r"\d{1,2}月\d{1,2}日",
         r"\d{1,2}月", r"\d{4}年", r"第\s*\d+\s*[周名位]", r"\d+\s*[月日号]"]


def allowed_numbers(facts):
    vals = []

    def add(v, item=None):
        if v is None:
            return
        v = float(v)
        vals.append(v)
        if item is not None and item.get("显示") == "百分比":
            vals.append(v * 100)

    for m in facts["指标"]:
        for k in ("本周", "上周", "变化", "目标"):
            add(m[k], m)
            if m[k] is not None:
                add(abs(m[k]), m)
        for v in m["趋势"]["值"]:
            add(v, m)
        if m["变化率"] is not None:
            vals += [m["变化率"] * 100, abs(m["变化率"] * 100)]
    for g in facts["分组"]:
        for r in g["明细"] + ([g["其他"]] if g["其他"] else []):
            for k in ("本周", "上周", "变化"):
                add(r[k], g)
                if r[k] is not None:
                    add(abs(r[k]), g)
            if r["变化率"] is not None:
                vals += [r["变化率"] * 100, abs(r["变化率"] * 100)]
    for s in facts["数据来源"]:
        vals.append(float(s["有效行数"]))
    vals.append(facts["异常阈值"] * 100)
    return vals


def check_numbers(texts, facts):
    allowed = allowed_numbers(facts)
    bad = []
    for t in texts:
        s = str(t)
        for p in _SKIP:
            s = re.sub(p, " ", s)
        for mt in re.finditer(r"[-+]?\d[\d,]*(?:\.\d+)?\s*%?", s):
            raw = mt.group(0).strip()
            is_pct = raw.endswith("%")
            try:
                v = abs(float(raw.rstrip("%").strip().replace(",", "")))
            except ValueError:
                continue
            if not is_pct and v <= 12 and float(v).is_integer():
                continue  # 3 条、5 个仓库 这类小整数不校验
            ok = False
            for a in allowed:
                a = abs(a)
                decs = len(raw.rstrip("%").strip().split(".")[1]) if "." in raw else 0
                tol = max(0.5 * 10 ** (-decs), 0.005 * a) + 1e-9
                if abs(v - a) <= tol:
                    ok = True
                    break
            if not ok:
                bad.append((raw, str(t)))
    return bad


def suggested_claims(facts):
    """按关注指标选取，不把这些默认观察误写成自动推断的业务原因。"""
    ms = {m["名称"]: m for m in facts["指标"]}
    priority = list(dict.fromkeys(list(facts["关注指标"]) + list(ms)))
    return [{"指标": n, "比较": "环比" if ms[n]["上周"] is not None else "本周"}
            for n in priority if n in ms][:3]


def describe_claim(ref, metrics):
    if set(ref) != {"指标", "比较"}:
        raise ConfigError("指标引用仅含「指标」与「比较」两个字段；原因请写在异常说明")
    name, view = ref["指标"], ref["比较"]
    if not isinstance(name, str) or name not in metrics:
        raise ConfigError(f"找不到引用的指标「{name}」，请对照 facts.md")
    if view not in ("本周", "环比", "目标"):
        raise ConfigError(f"「{name}」的比较方式应为 本周 / 环比 / 目标")
    m = metrics[name]
    cur, prev, target = m["本周"], m["上周"], m["目标"]
    if view == "目标" and target is None:
        raise ConfigError(f"「{name}」尚未配置目标，请改选本周或环比")
    if cur is None:
        statement = f"{name}本周缺数" + ("，达标情况待核实" if view == "目标" else "，暂不可比较" if view == "环比" else "")
    else:
        statement = f"{name}本周 {show(m, cur)}"
        if view == "环比":
            if prev is None:
                statement += "；上周缺数，不可比较"
            elif m["显示"] == "百分比":
                statement += f"；较上周 {show_change(m)}"
            elif prev == 0:
                statement += f"；上周为零，变化 {show(m, m['变化'], signed=True)}（不计算增长率）"
            else:
                statement += f"；上周 {show(m, prev)}，环比 {show_rate(m['变化率'])}"
        elif view == "目标":
            statement += f"；目标 {show(m, target)}，{target_status(m)}"
    return {"文本": statement, "依据": "指标引用", "指标": name, "比较": view,
            "本周来源": m.get("本周来源", "旧快照：见数据来源"),
            **({"上周来源": m.get("上周来源", "旧快照：见数据来源")} if view == "环比" else {})}


def stable_facts(facts):
    if "输入清单" not in facts:
        return facts  # 兼容旧稿与已有预审编号
    stable = {k: v for k, v in facts.items() if k not in ("生成时间", "准备文件")}
    stable["数据来源"] = [{k: v for k, v in item.items() if k != "修改时间"}
                        for item in facts["数据来源"]]
    return stable


def read_review(out_dir, facts, require_bound=False):
    p = state.safe_child(out_dir, "结论.json")
    if not os.path.isfile(p):
        raise ConfigError(f"找不到 {p}，先运行 prepare")
    try:
        with open(p, encoding="utf-8") as f:
            c = json.load(f)
    except json.JSONDecodeError as e:
        raise ConfigError(f"结论.json 不是合法 JSON（第 {e.lineno} 行）：{e.msg}")
    if not isinstance(c, dict):
        raise ConfigError("结论.json 须为含「核心结论」的对象")
    raw = c.get("核心结论")
    raw_focus, raw_notes = c.get("下周关注", []), c.get("异常说明", {})
    if not isinstance(raw, list) or not isinstance(raw_focus, list) or not isinstance(raw_notes, dict):
        raise ConfigError("核心结论和下周关注应为列表；异常说明应为指标到文字的对象")
    if any(not isinstance(s, str) for s in raw_focus + list(raw_notes.values())):
        raise ConfigError("下周关注和异常说明只接受文字")
    focus = [s.strip() for s in raw_focus if s.strip()]
    notes = {k: v.strip() for k, v in raw_notes.items()}
    for a in facts["异常"]:
        notes[a["指标"]] = notes.get(a["指标"]) or "原因待确认"
    core, errs = [], []
    ms = {m["名称"]: m for m in facts["指标"]}
    for i, x in enumerate(raw, 1):
        if isinstance(x, dict):
            try:
                core.append(describe_claim(x, ms))
            except ConfigError as exc:
                errs.append(f"核心结论第 {i} 条：{exc}")
        elif isinstance(x, str):
            s = x.strip()
            if not s:
                continue
            if len(s) > 60:
                errs.append(f"核心结论太长（{len(s)} 字，限 60）：{s[:30]}…")
            core.append({"文本": s, "依据": "人工文字"})
        else:
            errs.append(f"核心结论第 {i} 条应为指标引用或文字")
    if not 1 <= len(core) <= 3:
        errs.append(f"「核心结论」要写 1~3 条，现在是 {len(core)} 条")
    if require_bound:
        manual = [str(i) for i, r in enumerate(core, 1) if r["依据"] == "人工文字"]
        if manual:
            errs.append("本次要求核心结论全部引用指标，请将第 " + "、".join(manual) + " 条人工文字改为指标引用")
    if len(focus) > 3:
        errs.append("「下周关注」不超过 3 条")
    prose = [v["文本"] for v in core if v["依据"] == "人工文字"] + focus + list(notes.values())
    for number, text in check_numbers(prose, facts):
        errs.append(f"数字「{number}」在本周数据里找不到（出自：{text[:40]}）——请照抄 facts.md 里的数字")
    if errs:
        raise ConfigError("结论.json 需要修改：\n  - " + "\n  - ".join(errs))
    # 绑定预审时的事实与措辞，不是原始文件签名、审批身份或审计签章。
    ref = state.digest([stable_facts(facts), core, notes, focus])[:16]
    return {"周次": facts["周次"], "预审编号": ref, "核心结论": core, "异常说明": notes,
            "下周关注": focus, "数据质量": facts["数据质量"],
            "人工文字说明": "自由文本仅检查数字范围，不核实指标归属、因果或行动建议。"}


def load_conclusions(out_dir, facts):
    review = read_review(out_dir, facts)
    return [v["文本"] for v in review["核心结论"]], review["异常说明"], review["下周关注"]


def prepared(a):
    week = norm_week(a.week) if a.week else default_week()
    out_dir = report_dir(a.dept_dir, week)
    fp = state.safe_child(out_dir, "facts.json")
    if not os.path.isfile(fp):
        raise ConfigError(f"{week} 还没有 prepare（找不到 {fp}）")
    try:
        with open(fp, encoding="utf-8") as f:
            facts = json.load(f)
    except (UnicodeError, json.JSONDecodeError) as exc:
        raise ConfigError(f"{week} 的事实快照无法读取，请重跑 prepare") from exc
    if not isinstance(facts, dict) or facts.get("周次") != week or not all(
        isinstance(facts.get(key), list) for key in ("指标", "分组", "异常", "数据来源", "数据质量")
    ):
        raise ConfigError(f"事实快照不属于 {week} 或字段不完整，请重跑 prepare")
    return out_dir, facts


def cmd_review(a):
    out_dir, facts = prepared(a)
    review = read_review(out_dir, facts, a.require_bound)
    if a.json:
        print(json.dumps(review, ensure_ascii=False, indent=2))
        return
    print(f"{review['周次']} · 结论预审 {review['预审编号']}")
    for i, row in enumerate(review["核心结论"], 1):
        print(f"{i}. [{row['依据']}] {row['文本']}")
        if "本周来源" in row:
            print("   " + "；".join(f"{k} {row[k]}" for k in ("本周来源", "上周来源") if k in row))
    print(review["人工文字说明"])
    for n, reason in review["异常说明"].items():
        print(f"  异常·{n}：{reason}")
    for action in review["下周关注"]:
        print(f"  下周：{action}")
    for issue in review["数据质量"]:
        print(f"  待核对：{issue}")



# ============================================================ render：PPT
def _font(run, size=None, bold=None, color=None, name="WenQuanYi Zen Hei"):
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.util import Pt
    f = run.font
    f.name = name
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", name)
    if size:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color:
        f.color.rgb = RGBColor.from_string(color)


def _text(slide, x, y, w, h, text, size=14, bold=False, color=DARK, align=None, anchor=None, wrap=True):
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = Inches(0.05)
    if anchor:
        tf.vertical_anchor = {"middle": MSO_ANCHOR.MIDDLE, "top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align:
            p.alignment = {"center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "left": PP_ALIGN.LEFT}[align]
        segs = ln if isinstance(ln, list) else [(ln, {})]
        for seg, st in segs:
            r = p.add_run()
            r.text = seg
            _font(r, st.get("size", size), st.get("bold", bold), st.get("color", color))
    return tb


def _rect(slide, x, y, w, h, fill, line=None):
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line:
        s.line.color.rgb = RGBColor.from_string(line)
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def _pic(slide, path, x, y, max_w, max_h):
    from PIL import Image
    from pptx.util import Inches
    with Image.open(path) as im:
        iw, ih = im.size
    r = min(max_w / iw, max_h / ih)
    w, h = iw * r, ih * r
    slide.shapes.add_picture(path, Inches(x + (max_w - w) / 2), Inches(y + (max_h - h) / 2), Inches(w), Inches(h))


def _table(slide, x, y, w, rows, col_w, header_fill=BLUE, size=11, row_h=0.4):
    from pptx.dml.color import RGBColor
    from pptx.util import Inches
    nr, nc = len(rows), len(rows[0])
    shp = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    t = shp.table
    tot = sum(col_w)
    for j, cw in enumerate(col_w):
        t.columns[j].width = Inches(w * cw / tot)
    for i in range(nr):
        t.rows[i].height = Inches(row_h)
        for j in range(nc):
            cell = t.cell(i, j)
            val = rows[i][j]
            color = None
            if isinstance(val, tuple):
                val, color = val
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = str(val)
            _font(r, size, i == 0, "FFFFFF" if i == 0 else (color or DARK))
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(header_fill if i == 0 else ("FFFFFF" if i % 2 else LIGHT))
    return shp


class Deck:
    def __init__(self, facts):
        from pptx import Presentation
        from pptx.util import Inches
        self.f = facts
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)
        self.n = 0

    def slide(self, title, subtitle=None):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        self.n += 1
        _rect(s, 0, 0, 0.14, 7.5, BLUE)
        _text(s, 0.5, 0.3, 10.5, 0.6, title, size=24, bold=True)
        if subtitle:
            _text(s, 0.5, 0.88, 12, 0.4, subtitle, size=12, color="595959")
        _rect(s, 0.5, 1.3, 12.33, 0.03, "D9D9D9")
        foot = f"{self.f['部门']} · {self.f['周次']}（{self.f['日期范围']}）"
        _text(s, 0.5, 7.02, 7, 0.35, foot, size=9, color=GRAY)
        _text(s, 8.3, 7.02, 4.5, 0.35, f"{MARK}　{self.n}", size=9, color=GRAY, align="right")
        return s

    def save(self, path):
        self.prs.save(path)


def render_deck(facts, core, notes, focus, out_dir, manual_lines=()):
    f = facts
    d = Deck(f)
    ms = {m["名称"]: m for m in f["指标"]}

    # 1 封面
    s = d.prs.slides.add_slide(d.prs.slide_layouts[6])
    d.n += 1
    _rect(s, 0, 0, 13.333, 7.5, "FFFFFF")
    _rect(s, 0, 0, 0.35, 7.5, BLUE)
    _rect(s, 1.0, 3.55, 1.2, 0.06, GREEN)
    _text(s, 1.0, 2.2, 11, 1.2, f["标题"], size=40, bold=True)
    _text(s, 1.0, 3.8, 11, 0.6, f"{f['周次']}　{f['日期范围']}", size=20, color="404040")
    sub = f"{f['部门']}" + (f"　汇报对象：{f['汇报对象']}" if f.get("汇报对象") else "") + f"　生成于 {f['生成时间']}"
    _text(s, 1.0, 4.5, 11, 0.5, sub, size=14, color=GRAY)
    _text(s, 1.0, 6.7, 11, 0.4, MARK, size=11, color=ORANGE, bold=True)

    # 2 本周结论 + KPI 卡片
    explanation = (f"第 {'、'.join(map(str, manual_lines))} 条为人工表述，数字归属需人工核实" if manual_lines
                   else "指标结论取自本期快照")
    s = d.slide("本周结论", f"对比上周 {f['上周']}；{explanation}")
    y = 1.55
    for i, c in enumerate(core, 1):
        _rect(s, 0.5, y, 0.5, 0.5, BLUE)
        _text(s, 0.5, y, 0.5, 0.5, str(i), size=18, bold=True, color="FFFFFF", align="center", anchor="middle")
        _text(s, 1.15, y - 0.02, 11.6, 0.56, c, size=17, bold=True, anchor="middle")
        y += 0.72
    cards = [ms[n] for n in f["关注指标"] if n in ms][:6]
    if cards:
        n = len(cards)
        gap = 0.2
        w = (12.33 - gap * (n - 1)) / n
        y0 = 4.0
        for i, m in enumerate(cards):
            x = 0.5 + i * (w + gap)
            _rect(s, x, y0, w, 2.7, LIGHT, "E3E7ED")
            _text(s, x + 0.15, y0 + 0.15, w - 0.3, 0.4, m["名称"], size=13, color="595959")
            val = show(m, m["本周"])
            _text(s, x + 0.15, y0 + 0.6, w - 0.3, 0.8, val, size=26 if len(val) <= 9 else 20, bold=True)
            col = GREEN if m["判定"] == "好转" else ORANGE if m["判定"] == "变差" else GRAY
            arrow = "" if m["变化"] is None else "▲" if m["变化"] > 0 else "▼" if m["变化"] < 0 else "■"
            _text(s, x + 0.15, y0 + 1.45, w - 0.3, 0.4, f"较上周 {arrow} {show_change(m)}", size=13, bold=True, color=col)
            _text(s, x + 0.15, y0 + 1.85, w - 0.3, 0.35, f"上周 {show(m, m['上周'])}", size=11, color=GRAY)
            if m["目标"] is not None:
                _text(s, x + 0.15, y0 + 2.2, w - 0.3, 0.35, f"目标 {show(m, m['目标'])}　{target_status(m)}",
                      size=11, color=GRAY if m["达标"] is None else GREEN if m["达标"] else ORANGE)

    # 3 趋势（每页 2 张）
    trend = [(n, p) for n, p in f["图表"]["趋势"].items()]
    for i in range(0, len(trend), 2):
        pair = trend[i:i + 2]
        s = d.slide("关键指标趋势", f"近 {len(f['指标'][0]['趋势']['周'])} 周，最后一个点为本周")
        for j, (name, p) in enumerate(pair):
            _pic(s, os.path.join(out_dir, p), 0.5 + j * 6.25, 1.55, 6.0 if len(pair) == 2 else 12.3, 5.3)

    # 4 分组对比（每页 1 张 + 变化最大）
    for g in f["分组"]:
        p = f["图表"]["分组"].get(g["名称"])
        if not p:
            continue
        s = d.slide(g["名称"], f"本周 vs 上周；按本周{g['指标']}从高到低")
        _pic(s, os.path.join(out_dir, p), 0.5, 1.55, 8.6, 5.3)
        _rect(s, 9.4, 1.7, 3.43, 4.9, LIGHT, "E3E7ED")
        _text(s, 9.6, 1.85, 3.1, 0.4, "变化最大", size=15, bold=True)
        yy = 2.4
        for r in g["变化最大"]:
            up = (r["变化"] or 0) > 0
            _text(s, 9.6, yy, 3.1, 0.4, r["项"], size=13, bold=True)
            _text(s, 9.6, yy + 0.38, 3.1, 0.4, f"{show(g, r['变化'], True)}（{show_rate(r['变化率'])}）", size=12,
                  color=GREEN if up else ORANGE)
            yy += 0.95
        if not g["变化最大"]:
            _text(s, 9.6, yy, 3.1, 0.4, "无可比数据", size=12, color=GRAY)

    # 5 异常与说明
    s = d.slide("异常与说明", f"波动阈值 ±{f['异常阈值'] * 100:.0f}%；未达标、无数据也列在这里")
    if f["异常"]:
        rows = [["指标", "类型", "本周", "上周", "较上周", "说明"]]
        for a in f["异常"][:10]:
            m = ms.get(a["指标"], {})
            col = ORANGE if a["类型"] != "波动" or m.get("判定") == "变差" else GREEN
            rows.append([a["指标"], (a["类型"], col), show(m, m.get("本周")), show(m, m.get("上周")),
                         (show_change(m) if m else "—", col), notes.get(a["指标"], "原因待确认")])
        _table(s, 0.5, 1.6, 12.33, rows, [2.2, 1.2, 1.7, 1.7, 1.3, 5.2], size=12, row_h=0.46)
        if len(f["异常"]) > 10:
            _text(s, 0.5, 6.6, 12, 0.35, f"另有 {len(f['异常']) - 10} 项见 数据表「异常」页", size=11, color=GRAY)
    else:
        _text(s, 0.5, 3.2, 12.33, 0.8, "本周没有超出阈值的异常", size=24, color=GREEN, bold=True, align="center")

    # 6 下周关注 + 数据说明
    s = d.slide("下周关注与数据说明")
    _text(s, 0.5, 1.55, 6, 0.45, "下周关注", size=17, bold=True, color=BLUE)
    _text(s, 0.5, 2.1, 6, 4.5, [f"{i}. {x}" for i, x in enumerate(focus, 1)] or ["（无）"], size=15)
    _rect(s, 6.9, 1.55, 5.93, 5.2, LIGHT, "E3E7ED")
    _text(s, 7.1, 1.7, 5.5, 0.45, "数据说明（存疑项）", size=15, bold=True, color=ORANGE)
    q = f["数据质量"] or ["未发现数据问题"]
    _text(s, 7.1, 2.2, 5.5, 4.4, [f"· {x}" for x in q[:8]], size=11.5, color="404040")

    # 主报告不裁掉后台账所需的来源；分页给足空间，原始长文件名仍在 Excel。
    def paged(title, subtitle, header, contents, widths):
        batch = 8
        totals = max(1, math.ceil(len(contents) / batch))
        for i in range(totals):
            suffix = f"（{i + 1}/{totals}）" if totals > 1 else ""
            slide = d.slide(title + suffix, subtitle)
            page = contents[i * batch:(i + 1) * batch]
            _table(slide, 0.5, 1.55, 12.33, [header, *page], widths, size=12, row_h=0.58)

    def compact(value, limit):
        value = str(value)
        return value if len(value) <= limit else value[:limit // 2] + "…" + value[-(limit // 2):]

    has_week_counts = all("本周行数" in x and "上周行数" in x for x in f["数据来源"])
    header = ["数据源", "文件", "本周 / 上周行数" if has_week_counts else "有效行数", "日期范围"]
    rows = [[compact(x["数据源"], 16), compact(x["文件"], 58),
             f"{x['本周行数']:,} / {x['上周行数']:,}" if has_week_counts else f"{x['有效行数']:,}",
             x["日期范围"]] for x in f["数据来源"]]
    paged("收表与覆盖", "展示可读日期的数据行数，不代表上游已报齐；完整文件路径见同版 Excel。",
          header, rows, [1.6, 5.5, 2.0, 3.23])
    paged("指标口径", "本周指标取自本期源数据；历史回填、筛选细节见同版 Excel。",
          ["指标", "口径"], [[compact(m["名称"], 23), compact(m["口径"], 105)] for m in f["指标"]], [2.9, 9.43])

    name = f"周报_{f['部门']}_{f['周次']}.pptx"
    path = os.path.join(out_dir, name)
    d.save(path)
    return path


def convert_weekly(pptx):
    office = os.path.join(os.path.dirname(HERE), "office2pdf.py")
    stamp = os.path.join(os.path.dirname(HERE), "stamp_internal.py")
    try:
        r = subprocess.run([sys.executable, office, str(pptx), "--keep"], capture_output=True, text=True, timeout=180)
    except subprocess.TimeoutExpired as exc:
        raise ConfigError("转 PDF 超时（>180 秒）；保留上次正式版") from exc
    pdf = Path(pptx).with_suffix(".pdf")
    if r.returncode != 0 or not pdf.is_file():
        raise ConfigError("转 PDF 失败；保留上次正式版：" + (r.stderr or r.stdout)[-400:])
    if not os.path.isfile(stamp):
        raise ConfigError("缺少内部标注工具；保留上次正式版")
    try:
        stamped = subprocess.run([sys.executable, stamp, str(pdf)], capture_output=True, text=True, timeout=120)
    except subprocess.TimeoutExpired as exc:
        raise ConfigError("内部标注超时（>120 秒）；保留上次正式版") from exc
    if stamped.returncode or "跳过（缺 " in stamped.stdout or "[ok]" not in stamped.stdout:
        raise ConfigError("内部标注未完成；保留上次正式版：" + (stamped.stderr or stamped.stdout)[-400:])
    return pdf


def cmd_render(a):
    out_dir, facts = prepared(a)
    review = read_review(out_dir, facts, a.require_bound)
    review_id = review["预审编号"]
    if a.expect_review and a.expect_review != review_id:
        raise ConfigError("结论或事实已不同于指定预审版本，未生成文件。请重跑 review 后再交付。")
    core = [row["文本"] for row in review["核心结论"]]
    notes, focus = review["异常说明"], review["下周关注"]
    manual = [i for i, row in enumerate(review["核心结论"], 1) if row["依据"] == "人工文字"]
    if manual:
        print("提示：核心结论含人工表述，数字归属和业务解释需另行核实。")
    if a.no_pdf:
        if facts.get("准备文件"):
            _, names, expected = prepared_assets(facts)
            state.gather(out_dir, names, expected=expected)
        pptx = render_deck(facts, core, notes, focus, out_dir, manual_lines=manual)
        print(f"已生成 PPT 预览（未交付、未写历史）：{pptx}")
        return

    require_current(a, facts)
    xlsx, assets, expected = prepared_assets(facts)
    inputs = state.digest(facts["输入清单"])
    revision = state.revision_dir(out_dir, review_id)
    week = facts["周次"]
    if revision.exists():
        receipt = state.verify_revision(out_dir, week, review_id, expected_inputs=inputs)
        print(f"复用已交付的同一版本：{review_id}")
    else:
        revision.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix=".交付-", dir=revision.parent) as tmp:
            stage = Path(tmp) / "工作"
            staged = Path(tmp) / "交付件"
            stage.mkdir()
            staged.mkdir()
            state.gather(out_dir, assets, destination=stage, expected=expected)
            pptx = render_deck(facts, core, notes, focus, stage, manual_lines=manual)
            pdf = convert_weekly(pptx)
            pptx = Path(pptx)
            for item in (stage / xlsx, pptx, pdf):
                os.replace(item, staged / item.name)
            receipt = state.make_receipt(staged, facts, review_id,
                                         {"报告": pdf.name, "数据": xlsx, "底稿": pptx.name})
            state.atomic_json(staged / state.RECEIPT, receipt)
            # 核对可能在较慢的 Office 转换期间完成的补表或结论修改。
            _, latest = prepared(a)
            if (latest.get("准备文件") != facts["准备文件"]
                    or read_review(out_dir, latest, a.require_bound)["预审编号"] != review_id):
                raise ConfigError("转换期间准备稿或结论有变，未交付。请重新 review")
            require_current(a, facts)
            try:
                os.rename(staged, revision)
            except OSError:
                if not revision.exists():
                    raise
                # 并发同版本只能复用通过字节核对的正式文件，不能覆盖已有目录。
                receipt = state.verify_revision(out_dir, week, review_id, expected_inputs=inputs)
    by_role = {r["类型"]: r["文件"] for r in receipt["文件"]}
    pdf = revision / by_role["报告"]
    txt = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True, timeout=60).stdout \
        if shutil.which("pdftotext") else ""
    pages = txt.count("\f") or "?"
    print(f"完成：{pdf}（{pages} 页）")
    print(f"同版数据表：{revision / by_role['数据']}")
    print(f"回执：{revision / state.RECEIPT}")
    # 旧位置仍可用；版本目录才是一致性交付的权威入口。
    try:
        state.replace_copy(pdf, state.safe_child(out_dir, by_role["报告"]))
        state.replace_copy(revision / by_role["底稿"], state.safe_child(out_dir, "底稿/" + by_role["底稿"]))
        write_history(a.dept_dir, week, facts["指标"])
    except (OSError, state.StateError) as exc:
        print(f"提示：正式版保留完好，兼容副本或历史台账未更新：{exc}")


def cmd_verify(a):
    week = norm_week(a.week) if a.week else default_week()
    out_dir = report_dir(a.dept_dir, week)
    receipt = state.verify_revision(out_dir, week, a.review_id)
    if a.json:
        print(json.dumps(receipt, ensure_ascii=False, indent=2))
    else:
        print(f"{week} / {a.review_id} · PDF、Excel 和底稿均与交付回执一致")
        for f in receipt["文件"]:
            print(f"  {f['类型']}：{f['文件']}")


# ============================================================ check / draft
def cmd_check(a):
    cfg = load_config(a.dept_dir, a.config)
    sources, meta, _issues = load_sources(cfg, a.dept_dir)
    print("配置格式正确。")
    for s in meta:
        print(f"  [{s['数据源']}] {s['文件']}：{s['有效行数']} 行，{s['日期范围']}")
    for name, df in sources.items():
        wk = df.groupby("_周").size().tail(8)
        print(f"  [{name}] 最近各周行数：" + "，".join(f"{k} {v}" for k, v in wk.items()))
    week = norm_week(a.week) if a.week else default_week()
    facts = compute(cfg, a.dept_dir, week)
    print(f"\n{week} 试算（不写文件）：")
    for m in facts["指标"]:
        print(f"  {m['名称']}：本周 {show(m, m['本周'])}，上周 {show(m, m['上周'])}，{show_change(m)}")
    for x in facts["数据质量"]:
        print(f"  ! {x}")


def cmd_draft(a):
    import pandas as pd
    path = a.file if os.path.isabs(a.file) else os.path.join(a.dept_dir, a.file)
    if not os.path.isfile(path):
        raise ConfigError(f"找不到样本文件：{path}")
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        df = _read_csv(path, a.header - 1)
        sheet = 0
    else:
        sheet = a.sheet if a.sheet is not None else 0
        if isinstance(sheet, str) and sheet.isdigit():
            sheet = int(sheet)
        df = pd.read_excel(path, sheet_name=sheet, header=a.header - 1, dtype=object,
                           engine="xlrd" if ext == ".xls" else None)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    date_col, nums, cats = None, [], []
    for c in df.columns:
        s = df[c].dropna()
        if not len(s):
            continue
        num, _bad = to_num(s)
        if num.notna().mean() >= 0.9:
            nums.append(c)
            continue
        if date_col is None and pd.to_datetime(s, errors="coerce").notna().mean() >= 0.9:
            date_col = c
            continue
        k = s.astype(str).nunique()
        if 2 <= k <= 30:
            cats.append(c)
    if date_col is None:
        raise ConfigError("样本里没找到日期列。周报需要按日期分周，请确认文件里有日期列（或用 --header 指定表头行）")
    rel = os.path.relpath(path, a.dept_dir)
    folder, base = os.path.split(rel)
    stem = re.sub(r"[\d\-_.年月日周Ww]+$", "", os.path.splitext(base)[0]) or os.path.splitext(base)[0]
    pattern = os.path.join(folder, f"*{stem}*{os.path.splitext(base)[1]}")
    src = "数据"
    metrics = [{"名称": "记录数", "数据源": src, "计算": "计数", "单位": "条", "小数": 0, "方向": "无"}]
    for c in nums[:5]:
        metrics.append({"名称": f"{c}合计", "数据源": src, "计算": "求和", "列": c, "单位": "", "小数": 1,
                        "方向": "越大越好", "目标": None})
    groups = [{"名称": f"按{c}对比", "指标": metrics[1]["名称"] if len(metrics) > 1 else "记录数", "分组列": c, "前N": 8}
              for c in cats[:2]]
    cfg = {"标题": f"{os.path.basename(os.path.normpath(a.dept_dir))}周报", "部门": os.path.basename(os.path.normpath(a.dept_dir)),
           "汇报对象": "", "数据源": {src: {"文件": pattern, "sheet": sheet, "表头行": a.header, "日期列": date_col}},
           "指标": metrics, "分组对比": groups, "关注指标": [m["名称"] for m in metrics][:4],
           "趋势周数": 8, "异常阈值": 0.2}
    out = os.path.join(a.dept_dir, CONFIG_REL)
    if os.path.exists(out) and not a.force:
        out = os.path.join(a.dept_dir, "05_模板", "周报配置.草稿.json")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    print(f"已生成配置草稿：{out}")
    print(f"  日期列：{date_col}；数字列：{'、'.join(nums) or '无'}；可分组的列：{'、'.join(cats) or '无'}")
    print("  请和用户逐项确认：要看哪些指标（求和/计数/去重计数/平均）、单位与换算（如 ÷10000 → 万元）、"
          "方向（越大越好/越小越好/无）、目标值、按什么分组对比、筛选条件。")
    if out.endswith("草稿.json"):
        print(f"  注意：已有正式配置，草稿没有覆盖它；确认后把草稿内容合并进 {CONFIG_REL}")


def main():
    ap = argparse.ArgumentParser(
        description="数字表格型周报的固定出数工具（可选）。文字为主的周报不要用它。",
        epilog=(
            "正式交付只认 03_周报/<周次>/已交付/<预审编号>/ 里的 PDF 和 Excel，二者同版。\n"
            "周次目录下的 PDF 只是兼容副本，旁边的 Excel 可能已是下一版工作稿，不要搭配发出。\n"
            "回执只检查文件有没有拿错或改过，不证明上游数据正确，也不是电子签名。\n"
            "补表或改数先 reconcile，再 prepare 和 review。过期的预审编号不能 render。\n"
            "render --no-pdf 只是调试，不交付、不写历史。\n"
            "重新 prepare 默认不覆盖已写的结论.json；要覆盖才加 --reset。\n"
            "缺数不是零：源表该周没有行、或数值全缺失，结论里写未知，不要填 0。"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("prepare", "review", "reconcile", "render", "verify", "check"):
        p = sub.add_parser(name)
        p.add_argument("--dept-dir", required=True, help="部门文件夹，如 ~/资材")
        p.add_argument("--week", help="周次，如 2026-W38；不写按默认规则")
        p.add_argument("--config", help="配置文件路径（默认 05_模板/周报配置.json）")
        if name in ("review", "render"):
            p.add_argument("--require-bound", action="store_true", help="要求核心结论全部引用指标；不限制异常说明及下周关注")
        if name in ("review", "reconcile", "verify"):
            p.add_argument("--json", action="store_true", help="输出结构化结果，不改部门文件")
        if name == "verify":
            p.add_argument("--review-id", required=True, help="正式交付版的预审编号")
        if name == "prepare":
            p.add_argument("--reset", action="store_true", help="重新生成参考指标的 结论.json（会覆盖已写的结论）")
        if name == "render":
            p.add_argument("--expect-review", help="可选：只交付与此预审编号相同的快照和结论")
            p.add_argument("--no-pdf", action="store_true", help="只生成 PPT，不转 PDF（调试用）")
    p = sub.add_parser("draft")
    p.add_argument("--dept-dir", required=True)
    p.add_argument("--file", required=True, help="样本数据文件（相对部门文件夹）")
    p.add_argument("--sheet")
    p.add_argument("--header", type=int, default=1)
    p.add_argument("--force", action="store_true", help="覆盖已有的正式配置")
    a = ap.parse_args()
    a.dept_dir = os.path.abspath(os.path.expanduser(a.dept_dir))
    try:
        {"prepare": cmd_prepare, "review": cmd_review, "reconcile": cmd_reconcile,
         "render": cmd_render, "verify": cmd_verify, "check": cmd_check, "draft": cmd_draft}[a.cmd](a)
    except (ConfigError, state.StateError, OSError) as e:
        print(f"【需要处理】{e}")
        sys.exit(2)


if __name__ == "__main__":
    main()
