# -*- coding: utf-8 -*-
"""
费用闸门 cost-gate —— 多人共用 AI 平台的「唯一出网点」
============================================================
作用：
  1. 对 Open WebUI 提供 OpenAI 兼容接口，原样转发到上游模型（默认智谱开放平台）
  2. 按「用户组密钥」识别用户组，调用前检查本月额度，超限拦截
  3. 按实际 usage 计价（人民币），逐条记录调用日志（可追溯）
  4. 自检页  http://<服务器地址>:8031/        连通性、密钥、额度概览
  5. 管理页  http://<服务器地址>:8031/admin   费用明细、改上限、导出 CSV（需管理员密码）
     配置检查  管理页按钮：和一键初始化时的基线比较，发现有人在 Open WebUI 界面上手工改过配置
  6. 模拟模式 GATE_MOCK=1（只在本机测试用）：不连上游，返回假回复 + 按字数估算的费用，
     整条链路（登录、用户组权限、终端工具调用、计费、限额拦截）都能在没有 API key 时测试

运行环境：直接复用 Open WebUI 镜像里的 Python（fastapi / uvicorn / httpx 已内置），
          不需要额外构建镜像、不需要联网装包。
"""
import asyncio
import base64
import csv
import hmac
import html
import io
import json
import math
import os
import re
import sqlite3
import threading
import time
import urllib.parse
from contextlib import asynccontextmanager, contextmanager
from datetime import datetime, timedelta, timezone

import httpx
import uvicorn
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, JSONResponse, Response, StreamingResponse, RedirectResponse

VERSION = "1.4.0"
CN_TZ = timezone(timedelta(hours=8))  # 中国不用夏令时，固定 UTC+8


# ----------------------------------------------------------------- 配置
def _env(name, default=""):
    v = os.getenv(name, default).strip()
    return "" if v.startswith("请填写") else v  # .env 里未改的占位符视为未配置


UPSTREAM_BASE = _env("UPSTREAM_BASE", "https://open.bigmodel.cn/api/paas/v4").rstrip("/")
UPSTREAM_KEY = _env("ZHIPU_API_KEY")
ADMIN_PASSWORD = _env("GATE_ADMIN_PASSWORD")
DB_PATH = _env("GATE_DB_PATH", "/data/gate.db")
MODELS = [m.strip() for m in _env("GATE_MODELS", "glm-5.3-flash").split(",") if m.strip()]
PRICE_IN = float(_env("PRICE_INPUT", "0.8"))       # 元 / 百万 tokens（未命中缓存的输入）
PRICE_OUT = float(_env("PRICE_OUTPUT", "2.8"))     # 元 / 百万 tokens（输出，含思考）
PRICE_CACHE = float(_env("PRICE_CACHED", "0.23"))  # 元 / 百万 tokens（命中缓存的输入）
PRICE_EMBED = float(_env("PRICE_EMBEDDING", "0.5"))
WARN_PCT = float(_env("WARN_PCT", "80"))
CHARS_PER_TOKEN = float(_env("EST_CHARS_PER_TOKEN", "1.5"))  # 上游没回 usage 时的估算口径
STRIP_STREAM_OPTIONS = _env("STRIP_STREAM_OPTIONS", "true").lower() == "true"
OWUI_URL = _env("OWUI_URL", "http://open-webui:8080")
GATE_INTERNAL_URL = _env("GATE_INTERNAL_URL", "http://cost-gate:8000")
ADMIN_TEAM = _env("GATE_ADMIN_TEAM", "admin")  # 管理员组：成员在 Open WebUI 里是管理员，可查看全部对话
VIEWER_PASSWORD = _env("GATE_VIEWER_PASSWORD")  # 只读密码：只能看费用和记录，不能改
MOCK = _env("GATE_MOCK", "0").lower() in ("1", "true", "yes", "on")  # 模拟模式：只在本机测试时打开
MOCK_DELAY = float(_env("GATE_MOCK_DELAY_MS", "25")) / 1000          # 模拟流式输出每段间隔
MOCK_NOTE = "模拟模式（未连接智谱，费用为估算）"
# 单个对话的累计费用上限（元）：防止一个对话来回调用终端把用户组额度吃光；0 = 不限
CHAT_MAX_YUAN = float(_env("CHAT_MAX_YUAN", "5"))
# 单次请求的输入上限（估算 tokens）：对话太长或把大表格读进对话时拦下来；0 = 不限
MAX_INPUT_TOKENS = int(float(_env("MAX_INPUT_TOKENS", "100000")))
# 工具输出截断：单条工具结果（终端命令输出、读文件）超过这么多字时，只把开头和结尾发给模型（截掉的部分用户在界面上仍能看到）；0 = 不截断
TOOL_OUTPUT_MAX_CHARS = int(float(_env("TOOL_OUTPUT_MAX_CHARS", "12000")))
# 长对话提示：本对话上一次输入超过这么多 tokens，或本对话费用超过单对话上限的这个百分比时，提示用户新开对话；0 = 不提示
CHAT_HINT_TOKENS = int(float(_env("CHAT_HINT_TOKENS", "60000")))
CHAT_HINT_PCT = float(_env("CHAT_HINT_PCT", "60"))
# 一键初始化后的 Open WebUI 配置基线（配置检查用）
BASELINE_DIR = os.path.join(os.path.dirname(DB_PATH) or "/data", "owui_config")
try:
    EXTRA_BODY = json.loads(_env("GATE_EXTRA_BODY", "{}") or "{}")
except Exception:
    EXTRA_BODY = {}


def parse_teams(raw):
    """GATE_TEAMS 格式：代码|名称|月上限元|密钥;代码|名称|月上限元|密钥"""
    out = {}
    seen_keys = {}
    for part in raw.split(";"):
        part = part.strip()
        if not part:
            continue
        f = [x.strip() for x in part.split("|")]
        if len(f) != 4 or not f[0] or not f[1] or not f[3]:
            raise SystemExit(f"GATE_TEAMS 配置格式错误：{part!r}（应为 代码|名称|月上限|密钥）")
        code, name, raw_limit, key = f
        if any(p in key for p in ("请填写", "请生成")):
            raise SystemExit(f"GATE_TEAMS 用户组「{name}」({code}) 的密钥仍是占位符，请在 .env 里生成随机密钥")
        if code in out:
            raise SystemExit(f"GATE_TEAMS 用户组代码重复：{code!r}")
        if key in seen_keys:
            raise SystemExit(f"GATE_TEAMS 用户组「{name}」({code}) 与「{seen_keys[key]}」使用了重复密钥，各用户组密钥必须唯一")
        seen_keys[key] = f"{name}({code})"
        out[code] = {"code": code, "name": name, "limit": float(raw_limit), "key": key}
    return out


TEAMS = parse_teams(_env("GATE_TEAMS"))
KEY_TO_TEAM = {d["key"]: code for code, d in TEAMS.items()}
TEAM_COLORS = ["#2F6FB0", "#3A9A5B", "#D9822B", "#8C8C8C", "#7B5EA7", "#C0392B"]


# ----------------------------------------------------------------- 数据库
_db_lock = threading.Lock()


@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    try:
        with conn:
            yield conn
    finally:
        conn.close()


def init_db():
    os.makedirs(os.path.dirname(DB_PATH) or ".", exist_ok=True)
    with _db_lock, db() as c:
        c.execute("PRAGMA journal_mode=WAL")
        c.execute("""CREATE TABLE IF NOT EXISTS calls(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts TEXT, month TEXT, day TEXT,
            team TEXT, user_id TEXT, user_name TEXT, user_email TEXT, user_role TEXT,
            chat_id TEXT, task TEXT, endpoint TEXT, model TEXT, stream INTEGER,
            prompt_tokens INTEGER, completion_tokens INTEGER, cached_tokens INTEGER,
            cost REAL, estimated INTEGER, status INTEGER, latency_ms INTEGER, note TEXT)""")
        c.execute("CREATE INDEX IF NOT EXISTS ix_calls_dm ON calls(team, month)")
        c.execute("CREATE INDEX IF NOT EXISTS ix_calls_ts ON calls(ts)")
        c.execute("CREATE INDEX IF NOT EXISTS ix_calls_chat ON calls(chat_id)")
        c.execute("""CREATE TABLE IF NOT EXISTS budgets(
            team TEXT PRIMARY KEY, limit_yuan REAL, updated_at TEXT)""")
        for code, d in TEAMS.items():  # 首次启动写入初始上限；之后以管理页修改为准
            c.execute("INSERT OR IGNORE INTO budgets(team, limit_yuan, updated_at) VALUES(?,?,?)",
                      (code, d["limit"], now_cn().isoformat(timespec="seconds")))


def now_cn():
    return datetime.now(CN_TZ)


def month_of(dt=None):
    return (dt or now_cn()).strftime("%Y-%m")


def get_limit(team):
    with db() as c:
        r = c.execute("SELECT limit_yuan FROM budgets WHERE team=?", (team,)).fetchone()
    return float(r["limit_yuan"]) if r else TEAMS.get(team, {}).get("limit", 0.0)


def get_spent(team, month=None):
    with db() as c:
        r = c.execute("SELECT COALESCE(SUM(cost),0) s FROM calls WHERE team=? AND month=?",
                      (team, month or month_of())).fetchone()
    return float(r["s"])


def get_chat_spent(chat_id):
    if not chat_id:
        return 0.0
    with db() as c:
        r = c.execute("SELECT COALESCE(SUM(cost),0) s FROM calls WHERE chat_id=?", (chat_id,)).fetchone()
    return float(r["s"])


def get_chat_last_input(chat_id):
    """本对话最近一次成功的主对话调用的输入 tokens（标题生成等后台调用不算）"""
    if not chat_id:
        return 0
    with db() as c:
        r = c.execute("SELECT prompt_tokens FROM calls WHERE chat_id=? AND task='chat' AND status=200 "
                      "ORDER BY id DESC LIMIT 1", (chat_id,)).fetchone()
    return int(r["prompt_tokens"] or 0) if r else 0


def chat_hint(chat_spent, last_input):
    """长对话提示：返回提示文字，或空字符串"""
    why = []
    if CHAT_HINT_TOKENS and last_input >= CHAT_HINT_TOKENS:
        why.append(f"上一轮输入约 {last_input / 10000:.1f} 万 tokens")
    if CHAT_MAX_YUAN > 0 and CHAT_HINT_PCT and chat_spent >= CHAT_MAX_YUAN * CHAT_HINT_PCT / 100:
        why.append(f"已用 ¥{chat_spent:.2f}（上限 ¥{CHAT_MAX_YUAN:g}）")
    if not why:
        return ""
    return "这个对话已经比较长（" + "，".join(why) + "），每轮都更费钱。建议做完这一步就点「新对话」：文件都在本组共享目录里，不会丢。"


def spend_info(team, month=None):
    month = month or month_of()
    spent, limit = get_spent(team, month), get_limit(team)
    pct = (spent / limit * 100) if limit > 0 else 100.0  # 上限填 0 = 暂停该用户组使用
    return {"team": team, "name": TEAMS[team]["name"], "month": month,
            "spent": round(spent, 4), "limit": round(limit, 2), "pct": round(pct, 1),
            "warn": pct >= WARN_PCT, "blocked": spent >= limit}


CALL_COLUMNS = frozenset({
    "ts", "month", "day",
    "team", "user_id", "user_name", "user_email", "user_role",
    "chat_id", "task", "endpoint", "model", "stream",
    "prompt_tokens", "completion_tokens", "cached_tokens",
    "cost", "estimated", "status", "latency_ms", "note",
})


def log_call(**kw):
    bad_cols = set(kw) - CALL_COLUMNS
    if bad_cols:
        raise ValueError(f"非法的调用日志字段：{sorted(bad_cols)}")
    ts = now_cn()
    row = dict(ts=ts.isoformat(timespec="seconds"), month=month_of(ts), day=ts.strftime("%Y-%m-%d"))
    row.update(kw)
    cols = ",".join(row.keys())
    qs = ",".join("?" for _ in row)
    with _db_lock, db() as c:
        c.execute(f"INSERT INTO calls({cols}) VALUES({qs})", list(row.values()))


def calc_cost(prompt, completion, cached):
    uncached = max(prompt - cached, 0)
    return (uncached * PRICE_IN + cached * PRICE_CACHE + completion * PRICE_OUT) / 1_000_000


# ----------------------------------------------------------------- 工具函数
_client: httpx.AsyncClient = None
STARTED = now_cn()


@asynccontextmanager
async def lifespan(_app):
    global _client
    init_db()
    _client = httpx.AsyncClient(timeout=httpx.Timeout(connect=10, read=900, write=60, pool=30))
    yield
    await _client.aclose()


app = FastAPI(title="cost-gate", docs_url=None, redoc_url=None, openapi_url=None, lifespan=lifespan)


def err(status, message, typ="gate_error"):
    return JSONResponse({"error": {"message": message, "type": typ}}, status_code=status)


def who(request: Request):
    h = request.headers
    return dict(
        user_id=h.get("x-openwebui-user-id", ""),
        user_name=urllib.parse.unquote(h.get("x-openwebui-user-name", "")),
        user_email=h.get("x-openwebui-user-email", ""),
        user_role=h.get("x-openwebui-user-role", ""),
        chat_id=h.get("x-openwebui-chat-id", ""),
        task=h.get("x-owui-task", "") or "chat",
    )


def auth_team(request: Request):
    auth = request.headers.get("authorization", "")
    key = auth[7:].strip() if auth.lower().startswith("bearer ") else ""
    if not key:
        return None
    candidate = key.encode("utf-8")
    for k, code in KEY_TO_TEAM.items():
        if hmac.compare_digest(k.encode("utf-8"), candidate):
            return code
    return None


def usage_tuple(u):
    if not isinstance(u, dict):
        return None
    p = int(u.get("prompt_tokens") or 0)
    c = int(u.get("completion_tokens") or 0)
    details = u.get("prompt_tokens_details") or {}
    cached = int((details.get("cached_tokens") if isinstance(details, dict) else 0) or 0)
    return p, c, cached


def est_tokens(text_len):
    return int(text_len / CHARS_PER_TOKEN) + 1


def upstream_headers():
    return {"Authorization": f"Bearer {UPSTREAM_KEY}", "Content-Type": "application/json"}


TRUNC_NOTE = ("……【费用闸门：这段工具输出共 {n} 字，太长，中间 {cut} 字没有发给模型（界面上仍能看到全文）。"
              "需要细节时：把结果写进文件，再用 head / grep 只看需要的部分】……")


def _cut(text):
    if TOOL_OUTPUT_MAX_CHARS <= 0 or len(text) <= TOOL_OUTPUT_MAX_CHARS or "【费用闸门：这段工具输出共" in text:
        return text, False
    head = int(TOOL_OUTPUT_MAX_CHARS * 0.6)
    tail = TOOL_OUTPUT_MAX_CHARS - head
    tail_text = text[-tail:] if tail > 0 else ""
    return text[:head] + "\n" + TRUNC_NOTE.format(n=len(text), cut=len(text) - head - tail) + "\n" + tail_text, True


def _truncate_message_content(content):
    if isinstance(content, str):
        new_text, hit = _cut(content)
        return new_text, int(hit)
    if not isinstance(content, list):
        return content, 0
    hits = 0
    for part in content:
        if isinstance(part, dict) and isinstance(part.get("text"), str):
            part["text"], hit = _cut(part["text"])
            hits += int(hit)
    return content, hits


def truncate_tool_outputs(body):
    """把过长的工具结果（role=tool）截成「开头 60% + 结尾 40%」。规则固定，同一条历史每次截得一样，不影响缓存命中。
    返回截断的条数。"""
    if TOOL_OUTPUT_MAX_CHARS <= 0:
        return 0
    total_hits = 0
    for msg in body.get("messages") or []:
        if not isinstance(msg, dict) or msg.get("role") != "tool":
            continue
        msg["content"], hits = _truncate_message_content(msg.get("content"))
        total_hits += hits
    return total_hits


def check_limits(team, meta, prompt_chars):
    """单对话费用上限 + 单次输入上限。返回 None=放行，或 (状态码, 类型, 提示)"""
    if MAX_INPUT_TOKENS and est_tokens(prompt_chars) > MAX_INPUT_TOKENS:
        return (413, "input_too_long",
                f"本次发送的内容约 {est_tokens(prompt_chars) / 10000:.1f} 万 tokens，超过单次上限 {MAX_INPUT_TOKENS / 10000:g} 万。"
                f"通常是对话太长，或把整张大表格读进了对话。请点「新对话」重新开始；大文件请先让助手只读取摘要或片段。")
    chat_id = meta.get("chat_id")
    if CHAT_MAX_YUAN > 0 and chat_id and not chat_id.startswith("local:"):
        spent = get_chat_spent(chat_id)
        if spent >= CHAT_MAX_YUAN:
            return (402, "chat_budget_exceeded",
                    f"这个对话已用 ¥{spent:.2f}，达到单个对话上限 ¥{CHAT_MAX_YUAN:g}。为了节约用户组额度，请点「新对话」重新开始"
                    f"（需要的结论可以复制过去，文件都在本组共享目录里）。")
    return None


def budget_block_message(info):
    return (f"【{info['name']}】本月 AI 额度已用完：已用 ¥{info['spent']:.2f} / 上限 ¥{info['limit']:.2f}。"
            f"请联系平台管理员调整额度，下月 1 日自动恢复。")


# ----------------------------------------------------------------- 模拟模式（本机测试用）
def _text_of(content):
    """OpenAI 消息的 content 可能是字符串，也可能是 [{type:text,text:..}, {type:image_url..}]"""
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        return "".join(p.get("text", "") for p in content if isinstance(p, dict))
    return ""


def _tool_names(body):
    out = []
    for t in body.get("tools") or []:
        fn = (t or {}).get("function") or {}
        if fn.get("name"):
            out.append(fn)
    return out


def mock_reply(body, task):
    """返回 (content, reasoning, tool_calls)。规则固定、可预期，方便对照测试。"""
    fixed = {"title_generation": '{"title": "模拟对话"}', "tags_generation": '{"tags": ["模拟"]}',
             "follow_up_generation": '{"follow_ups": []}', "query_generation": '{"queries": []}',
             "autocomplete_generation": '{"text": ""}', "emoji_generation": "🙂"}
    if task in fixed:
        return fixed[task], "", None
    msgs = body.get("messages") or []
    last = msgs[-1] if msgs else {}
    tools = _tool_names(body)
    names = [f["name"] for f in tools]
    if last.get("role") == "tool":
        out = _text_of(last.get("content"))
        cut = "（发给模型前已被费用闸门截断）" if "【费用闸门：这段工具输出共" in out else ""
        return (f"【模拟回复】工具已执行，返回 {len(out)} 字{cut}，前 800 字如下：\n\n```\n{out[:800]}\n```\n\n"
                f"（链路正常：模型 → 工具 → 结果回传。）"), "模拟思考：读取工具结果。", None
    text = _text_of(last.get("content")).strip()
    nudged = "（平台提示，不用单独回复" in text
    text = text.split("\n\n（平台提示，不用单独回复")[0].strip()  # 过滤器加的长对话收尾提示，不影响模拟命令
    if text.startswith("#工具"):
        if not tools:
            return "【模拟回复】本次请求没有带任何工具。请确认对话里已选择用户组终端（或用户组助手已绑定终端）。", "", None
        lines = []
        for f in tools:
            props = ((f.get("parameters") or {}).get("properties") or {})
            lines.append(f"- `{f['name']}`（参数：{', '.join(props) or '无'}）：{(f.get('description') or '')[:60]}")
        return "【模拟回复】本次请求可用的工具：\n" + "\n".join(lines) + \
            '\n\n调用方法：发送 `#调用 工具名 {"参数名": "值"}`', "", None
    if text.startswith("#调用"):
        m = re.match(r"#调用\s+(\S+)\s*(.*)$", text, re.S)
        if not m:
            return '【模拟回复】格式：`#调用 工具名 {"参数名": "值"}`', "", None
        name, args = m.group(1), (m.group(2).strip() or "{}")
        if name not in names:
            return f"【模拟回复】找不到工具 `{name}`。本次可用：{', '.join(names) or '无'}", "", None
        try:
            json.loads(args)
        except Exception:
            return f"【模拟回复】参数不是合法 JSON：`{args[:200]}`", "", None
        call = {"id": "call_mock_" + str(int(time.time() * 1000)), "type": "function",
                "function": {"name": name, "arguments": args}}
        return "", f"模拟思考：按指令调用工具 {name}。", [call]
    nudge = "\n- 消息末尾带有长对话收尾提示（过滤器已生效）" if nudged else ""
    return (f"【模拟回复 · 未连接智谱】收到你的消息（{len(text)} 字）。{nudge}\n\n"
            f"- 模型：{body.get('model', '')}\n- 本次消息条数：{len(msgs)}\n"
            f"- 可用工具：{len(names)} 个{('（' + '、'.join(names[:8]) + '）') if names else ''}\n\n"
            "测试命令：发送 `#工具` 查看可用工具；发送 `#调用 工具名 {\"参数\": \"值\"}` 让模拟模型调用工具。"), \
        "模拟思考：这是固定的假回复，用于检查界面和计费。", None


def _chunks(text, size=8):
    return [text[i:i + size] for i in range(0, len(text), size)] if text else []


async def mock_chat(body, team, model, stream, meta, t0, cut_note=""):
    content, reasoning, tool_calls = mock_reply(body, meta.get("task", "chat"))
    prompt_chars = len(json.dumps(body.get("messages", []), ensure_ascii=False)) + \
        len(json.dumps(body.get("tools", []), ensure_ascii=False))
    out_chars = len(content) + len(reasoning) + len(json.dumps(tool_calls or [], ensure_ascii=False))
    p, c = est_tokens(prompt_chars), est_tokens(out_chars)
    usage = {"prompt_tokens": p, "completion_tokens": c, "total_tokens": p + c,
             "prompt_tokens_details": {"cached_tokens": 0}}
    finish = "tool_calls" if tool_calls else "stop"
    cid, created = f"mock-{int(time.time() * 1000)}", int(time.time())

    def log(note=MOCK_NOTE):
        note = "；".join(x for x in (note, cut_note) if x)
        log_call(team=team, endpoint="chat", model=model, stream=int(stream), prompt_tokens=p, completion_tokens=c,
                 cached_tokens=0, cost=calc_cost(p, c, 0), estimated=1, status=200,
                 latency_ms=int((time.monotonic() - t0) * 1000), note=note, **meta)

    if not stream:
        msg = {"role": "assistant", "content": content or None}
        if reasoning:
            msg["reasoning_content"] = reasoning
        if tool_calls:
            msg["tool_calls"] = tool_calls
        log()
        return JSONResponse({"id": cid, "object": "chat.completion", "created": created, "model": model,
                             "choices": [{"index": 0, "message": msg, "finish_reason": finish}], "usage": usage})

    def sse(delta=None, finish_reason=None, usage_obj=None):
        obj = {"id": cid, "object": "chat.completion.chunk", "created": created, "model": model,
               "choices": [] if usage_obj else [{"index": 0, "delta": delta or {}, "finish_reason": finish_reason}]}
        if usage_obj:
            obj["usage"] = usage_obj
        return ("data: " + json.dumps(obj, ensure_ascii=False) + "\n\n").encode("utf-8")

    async def gen():
        note = MOCK_NOTE
        try:
            yield sse({"role": "assistant", "content": ""})
            for piece in _chunks(reasoning):
                yield sse({"reasoning_content": piece})
                await asyncio.sleep(MOCK_DELAY)
            for piece in _chunks(content):
                yield sse({"content": piece})
                await asyncio.sleep(MOCK_DELAY)
            for i, tc in enumerate(tool_calls or []):
                yield sse({"tool_calls": [dict(index=i, **tc)]})
            yield sse({}, finish)
            yield sse(usage_obj=usage)
            yield b"data: [DONE]\n\n"
        except asyncio.CancelledError:
            note = MOCK_NOTE + "；用户中途停止"
            raise
        finally:
            try:
                log(note)
            except Exception:
                pass

    return StreamingResponse(gen(), media_type="text/event-stream",
                             headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"})


def mock_embeddings(body):
    import hashlib
    inp = body.get("input", "")
    items = inp if isinstance(inp, list) else [inp]
    raw_dim = body.get("dimensions")
    dim = 1024 if raw_dim is None else int(raw_dim)
    if not 1 <= dim <= 8192:
        raise ValueError("dimensions must be between 1 and 8192")
    data, chars = [], 0
    for i, it in enumerate(items):
        t = it if isinstance(it, str) else json.dumps(it)
        chars += len(t)
        seed = hashlib.sha256(t.encode("utf-8")).digest()
        vec, k = [], 0
        while len(vec) < dim:  # 同一段文字永远得到同一个向量，方便复测
            block = hashlib.sha256(seed + k.to_bytes(4, "little")).digest()
            vec.extend((b - 127.5) / 127.5 for b in block)
            k += 1
        vec = vec[:dim]
        n = math.sqrt(sum(v * v for v in vec)) or 1.0
        data.append({"object": "embedding", "index": i, "embedding": [round(v / n, 6) for v in vec]})
    p = est_tokens(chars)
    return {"object": "list", "data": data, "model": body.get("model", ""),
            "usage": {"prompt_tokens": p, "total_tokens": p}}


# ----------------------------------------------------------------- OpenAI 兼容接口
async def _preflight_api_request(request: Request, endpoint: str, *, invalid_key_msg: str, blocked_task: str = ""):
    """统一鉴权、额度拦截与 JSON 对象解析。返回 (team, body, meta, error_response)。"""
    team = auth_team(request)
    if not team:
        return None, None, None, err(401, invalid_key_msg, "invalid_key")
    if not UPSTREAM_KEY and not MOCK:
        return None, None, None, err(503, "费用闸门：尚未配置智谱 API 密钥（.env 里的 ZHIPU_API_KEY）。", "no_upstream_key")

    meta = who(request)
    info = spend_info(team)
    if info["blocked"]:
        blocked_meta = dict(meta)
        if blocked_task:
            blocked_meta["task"] = blocked_task
        log_call(team=team, endpoint=endpoint, model="", stream=0, prompt_tokens=0, completion_tokens=0,
                 cached_tokens=0, cost=0.0, estimated=0, status=402, latency_ms=0,
                 note="用户组本月额度已用完", **blocked_meta)
        return None, None, None, err(402, budget_block_message(info), "budget_exceeded")

    try:
        body = await request.json()
    except Exception:
        return None, None, None, err(400, "费用闸门：请求体不是合法 JSON。")
    if not isinstance(body, dict):
        return None, None, None, err(400, "费用闸门：请求体必须是 JSON 对象。")
    return team, body, meta, None


def _measure_delta_chars(delta):
    if not isinstance(delta, dict):
        return 0
    total = 0
    for key in ("content", "reasoning_content"):
        val = delta.get(key)
        if isinstance(val, str):
            total += len(val)
    for tc in delta.get("tool_calls") or []:
        fn = (tc or {}).get("function") or {}
        total += len(fn.get("arguments") or "") + len(fn.get("name") or "")
    return total


class StreamUsageScanner:
    """线性扫描流式 SSE 字节帧，提取上游 usage 或统计输出字符数以供兜底估算。"""

    def __init__(self):
        self.usage = None
        self.out_chars = 0
        self.done = False
        self._buf = b""

    def feed(self, chunk: bytes):
        data = self._buf + chunk
        if b"\n" not in data:
            self._buf = data
            return
        lines = data.split(b"\n")
        self._buf = lines.pop()
        for raw_line in lines:
            self._consume_line(raw_line.strip())

    def _consume_line(self, line: bytes):
        if not line.startswith(b"data:"):
            return
        payload = line[5:].strip()
        if payload == b"[DONE]":
            self.done = True
            return
        try:
            obj = json.loads(payload)
        except Exception:
            return
        if not isinstance(obj, dict):
            return
        ut = usage_tuple(obj.get("usage"))
        if ut:
            self.usage = ut
        for choice in obj.get("choices") or []:
            if isinstance(choice, dict):
                self.out_chars += _measure_delta_chars(choice.get("delta"))

    def finalize(self, prompt_chars: int, base_note: str = ""):
        if self._buf:
            self.feed(b"\n")
        if self.usage:
            p, c, cached = self.usage
            return p, c, cached, 0, base_note
        p, c = est_tokens(prompt_chars), est_tokens(self.out_chars)
        return p, c, 0, 1, (base_note or "上游未返回 usage，按字符估算")


def _extract_nonstream_tokens(status_code: int, raw: bytes, prompt_chars: int):
    if status_code != 200:
        return 0, 0, 0, 0, raw[:300].decode("utf-8", "replace")
    try:
        data = json.loads(raw)
    except Exception:
        data = None
    if not isinstance(data, dict):
        return 0, 0, 0, 0, ""
    ut = usage_tuple(data.get("usage"))
    if ut:
        p, c, cached = ut
        return p, c, cached, 0, ""
    out_chars = len(json.dumps(data.get("choices", []), ensure_ascii=False))
    return est_tokens(prompt_chars), est_tokens(out_chars), 0, 1, ""


async def _settle_nonstream_chat(resp, *, team, model, stream, prompt_chars, cut_note, meta, t0):
    try:
        raw = await resp.aread()
    except Exception as e:
        log_call(team=team, endpoint="chat", model=model, stream=int(stream), prompt_tokens=0,
                 completion_tokens=0, cached_tokens=0, cost=0.0, estimated=0, status=599,
                 latency_ms=int((time.monotonic() - t0) * 1000), note=f"读取上游响应失败: {type(e).__name__}", **meta)
        return err(502, f"费用闸门：读取智谱响应失败（{type(e).__name__}）。", "upstream_read_error")
    finally:
        await resp.aclose()

    latency = int((time.monotonic() - t0) * 1000)
    p, c, cached, estimated, note = _extract_nonstream_tokens(resp.status_code, raw, prompt_chars)
    if resp.status_code == 200:
        note = "；".join(x for x in (note, cut_note) if x)
    cost = calc_cost(p, c, cached) if resp.status_code == 200 else 0.0
    log_call(team=team, endpoint="chat", model=model, stream=int(stream), prompt_tokens=p,
             completion_tokens=c, cached_tokens=cached, cost=cost, estimated=estimated,
             status=resp.status_code, latency_ms=latency, note=note, **meta)
    ctype = resp.headers.get("content-type", "application/json")
    return Response(content=raw, status_code=resp.status_code, media_type=ctype.split(";")[0])


@app.get("/v1/models")
async def models():
    return {"object": "list", "data": [{"id": m, "object": "model", "owned_by": "zhipu"} for m in MODELS]}


@app.post("/v1/chat/completions")
async def chat_completions(request: Request):
    team, body, meta, early_err = await _preflight_api_request(
        request,
        "chat",
        invalid_key_msg="费用闸门：用户组密钥无效，请检查 Open WebUI 连接配置。",
    )
    if early_err is not None:
        return early_err

    for k, v in EXTRA_BODY.items():
        body.setdefault(k, v)
    if STRIP_STREAM_OPTIONS:
        body.pop("stream_options", None)
    stream = bool(body.get("stream"))
    model = str(body.get("model", ""))
    n_cut = truncate_tool_outputs(body)
    cut_note = f"截断工具输出 {n_cut} 处" if n_cut else ""
    prompt_chars = (
        len(json.dumps(body.get("messages", []), ensure_ascii=False))
        + len(json.dumps(body.get("tools", []), ensure_ascii=False))
    )
    t0 = time.monotonic()

    blocked = check_limits(team, meta, prompt_chars)
    if blocked:
        status, typ, message = blocked
        log_call(team=team, endpoint="chat", model=model, stream=int(stream), prompt_tokens=0,
                 completion_tokens=0, cached_tokens=0, cost=0.0, estimated=0, status=status,
                 latency_ms=0, note=message[:120], **meta)
        return err(status, message, typ)

    if MOCK:
        return await mock_chat(body, team, model, stream, meta, t0, cut_note)

    req_headers = upstream_headers()
    if stream:
        req_headers = {**req_headers, "Accept-Encoding": "identity"}
    try:
        req = _client.build_request("POST", f"{UPSTREAM_BASE}/chat/completions", headers=req_headers, json=body)
        resp = await _client.send(req, stream=True)
    except Exception as e:
        log_call(team=team, endpoint="chat", model=model, stream=int(stream), prompt_tokens=0,
                 completion_tokens=0, cached_tokens=0, cost=0.0, estimated=0, status=599,
                 latency_ms=int((time.monotonic() - t0) * 1000), note=f"上游连接失败: {type(e).__name__}", **meta)
        return err(502, f"费用闸门：连接智谱失败（{type(e).__name__}）。请打开自检页查看网络状态。", "upstream_unreachable")

    if resp.status_code != 200 or not stream:
        return await _settle_nonstream_chat(
            resp, team=team, model=model, stream=stream,
            prompt_chars=prompt_chars, cut_note=cut_note, meta=meta, t0=t0,
        )

    scanner = StreamUsageScanner()

    async def relay():
        note = ""
        final_status = 200
        try:
            async for chunk in resp.aiter_bytes():
                scanner.feed(chunk)
                yield chunk
        except asyncio.CancelledError:
            final_status = 499
            note = "用户中途停止"
            raise
        except Exception as e:
            final_status = 599
            note = f"流中断: {type(e).__name__}"
            raise
        finally:
            await resp.aclose()
            p, c, cached, estimated, resolved_note = scanner.finalize(prompt_chars, note)
            full_note = "；".join(x for x in (resolved_note, cut_note) if x)
            try:
                log_call(team=team, endpoint="chat", model=model, stream=1, prompt_tokens=p,
                         completion_tokens=c, cached_tokens=cached, cost=calc_cost(p, c, cached),
                         estimated=estimated, status=final_status, latency_ms=int((time.monotonic() - t0) * 1000),
                         note=full_note, **meta)
            except Exception:
                pass

    headers = {"Cache-Control": "no-cache", "X-Accel-Buffering": "no"}
    return StreamingResponse(relay(), media_type="text/event-stream", headers=headers)


@app.post("/v1/embeddings")
async def embeddings(request: Request):
    team, body, meta, early_err = await _preflight_api_request(
        request,
        "embeddings",
        invalid_key_msg="费用闸门：用户组密钥无效。",
        blocked_task="embedding",
    )
    if early_err is not None:
        return early_err

    meta["task"] = "embedding"
    model_name = str(body.get("model", ""))
    t0 = time.monotonic()
    if MOCK:
        try:
            data = mock_embeddings(body)
        except (TypeError, ValueError) as e:
            return err(400, f"费用闸门：请求参数不合法（{e}）。")
        p = data["usage"]["prompt_tokens"]
        log_call(team=team, endpoint="embeddings", model=model_name, stream=0, prompt_tokens=p,
                 completion_tokens=0, cached_tokens=0, cost=p * PRICE_EMBED / 1_000_000, estimated=1, status=200,
                 latency_ms=int((time.monotonic() - t0) * 1000), note=MOCK_NOTE, **meta)
        return JSONResponse(data)

    try:
        resp = await _client.post(f"{UPSTREAM_BASE}/embeddings", headers=upstream_headers(), json=body)
    except Exception as e:
        return err(502, f"费用闸门：连接智谱失败（{type(e).__name__}）。", "upstream_unreachable")

    p = 0
    if resp.status_code == 200:
        try:
            p = int((resp.json().get("usage") or {}).get("prompt_tokens") or 0)
        except Exception:
            pass
    cost = (p * PRICE_EMBED / 1_000_000) if resp.status_code == 200 else 0.0
    log_call(team=team, endpoint="embeddings", model=model_name, stream=0,
             prompt_tokens=p, completion_tokens=0, cached_tokens=0, cost=cost,
             estimated=0, status=resp.status_code, latency_ms=int((time.monotonic() - t0) * 1000),
             note="" if resp.status_code == 200 else resp.text[:300], **meta)
    ctype = resp.headers.get("content-type", "application/json")
    return Response(content=resp.content, status_code=resp.status_code, media_type=ctype.split(";")[0])


# ----------------------------------------------------------------- 额度查询（给 Open WebUI 过滤器用）
@app.get("/api/spend")
async def api_spend(team: str, chat_id: str = ""):
    if team not in TEAMS:
        return err(404, f"未知用户组代码 {team}")
    info = spend_info(team)
    if chat_id:
        info["chat_spent"] = round(get_chat_spent(chat_id), 4)
        info["chat_last_input"] = get_chat_last_input(chat_id)
        info["chat_hint"] = chat_hint(info["chat_spent"], info["chat_last_input"])
    info["chat_limit"] = CHAT_MAX_YUAN
    return info


@app.get("/health")
async def health():
    return {"status": "ok", "version": VERSION, "mock": MOCK}


# ----------------------------------------------------------------- 页面公共部分
CSS = """
*{box-sizing:border-box}body{margin:0;font:14px/1.6 -apple-system,"Microsoft YaHei","PingFang SC",sans-serif;color:#333;background:#F4F6F9}
header{background:#1F3B5C;color:#fff;padding:14px 28px;display:flex;align-items:center;gap:18px}
header h1{font-size:18px;margin:0}header a{color:#BFD6F0;text-decoration:none;margin-left:auto}
main{max-width:1180px;margin:22px auto;padding:0 16px}
.card{background:#fff;border-radius:8px;padding:18px 22px;margin-bottom:18px;box-shadow:0 1px 3px rgba(0,0,0,.06)}
.card h2{font-size:16px;margin:0 0 12px;color:#1F3B5C}
table{border-collapse:collapse;width:100%}th,td{padding:9px 12px;border-bottom:1px solid #E6E9EE;text-align:left;white-space:nowrap}
th{background:#F7F9FC;color:#555;font-weight:600}td.num,th.num{text-align:right}
.ok{color:#3A9A5B;font-weight:700}.bad{color:#C0392B;font-weight:700}.warn{color:#D9822B;font-weight:700}
.bar{height:12px;background:#E9EDF2;border-radius:6px;overflow:hidden;min-width:160px}.bar i{display:block;height:100%}
.muted{color:#888;font-size:12px}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px}
.kpi{background:#F7F9FC;border-radius:8px;padding:14px}.kpi b{font-size:24px;display:block}
input,button,select{font:inherit;padding:5px 9px;border:1px solid #C9D1DB;border-radius:5px}button{background:#2F6FB0;color:#fff;border:0;cursor:pointer}
.scroll{overflow-x:auto}table.wrap td{white-space:normal}table.wrap td:first-child{white-space:nowrap;width:150px;color:#555}
details.card summary{cursor:pointer;font-size:16px;font-weight:700;color:#1F3B5C;list-style:none;display:flex;align-items:center;justify-content:space-between;gap:12px}
details.card summary::-webkit-details-marker{display:none}
details.card summary .fold-hint{font-size:12px;font-weight:400;color:#666}
details.card[open] summary{margin-bottom:14px;padding-bottom:10px;border-bottom:1px solid #E6E9EE}
.ops-subcard{background:#F7F9FC;border:1px solid #E6E9EE;border-radius:6px;padding:14px 16px;margin-top:12px}
.ops-subcard h3{font-size:14px;margin:0 0 6px;color:#1F3B5C}
tr.row-bad{background:#FDF3F2}
th[title]{text-decoration:underline dotted #99A;text-underline-offset:3px;cursor:help}
"""


MOCK_BANNER = ('<div style="background:#D9822B;color:#fff;padding:10px 28px;font-weight:700">'
               '【模拟模式】没有连接智谱：AI 回复是假的，费用是按字数估算的模拟值。只用于本机测试，正式环境的 GATE_MOCK 必须为 0。</div>')


def page(title, body, admin_link=True):
    link = '<a href="/admin">管理页 →</a>' if admin_link else '<a href="/">← 自检页</a>'
    return HTMLResponse(f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{html.escape(title)}</title>
<style>{CSS}</style></head><body><header><h1>AI 平台 · {html.escape(title)}</h1>{link}</header>{MOCK_BANNER if MOCK else ""}
<main>{body}<p class="muted">cost-gate v{VERSION} · 启动于 {STARTED:%Y-%m-%d %H:%M} · 单价（元/百万 tokens）输入 {PRICE_IN} / 缓存命中 {PRICE_CACHE} / 输出 {PRICE_OUT}</p></main>
</body></html>""")


def esc(v):
    return html.escape("" if v is None else str(v))


def valid_month(s):
    if not s or not re.fullmatch(r"[0-9]{4}-[0-9]{2}", s):
        return None
    return s if int(s[:4]) > 0 and 1 <= int(s[5:7]) <= 12 else None


def budget_rows(month):
    rows = []
    for i, code in enumerate(TEAMS):
        s = spend_info(code, month)
        color = "#C0392B" if s["blocked"] else ("#D9822B" if s["warn"] else TEAM_COLORS[i % len(TEAM_COLORS)])
        width = min(s["pct"], 100)
        state = '<span class="bad">已拦截</span>' if s["blocked"] else ('<span class="warn">超过预警线</span>' if s["warn"] else '<span class="ok">正常</span>')
        rows.append((code, s, color, width, state))
    return rows


# ----------------------------------------------------------------- 自检页
async def check_upstream():
    if MOCK:
        return True, "模拟模式：不连接智谱", "本机测试用。正式环境请把 GATE_MOCK 设为 0。"
    t0 = time.monotonic()
    try:
        r = await _client.get(f"{UPSTREAM_BASE}/models", headers={"Authorization": f"Bearer {UPSTREAM_KEY or 'test'}"},
                              timeout=httpx.Timeout(10))
        ms = int((time.monotonic() - t0) * 1000)
        return True, f"通（HTTP {r.status_code}，{ms} ms）", ""
    except httpx.ConnectTimeout:
        return False, "不通：连接超时", "多半是出口防火墙没放行。请放行服务器访问 open.bigmodel.cn 的 443 端口。"
    except httpx.ConnectError as e:
        msg = str(e)
        if "Name or service not known" in msg or "Temporary failure in name resolution" in msg or "nodename" in msg:
            return False, "不通：域名解析失败", "请检查服务器的 DNS 设置（可填公共 DNS 或内网路由器地址）。"
        if "CERTIFICATE" in msg.upper() or "SSL" in msg.upper():
            return False, "不通：证书校验失败", "网络出口可能有 HTTPS 解密设备，需要导入其根证书。"
        return False, f"不通：{msg[:120]}", "请截图发给平台管理员。"
    except Exception as e:
        return False, f"不通：{type(e).__name__}", "请截图发给平台管理员。"


@app.get("/", response_class=HTMLResponse)
async def selfcheck():
    ok_up, up_text, up_hint = await check_upstream()
    try:
        if DB_PATH != ":memory:" and not (
            os.access(DB_PATH, os.W_OK) and os.access(os.path.dirname(os.path.abspath(DB_PATH)) or ".", os.W_OK)
        ):
            raise PermissionError("数据库文件或目录不可写")
        with _db_lock, db() as c:
            c.execute("BEGIN IMMEDIATE")
            c.execute("ROLLBACK")
            last = c.execute("SELECT ts FROM calls WHERE status=200 ORDER BY id DESC LIMIT 1").fetchone()
        db_ok, last_ok = True, (last["ts"] if last else "暂无")
    except Exception as e:
        db_ok, last_ok = False, f"{type(e).__name__}"
    items = [
        ("费用闸门运行", True, f"正常（v{VERSION}）", ""),
        ("智谱 API 网络连通", ok_up, up_text, up_hint),
        ("智谱 API 密钥", True, "模拟模式：不需要密钥", "") if MOCK else ("智谱 API 密钥", bool(UPSTREAM_KEY), "已配置（有效性请在管理页点「测试密钥」）" if UPSTREAM_KEY else "未配置",
         "" if UPSTREAM_KEY else "在 .env 里填写 ZHIPU_API_KEY 后，重启 cost-gate 容器。"),
        ("用户组密钥", bool(TEAMS), f"已配置 {len(TEAMS)} 个：" + "、".join(d["name"] for d in TEAMS.values()), ""),
        ("费用数据库", db_ok, "可读写" if db_ok else f"异常：{last_ok}", "" if db_ok else "检查 /data 挂载目录权限。"),
        ("用量保护", True, (f"单个对话上限 ¥{CHAT_MAX_YUAN:g}" if CHAT_MAX_YUAN else "单个对话不限") + "；" +
         (f"单次输入上限 {MAX_INPUT_TOKENS / 10000:g} 万 tokens" if MAX_INPUT_TOKENS else "单次输入不限") + "；" +
         (f"工具输出超过 {TOOL_OUTPUT_MAX_CHARS} 字截断" if TOOL_OUTPUT_MAX_CHARS else "工具输出不截断") + "；" +
         (f"长对话提示：输入 ≥ {CHAT_HINT_TOKENS / 10000:g} 万 tokens 或费用 ≥ {CHAT_HINT_PCT:g}%" if (CHAT_HINT_TOKENS or CHAT_HINT_PCT) else "不做长对话提示"),
         "在 .env 里用 CHAT_MAX_YUAN、MAX_INPUT_TOKENS、TOOL_OUTPUT_MAX_CHARS、CHAT_HINT_TOKENS、CHAT_HINT_PCT 调整"),
        ("管理员密码", bool(ADMIN_PASSWORD), "已设置" if ADMIN_PASSWORD else "未设置（管理页无法登录）",
         "" if ADMIN_PASSWORD else "在 .env 里填写 GATE_ADMIN_PASSWORD。"),
    ]
    sorted_items = sorted(items, key=lambda it: it[1])
    bad_count = sum(1 for _, good, _, _ in sorted_items if not good)
    summary_banner = (
        f"<div class='card' style='border-left:4px solid #C0392B'><b class='bad'>发现 {bad_count} 项异常需优先处理</b>"
        " · 异常项已自动置顶，请按右侧「处理办法」逐项排查。</div>"
        if bad_count
        else f"<div class='card' style='border-left:4px solid #3A9A5B'><b class='ok'>✔ 全部 {len(sorted_items)} 项运行自检通过</b>"
             f" · 最近一次成功调用：{esc(last_ok)}</div>"
    )
    trs = "".join(
        f"<tr class='{'' if good else 'row-bad'}'><td>{esc(n)}</td>"
        f"<td class='{'ok' if good else 'bad'}'>{'✔' if good else '✘'} {esc(t)}</td>"
        f"<td class='muted'>{esc(h) or '—'}</td></tr>"
        for n, good, t, h in sorted_items)
    month = month_of()
    brs = "".join(
        f"<tr><td>{esc(s['name'])}</td><td class='num'>¥{s['spent']:.2f}</td>"
        f"<td class='num'>¥{max(s['limit'] - s['spent'], 0.0):.2f}</td><td class='num'>¥{s['limit']:.2f}</td>"
        f"<td><div class='bar'><i style='width:{w}%;background:{col}'></i></div></td><td class='num'>{s['pct']:.1f}%</td><td>{st}</td></tr>"
        for code, s, col, w, st in budget_rows(month))
    body = f"""{summary_banner}
<div class="card"><h2>连通性与配置自检</h2><div class="scroll"><table><tr><th>检查项</th><th>当前状态</th><th>处理办法</th></tr>{trs}</table></div>
<p class="muted">刷新页面即可重新执行实时检测</p></div>
<div class="card"><h2>本月（{month}）各用户组可用额度</h2><div class="scroll"><table><tr><th>用户组</th><th class="num">本月已用</th><th class="num">剩余可用</th><th class="num">月上限</th><th>使用进度</th><th class="num">占比</th><th>状态</th></tr>{brs}</table></div></div>"""
    return page("自检", body)


# ----------------------------------------------------------------- 管理页
def auth_level(request: Request):
    """返回 'admin'（可改）/ 'viewer'（只读）/ None"""
    auth = request.headers.get("authorization", "")
    if not auth.lower().startswith("basic "):
        return None
    try:
        _user, sep, pw = base64.b64decode(auth[6:]).decode("utf-8").partition(":")
        if not sep:
            return None
        candidate = pw.encode("utf-8")
    except Exception:
        return None
    if ADMIN_PASSWORD and hmac.compare_digest(candidate, ADMIN_PASSWORD.encode('utf-8')):
        return "admin"
    if VIEWER_PASSWORD and hmac.compare_digest(candidate, VIEWER_PASSWORD.encode('utf-8')):
        return "viewer"
    return None


def admin_ok(request: Request):
    return auth_level(request) == "admin"


def csrf_ok(request: Request):
    """阻止跨站 POST（CSRF）：校验 Sec-Fetch-Site 与 Origin/Referer 同源。"""
    sec_fetch = (request.headers.get("sec-fetch-site") or "").strip().lower()
    if sec_fetch and sec_fetch not in ("same-origin", "same-site", "none"):
        return False
    host = (request.headers.get("host") or "").strip().lower()
    for hdr in ("origin", "referer"):
        val = (request.headers.get(hdr) or "").strip()
        if not val:
            continue
        parsed = urllib.parse.urlparse(val)
        if not parsed.netloc or (host and parsed.netloc.lower() != host):
            return False
    return True


def csrf_denied():
    return Response("跨站请求被拒绝，请从本平台管理页操作。", status_code=403)


def view_ok(request: Request):
    return auth_level(request) in ("admin", "viewer")


def need_auth():
    return Response("需要管理员密码", status_code=401, headers={"WWW-Authenticate": 'Basic realm="cost-gate admin", charset="UTF-8"'})


def svg_daily(month):
    with db() as c:
        rows = c.execute("SELECT day, team, SUM(cost) s FROM calls WHERE month=? GROUP BY day, team", (month,)).fetchall()
    y, m = map(int, month.split("-"))
    first = datetime(y, m, 1)
    nxt = datetime(y + (m == 12), m % 12 + 1, 1)
    days = [(first + timedelta(d)).strftime("%Y-%m-%d") for d in range((nxt - first).days)]
    val = {}
    for r in rows:
        val.setdefault(r["day"], {})[r["team"]] = r["s"]
    mx = max([sum(v.values()) for v in val.values()] + [0.01])
    W, H, pad = 1100, 220, 40
    bw = (W - pad * 2) / len(days)
    parts = [f'<svg viewBox="0 0 {W} {H + 40}" width="100%" role="img" aria-label="按日费用">']
    for g in range(5):
        gy = H - (H - 20) * g / 4
        parts.append(f'<line x1="{pad}" x2="{W - pad}" y1="{gy:.1f}" y2="{gy:.1f}" stroke="#EEE"/>'
                     f'<text x="{pad - 6}" y="{gy + 4:.1f}" font-size="11" text-anchor="end" fill="#888">¥{mx * g / 4:.{3 if mx < 1 else 2}f}</text>')
    for i, d in enumerate(days):
        x = pad + i * bw
        base = H
        for j, code in enumerate(TEAMS):
            v = val.get(d, {}).get(code, 0)
            h = (H - 20) * v / mx
            if h > 0:
                parts.append(f'<rect x="{x + 2:.1f}" y="{base - h:.1f}" width="{bw - 4:.1f}" height="{h:.1f}" fill="{TEAM_COLORS[j % len(TEAM_COLORS)]}"><title>{esc(d)} {esc(TEAMS[code]["name"])} ¥{v:.3f}</title></rect>')
                base -= h
        if i % 2 == 0:
            parts.append(f'<text x="{x + bw / 2:.1f}" y="{H + 16}" font-size="11" text-anchor="middle" fill="#888">{d[8:]}</text>')
    lx = pad
    for j, code in enumerate(TEAMS):
        parts.append(f'<rect x="{lx}" y="{H + 26}" width="12" height="10" fill="{TEAM_COLORS[j % len(TEAM_COLORS)]}"/>'
                     f'<text x="{lx + 16}" y="{H + 35}" font-size="12" fill="#555">{esc(TEAMS[code]["name"])}</text>')
        lx += 110
    parts.append("</svg>")
    return "".join(parts)


@app.get("/admin", response_class=HTMLResponse)
async def admin(request: Request, month: str = "", msg: str = ""):
    if not view_ok(request):
        return need_auth()
    is_admin = admin_ok(request)
    month = valid_month(month) or month_of()
    with db() as c:
        months = [r["month"] for r in c.execute("SELECT DISTINCT month FROM calls ORDER BY month DESC").fetchall()]
        tot = c.execute("SELECT COUNT(*) n, COALESCE(SUM(cost),0) s, COALESCE(SUM(prompt_tokens),0) p, COALESCE(SUM(completion_tokens),0) o, COALESCE(SUM(estimated),0) e FROM calls WHERE month=?", (month,)).fetchone()
        users = c.execute("""SELECT user_name, user_email, team, COUNT(*) n, SUM(prompt_tokens+completion_tokens) t, SUM(cost) s
                             FROM calls WHERE month=? GROUP BY user_email, team ORDER BY s DESC LIMIT 10""", (month,)).fetchall()
        tasks = c.execute("SELECT task, COUNT(*) n, SUM(cost) s FROM calls WHERE month=? GROUP BY task ORDER BY s DESC", (month,)).fetchall()
        chats = c.execute("""SELECT chat_id, MAX(user_name) u, team, COUNT(*) n, SUM(prompt_tokens) p, SUM(cost) s, MIN(ts) t0, MAX(ts) t1
                             FROM calls WHERE month=? AND chat_id<>'' GROUP BY chat_id, team ORDER BY s DESC LIMIT 10""", (month,)).fetchall()
        blocked = c.execute("""SELECT ts, user_name, team, status, note FROM calls WHERE month=? AND status IN (402, 413)
                               ORDER BY id DESC LIMIT 20""", (month,)).fetchall()
        recent = c.execute("SELECT * FROM calls WHERE month=? ORDER BY id DESC LIMIT 50", (month,)).fetchall()
    if month_of() not in months:
        months.insert(0, month_of())
    opts = "".join(f'<option {"selected" if m == month else ""}>{esc(m)}</option>' for m in months)
    brs = "".join(
        f"<tr><td>{esc(s['name'])}</td><td class='num'>¥{s['spent']:.2f}</td>"
        f"<td class='num'>¥{max(s['limit'] - s['spent'], 0.0):.2f}</td>"
        + (f"<td><form method='post' action='/admin/budget' style='margin:0;display:flex;gap:6px'>"
           f"<input type='hidden' name='team' value='{esc(code)}'><input name='limit' value='{s['limit']:.2f}' size='7'>"
           f"<button>保存</button></form></td>" if is_admin else f"<td class='num'>¥{s['limit']:.2f}</td>") +
        f"<td><div class='bar'><i style='width:{w}%;background:{col}'></i></div></td><td class='num'>{s['pct']:.1f}%</td><td>{st}</td></tr>"
        for code, s, col, w, st in budget_rows(month))
    urs = "".join(f"<tr><td>{esc(u['user_name'] or '（未知）')}</td><td>{esc(u['user_email'])}</td><td>{esc(TEAMS.get(u['team'], {}).get('name', u['team']))}</td>"
                  f"<td class='num'>{u['n']}</td><td class='num'>{(u['t'] or 0):,}</td><td class='num'>¥{(u['s'] or 0):.3f}</td></tr>" for u in users) or "<tr><td colspan=6 class='muted'>暂无</td></tr>"
    task_name = {"chat": "对话", "title_generation": "生成标题", "tags_generation": "生成标签", "follow_up_generation": "追问建议",
                 "embedding": "向量化", "query_generation": "检索词", "autocomplete_generation": "自动补全", "selfcheck": "密钥测试"}
    trs = "".join(f"<tr><td>{esc(task_name.get(t['task'], t['task']))}</td><td class='num'>{t['n']}</td><td class='num'>¥{(t['s'] or 0):.3f}</td></tr>" for t in tasks) or "<tr><td colspan=3 class='muted'>暂无</td></tr>"
    rrs = "".join(
        f"<tr><td>{esc(r['ts'][5:16].replace('T', ' '))}</td><td>{esc(r['user_name'])}</td><td>{esc(TEAMS.get(r['team'], {}).get('name', r['team']))}</td>"
        f"<td>{esc(task_name.get(r['task'], r['task']))}</td><td class='num'>{r['prompt_tokens']:,}</td><td class='num'>{r['cached_tokens']:,}</td>"
        f"<td class='num'>{r['completion_tokens']:,}</td><td class='num'>¥{r['cost']:.4f}{'*' if r['estimated'] else ''}</td>"
        f"<td class='num'>{r['latency_ms'] / 1000:.1f}s</td><td class='{'ok' if r['status'] == 200 else 'bad'}'>{r['status']}</td><td class='muted'>{esc(r['note'])[:60]}</td></tr>"
        for r in recent) or "<tr><td colspan=11 class='muted'>暂无</td></tr>"
    has_heavy_chat = any(CHAT_MAX_YUAN and (r["s"] or 0) >= CHAT_MAX_YUAN * 0.8 for r in chats)
    crs = "".join(
        f"<tr><td>{esc(r['u'] or '（未知）')}</td><td>{esc(TEAMS.get(r['team'], {}).get('name', r['team']))}</td>"
        f"<td class='muted'>{esc(r['chat_id'][:8])}…</td><td>{esc(r['t0'][5:16].replace('T', ' '))} ~ {esc(r['t1'][11:16])}</td>"
        f"<td class='num'>{r['n']}</td><td class='num'>{(r['p'] or 0) / max(r['n'], 1):,.0f}</td>"
        f"<td class='num {'bad' if CHAT_MAX_YUAN and (r['s'] or 0) >= CHAT_MAX_YUAN * 0.8 else ''}'>¥{(r['s'] or 0):.3f}</td></tr>"
        for r in chats) or "<tr><td colspan=7 class='muted'>暂无</td></tr>"
    brs2 = "".join(
        f"<tr><td>{esc(r['ts'][5:16].replace('T', ' '))}</td><td>{esc(r['user_name'])}</td>"
        f"<td>{esc(TEAMS.get(r['team'], {}).get('name', r['team']))}</td><td class='bad'>{r['status']}</td><td class='muted'>{esc(r['note'])}</td></tr>"
        for r in blocked) or "<tr><td colspan=5 class='muted'>本月没有被拦截的请求</td></tr>"
    notice = f"<div class='card' style='border-left:4px solid #3A9A5B'>{esc(msg)}</div>" if msg else ""
    readonly_badge = "" if is_admin else "<span class='muted'>只读模式：可查看报表和导出 CSV，不能修改额度或执行运维初始化</span>"

    blocked_open = " open" if blocked else ""
    blocked_summary = (
        f"<span class='bad'>被拦截的请求（最近 {len(blocked)} 条异常拦截）</span>"
        if blocked
        else "<span>被拦截的请求（本月 0 次拦截，运行正常）</span>"
    )
    chats_open = " open" if has_heavy_chat else ""

    ops_drawer = ""
    if is_admin:
        ops_drawer = f"""
<details class="card">
  <summary><span>低频运维与初始化工具箱（密钥连通测试 · Open WebUI 初始化 · 配置基线检查 · 批量建号）</span><span class="fold-hint">按需展开 ▾</span></summary>
  <div class="ops-subcard">
    <h3>1. 测试智谱 API 密钥</h3>
    <p class="muted">发送一条极短测试消息验证密钥与网络是否真正可用（约消耗 ¥0.001，记入管理员组额度）。</p>
    <form method="post" action="/admin/testkey" style="margin:0"><button type="submit" style="background:#D9822B">测试智谱密钥</button></form>
  </div>
  <div class="ops-subcard">
    <h3>2. 平台一键初始化（Open WebUI）</h3>
    <p class="muted">首次部署、修改提示词或新增用户组时执行一次（幂等可重复运行）：自动创建用户组组、隔离终端权限、配置用户组助手、快捷指令、额度显示过滤器并保存配置基线。</p>
    <form method="post" action="/admin/setup" style="display:flex;gap:8px;flex-wrap:wrap">
      <input name="email" placeholder="Open WebUI 管理员邮箱" size="28"><input name="password" type="password" placeholder="管理员密码" size="18"><button>一键初始化</button>
    </form>
  </div>
  <div class="ops-subcard">
    <h3>3. 配置漂移检查</h3>
    <p class="muted">与最近一次「一键初始化」保存的基线对比，排查是否有人在 Open WebUI 网页手工改动过助手、提示词、权限或过滤器。</p>
    <form method="post" action="/admin/drift" style="display:flex;gap:8px;flex-wrap:wrap">
      <input name="email" placeholder="Open WebUI 管理员邮箱" size="28"><input name="password" type="password" placeholder="管理员密码" size="18"><button style="background:#8C8C8C">检查配置</button>
    </form>
  </div>
  <div class="ops-subcard">
    <h3>4. 批量导入用户账号</h3>
    <p class="muted">每行一人：<b>姓名,登录名,用户组,初始密码</b>（登录名不含 @ 时自动补 <code>@localhost</code>；可选用户组：{esc("、".join(d["name"] for _, d in TEAMS.items()))}）。已存在的账号自动跳过。</p>
    <form method="post" action="/admin/users">
      <textarea name="lines" rows="5" style="width:100%;font:13px monospace;padding:8px;border:1px solid #C9D1DB;border-radius:5px" placeholder="张三,zhangsan,A 组,Abc12345&#10;李四,lisi,B 组,Abc12345"></textarea>
      <div style="display:flex;gap:8px;margin-top:8px;flex-wrap:wrap"><input name="email" placeholder="Open WebUI 管理员邮箱" size="28"><input name="password" type="password" placeholder="管理员密码" size="18"><button>导入账号</button></div>
    </form>
  </div>
</details>"""

    body = f"""{notice}
<div class="card" style="display:flex;gap:12px;align-items:center;flex-wrap:wrap">
<form method="get" style="margin:0">统计月份 <select name="month" onchange="this.form.submit()">{opts}</select></form>
<a href="/admin/export.csv?month={esc(month)}"><button type="button">导出本月明细 CSV（Excel 可打开）</button></a>
{readonly_badge}</div>

<div class="card"><div class="grid">
<div class="kpi">本月调用次数<b>{tot['n']:,}</b><span class="muted">含对话、标题生成与工具回合</span></div>
<div class="kpi">本月累计费用<b>¥{tot['s']:.2f}</b><span class="muted">按智谱实际 token 单价实时结算</span></div>
<div class="kpi">输入 / 输出 tokens<b>{tot['p']:,} / {tot['o']:,}</b><span class="muted">命中缓存部分按优惠单价计费</span></div>
<div class="kpi">估算计费调用<b>{tot['e']}</b><span class="muted">上游未回 usage 时按字数估算（流水标 *）</span></div></div></div>

<div class="card"><h2>用户组额度监控{"（修改月上限立即生效；填 0 即暂停该用户组调用）" if is_admin else ""}</h2>
<div class="scroll"><table><tr><th>用户组</th><th class="num">本月已用</th><th class="num">剩余可用</th><th>月上限（元）</th><th>使用进度</th><th class="num">占比</th><th>状态</th></tr>{brs}</table></div></div>

<details class="card"{blocked_open}>
  <summary>{blocked_summary}<span class="fold-hint">402 = 额度/单对话触顶 · 413 = 单次输入超 {MAX_INPUT_TOKENS / 10000:g} 万 tokens ▾</span></summary>
  <div class="scroll"><table><tr><th>时间</th><th>用户</th><th>用户组</th><th>状态码</th><th>拦截原因</th></tr>{brs2}</table></div>
</details>

<div class="card"><h2>按日费用趋势</h2>{svg_daily(month)}</div>

<details class="card" open>
  <summary><span>按用户 Top 10 与调用用途分布</span><span class="fold-hint">收起 / 展开 ▾</span></summary>
  <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:18px">
    <div><h3 style="margin:0 0 8px;font-size:14px;color:#1F3B5C">按人费用 Top 10</h3><div class="scroll"><table><tr><th>姓名</th><th>邮箱</th><th>用户组</th><th class="num">次数</th><th class="num">tokens</th><th class="num">费用</th></tr>{urs}</table></div></div>
    <div><h3 style="margin:0 0 8px;font-size:14px;color:#1F3B5C">按用途拆分</h3><table><tr><th>用途</th><th class="num">次数</th><th class="num">费用</th></tr>{trs}</table></div>
  </div>
</details>

<details class="card"{chats_open}>
  <summary><span>单个长对话花费 Top 10{"（存在接近单对话上限的长对话）" if has_heavy_chat else ""}</span><span class="fold-hint">单对话上限 ¥{CHAT_MAX_YUAN:g} ▾</span></summary>
  <p class="muted">标红表示已超过单对话上限的 80%；「平均输入 tokens」越高说明上下文越长，建议提醒用户及时开启新对话。</p>
  <div class="scroll"><table><tr><th>用户</th><th>用户组</th><th>对话</th><th>时间</th><th class="num">调用次数</th><th class="num">平均输入 tokens</th><th class="num">费用</th></tr>{crs}</table></div>
</details>

<details class="card">
  <summary><span>最近 50 次调用流水明细</span><span class="fold-hint">排查单笔耗时、缓存命中与截断备注 ▾</span></summary>
  <div class="scroll"><table><tr><th>时间</th><th>用户</th><th>用户组</th><th>用途</th><th class="num">输入</th><th class="num">缓存命中</th><th class="num">输出</th><th class="num">费用</th><th class="num">耗时</th><th>状态</th><th>备注</th></tr>{rrs}</table></div>
</details>
{ops_drawer}"""
    return page("费用管理", body, admin_link=False)


# ----------------------------------------------------------------- 配置检查
def _csv_safe(v):
    """防止 Excel CSV 公式注入：以公式触发字符开头时加前导单引号"""
    if isinstance(v, str) and v and v[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + v
    return v


@app.post("/admin/drift", response_class=HTMLResponse)
async def admin_drift(request: Request):
    if not admin_ok(request):
        return need_auth()
    if not csrf_ok(request):
        return csrf_denied()
    from owui_setup import Setup
    f = await _form(request)
    async with Setup(OWUI_URL, f.get("email", ""), f.get("password", ""), TEAMS, ADMIN_TEAM) as st:
        try:
            when, diffs = await st.check_drift(BASELINE_DIR)
        except Exception as e:
            return _result_page("配置检查", [(False, str(e))])
    if not diffs:
        body = (f"<div class='card'><h2>配置检查</h2><p class='ok'>✔ 和基线（{esc(when)} 一键初始化后）完全一致，没有人在界面上改过本平台的配置。</p>"
                "<p><a href='/admin'><button>返回管理页</button></a></p></div>")
        return page("配置检查", body, admin_link=False)
    trs = "".join(
        f"<tr><td>{esc(p)}</td><td>{'<span class=muted>（无）</span>' if a is None else esc(a)}</td>"
        f"<td class='{'bad' if b is None else 'warn'}'>{'（已删除）' if b is None else esc(b)}</td></tr>" for p, a, b in diffs[:200])
    body = f"""<div class="card"><h2>配置检查：发现 {len(diffs)} 处和基线不同</h2>
<p class="muted">基线 = {esc(when)} 最近一次「一键初始化」后的配置。下面是之后在 Open WebUI 界面上被改动的地方。
<br>处理办法：改动是有意的 → 把它写进代码（owui_setup.py），本机测试后再部署，再点一键初始化（会覆盖成代码里的设置并更新基线）；
不是有意的 → 直接点一键初始化恢复。</p>
<div class="scroll"><table><tr><th>位置</th><th>基线</th><th>现在</th></tr>{trs}</table></div>
<p><a href="/admin"><button>返回管理页</button></a></p></div>"""
    return page("配置检查", body, admin_link=False)


@app.post("/admin/budget")
async def admin_budget(request: Request):
    if not admin_ok(request):
        return need_auth()
    if not csrf_ok(request):
        return csrf_denied()
    form = await _form(request)
    team = form.get("team", "")
    try:
        limit = round(float(form.get("limit", "")), 2)
        if not (math.isfinite(limit) and limit >= 0 and team in TEAMS):
            raise ValueError
    except Exception:
        return RedirectResponse("/admin?msg=" + urllib.parse.quote("上限格式不对，请填数字"), status_code=303)
    with _db_lock, db() as c:
        c.execute("INSERT INTO budgets(team, limit_yuan, updated_at) VALUES(?,?,?) ON CONFLICT(team) DO UPDATE SET limit_yuan=excluded.limit_yuan, updated_at=excluded.updated_at",
                  (team, limit, now_cn().isoformat(timespec="seconds")))
    return RedirectResponse("/admin?msg=" + urllib.parse.quote(f"已把 {TEAMS[team]['name']} 的月上限改为 ¥{limit:.2f}"), status_code=303)


def _log_selfcheck_call(team, status_code, latency, ut=(0, 0, 0), cost=0.0, note=""):
    log_call(
        team=team, user_id="", user_name="管理员自检", user_email="", user_role="admin",
        chat_id="", task="selfcheck", endpoint="chat", model=MODELS[0], stream=0,
        prompt_tokens=ut[0], completion_tokens=ut[1], cached_tokens=ut[2],
        cost=cost, estimated=0, status=status_code, latency_ms=latency, note=note,
    )


def _interpret_testkey_response(resp, team: str, latency: int) -> str:
    if resp.status_code != 200:
        _log_selfcheck_call(team, resp.status_code, latency, note=resp.text[:200])
        if resp.status_code == 401:
            return "密钥无效（HTTP 401）：请检查 .env 里的 ZHIPU_API_KEY。"
        if resp.status_code == 429:
            return f"智谱返回 429（额度不足或并发超限）：{resp.text[:150]}"
        return f"智谱返回 HTTP {resp.status_code}：{resp.text[:150]}"

    try:
        data = resp.json()
    except Exception:
        data = None
    if not isinstance(data, dict):
        _log_selfcheck_call(
            team, resp.status_code, latency,
            note=f"上游返回非 JSON 响应：{resp.text[:200]}",
        )
        return f"上游返回 HTTP 200 但不是合法 JSON（可能被代理或网关拦截）：{resp.text[:120]}"

    ut = usage_tuple(data.get("usage")) or (0, 0, 0)
    _log_selfcheck_call(team, 200, latency, ut=ut, cost=calc_cost(*ut))
    return f"密钥有效：智谱正常应答（{latency} ms，消耗 {ut[0] + ut[1]} tokens）。"


@app.post("/admin/testkey")
async def admin_testkey(request: Request):
    if not admin_ok(request):
        return need_auth()
    if not csrf_ok(request):
        return csrf_denied()
    if MOCK:
        return RedirectResponse("/admin?msg=" + urllib.parse.quote("当前是模拟模式，不会连接智谱，无需测试密钥。"), status_code=303)
    if not UPSTREAM_KEY:
        return RedirectResponse("/admin?msg=" + urllib.parse.quote("尚未配置智谱 API 密钥（.env 里的 ZHIPU_API_KEY）。"), status_code=303)
    if not TEAMS or not MODELS:
        return RedirectResponse("/admin?msg=" + urllib.parse.quote("尚未配置用户组或模型。"), status_code=303)

    team = ADMIN_TEAM if ADMIN_TEAM in TEAMS else next(iter(TEAMS))
    body = {"model": MODELS[0], "messages": [{"role": "user", "content": "只回复：好"}], "max_tokens": 16, "stream": False}
    t0 = time.monotonic()
    try:
        resp = await _client.post(f"{UPSTREAM_BASE}/chat/completions", headers=upstream_headers(), json=body, timeout=60)
        msg = _interpret_testkey_response(resp, team, int((time.monotonic() - t0) * 1000))
    except Exception as e:
        msg = f"连接智谱失败：{type(e).__name__}。请先看自检页的网络连通项。"
    return RedirectResponse("/admin?msg=" + urllib.parse.quote(msg), status_code=303)


@app.get("/admin/export.csv")
async def admin_export(request: Request, month: str = ""):
    if not view_ok(request):
        return need_auth()
    month = valid_month(month) or month_of()
    with db() as c:
        rows = c.execute("SELECT * FROM calls WHERE month=? ORDER BY id", (month,)).fetchall()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["时间", "用户组", "姓名", "邮箱", "角色", "对话ID", "用途", "接口", "模型", "流式", "输入tokens", "缓存命中tokens",
                "输出tokens", "费用(元)", "是否估算", "HTTP状态", "耗时(ms)", "备注"])
    for r in rows:
        raw_row = [r["ts"], TEAMS.get(r["team"], {}).get("name", r["team"]), r["user_name"], r["user_email"], r["user_role"],
                   r["chat_id"], r["task"], r["endpoint"], r["model"], r["stream"], r["prompt_tokens"], r["cached_tokens"],
                   r["completion_tokens"], f"{r['cost']:.6f}", "是" if r["estimated"] else "", r["status"], r["latency_ms"], r["note"]]
        w.writerow([_csv_safe(v) for v in raw_row])
    data = "﻿" + buf.getvalue()
    fname = urllib.parse.quote(f"AI平台费用明细_{month}.csv")
    return Response(data.encode("utf-8"), media_type="text/csv; charset=utf-8",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{fname}"})


async def _form(request):
    return {k: v[0] for k, v in urllib.parse.parse_qs((await request.body()).decode("utf-8", "replace"), keep_blank_values=True).items()}


def _result_page(title, log):
    lis = "".join(f"<tr><td class='{'ok' if good else 'bad'}'>{'✔' if good else '✘'}</td><td>{esc(m)}</td></tr>" for good, m in log)
    return page(title, f"<div class='card'><h2>{esc(title)}</h2><table>{lis}</table><p><a href='/admin'><button>返回管理页</button></a></p></div>", admin_link=False)


@app.post("/admin/setup", response_class=HTMLResponse)
async def admin_setup(request: Request):
    if not admin_ok(request):
        return need_auth()
    if not csrf_ok(request):
        return csrf_denied()
    from owui_setup import Setup
    f = await _form(request)
    log = await Setup(OWUI_URL, f.get("email", ""), f.get("password", ""), TEAMS, ADMIN_TEAM).run_all(GATE_INTERNAL_URL, list(TEAMS), BASELINE_DIR)
    return _result_page("平台初始化结果", log)


@app.post("/admin/users", response_class=HTMLResponse)
async def admin_users(request: Request):
    if not admin_ok(request):
        return need_auth()
    if not csrf_ok(request):
        return csrf_denied()
    from owui_setup import Setup
    f = await _form(request)
    log = await Setup(OWUI_URL, f.get("email", ""), f.get("password", ""), TEAMS, ADMIN_TEAM).import_users(f.get("lines", ""))
    return _result_page("账号导入结果", log)


if __name__ == "__main__":
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    if not TEAMS:
        raise SystemExit("未配置 GATE_TEAMS，费用闸门无法启动。")
    if MOCK:
        print("=" * 60 + "\n【模拟模式】GATE_MOCK=1：不连接智谱，只用于本机测试\n" + "=" * 60, flush=True)
    uvicorn.run(app, host="0.0.0.0", port=int(_env("GATE_PORT", "8000")), log_level="info", access_log=False)
