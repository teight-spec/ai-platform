"""Unit tests for cost-gate app and Open WebUI budget filter."""
import asyncio
import base64
import importlib
import json
import os
import sqlite3
import sys
import tempfile
import unittest
import urllib.parse
from pathlib import Path
from unittest.mock import patch

import httpx
from fastapi.testclient import TestClient

COST_GATE_DIR = str(Path(__file__).resolve().parents[1])
if COST_GATE_DIR not in sys.path:
    sys.path.insert(0, COST_GATE_DIR)


def _basic(pw: str) -> dict[str, str]:
    tok = base64.b64encode(f"u:{pw}".encode()).decode()
    return {"Authorization": f"Basic {tok}"}


class TestCostGate(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        root = Path(cls.tmp.name)
        cls.env_backup = os.environ.copy()
        os.environ.update({
            "GATE_MOCK": "1",
            "GATE_MOCK_DELAY_MS": "0",
            "GATE_MODELS": "glm-5.3-flash",
            "ZHIPU_API_KEY": "",
            "UPSTREAM_BASE": "http://gateway-fixture.invalid/v1",
            "GATE_DB_PATH": str(root / "gate.db"),
            "GATE_TEAMS": "a|A 组|10|k-a;admin|管理员组|50|k-admin",
            "GATE_ADMIN_TEAM": "admin",
            "GATE_ADMIN_PASSWORD": "admin-pw",
            "GATE_VIEWER_PASSWORD": "viewer-pw",
            "TOOL_OUTPUT_MAX_CHARS": "100",
            "CHAT_MAX_YUAN": "1",
            "MAX_INPUT_TOKENS": "500",
        })
        import app as gate_app
        cls.app_mod = importlib.reload(gate_app)
        cls.client_cm = TestClient(cls.app_mod.app)
        cls.client = cls.client_cm.__enter__()

    @classmethod
    def tearDownClass(cls):
        cls.client_cm.__exit__(None, None, None)
        os.environ.clear()
        os.environ.update(cls.env_backup)
        cls.tmp.cleanup()

    def test_health_models_and_auth(self):
        r = self.client.get("/health")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["status"], "ok")
        self.assertTrue(r.json()["mock"])

        r_models = self.client.get("/v1/models")
        self.assertEqual(r_models.status_code, 200)
        self.assertEqual(r_models.json()["data"][0]["id"], "glm-5.3-flash")

        r_unauth = self.client.post("/v1/chat/completions", json={"model": "glm-5.3-flash", "messages": []})
        self.assertEqual(r_unauth.status_code, 401)

    def test_chat_completions_mock_and_tool_truncation_and_stream(self):
        hdr = {"Authorization": "Bearer k-a", "x-openwebui-chat-id": "c1",
               "x-openwebui-user-name": urllib.parse.quote("张三")}
        r = self.client.post("/v1/chat/completions", headers=hdr, json={
            "model": "glm-5.3-flash",
            "stream": False,
            "messages": [{"role": "user", "content": "hello"}],
        })
        self.assertEqual(r.status_code, 200)
        self.assertIn("模拟回复", r.json()["choices"][0]["message"]["content"])

        # Tool output truncation
        long_out = "A" * 150 + "B" * 150
        r_tool = self.client.post("/v1/chat/completions", headers=hdr, json={
            "model": "glm-5.3-flash",
            "stream": False,
            "messages": [{"role": "tool", "content": long_out}],
        })
        self.assertEqual(r_tool.status_code, 200)
        self.assertIn("已被费用闸门截断", r_tool.json()["choices"][0]["message"]["content"])

        # Streaming SSE
        r_sse = self.client.post("/v1/chat/completions", headers=hdr, json={
            "model": "glm-5.3-flash",
            "stream": True,
            "messages": [{"role": "user", "content": "hi"}],
        })
        self.assertEqual(r_sse.status_code, 200)
        self.assertIn("data: [DONE]", r_sse.text)

    def test_bad_request_bodies_and_limits(self):
        hdr = {"Authorization": "Bearer k-a"}
        self.assertEqual(self.client.post("/v1/chat/completions", headers=hdr, content="not-json").status_code, 400)
        self.assertEqual(self.client.post("/v1/chat/completions", headers=hdr, json=[1, 2]).status_code, 400)
        self.assertEqual(
            self.client.post("/v1/chat/completions", headers=hdr, json={
                "model": "glm-5.3-flash",
                "messages": [{"role": "user", "content": "x" * 2000}],
            }).status_code,
            413,
        )

    def test_embeddings_validation(self):
        hdr = {"Authorization": "Bearer k-a"}
        r = self.client.post("/v1/embeddings", headers=hdr, json={"input": "hello", "dimensions": 16})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(len(r.json()["data"][0]["embedding"]), 16)
        self.assertEqual(self.client.post("/v1/embeddings", headers=hdr, content="bad").status_code, 400)
        self.assertEqual(self.client.post("/v1/embeddings", headers=hdr, json=["bad"]).status_code, 400)
        self.assertEqual(self.client.post("/v1/embeddings", headers=hdr, json={"input": "hi", "dimensions": 8193}).status_code, 400)

    def test_selfcheck_admin_and_month_validation(self):
        r_sc = self.client.get("/")
        self.assertEqual(r_sc.status_code, 200)
        self.assertIn("连通性与配置自检", r_sc.text)

        self.assertEqual(self.client.get("/admin").status_code, 401)
        r_admin = self.client.get("/admin?month=invalid-month", headers=_basic("admin-pw"))
        self.assertEqual(r_admin.status_code, 200)
        self.assertNotIn("invalid-month", r_admin.text)
        self.assertEqual(self.app_mod.valid_month("2026-12"), "2026-12")

        r_csv = self.client.get("/admin/export.csv?month=bad", headers=_basic("viewer-pw"))
        self.assertEqual(r_csv.status_code, 200)

        # Viewer cannot mutate budget; admin can, but inf/negative rejected
        self.assertEqual(self.client.post("/admin/budget", headers=_basic("viewer-pw"), data={"team": "a", "limit": "20"}).status_code, 401)
        r_inf = self.client.post("/admin/budget", headers=_basic("admin-pw"), data={"team": "a", "limit": "inf"}, follow_redirects=False)
        self.assertEqual(r_inf.status_code, 303)
        self.assertEqual(self.app_mod.get_limit("a"), 10.0)

    def test_spend_api_and_budget_filter_resilience(self):
        r = self.client.get("/api/spend", params={"team": "a", "chat_id": "c1"})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["team"], "a")
        self.assertEqual(self.client.get("/api/spend", params={"team": "unknown"}).status_code, 404)

        import team_budget_filter
        flt = team_budget_filter.Filter()
        flt.valves.gate_url = "http://gateway-fixture.invalid"
        body = {"messages": [{"role": "user", "content": "hi"}]}
        new_client = httpx.AsyncClient
        cases = [(503, {}), (200, []), (200, {"name": "汇总暂不可用"})]
        for status, payload in cases:
            with self.subTest(status=status, payload=payload):
                transport = httpx.MockTransport(
                    lambda _, s=status, p=payload: httpx.Response(s, json=p)
                )
                with patch.object(
                    httpx,
                    "AsyncClient",
                    side_effect=lambda t=transport, **opts: new_client(transport=t, **opts),
                ):
                    out = asyncio.run(flt.inlet(body, __model__={"id": "a.glm-5.3-flash"}))
                self.assertEqual(out, body)

    def _fake_wire(self, frames, stream, chat_id):
        cancelled = []
        class Wire(httpx.AsyncByteStream):
            async def __aiter__(self):
                for frame in frames:
                    if isinstance(frame, Exception):
                        raise frame
                    yield frame

            async def aclose(self):
                cancelled.append(True)

        def local_only(request):
            self.assertEqual(request.url.host, "gateway-fixture.invalid")
            self.assertEqual(request.url.path, "/v1/chat/completions")
            self.assertEqual(request.method, "POST")
            return httpx.Response(200, stream=Wire(), headers={"content-type": "text/event-stream" if stream else "application/json"})

        upstream = httpx.AsyncClient(transport=httpx.MockTransport(local_only), trust_env=False)
        try:
            with (patch.object(self.app_mod, "MOCK", False),
                  patch.object(self.app_mod, "UPSTREAM_KEY", "offline-unit-fixture"),
                  patch.object(self.app_mod, "_client", upstream)):
                result = self.client.post("/v1/chat/completions",
                    headers={"Authorization": "Bearer k-a", "x-openwebui-chat-id": chat_id},
                    json={"model": "glm-5.3-flash", "messages": [{"role": "user", "content": "核对进度"}], "stream": stream})
        finally:
            asyncio.run(upstream.aclose())
        self.assertTrue(cancelled)
        with self.app_mod.db() as db:
            record = db.execute("SELECT status,prompt_tokens,completion_tokens,estimated,cost FROM calls WHERE chat_id=?",
                                (chat_id,)).fetchone()
        self.assertIsNotNone(record)
        return result, record

    def test_interrupted_read_closes_stream_and_reports_no_bill(self):
        result, entry = self._fake_wire([httpx.ReadError("synthetic connection lost")], False, "read-drop")
        self.assertEqual(result.status_code, 502)
        self.assertEqual(result.json()["error"]["type"], "upstream_read_error")
        self.assertEqual((entry["status"], entry["cost"]), (599, 0))

    def test_split_stream_lines_relay_and_account_from_usage(self):
        frames = [b'data: {"choices":[{"delta":{"content":"ok"}}]}\n\nda',
                  b'ta: {"usage":{"prompt_tokens":41,"completion_tokens":7}}\n\ndata: [DONE]\n\n']
        result, entry = self._fake_wire(frames, True, "stream-frames")
        self.assertEqual(result.status_code, 200)
        self.assertEqual(result.content, b"".join(frames))
        self.assertEqual((entry["prompt_tokens"], entry["completion_tokens"], entry["estimated"]), (41, 7, 0))

    def test_database_read_handle_closes_and_admin_accepts_configured_localized_password(self):
        with self.app_mod.db() as db:
            self.assertEqual(db.execute("SELECT 1").fetchone()[0], 1)
        with self.assertRaises(sqlite3.ProgrammingError):
            db.execute("SELECT 1")
        with patch.object(self.app_mod, "ADMIN_PASSWORD", "测试密码"):
            self.assertEqual(self.client.get("/admin", headers=_basic("测试密码")).status_code, 200)

    def test_parse_teams_rejects_placeholders_and_duplicates(self):
        parse = self.app_mod.parse_teams
        for bad in (
            "a|A 组|50|请填写密钥",
            "a|A 组|50|请生成随机值",
            "a|A 组|50|same-key;b|B 组|50|same-key",
            "a|A 组|50|k1;a|A 组二|50|k2",
        ):
            with self.subTest(bad=bad):
                with self.assertRaises(SystemExit):
                    parse(bad)
        ok = parse("a|A 组|50|k1;admin|管理员组|80|k2")
        self.assertEqual(set(ok), {"a", "admin"})

    def test_log_call_rejects_unknown_columns(self):
        with self.assertRaises(ValueError):
            self.app_mod.log_call(team="a", bogus_col="x")

    def test_csv_formula_injection_neutralized(self):
        csv_safe = self.app_mod._csv_safe
        for raw in ("=SUM(A1:A2)", "+cmd|' /C calc'!A0", "-1+1", "@SUM(1,2)", "\t=1", "\r=1"):
            self.assertEqual(csv_safe(raw), "'" + raw)
        self.assertEqual(csv_safe("正常文本"), "正常文本")
        self.assertEqual(csv_safe(123), 123)

        self.app_mod.log_call(
            team="a", endpoint="chat", model="glm-5.3-flash", stream=0,
            prompt_tokens=1, completion_tokens=1, cached_tokens=0, cost=0.0,
            estimated=0, status=200, latency_ms=1,
            user_id="u-csv", user_name="=HYPERLINK(\"http://evil\")",
            user_email="@bad@example.com", user_role="user", chat_id="csv-inj",
            task="chat", note="+2+3",
        )
        r = self.client.get("/admin/export.csv", headers=_basic("viewer-pw"))
        self.assertEqual(r.status_code, 200)
        self.assertIn("'=HYPERLINK(", r.text)
        self.assertIn("'@bad@example.com", r.text)
        self.assertIn("'+2+3", r.text)

    def test_embeddings_blocked_logged_and_non_200_free_with_content_type(self):
        # 1) Blocked team logs 402 to calls
        with patch.object(self.app_mod, "get_limit", return_value=0.0):
            r_blk = self.client.post(
                "/v1/embeddings",
                headers={"Authorization": "Bearer k-a", "x-openwebui-chat-id": "emb-blocked"},
                json={"input": "blocked"},
            )
        self.assertEqual(r_blk.status_code, 402)
        with self.app_mod.db() as db:
            row = db.execute(
                "SELECT endpoint, task, status, cost FROM calls WHERE chat_id=?",
                ("emb-blocked",),
            ).fetchone()
        self.assertIsNotNone(row)
        self.assertEqual((row["endpoint"], row["task"], row["status"], row["cost"]), ("embeddings", "embedding", 402, 0.0))

        # 2) Upstream non-200 sets cost=0.0 and preserves upstream content-type
        upstream = httpx.AsyncClient(
            transport=httpx.MockTransport(
                lambda _: httpx.Response(
                    502,
                    content=b"<html>bad gateway</html>",
                    headers={"content-type": "text/html; charset=utf-8"},
                )
            ),
            trust_env=False,
        )
        try:
            with (
                patch.object(self.app_mod, "MOCK", False),
                patch.object(self.app_mod, "UPSTREAM_KEY", "offline-unit-fixture"),
                patch.object(self.app_mod, "_client", upstream),
            ):
                r_err = self.client.post(
                    "/v1/embeddings",
                    headers={"Authorization": "Bearer k-a", "x-openwebui-chat-id": "emb-502"},
                    json={"input": "hi", "model": "embedding-3"},
                )
        finally:
            asyncio.run(upstream.aclose())
        self.assertEqual(r_err.status_code, 502)
        self.assertEqual(r_err.headers["content-type"].split(";")[0], "text/html")
        with self.app_mod.db() as db:
            row2 = db.execute(
                "SELECT status, cost, prompt_tokens FROM calls WHERE chat_id=?",
                ("emb-502",),
            ).fetchone()
        self.assertIsNotNone(row2)
        self.assertEqual((row2["status"], row2["cost"], row2["prompt_tokens"]), (502, 0.0, 0))

    def test_admin_testkey_missing_key_and_non_json_200(self):
        with (
            patch.object(self.app_mod, "MOCK", False),
            patch.object(self.app_mod, "UPSTREAM_KEY", ""),
        ):
            r_no_key = self.client.post("/admin/testkey", headers=_basic("admin-pw"), follow_redirects=False)
        self.assertEqual(r_no_key.status_code, 303)
        self.assertIn("ZHIPU_API_KEY", urllib.parse.unquote(r_no_key.headers["location"]))

        upstream = httpx.AsyncClient(
            transport=httpx.MockTransport(
                lambda _: httpx.Response(200, text="<html>portal login</html>", headers={"content-type": "text/html"})
            ),
            trust_env=False,
        )
        try:
            with (
                patch.object(self.app_mod, "MOCK", False),
                patch.object(self.app_mod, "UPSTREAM_KEY", "offline-unit-fixture"),
                patch.object(self.app_mod, "_client", upstream),
            ):
                r_html = self.client.post("/admin/testkey", headers=_basic("admin-pw"), follow_redirects=False)
        finally:
            asyncio.run(upstream.aclose())
        self.assertEqual(r_html.status_code, 303)
        loc = urllib.parse.unquote(r_html.headers["location"])
        self.assertIn("非合法 JSON" if "非合法 JSON" in loc else "不是合法 JSON", loc)

    def test_budget_filter_defaults_and_multimodal_nudge(self):
        import team_budget_filter
        flt = team_budget_filter.Filter()
        self.assertIn("admin", flt.valves.team_codes.split(","))
        self.assertEqual(flt._team({"id": "admin.glm-5.3-flash"}), "admin")

        # Multimodal with existing text block
        body_mm = {
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "image_url", "image_url": {"url": "data:image/png;base64,AAA"}},
                        {"type": "text", "text": "看图说话"},
                    ],
                }
            ]
        }
        flt._nudge_model(body_mm)
        self.assertIn("平台提示", body_mm["messages"][0]["content"][1]["text"])

        # Multimodal image-only list appends a new text part
        body_img = {
            "messages": [
                {"role": "user", "content": [{"type": "image_url", "image_url": {"url": "data:image/png;base64,AAA"}}]}
            ]
        }
        flt._nudge_model(body_img)
        self.assertEqual(len(body_img["messages"][0]["content"]), 2)
        self.assertEqual(body_img["messages"][0]["content"][1]["type"], "text")
        self.assertIn("平台提示", body_img["messages"][0]["content"][1]["text"])

    def test_owui_setup_diff_baseline_rotation_and_context_manager(self):
        import owui_setup

        diffs = []
        owui_setup._diff(
            {"a": 1, "b": {"x": "old", "drop": True}, "long": "x" * 70},
            {"a": 1, "b": {"x": "new", "add": 2}, "long": "y" * 70},
            "",
            diffs,
        )
        paths = [d[0] for d in diffs]
        self.assertIn("b › x", paths)
        self.assertIn("b › drop", paths)
        self.assertIn("b › add", paths)
        self.assertIn("long", paths)

        async def _exercise():
            teams = {"a": {"code": "a", "name": "A 组", "limit": 50.0, "key": "k-a"}}
            async with owui_setup.Setup("http://owui.invalid", "a@b", "pw", teams, "admin") as st:
                self.assertFalse(st.client.is_closed)
                with tempfile.TemporaryDirectory() as d:
                    async def fake_snap():
                        return {"用户组": {"A 组": {"说明": "ok"}}}
                    st.snapshot = fake_snap
                    for _ in range(25):
                        await st.save_baseline(d)
                    base_file = Path(d) / "基线.json"
                    self.assertTrue(base_file.is_file())
                    loaded = json.loads(base_file.read_text(encoding="utf-8"))
                    self.assertEqual(loaded["配置"]["用户组"]["A 组"]["说明"], "ok")
                    hist = [p.name for p in Path(d).iterdir() if p.name.startswith("基线_") and p.name.endswith(".json")]
                    self.assertEqual(len(hist), owui_setup.BASELINE_KEEP)
                    tmp_leftovers = [p.name for p in Path(d).iterdir() if p.name.endswith(".tmp")]
                    self.assertEqual(tmp_leftovers, [])
            self.assertTrue(st.client.is_closed)

        asyncio.run(_exercise())

    def test_admin_progressive_disclosure_and_stream_scanner(self):
        r_admin = self.client.get("/admin", headers=_basic("admin-pw"))
        self.assertEqual(r_admin.status_code, 200)
        self.assertIn("剩余可用", r_admin.text)
        self.assertIn("低频运维与初始化工具箱", r_admin.text)
        for action in ("/admin/testkey", "/admin/setup", "/admin/drift", "/admin/users"):
            self.assertIn(f'action="{action}"', r_admin.text)

        scanner = self.app_mod.StreamUsageScanner()
        scanner.feed(b'data: {"choices":[{"delta":{"content":"abc","reasoning_content":"xy"}}]}\n\n')
        scanner.feed(b"data: [DONE]\n\n")
        p, c, cached, est, note = scanner.finalize(prompt_chars=30)
        self.assertEqual(est, 1)
        self.assertEqual(cached, 0)
        self.assertGreater(p, 0)
        self.assertGreater(c, 0)
        self.assertIn("按字符估算", note)


if __name__ == "__main__":
    unittest.main(verbosity=2)
