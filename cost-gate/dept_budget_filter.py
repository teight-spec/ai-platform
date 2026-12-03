"""
title: 部门额度显示
author: AI 平台管理员
version: 1.2.0
description: 每次对话前，在回复上方显示「本部门本月已用 ¥x / ¥y · 本对话 ¥a / ¥b」；额度用完时直接提示，不再调用模型；对话太长时提示新开对话。
"""
import math

from pydantic import BaseModel, Field
import httpx


class Filter:
    class Valves(BaseModel):
        gate_url: str = Field(default="http://cost-gate:8000", description="费用闸门的内部地址")
        dept_codes: str = Field(default="zc,cw,yx,zb", description="部门代码（= 模型连接前缀），逗号分隔")
        priority: int = Field(default=0, description="过滤器执行顺序")
        long_chat_hint: bool = Field(default=True, description="对话太长时提示员工新开对话，并请助手在本轮结束时收尾")

    _NUDGE_TEXT = (
        "（平台提示，不用单独回复：本对话已经比较长。做完当前这一步后，如有本次新确认的口径，"
        "先列出「建议记入部门说明」；再用一句话建议用户点「新对话」继续。）"
    )

    def __init__(self):
        self.valves = self.Valves()

    def _dept(self, model: dict):
        codes = {c.strip() for c in self.valves.dept_codes.split(",") if c.strip()}
        info = (model or {}).get("info") or {}
        for mid in (info.get("base_model_id") or "", (model or {}).get("id") or ""):
            if "." in mid and mid.split(".", 1)[0] in codes:
                return mid.split(".", 1)[0]
        return None

    @staticmethod
    def _nudge_model(body: dict):
        """只影响本次发给模型的内容（不写进对话记录）：请助手做完这一步后收尾"""
        msgs = body.get("messages") or []
        if not msgs or not isinstance(msgs[-1], dict) or msgs[-1].get("role") != "user":
            return
        content = msgs[-1].get("content")
        if isinstance(content, str):
            msgs[-1]["content"] = content + "\n\n" + Filter._NUDGE_TEXT
        elif isinstance(content, list):
            for part in reversed(content):
                if isinstance(part, dict) and part.get("type") == "text" and isinstance(part.get("text"), str):
                    part["text"] = part["text"] + "\n\n" + Filter._NUDGE_TEXT
                    return
            content.append({"type": "text", "text": Filter._NUDGE_TEXT})

    async def inlet(self, body: dict, __user__: dict = None, __model__: dict = None, __event_emitter__=None,
                    __metadata__: dict = None) -> dict:
        dept = self._dept(__model__)
        if not dept:
            return body
        chat_id = (__metadata__ or {}).get("chat_id") or ""
        try:
            async with httpx.AsyncClient(timeout=3, trust_env=False) as client:
                r = await client.get(f"{self.valves.gate_url.rstrip('/')}/api/spend", params={"dept": dept, "chat_id": chat_id})
                r.raise_for_status()
                s = r.json()
            if not isinstance(s, dict) or not isinstance(s.get("name"), str):
                return body
            required = ("spent", "limit", "pct")
            numbers = [s.get(k) for k in required] + [s[k] for k in ("chat_limit", "chat_spent") if k in s]
            if not all(type(value) in (int, float) and math.isfinite(value) for value in numbers):
                return body
            if s.get("chat_hint") and not isinstance(s["chat_hint"], str):
                return body
        except Exception:
            return body  # 查不到额度时不影响正常使用，费用闸门仍会兜底拦截
        if s.get("blocked"):
            raise Exception(f"【{s['name']}】本月 AI 额度已用完（已用 ¥{s['spent']:.2f} / 上限 ¥{s['limit']:.2f}），"
                            f"请联系平台管理员，下月 1 日自动恢复。")
        text = f"{s['name']} · 本月已用 ¥{s['spent']:.2f} / ¥{s['limit']:.2f}（{s['pct']:.0f}%）"
        if s.get("chat_limit") and chat_id and not chat_id.startswith("local:"):
            text += f" · 本对话 ¥{s.get('chat_spent', 0):.2f} / ¥{s['chat_limit']:g}"
            if s.get("chat_spent", 0) >= s["chat_limit"]:
                raise Exception(f"这个对话已用 ¥{s['chat_spent']:.2f}，达到单个对话上限 ¥{s['chat_limit']:g}。"
                                f"请点「新对话」重新开始（需要的结论可以复制过去，文件都在部门文件夹里）。")
        if s.get("warn"):
            text += "　已超过预警线，请节约使用"
        hint = s.get("chat_hint") or ""
        if hint and self.valves.long_chat_hint:
            text += "　｜　" + hint
            self._nudge_model(body)
        if __event_emitter__:
            await __event_emitter__({"type": "status", "data": {"description": text, "done": True, "hidden": False}})
        return body
