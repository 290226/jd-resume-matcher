"""LLM 调用。走 OpenAI 兼容接口，用 requests 直接发，不引第三方 SDK。"""

from __future__ import annotations

import json
import re
import time

import requests


class LLMError(RuntimeError):
    pass


class TruncatedError(LLMError):
    """正文写到一半被 token 上限截断，加大预算重试通常就能过。"""


_SECRET_PATTERNS = (
    (re.compile(r"sk-[A-Za-z0-9_\-]{8,}"), "sk-****"),
    (re.compile(r"ghp_[A-Za-z0-9]{8,}"), "ghp_****"),
    (re.compile(r"github_pat_[A-Za-z0-9_]{8,}"), "github_pat_****"),
    (re.compile(r"(Bearer\s+)[A-Za-z0-9._\-]{8,}"), r"\1****"),
)


def mask_secrets(text: str) -> str:
    """错误信息可能被贴到 issue 里，先把密钥形态的串抹掉。"""
    out = str(text)
    for pattern, repl in _SECRET_PATTERNS:
        out = pattern.sub(repl, out)
    return out


class LLM:
    def __init__(self, cfg: dict):
        self.base = cfg["api_base"].rstrip("/")
        self.key = cfg["api_key"]
        self.model = cfg["model"]
        self.timeout = cfg.get("timeout", 300)
        self.max_tokens = cfg.get("max_tokens", 4096)
        self.session = requests.Session()

    def chat(
        self, system: str, user: str, temperature: float = 0.3, max_tokens: int | None = None
    ) -> str:
        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user},
            ],
            "temperature": temperature,
            "max_tokens": max_tokens or self.max_tokens,
        }
        url = f"{self.base}/chat/completions"
        headers = {
            "Authorization": f"Bearer {self.key}",
            "Content-Type": "application/json",
        }

        last_err = None
        budget = max_tokens or self.max_tokens
        for attempt in range(4):
            payload["max_tokens"] = budget
            try:
                resp = self.session.post(
                    url, headers=headers, json=payload, timeout=self.timeout
                )
                if resp.status_code == 200:
                    return _extract_content(resp.json())
                last_err = mask_secrets(f"HTTP {resp.status_code}: {resp.text[:300]}")
                if resp.status_code in (401, 403):
                    raise LLMError(f"鉴权失败，检查 api_key。{last_err}")
                if resp.status_code < 500 and resp.status_code != 429:
                    raise LLMError(last_err)
            except TruncatedError as exc:
                # 带推理的模型会先花 token 想，想多了正文就写不完。
                # 直接把预算翻倍再来一次，比让用户去改配置省事。
                last_err = str(exc)
                budget = min(budget * 2, 32000)
                if budget >= 32000 and attempt >= 2:
                    raise LLMError(f"{exc}（预算已加到 {budget}，不再重试）")
                continue
            except requests.RequestException as exc:
                last_err = mask_secrets(str(exc))
            time.sleep(2 * (attempt + 1))
        raise LLMError(f"调用失败：{last_err}")

    def chat_json(self, system: str, user: str, temperature: float = 0.3) -> dict:
        """要求返回 JSON，容忍模型包了代码块或加了前后废话。

        有些服务端截断了正文却照样报 stop，解析失败时只能靠加大预算重试。
        """
        budget = self.max_tokens
        last: LLMError | None = None
        for _ in range(3):
            raw = self.chat(system, user, temperature, max_tokens=budget)
            try:
                return parse_json_loose(raw)
            except LLMError as exc:
                last = exc
                if budget >= 32000:
                    raise
                budget = min(budget * 2, 32000)
        raise last or LLMError("解析失败")


def _extract_content(data: dict) -> str:
    """从响应里取正文。

    带推理的模型会先花 token 想，想多了正文就被截断，finish_reason 是 length。
    这种情况抛 TruncatedError，让上层加大预算重试，而不是把半截 JSON 交给下游。
    """
    choices = data.get("choices") or []
    if not choices:
        raise LLMError(f"响应里没有 choices：{mask_secrets(str(data)[:300])}")

    choice = choices[0]
    message = choice.get("message") or {}
    content = message.get("content")

    if choice.get("finish_reason") == "length":
        raise TruncatedError("模型写到一半碰到 token 上限")

    if content is None or not str(content).strip():
        content = message.get("reasoning") or message.get("reasoning_content") or ""
    if not str(content).strip():
        raise LLMError(f"模型返回了空内容：{mask_secrets(str(choice)[:300])}")
    return str(content)


def parse_json_loose(raw: str) -> dict:
    text = raw.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    # 退一步，抓最外层的花括号
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end > start:
        candidate = text[start : end + 1]
        try:
            return json.loads(candidate)
        except json.JSONDecodeError:
            pass
    raise LLMError(f"模型返回的不是合法 JSON：{raw[:300]}")
