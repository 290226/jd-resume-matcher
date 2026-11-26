"""LLM 调用。走 OpenAI 兼容接口，用 requests 直接发，不引第三方 SDK。"""

from __future__ import annotations

import json
import re
import time

import requests


class LLMError(RuntimeError):
    pass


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
        self.timeout = cfg.get("timeout", 180)
        self.session = requests.Session()

    def chat(self, system: str, user: str, temperature: float = 0.3) -> str:
        payload = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": user},
            ],
            "temperature": temperature,
        }
        url = f"{self.base}/chat/completions"
        headers = {
            "Authorization": f"Bearer {self.key}",
            "Content-Type": "application/json",
        }

        last_err = None
        for attempt in range(3):
            try:
                resp = self.session.post(
                    url, headers=headers, json=payload, timeout=self.timeout
                )
                if resp.status_code == 200:
                    data = resp.json()
                    return data["choices"][0]["message"]["content"]
                last_err = mask_secrets(f"HTTP {resp.status_code}: {resp.text[:300]}")
                if resp.status_code in (401, 403):
                    raise LLMError(f"鉴权失败，检查 api_key。{last_err}")
                if resp.status_code < 500 and resp.status_code != 429:
                    raise LLMError(last_err)
            except requests.RequestException as exc:
                last_err = mask_secrets(str(exc))
            time.sleep(2 * (attempt + 1))
        raise LLMError(f"调用失败：{last_err}")

    def chat_json(self, system: str, user: str, temperature: float = 0.3) -> dict:
        """要求返回 JSON，容忍模型包了代码块或加了前后废话。"""
        raw = self.chat(system, user, temperature)
        return parse_json_loose(raw)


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
