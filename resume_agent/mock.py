"""离线模式。用预置响应替代模型调用，方便演示和自测。"""

from __future__ import annotations

import json
from pathlib import Path


class MockLLM:
    """按调用顺序返回预置 JSON。P1、P2、P3 各一次。"""

    def __init__(self, items: list[dict]):
        self.items = items
        self.calls = 0

    def chat(self, system: str, user: str, temperature: float = 0.3) -> str:
        return json.dumps(self.chat_json(system, user, temperature), ensure_ascii=False)

    def chat_json(self, system: str, user: str, temperature: float = 0.3) -> dict:
        idx = min(self.calls, len(self.items) - 1)
        self.calls += 1
        return self.items[idx]


def load_example_responses(base: Path) -> MockLLM | None:
    """读取 examples/offline 下的三段预置响应。缺失就返回 None。"""
    folder = base / "examples" / "offline"
    names = ["p1_jd_profile.json", "p2_patch.json", "p3_review.json"]
    if not all((folder / n).exists() for n in names):
        return None
    items = [json.loads((folder / n).read_text(encoding="utf-8")) for n in names]
    return MockLLM(items)
