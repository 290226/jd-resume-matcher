"""离线演示。不调 API，用预置响应跑通全链路，用来验证工程和看成品效果。

python tools/offline_demo.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from resume_agent import config, pipeline


class MockLLM:
    """按调用顺序返回预置 JSON。压缩轮不会触发，所以三次够用。"""

    def __init__(self, items: list[dict]):
        self.items = items
        self.calls = 0

    def chat(self, system: str, user: str, temperature: float = 0.3) -> str:
        return json.dumps(self.chat_json(system, user, temperature), ensure_ascii=False)

    def chat_json(self, system: str, user: str, temperature: float = 0.3) -> dict:
        idx = min(self.calls, len(self.items) - 1)
        self.calls += 1
        return self.items[idx]


def main() -> None:
    offline = ROOT / "examples" / "offline"
    items = [
        json.loads((offline / "p1_jd_profile.json").read_text(encoding="utf-8")),
        json.loads((offline / "p2_patch.json").read_text(encoding="utf-8")),
        json.loads((offline / "p3_review.json").read_text(encoding="utf-8")),
    ]

    jd = (ROOT / "examples" / "jd_example.txt").read_text(encoding="utf-8")
    resume = ROOT / "examples" / "resume_example.docx"

    cfg = config.load()
    cfg["max_chars_per_bullet"] = 45

    report = pipeline.run(
        jd, resume, ROOT / "demo_runs", cfg, llm=MockLLM(items)
    )

    print("\n" + "=" * 56)
    print(f"岗位      {report['role']}")
    print(f"页数      {report['pages_before']} → {report['pages_after']}")
    print(f"改写      {len(report['applied'])} 段")
    print(f"未定位    {len(report['missed'])} 段")
    print(f"数字拦截  {len(report['number_risks'])} 条")
    review = report.get("review") or {}
    print(f"评分      {review.get('total')}/25  {review.get('verdict')}")
    print(f"关键词    覆盖 {len(report['keyword_coverage'].get('covered', []))} 项，"
          f"缺 {len(report['keyword_coverage'].get('missing', []))} 项")
    print(f"Word      {report['outputs']['docx']}")
    print(f"PDF       {report['outputs']['pdf']}")
    print("=" * 56)


if __name__ == "__main__":
    main()
