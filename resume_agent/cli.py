"""命令行入口。没装 UI 之前先用这个跑通。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import config, pipeline


def _read_jd(arg_jd: str | None) -> str:
    if arg_jd:
        p = Path(arg_jd)
        if p.exists():
            return p.read_text(encoding="utf-8")
        return arg_jd

    print("粘贴 JD 正文，单独一行输入 END 结束。")
    print("也可以直接输入一个 txt 文件的路径。\n")
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    text = "\n".join(lines).strip()

    if text and not text.startswith(("http", "/", "C:", "D:", "F:")):
        return text
    candidate = Path(text)
    if text and candidate.exists():
        return candidate.read_text(encoding="utf-8")
    raise SystemExit("JD 是空的。")


def _ask_resume(arg: str | None) -> Path:
    raw = arg or input("简历 docx 路径：").strip().strip('"')
    path = Path(raw)
    if not path.exists():
        raise SystemExit(f"找不到文件：{path}")
    if path.suffix.lower() != ".docx":
        raise SystemExit("只支持 .docx。.doc 请先用 Word 另存为 docx。")
    return path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="按 JD 定制简历")
    parser.add_argument("--jd", help="JD 文本或 txt 路径")
    parser.add_argument("--resume", help="原版简历 docx 路径")
    parser.add_argument("--out", default="runs", help="输出目录，默认 runs")
    parser.add_argument("--init", action="store_true", help="生成配置文件后退出")
    args = parser.parse_args(argv)

    cfg = config.load()

    if args.init or not cfg.get("api_key"):
        path = config.save(cfg)
        print(f"配置文件：{path}")
        if not cfg.get("api_key"):
            print("填入 api_key 和 api_base 后重新运行。")
            return 0

    jd_text = _read_jd(args.jd)
    resume = _ask_resume(args.resume)

    report = pipeline.run(jd_text, resume, args.out, cfg)

    print("\n" + "=" * 52)
    print(f"岗位      {report['role']}")
    print(f"页数      {report['pages_before']} → {report['pages_after']}")
    print(f"改写      {len(report['applied'])} 段")
    if report["missed"]:
        print(f"未定位    {len(report['missed'])} 段")
    if report["number_risks"]:
        print(f"数字拦截  {len(report['number_risks'])} 条（已回退原文）")
    review = report.get("review") or {}
    if review:
        print(f"评分      {review.get('total', '?')}/25  {review.get('verdict', '')}")
    if report["overflow"] and report["overflow"] != "none":
        print(f"篇幅提示  {report['overflow']}")
    print("-" * 52)
    print(f"Word  {report['outputs']['docx']}")
    if report["outputs"]["pdf"]:
        print(f"PDF   {report['outputs']['pdf']}")
    print("=" * 52)
    return 0


if __name__ == "__main__":
    sys.exit(main())
