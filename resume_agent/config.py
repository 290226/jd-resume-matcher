"""配置读写。密钥放用户目录，不进项目。"""

from __future__ import annotations

import json
from pathlib import Path

CONFIG_DIR = Path.home() / ".resume_agent"
CONFIG_PATH = CONFIG_DIR / "config.json"

DEFAULTS = {
    "api_base": "https://api.deepseek.com/v1",
    "api_key": "",
    "model": "deepseek-chat",
    "timeout": 300,
    "max_tokens": 8192,
    "max_chars_per_bullet": 45,
    "max_compress_rounds": 2,
    "max_review_rounds": 2,
    # 文字压不下去时依次尝试的字号倍数，版式不动，只等比缩字号和行距
    "shrink_steps": [0.95, 0.90, 0.85],
}


def load() -> dict:
    cfg = dict(DEFAULTS)
    if CONFIG_PATH.exists():
        cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
    return cfg


def save(cfg: dict) -> Path:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return CONFIG_PATH


def require_api_key(cfg: dict) -> str:
    key = (cfg.get("api_key") or "").strip()
    if not key:
        raise SystemExit(
            f"还没配置 API key。\n"
            f"请编辑 {CONFIG_PATH}，填入 api_key 与 api_base 后重试。"
        )
    return key


def output_dir() -> Path:
    """输出目录。打包成 exe 后不能往临时解压目录写，统一放文档下。"""
    docs = Path.home() / "Documents"
    base = docs if docs.is_dir() else Path.home()
    out = base / "ResumeAgent"
    out.mkdir(parents=True, exist_ok=True)
    return out
