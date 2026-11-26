"""发布 Release 并上传构建产物。

python tools/publish_release.py v0.1.0 dist/ResumeAgent.exe
"""

from __future__ import annotations

import json
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path

OWNER = "290226"
REPO = "jd-resume-matcher"
API = "https://api.github.com"


def get_token() -> str:
    out = subprocess.run(
        ["git", "credential", "fill"],
        input="protocol=https\nhost=github.com\n\n",
        capture_output=True,
        text=True,
    ).stdout
    for line in out.splitlines():
        if line.startswith("password="):
            return line.split("=", 1)[1]
    raise SystemExit("拿不到 GitHub 凭据，先 git push 一次让凭据存进去")


def api_call(token: str, url: str, method: str = "GET", body: dict | None = None) -> dict:
    data = json.dumps(body, ensure_ascii=False).encode("utf-8") if body else None
    req = urllib.request.Request(
        url,
        method=method,
        data=data,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "Content-Type": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            return json.load(resp)
    except urllib.error.HTTPError as exc:
        raise SystemExit(f"HTTP {exc.code}: {exc.read().decode()[:400]}")


def upload_asset(token: str, release: dict, path: Path) -> dict:
    url = (
        f"https://uploads.github.com/repos/{OWNER}/{REPO}/releases/"
        f"{release['id']}/assets?name={path.name}"
    )
    data = path.read_bytes()
    req = urllib.request.Request(
        url,
        method="POST",
        data=data,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "Content-Type": "application/octet-stream",
            "Content-Length": str(len(data)),
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=600) as resp:
            return json.load(resp)
    except urllib.error.HTTPError as exc:
        raise SystemExit(f"上传失败 HTTP {exc.code}: {exc.read().decode()[:400]}")


def main() -> int:
    if len(sys.argv) < 3:
        print(__doc__)
        return 1
    tag, asset = sys.argv[1], Path(sys.argv[2])
    if not asset.exists():
        raise SystemExit(f"找不到文件 {asset}")

    token = get_token()

    notes = (Path(__file__).resolve().parent.parent / "docs" / "release-notes.md")
    body = notes.read_text(encoding="utf-8") if notes.exists() else f"版本 {tag}"

    release = api_call(
        token,
        f"{API}/repos/{OWNER}/{REPO}/releases",
        "POST",
        {
            "tag_name": tag,
            "name": tag,
            "body": body,
            "draft": False,
            "prerelease": False,
        },
    )
    print(f"Release 已建 {release['html_url']}")

    size_mb = asset.stat().st_size / 1048576
    print(f"上传 {asset.name}（{size_mb:.1f} MB）...")
    result = upload_asset(token, release, asset)
    print(f"上传完成 {result['browser_download_url']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
