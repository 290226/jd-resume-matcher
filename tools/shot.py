"""截取界面窗口，用于 README 展示图。

只截目标窗口的矩形区域，不碰整个屏幕。
用法：
    python tools/shot.py 输出目录 [等待秒数 目标窗口标题]
"""
from __future__ import annotations

import sys
import time
from pathlib import Path

import win32con
import win32gui
from PIL import ImageGrab


def find_window(title: str) -> int:
    found: list[int] = []

    def cb(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        if win32gui.GetWindowText(hwnd) == title:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(cb, None)
    return found[0] if found else 0


def grab(hwnd: int, out: Path) -> bool:
    try:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    time.sleep(0.6)
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    if right - left < 200 or bottom - top < 200:
        return False
    img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out)
    print(f"{out}  {img.size[0]}x{img.size[1]}")
    return True


def main() -> int:
    out_dir = Path(sys.argv[1])
    wait = float(sys.argv[2]) if len(sys.argv) > 2 else 4.0
    title = sys.argv[3] if len(sys.argv) > 3 else "简历定制"
    time.sleep(wait)
    hwnd = find_window(title)
    if not hwnd:
        print(f"找不到窗口：{title}")
        return 1
    name = sys.argv[4] if len(sys.argv) > 4 else "shot.png"
    return 0 if grab(hwnd, out_dir / name) else 1


if __name__ == "__main__":
    sys.exit(main())
