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
    """优先用 PrintWindow 直接抓窗口内容，不怕被别的窗口盖住。

    ImageGrab 截的是屏幕区域，窗口一旦被抢到后面就截到别人的界面，
    所以只在 PrintWindow 拿不到内容时才回退到屏幕截图。
    """
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    if right - left < 200 or bottom - top < 200:
        return False

    img = _print_window(hwnd, right - left, bottom - top)
    if img is None:
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass
        time.sleep(0.6)
        img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)

    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out)
    print(f"{out}  {img.size[0]}x{img.size[1]}")
    return True


def _print_window(hwnd: int, width: int, height: int):
    """PW_RENDERFULLCONTENT 能让 WebView2 这类子窗口也渲染出来。"""
    try:
        import ctypes
        from ctypes import wintypes
        from PIL import Image

        user32 = ctypes.windll.user32
        gdi32 = ctypes.windll.gdi32

        hdc_screen = user32.GetDC(0)
        hdc = gdi32.CreateCompatibleDC(hdc_screen)
        bmp = gdi32.CreateCompatibleBitmap(hdc_screen, width, height)
        gdi32.SelectObject(hdc, bmp)

        PW_RENDERFULLCONTENT = 0x00000002
        ok = user32.PrintWindow(hwnd, hdc, PW_RENDERFULLCONTENT)

        class BITMAPINFOHEADER(ctypes.Structure):
            _fields_ = [
                ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG),
                ("biHeight", wintypes.LONG), ("biPlanes", wintypes.WORD),
                ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
                ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
                ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
                ("biClrImportant", wintypes.DWORD),
            ]

        bi = BITMAPINFOHEADER()
        bi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bi.biWidth = width
        bi.biHeight = -height          # 负数表示自上而下，省一次翻转
        bi.biPlanes = 1
        bi.biBitCount = 32
        bi.biCompression = 0

        buf = ctypes.create_string_buffer(width * height * 4)
        gdi32.GetDIBits(hdc, bmp, 0, height, buf, ctypes.byref(bi), 0)

        gdi32.DeleteObject(bmp)
        gdi32.DeleteDC(hdc)
        user32.ReleaseDC(0, hdc_screen)

        if not ok:
            return None
        return Image.frombuffer("RGBA", (width, height), buf, "raw", "BGRA", 0, 1).convert("RGB")
    except Exception as exc:
        print("PrintWindow 失败，回退屏幕截图：", exc)
        return None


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
