"""用 Windows 内置 OCR 识别图片文字。

python tools/ocr_images.py 图片1.jpg 图片2.jpg
"""

from __future__ import annotations

import asyncio
import sys
from pathlib import Path

from winrt.windows.globalization import Language
from winrt.windows.graphics.imaging import BitmapDecoder
from winrt.windows.media.ocr import OcrEngine
from winrt.windows.storage.streams import FileRandomAccessStream

READ = 0   # FileAccessMode.Read，storage 模块在本机不可用，直接传枚举值


async def ocr_image(path: Path, lang: str = "zh-Hans-CN") -> str:
    stream = await FileRandomAccessStream.open_async(str(path.resolve()), READ)
    decoder = await BitmapDecoder.create_async(stream)
    bitmap = await decoder.get_software_bitmap_async()

    engine = OcrEngine.try_create_from_language(Language(lang))
    if engine is None:
        engine = OcrEngine.try_create_from_user_profile_languages()
    if engine is None:
        raise RuntimeError("系统没有可用的 OCR 语言包")

    result = await engine.recognize_async(bitmap)
    return "\n".join(line.text for line in result.lines)


async def main_async(paths: list[str]) -> None:
    for raw in paths:
        p = Path(raw)
        if not p.exists():
            print(f"[跳过] 找不到 {p}")
            continue
        print(f"\n{'=' * 50}\n{p.name}\n{'=' * 50}")
        try:
            text = await ocr_image(p)
            print(text if text.strip() else "（没识别到文字）")
        except Exception as exc:
            print(f"[失败] {type(exc).__name__}: {exc}")


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        sys.exit(1)
    asyncio.run(main_async(args))
