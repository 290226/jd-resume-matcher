"""docx 读写。段落级改写，保留原有字体与项目符号。"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


@dataclass
class Seg:
    id: int
    kind: str          # "para" | "cell"
    text: str
    para: Paragraph
    style: str = ""


@dataclass
class Snapshot:
    segs: list[Seg] = field(default_factory=list)
    total_chars: int = 0
    bullet_count: int = 0

    def by_id(self, seg_id: int) -> Seg | None:
        for s in self.segs:
            if s.id == seg_id:
                return s
        return None


def _iter_blocks(doc):
    """按文档顺序产出段落，含表格单元格内的段落。"""
    body = doc.element.body
    seen = set()
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield "para", Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            for row in table.rows:
                for cell in row.cells:
                    key = id(cell._tc)
                    if key in seen:      # 合并单元格会重复返回同一个 tc
                        continue
                    seen.add(key)
                    for p in cell.paragraphs:
                        yield "cell", p


def scan(doc) -> Snapshot:
    snap = Snapshot()
    idx = 0
    for kind, para in _iter_blocks(doc):
        text = para.text.strip()
        if not text:
            continue
        idx += 1
        style = ""
        try:
            style = para.style.name or ""
        except Exception:
            pass
        seg = Seg(id=idx, kind=kind, text=text, para=para, style=style)
        snap.segs.append(seg)
        snap.total_chars += len(text)
        if _looks_like_bullet(para, style):
            snap.bullet_count += 1
    return snap


def _looks_like_bullet(para: Paragraph, style: str) -> bool:
    if "List" in style or "列表" in style:
        return True
    ppr = para._p.pPr
    if ppr is not None and ppr.numPr is not None:
        return True
    return len(para.text.strip()) > 20


def render_for_llm(snap: Snapshot) -> str:
    lines = []
    for s in snap.segs:
        lines.append(f"[#{s.id}] {s.text}")
    return "\n".join(lines)


def _norm(text: str) -> str:
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[，。；：、！？,.;:!?\"'“”‘’（）()《》<>\[\]]", "", text)
    return text


def _write_para(para: Paragraph, new_text: str) -> None:
    """把新文本写进一个已有 run，其余 run 清空，格式跟着宿主 run 走。"""
    runs = para.runs
    if not runs:
        para.add_run(new_text)
        return

    host = None
    for r in runs:                      # 优先挑不加粗的非空 run，避免整段变粗
        if r.text.strip() and not r.bold:
            host = r
            break
    if host is None:
        for r in runs:
            if r.text.strip():
                host = r
                break
    if host is None:
        host = runs[0]

    host.text = new_text
    for r in runs:
        if r is not host:
            r.text = ""


def apply_patches(snap: Snapshot, patches: list[dict]) -> tuple[list[str], list[dict]]:
    """返回 (成功应用的段落编号, 失败项)。"""
    applied: list[str] = []
    missed: list[dict] = []

    for patch in patches:
        seg = None
        raw_id = str(patch.get("id", "")).lstrip("#").strip()
        if raw_id.isdigit():
            seg = snap.by_id(int(raw_id))

        # id 对不上就退回文本匹配
        if seg is None:
            old_norm = _norm(patch.get("old", ""))
            if old_norm:
                for s in snap.segs:
                    if _norm(s.text) == old_norm:
                        seg = s
                        break

        if seg is None:
            missed.append({"reason": "定位失败", "patch": patch})
            continue

        new_text = (patch.get("new") or "").strip()
        if not new_text:
            missed.append({"reason": "新文本为空", "patch": patch})
            continue

        _write_para(seg.para, new_text)
        seg.text = new_text
        applied.append(f"#{seg.id}")

    return applied, missed


def delete_segments(snap: Snapshot, ids: list) -> list[str]:
    """删段落。整段移除 p 元素，不是清空文本，否则会留下空行。"""
    removed = []
    for raw in ids:
        sid = int(str(raw).lstrip("#").strip())
        seg = snap.by_id(sid)
        if seg is None:
            continue
        el = seg.para._p
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            removed.append(f"#{sid}")
    return removed


# ---------- 数字白名单 ----------

NUM_RE = re.compile(r"\d+(?:\.\d+)?")

# 中文数字只在紧跟量词时才认，否则"统一""一部分""十分之一"全会误判
CN_NUM_RE = re.compile(r"([零一二两三四五六七八九十百千万亿]+)(?=[年月日号个次倍条项人天周届位])")

CN_DIGITS = {
    "零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
    "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
    "百": 100, "千": 1000, "万": 10000, "亿": 100000000,
}


def _cn_to_arabic(token: str) -> str | None:
    total, section, num = 0, 0, 0
    for ch in token:
        if ch not in CN_DIGITS:
            return None
        val = CN_DIGITS[ch]
        if val >= 10:
            if num == 0:
                num = 1
            section += num * val
            if val >= 10000:
                total = (total + section) * val
                section = 0
            num = 0
        else:
            num = val
    result = total + section + num
    return str(result) if result else None


def extract_numbers(text: str) -> set[str]:
    nums = set(NUM_RE.findall(text))
    for token in CN_NUM_RE.findall(text):
        converted = _cn_to_arabic(token)
        if converted:
            nums.add(converted)
    return nums


def check_numbers(patches: list[dict], source_text: str) -> list[dict]:
    """新文本里的数字必须能在原文找到，否则判为疑似编造。"""
    allowed = extract_numbers(source_text)
    risks = []
    for patch in patches:
        extra = extract_numbers(patch.get("new", "")) - allowed
        if extra:
            risks.append(
                {
                    "id": patch.get("id"),
                    "text": patch.get("new"),
                    "extra_numbers": sorted(extra),
                }
            )
    return risks


# ---------- 导出 ----------

def _kill_orphan_word(since: float) -> None:
    """COM 退出后 Word 进程有时会残留，按启动时间判断只清理本次新起的。"""
    try:
        import psutil
    except ImportError:
        return
    for proc in psutil.process_iter(["name", "create_time"]):
        try:
            if (proc.info["name"] or "").lower() != "winword.exe":
                continue
            if proc.info["create_time"] >= since - 2:
                proc.kill()
        except Exception:
            continue


def export(docx_path: str | Path, pdf_path: str | Path | None = None, timeout: int = 90) -> int:
    """打开 Word 数页数，需要时另存 PDF，返回页数。

    有些 docx 存得不太规范，Word 会卡在打开阶段，但 python-docx 能正常读。
    数页数时遇到这种文件就重存一份副本再试，要出 PDF 则不做这个降级。
    """
    try:
        return _export_once(docx_path, pdf_path, timeout)
    except TimeoutError:
        if pdf_path is not None:
            raise
        import tempfile

        src = Path(docx_path)
        tmp = Path(tempfile.gettempdir()) / f"_ra_{src.stem}.docx"
        try:
            Document(str(src)).save(str(tmp))
            return _export_once(tmp, None, timeout)
        except TimeoutError:
            raise
        finally:
            tmp.unlink(missing_ok=True)


def _export_once(docx_path: str | Path, pdf_path: str | Path | None, timeout: int) -> int:
    import threading
    import time

    import pythoncom
    import win32com.client

    docx_abs = str(Path(docx_path).resolve())
    if pdf_path is not None:
        pdf_abs = str(Path(pdf_path).resolve())
        Path(pdf_abs).unlink(missing_ok=True)
    else:
        pdf_abs = None

    started = time.time()
    box: dict = {}

    def worker() -> None:
        pythoncom.CoInitialize()
        word = None
        doc = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(
                docx_abs,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
            pages = int(doc.ComputeStatistics(2))     # wdStatisticPages
            if pdf_abs:
                doc.SaveAs(pdf_abs, FileFormat=17)    # wdFormatPDF
            box["pages"] = pages
        except Exception as exc:                      # noqa: BLE001
            box["error"] = exc
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    thread.join(timeout)

    if thread.is_alive():
        _kill_orphan_word(started)
        raise TimeoutError(
            f"Word 打开 {Path(docx_path).name} 超过 {timeout} 秒没有响应。"
            f"通常是后台弹了对话框，检查一下任务栏里有没有 Word 窗口。"
        )
    if "error" in box:
        raise box["error"]

    time.sleep(0.3)
    _kill_orphan_word(started)
    return int(box["pages"])


def open_document(path: str | Path):
    return Document(str(path))


def save_document(doc, path: str | Path) -> Path:
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    return out
