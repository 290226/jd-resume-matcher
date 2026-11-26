"""图形界面入口。python app.py"""

from __future__ import annotations

import subprocess
import sys
import threading
import time
import uuid
from pathlib import Path

import webview

from resume_agent import config, pipeline
from resume_agent.mock import load_example_responses

ROOT = Path(__file__).resolve().parent


def resource_path(rel: str) -> Path:
    """源码运行取项目目录，打包后取 PyInstaller 解压目录。"""
    base = Path(getattr(sys, "_MEIPASS", ROOT))
    return base / rel


HTML = resource_path("ui/index.html")
DEMO = "--demo" in sys.argv


class Api:
    def __init__(self) -> None:
        # 属性名以下划线开头，pywebview 才不会把它当成要暴露给 JS 的对象去递归遍历
        self._window = None
        self.jobs: dict[str, dict] = {}

    # ---- 界面日志 ----

    def log(self, msg: str) -> dict:
        """前端报错回传到本机日志，界面白屏时至少还有线索可查。"""
        line = f"{time.strftime('%H:%M:%S')} {msg}\n"
        try:
            with open(config.output_dir() / "ui.log", "a", encoding="utf-8") as fh:
                fh.write(line)
        except Exception:
            pass
        print("[ui]", msg, file=sys.stderr)
        return {"ok": True}

    # ---- 配置 ----

    def get_config(self) -> dict:
        cfg = config.load()
        key = (cfg.get("api_key") or "").strip()
        masked = ""
        if len(key) > 12:
            masked = f"{key[:6]}****{key[-4:]}"
        return {
            "api_base": cfg.get("api_base", ""),
            "model": cfg.get("model", ""),
            "api_key_masked": masked,
            "has_key": bool(key),
        }

    def save_config(self, base: str, key: str, model: str) -> dict:
        try:
            cfg = config.load()
            cfg["api_base"] = (base or "").strip() or cfg["api_base"]
            cfg["model"] = (model or "").strip() or cfg["model"]
            cfg["api_key"] = (key or "").strip()
            path = config.save(cfg)
            return {"ok": True, "path": str(path)}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    # ---- 文件 ----

    def pick_resume(self) -> dict:
        try:
            picked = self._window.create_file_dialog(
                webview.OPEN_DIALOG,
                allow_multiple=False,
                file_types=("Word 文档 (*.docx)", "所有文件 (*.*)"),
            )
        except Exception as exc:
            return {"path": "", "error": str(exc)}
        if not picked:
            return {"path": ""}
        path = Path(picked[0])
        return {"path": str(path), "size": path.stat().st_size}

    def is_demo(self) -> dict:
        """演示模式：不需要 Key，用预置响应跑示例数据。"""
        if not DEMO:
            return {"demo": False}
        resume = resource_path("examples/resume_example.docx")
        jd = resource_path("examples/jd_example.txt")
        if not resume.exists() or not jd.exists():
            return {"demo": False}
        return {
            "demo": True,
            "jd": jd.read_text(encoding="utf-8"),
            "resume": str(resume),
            "resume_name": resume.name,
            "resume_size": resume.stat().st_size,
        }

    # ---- 任务 ----

    def start_job(self, jd: str, resume: str, demo: bool = False) -> dict:
        cfg = config.load()
        llm = None
        if demo:
            llm = load_example_responses(ROOT)
            if llm is None:
                return {"ok": False, "error": "找不到演示数据 examples/offline"}
        elif not (cfg.get("api_key") or "").strip():
            return {"ok": False, "error": "还没配置 API Key"}

        job_id = uuid.uuid4().hex[:8]
        job: dict = {"lines": [], "done": False, "result": None, "error": None}
        self.jobs[job_id] = job

        def worker() -> None:
            try:
                def progress(msg: str) -> None:
                    job["lines"].append(msg)

                job["result"] = pipeline.run(
                    jd, resume, config.output_dir(), cfg, progress=progress, llm=llm
                )
            except SystemExit as exc:
                job["error"] = str(exc)
            except Exception as exc:
                job["error"] = f"{type(exc).__name__}: {exc}"
            finally:
                job["done"] = True

        threading.Thread(target=worker, daemon=True).start()
        return {"ok": True, "job_id": job_id}

    def poll(self, job_id: str) -> dict:
        job = self.jobs.get(job_id)
        if not job:
            return {"lines": [], "done": True, "result": None, "error": "任务不存在"}
        return {
            "lines": job["lines"],
            "done": job["done"],
            "result": job["result"],
            "error": job["error"],
        }

    # ---- 打开 ----

    def open_path(self, path: str) -> None:
        if not path:
            return
        p = Path(path)
        if p.is_file():
            try:
                import os

                os.startfile(str(p))     # noqa: S606
            except Exception:
                subprocess.Popen(["explorer", str(p)])

    def open_folder(self, path: str) -> None:
        if not path:
            return
        p = Path(path)
        if p.is_dir():
            subprocess.Popen(["explorer", str(p)])


def selftest() -> int:
    """打包后自检。无控制台模式下结果写到文件。"""
    import traceback

    lines: list[str] = []

    def check(name: str, fn) -> None:
        try:
            fn()
            lines.append(f"[OK]   {name}")
        except Exception as exc:
            lines.append(f"[FAIL] {name}: {exc}")
            lines.append(traceback.format_exc())

    out = config.output_dir()

    def t_docx() -> None:
        from docx import Document

        doc = Document()
        doc.add_paragraph("自检")
        p = out / "_selftest.docx"
        doc.save(str(p))
        p.unlink()

    def t_pdf() -> None:
        from docx import Document

        from resume_agent import docx_io

        doc = Document()
        doc.add_paragraph("自检文档")
        src = out / "_selftest.docx"
        dst = out / "_selftest.pdf"
        doc.save(str(src))
        pages = docx_io.export(src, dst)
        assert pages >= 1, f"页数异常 {pages}"
        src.unlink()
        dst.unlink(missing_ok=True)

    def t_ui() -> None:
        assert HTML.exists(), f"界面文件缺失 {HTML}"

    def t_webview() -> None:
        import webview

        assert hasattr(webview, "create_window")

    check("python-docx 读写", t_docx)
    check("Word COM 转 PDF", t_pdf)
    check("界面文件", t_ui)
    check("pywebview", t_webview)

    log = out / "selftest.log"
    log.write_text("\n".join(lines), encoding="utf-8")
    return 0


def main() -> int:
    if "--selftest" in sys.argv:
        return selftest()

    if not HTML.exists():
        print(f"找不到界面文件：{HTML}")
        return 1

    api = Api()
    window = webview.create_window(
        "简历定制",
        str(HTML),
        js_api=api,
        width=1140,
        height=820,
        min_size=(920, 660),
        background_color="#f6f7f9",
    )
    api._window = window
    webview.start()
    return 0


if __name__ == "__main__":
    sys.exit(main())
