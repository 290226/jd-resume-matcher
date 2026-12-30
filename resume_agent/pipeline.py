"""主流程。JD 解析 → 改写 → 数字校验 → 回写 → 页数实测 → 压缩 → 评审。"""

from __future__ import annotations

import json
import shutil
from datetime import datetime
from pathlib import Path

from . import docx_io, prompts
from .llm import LLM, LLMError


def build_budget(snap: docx_io.Snapshot, orig_pages: int, max_chars: int) -> dict:
    per_page = snap.total_chars / max(orig_pages, 1)
    target = int(per_page * 0.95)
    return {
        "max_chars_per_bullet": max_chars,
        "max_total_chars": target,
        "max_bullets": max(6, int(snap.bullet_count * 0.9)),
        "note": (
            f"原简历实测 {orig_pages} 页、{snap.total_chars} 字。"
            f"改写后总字数不超过 {target} 字，bullet 不超过 "
            f"{max(6, int(snap.bullet_count * 0.9))} 条。"
        ),
    }


def _drop_patches(patch: dict, bad: list[dict]) -> None:
    """把被校验拦下的补丁从列表里剔除，那些段落就回退成原文。"""
    if not bad:
        return
    ids = {str(r.get("id", "")).lstrip("#") for r in bad}
    patch["patches"] = [
        p for p in patch.get("patches", [])
        if str(p.get("id", "")).lstrip("#") not in ids
    ]


def _dump(path: Path, obj) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _apply_and_export(
    resume_path: Path,
    patch: dict,
    work_docx: Path,
    work_pdf: Path,
    scale: float | None = None,
) -> tuple[int | None, list[str], list[dict]]:
    """从原简历重新加载，应用补丁，导出 PDF 并数页。

    scale 给了就再整体缩一次字号，用来兜住文字压不下去的超页情况。
    """
    doc = docx_io.open_document(resume_path)
    snap = docx_io.scan(doc)

    applied, missed = docx_io.apply_patches(snap, patch.get("patches", []))
    deleted = docx_io.delete_segments(snap, [d.get("id") for d in patch.get("delete", [])])

    if scale is not None:
        docx_io.scale_fonts(doc, scale)

    docx_io.save_document(doc, work_docx)

    try:
        pages = docx_io.export(work_docx, work_pdf)
    except Exception as exc:                     # Word 未安装或文件被占用
        return None, applied + [f"删除:{d}" for d in deleted], missed + [
            {"reason": f"导出失败：{exc}"}
        ]

    return pages, applied + [f"删除:{d}" for d in deleted], missed


def run(
    jd_text: str,
    resume_path: str | Path,
    out_dir: str | Path,
    cfg: dict,
    progress=print,
    llm=None,
) -> dict:
    resume_path = Path(resume_path).resolve()
    if not resume_path.exists():
        raise SystemExit(f"找不到简历：{resume_path}")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = Path(out_dir) / stamp
    out.mkdir(parents=True, exist_ok=True)
    (out / "jd.txt").write_text(jd_text, encoding="utf-8")

    llm = llm or LLM(cfg)
    max_chars = cfg.get("max_chars_per_bullet", 45)

    progress("[1/5] 解析原简历")
    doc = docx_io.open_document(resume_path)
    snap = docx_io.scan(doc)
    source_text = "\n".join(s.text for s in snap.segs)
    resume_block = docx_io.render_for_llm(snap)
    _dump(out / "snapshot.json", [{"id": s.id, "kind": s.kind, "text": s.text} for s in snap.segs])

    try:
        orig_pages = docx_io.export(resume_path)
    except Exception as exc:
        progress(f"    数页失败，按 1 页估算：{exc}")
        orig_pages = 1

    budget = build_budget(snap, orig_pages, max_chars)
    _dump(out / "budget.json", budget)
    progress(f"    原简历 {len(snap.segs)} 段、{snap.total_chars} 字、{orig_pages} 页")

    progress("[2/5] 解析 JD")
    try:
        profile = llm.chat_json(
            prompts.SYSTEM,
            prompts.fill(prompts.P1_JD, jd=jd_text),
            temperature=0.2,
        )
    except LLMError as exc:
        raise SystemExit(f"JD 解析失败：{exc}")
    _dump(out / "jd_profile.json", profile)
    progress(f"    岗位：{profile.get('role_title', '未知')}，"
             f"硬性要求 {len(profile.get('must_have', []))} 条")

    progress("[3/5] 改写简历")
    patch = llm.chat_json(
        prompts.SYSTEM,
        prompts.fill(
            prompts.P2_REWRITE,
            max_chars=max_chars,
            budget=json.dumps(budget, ensure_ascii=False, indent=2),
            resume=resume_block,
            profile=json.dumps(profile, ensure_ascii=False, indent=2),
        ),
        temperature=0.4,
    )
    _dump(out / "patch_r1.json", patch)

    risks = docx_io.check_numbers(patch.get("patches", []), source_text)
    all_number_risks = list(risks)
    if risks:
        progress(f"    数字校验拦下 {len(risks)} 条疑似编造，已回退为原文")
        _dump(out / "number_risks.json", risks)
        _drop_patches(patch, risks)

    shape_risks = docx_io.check_shape(patch.get("patches", []), snap)
    if shape_risks:
        progress(f"    形态校验拦下 {len(shape_risks)} 条（被拆成短句或篇幅走样），已回退为原文")
        _dump(out / "shape_risks.json", shape_risks)
        _drop_patches(patch, shape_risks)

    work_docx = out / "resume_out.docx"
    work_pdf = out / "resume_out.pdf"
    pages, applied, missed = _apply_and_export(resume_path, patch, work_docx, work_pdf)
    progress(f"    应用 {len(applied)} 段，未定位 {len(missed)} 段，输出 {pages} 页")

    progress("[4/5] 页数校验")
    rounds = 0
    while pages is not None and pages > 1 and rounds < cfg.get("max_compress_rounds", 2):
        rounds += 1
        progress(f"    第 {rounds} 轮压缩，当前 {pages} 页")
        patch = llm.chat_json(
            prompts.SYSTEM,
            prompts.fill(
                prompts.P2_COMPRESS,
                pages=pages,
                prev=json.dumps(patch, ensure_ascii=False, indent=2),
                resume=resume_block,
                profile=json.dumps(profile, ensure_ascii=False, indent=2),
                budget=json.dumps(budget, ensure_ascii=False, indent=2),
            ),
            temperature=0.3,
        )
        _dump(out / f"patch_compress_r{rounds}.json", patch)

        risks = docx_io.check_numbers(patch.get("patches", []), source_text)
        all_number_risks.extend(risks)
        if risks:
            _dump(out / f"number_risks_r{rounds}.json", risks)
            _drop_patches(patch, risks)
        shape_issues = docx_io.check_shape(patch.get("patches", []), snap, allow_shrink=True)
        if shape_issues:
            shape_risks.extend(shape_issues)
            _dump(out / f"shape_risks_r{rounds}.json", shape_issues)
            _drop_patches(patch, shape_issues)
        pages, applied, missed = _apply_and_export(resume_path, patch, work_docx, work_pdf)
        progress(f"    压缩后 {pages} 页")

    # 文字压了两轮还超页，就动字号。版式不动，只等比缩小字号和行距，
    # 从 95% 一档一档往下试，缩到 85% 还超就不再动了，那样已经影响阅读。
    shrink = None
    if pages is not None and pages > 1:
        progress("    文字压不下去，改缩字号")
        for factor in cfg.get("shrink_steps", [0.95, 0.90, 0.85]):
            pages, applied, missed = _apply_and_export(
                resume_path, patch, work_docx, work_pdf, scale=factor
            )
            if pages is None:
                break
            progress(f"    字号缩到 {factor:.0%}，{pages} 页")
            if pages <= 1:
                shrink = factor
                break

    if pages == 1:
        if shrink:
            progress(f"    正好一页，字号缩到 {shrink:.0%}")
        else:
            progress("    正好一页")
    elif pages is not None and pages > 1:
        progress(f"    压了 {rounds} 轮、字号缩到 {shrink or 0.85:.0%} 仍是 {pages} 页，看报告里的 overflow 提示")
    elif pages is not None and pages < 1:
        progress("    不足一页，内容偏少")

    progress("[5/5] 评审")
    final_doc = docx_io.open_document(work_docx)
    final_snap = docx_io.scan(final_doc)
    review = {}
    try:
        review = llm.chat_json(
            prompts.SYSTEM,
            prompts.fill(
                prompts.P3_REVIEW,
                resume=docx_io.render_for_llm(final_snap),
                profile=json.dumps(profile, ensure_ascii=False, indent=2),
            ),
            temperature=0.1,
        )
        _dump(out / "review.json", review)
        progress(f"    总分 {review.get('total', '?')}/25，"
                 f"{review.get('verdict', '?')}")
    except LLMError as exc:
        progress(f"    评审跳过：{exc}")

    report = {
        "run_at": stamp,
        "resume": resume_path.name,     # 只留文件名，避免分享报告时带出完整路径
        "role": profile.get("role_title"),
        "pages_before": orig_pages,
        "pages_after": pages,
        "compress_rounds": rounds,
        "font_scale": shrink,
        "budget": budget,
        "applied": applied,
        "missed": missed,
        "number_risks": all_number_risks,
        "shape_risks": shape_risks,
        "review": review,
        "gaps": patch.get("gaps", []),
        "keyword_coverage": patch.get("keyword_coverage", {}),
        "reorder": patch.get("reorder", []),
        "overflow": patch.get("overflow", "none"),
        "outputs": {
            "docx": str(work_docx),
            "pdf": str(work_pdf) if work_pdf.exists() else None,
        },
    }
    _dump(out / "report.json", report)

    if not work_pdf.exists():
        progress("    PDF 没生成，检查是否装了 Word 或 WPS")

    return report
