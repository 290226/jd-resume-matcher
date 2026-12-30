"""生成测试用简历，并跑一遍不依赖 API 的冒烟测试。

用法：python tools/smoke_test.py
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

from resume_agent import docx_io


def make_sample(path: Path) -> Path:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "等线"
    style.font.size = Pt(10.5)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("张 三")
    run.bold = True
    run.font.size = Pt(18)

    contact = doc.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact.add_run("13800000000 | zhangsan@example.com | 上海")

    doc.add_paragraph().add_run("教育背景").bold = True
    doc.add_paragraph("XX 大学  电子信息  硕士                                        2023.09 - 2026.06")
    doc.add_paragraph("XX 大学  自动化  本科                                    2019.09 - 2023.06")

    doc.add_paragraph().add_run("工作经历").bold = True
    doc.add_paragraph("某某科技有限公司  算法实习生                          2025.03 - 2025.09")
    for line in [
        "负责雷达点云脏污检测模块的数据处理工作，把残差噪声从 0.68m 降到 0.05m。",
        "使用 Qwen-VL 对采集图像做初筛，配合规则过滤降低调用量。",
        "维护检测流水线的日常运行，保证线上服务稳定。",
    ]:
        doc.add_paragraph(line, style="List Bullet")

    doc.add_paragraph("某某研究院  研究助理                          2023.07 - 2024.12")
    for line in [
        "负责知识图谱补全任务，基于 Kinship 数据集做模型训练与评估。",
        "参与 TransE 模型的调参工作，记录实验结果。",
    ]:
        doc.add_paragraph(line, style="List Bullet")

    doc.add_paragraph().add_run("专业技能").bold = True
    doc.add_paragraph("Python、PyTorch、Transformer、vLLM、Docker")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


def smoke() -> None:
    sample = make_sample(ROOT / "samples" / "resume_sample.docx")
    print(f"样例简历：{sample}")

    doc = docx_io.open_document(sample)
    snap = docx_io.scan(doc)
    print(f"\n扫描到 {len(snap.segs)} 段，{snap.total_chars} 字，{snap.bullet_count} 条 bullet")
    for s in snap.segs[:6]:
        print(f"  [#{s.id}] ({s.kind}) {s.text[:40]}")

    source_text = "\n".join(s.text for s in snap.segs)

    # 正常补丁 + 一条编造数字的补丁
    patches = [
        {
            "id": "#8",
            "old": "负责雷达点云脏污检测模块的数据处理工作，把残差噪声从 0.68m 降到 0.05m。",
            "new": "重构雷达点云脏污检测的数据处理链路，把残差噪声从 0.68m 压到 0.05m。",
            "fact_check": "0.68、0.05 来自原文同段",
        },
        {
            "id": "#9",
            "old": "使用 Qwen-VL 对采集图像做初筛，配合规则过滤降低调用量。",
            "new": "用 Qwen-VL 做图像初筛，规则过滤后再调用模型，调用量降到原来的十分之一。",
            "fact_check": "none",
        },
        {
            "id": "#10",
            "old": "维护检测流水线的日常运行，保证线上服务稳定。",
            "new": "接管检测流水线运维，把日均 12000 次调用的失败率降到 0.3%。",
            "fact_check": "12000 来自原文",
        },
    ]

    risks = docx_io.check_numbers(patches, source_text)
    print(f"\n数字校验拦下 {len(risks)} 条：")
    for r in risks:
        print(f"  {r['id']} 多出数字 {r['extra_numbers']}")

    # 被拦下的不进补丁
    bad = {str(r["id"]).lstrip("#") for r in risks}
    clean = [p for p in patches if str(p["id"]).lstrip("#") not in bad]

    applied, missed = docx_io.apply_patches(snap, clean)
    print(f"\n应用 {applied}，未定位 {len(missed)}")

    out_docx = ROOT / "samples" / "resume_out.docx"
    docx_io.save_document(doc, out_docx)
    print(f"写出：{out_docx}")

    try:
        pages = docx_io.export(out_docx, ROOT / "samples" / "resume_out.pdf")
        print(f"页数：{pages}")
    except Exception as exc:
        print(f"导出失败（可能没装 Word）：{exc}")

    # 中文数字归一化检查
    print("\n中文数字归一化与误报检查：")
    cases = ["三年经验", "3年经验", "统一管理", "一部分工作", "十分之一", "一个团队"]
    for c in cases:
        print(f"  {c:<10} -> {sorted(docx_io.extract_numbers(c))}")

    # 缩字号兜底检查：生效字号要按比例变小，制表位不能动
    print("\n缩字号检查：")
    from docx import Document
    doc2 = Document(str(ROOT / "examples" / "resume_example.docx"))
    before = [docx_io._effective_size(r) for p in doc2.paragraphs for r in p.runs
              if r.text.strip()]
    tabs_before = sum(len(p.paragraph_format.tab_stops) for p in doc2.paragraphs)
    info = docx_io.scale_fonts(doc2, 0.9)
    after = [docx_io._effective_size(r) for p in doc2.paragraphs for r in p.runs
             if r.text.strip()]
    tabs_after = sum(len(p.paragraph_format.tab_stops) for p in doc2.paragraphs)

    dropped = sum(1 for a, b in zip(after, before) if a is not None and b is not None and a < b)
    print(f"  改动 run {info['runs']} 个，生效字号变小 {dropped} 个，最小 {info['smallest_pt']}pt")
    print(f"  最低字号不低于 {docx_io.FONT_FLOOR_PT}pt：{min(after) >= docx_io.FONT_FLOOR_PT}")
    print(f"  制表位 {tabs_before} -> {tabs_after}（应保持不变）")

    # 形态校验：自然段被拆成短句、被压得过短，都要打回
    print("\n形态校验：")
    prose = (
        "负责公司内部数据平台的日常维护与迭代，参与需求评审并拆解任务，"
        "和前端、算法同学一起把采集到的原始日志整理成可用的训练数据，"
        "同时承接了数据清洗脚本的迁移工作，保证历史任务的调度不中断。"
    )
    seg = docx_io.Seg(id=1, kind="para", text=prose, para=None, style="Normal")
    snap2 = docx_io.Snapshot(segs=[seg], total_chars=len(prose))
    cases = [
        ("正常改写", "接管内部数据平台的维护与迭代，参与需求评审并拆解任务，与前端和算法同学一起把原始日志整理成训练数据，同时完成清洗脚本迁移，保证历史任务调度不中断。"),
        ("换行切短句", "接管数据平台维护。\n参与需求评审。\n整理训练数据。"),
        ("压得过短", "接管数据平台维护，整理训练数据。"),
        ("拆成一串短句", "接管数据平台日常维护。参与需求评审拆解任务。整理采集原始日志数据。迁移数据清洗脚本任务。保证历史任务调度稳定。协调前端算法推进迭代。承接平台日常维护工作。保障训练数据质量可用。配合团队完成需求交付。维护线上服务稳定运行。"),
    ]
    for label, new_text in cases:
        patch = {"id": "#1", "old": prose, "new": new_text}
        issues = docx_io.check_shape([patch], snap2)
        print(f"  {label:<8} -> {'打回：' + '；'.join(issues[0]['reasons']) if issues else '通过'}")
    # 压缩阶段放宽下限，压短不该打回
    short = {"id": "#1", "old": prose, "new": "接管数据平台维护与迭代，参与需求评审并拆解任务，与前端和算法同学一起整理训练数据。"}
    print(f"  压缩放宽 -> {'打回' if docx_io.check_shape([short], snap2, allow_shrink=True) else '通过'}")

    # 技能行只许重排删减，不许塞新词
    skills = "测试与评测：台架与 HIL 环境搭建、CANoe 总线仿真与 UDS 诊断验证；测试用例设计、自动化测试脚本与工具开发、评测口径与判据库设计、badcase 聚类归因与缺陷闭环"
    seg3 = docx_io.Seg(id=2, kind="para", text=skills, para=None, style="Normal")
    snap3 = docx_io.Snapshot(segs=[seg3], total_chars=len(skills))
    list_cases = [
        ("只重排", "测试与评测：CANoe 总线仿真与 UDS 诊断验证、台架与 HIL 环境搭建；测试用例设计、自动化测试脚本与工具开发、评测口径与判据库设计、badcase 聚类归因与缺陷闭环"),
        ("塞关键词", "测试与评测：台架与 HIL 环境搭建、CANoe 总线仿真与 UDS 诊断验证；测试用例设计、自动化测试脚本与工具开发、测试方案、评测口径与判据库设计、测试标准与测试 SOP 文档输出、质量风险、质量管控与缺陷闭环"),
    ]
    for label, new_text in list_cases:
        issues = docx_io.check_shape([{"id": "#2", "old": skills, "new": new_text}], snap3)
        print(f"  技能行{label} -> {'打回：' + '；'.join(issues[0]['reasons']) if issues else '通过'}")


if __name__ == "__main__":
    smoke()
