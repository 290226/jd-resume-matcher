"""生成示例简历。python tools/make_example.py"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

# A4 宽 595.28pt，左右各 44pt 边距，正文可用宽度就是 507pt
TEXT_WIDTH = 507


def set_font(run, size=10.5, bold=False, color=None):
    run.font.name = "等线"
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "等线")


def section(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    set_font(p.add_run(title), 11, bold=True)
    # 标题下加一条细线
    pPr = p._p.get_or_add_pPr()
    from docx.oxml import OxmlElement
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "999999")
    borders.append(bottom)
    pPr.append(borders)


def line(doc, left, right=""):
    """左侧写单位或项目名，右侧日期右对齐。

    日期用右对齐制表位，从右边距往回排。之前用的是固定左制表位，
    「2023.09 - 2026.06」这种长日期会超出右边距折行，折下来的半个日期
    又回落到最左边，每条经历都多占一行。
    """
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(TEXT_WIDTH), WD_TAB_ALIGNMENT.RIGHT)
    set_font(p.add_run(left), 10.5, bold=True)
    if right:
        p.add_run("\t")
        set_font(p.add_run(right), 10)
    return p


def bullet(doc, text):
    p = doc.add_paragraph(text, style="List Bullet")
    p.paragraph_format.space_after = Pt(1)
    # 悬挂缩进和左缩进取同一个值，符号才正好压在左边距上，不会凸出去
    p.paragraph_format.left_indent = Pt(16)
    p.paragraph_format.first_line_indent = Pt(-16)
    for r in p.runs:
        set_font(r, 10.5)


def build(path: Path) -> Path:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "等线"
    style.font.size = Pt(10.5)

    for s in doc.sections:
        s.page_width = Mm(210)          # A4
        s.page_height = Mm(297)
        s.top_margin = Pt(36)
        s.bottom_margin = Pt(36)
        s.left_margin = Pt(44)
        s.right_margin = Pt(44)

    name = doc.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(name.add_run("林 嘉 言"), 19, bold=True)

    contact = doc.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(contact.add_run("138-0000-0000  |  jia.yan.lin@example.com  |  上海  |  github.com/jialin"), 9.5,
             color=RGBColor(0x44, 0x44, 0x44))

    section(doc, "教育背景")
    # 示例简历放公开仓库，学校名做打码处理，避免把真实学历信息暴露出去
    line(doc, "XX 大学  电子信息  硕士", "2023.09 - 2026.06")
    line(doc, "XX 大学  自动化  本科", "2019.09 - 2023.06")

    section(doc, "实习经历")
    line(doc, "某激光雷达公司  感知算法实习生", "2025.03 - 2025.09")
    bullet(doc, "负责车载激光雷达镜头脏污检测模块的算法开发与数据闭环。")
    bullet(doc, "使用 Qwen-VL 对采集图像做初筛，配合规则过滤把模型调用量降低约 90%。")
    bullet(doc, "设计仰角带动态阈值策略，把残差噪声从 0.68m 降到 0.05m。")
    bullet(doc, "维护检测流水线的日常运行，处理线上告警。")

    line(doc, "某研究院  研究助理", "2023.07 - 2024.12")
    bullet(doc, "负责知识图谱补全任务，基于 Kinship 数据集训练 TransE 及改进模型。")
    bullet(doc, "通过引入 GCN 融合与 Optuna 调参，把 MRR 从 0.1064 提升到 0.2555。")
    bullet(doc, "整理实验记录并撰写技术报告。")

    section(doc, "项目经历")
    line(doc, "机械零件三维重建", "2025.10 - 至今")
    bullet(doc, "基于 DeepCAD 数据集实现正交三视图到三维体素的重建。")
    bullet(doc, "搭建 GCA 与 MGCL 模块，在 RTX 4090 上完成训练验证。")
    bullet(doc, "使用 AutoDL 容器环境管理 50GB 数据盘。")

    line(doc, "机械臂抓取策略学习", "2025.06 - 2025.09")
    bullet(doc, "在 PyBullet 仿真环境搭建抓取任务，用行为克隆训练 6 自由度机械臂策略。")
    bullet(doc, "采集 3000 条专家演示轨迹，成功率从 42% 提升到 78%。")
    bullet(doc, "把训练好的策略迁移到真实 UR5 机械臂，完成 20 次抓取测试。")

    section(doc, "专业技能")
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1)
    set_font(p.add_run("Python、PyTorch、Transformer、vLLM、Docker、Linux、Git"), 10.5)
    p2 = doc.add_paragraph()
    set_font(p2.add_run("熟悉 Qwen-VL 等多模态模型的推理与微调"), 10.5)

    section(doc, "其他")
    bullet(doc, "英语 CET-6，可无障碍阅读英文技术文档与论文。")
    bullet(doc, "持续跟进具身智能方向进展，复现过 Diffusion Policy 的仿真实验。")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


if __name__ == "__main__":
    out = build(ROOT / "examples" / "resume_example.docx")
    print(out)
