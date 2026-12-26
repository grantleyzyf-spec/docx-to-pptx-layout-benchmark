#!/usr/bin/env python3
"""Generate anonymized .docx benchmark fixtures and verified 16:9 reference .pptx outputs."""
from pathlib import Path
from PIL import Image, ImageDraw
from docx import Document
from docx.shared import Inches as DocxInches
from pptx import Presentation
from pptx.util import Inches

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "fixtures"
ASSETS = FIXTURES / "_assets"


def make_chart_png(path: Path, title: str, bars: list[tuple[str, int]], color: tuple[int, int, int]):
    img = Image.new("RGB", (960, 540), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, 960, 72], fill=(31, 78, 121))
    draw.text((32, 24), title, fill=(255, 255, 255))
    max_v = max(v for _, v in bars) or 1
    x = 80
    for label, val in bars:
        h = int((val / max_v) * 300)
        draw.rectangle([x, 420 - h, x + 120, 420], fill=color)
        draw.text((x + 10, 435), f"{label}: {val}", fill=(30, 41, 59))
        x += 200
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path)


def build_pair(stem: str, title: str, subtitle: str, sections: list[dict]):
    # 1. Build source .docx
    doc = Document()
    doc.add_heading(title, level=0)
    doc.add_paragraph(subtitle)
    for sec in sections:
        doc.add_heading(sec["heading"], level=1)
        doc.add_paragraph(sec["body"])
        if sec.get("table"):
            rows = sec["table"]
            tbl = doc.add_table(rows=len(rows), cols=len(rows[0]))
            for r_i, r in enumerate(rows):
                for c_i, val in enumerate(r):
                    tbl.cell(r_i, c_i).text = str(val)
        if sec.get("image"):
            doc.add_picture(str(sec["image"]), width=DocxInches(4.8))
            doc.add_paragraph(sec.get("caption", "Figure"))
    doc.save(str(FIXTURES / f"{stem}.docx"))

    # 2. Build structure-preserving 16:9 reference .pptx
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = title
    s0.placeholders[1].text = subtitle

    for sec in sections:
        sl = prs.slides.add_slide(prs.slide_layouts[5])
        sl.shapes.title.text = sec["heading"]
        tb = sl.shapes.add_textbox(Inches(0.7), Inches(1.4), Inches(11.9), Inches(1.1))
        tb.text_frame.word_wrap = True
        tb.text_frame.text = sec["body"]

        if sec.get("table"):
            rows = sec["table"]
            sh = sl.shapes.add_table(len(rows), len(rows[0]), Inches(0.7), Inches(2.7), Inches(11.9), Inches(3.2))
            for r_i, r in enumerate(rows):
                for c_i, val in enumerate(r):
                    sh.table.cell(r_i, c_i).text = str(val)
        elif sec.get("image"):
            sl.shapes.add_picture(str(sec["image"]), Inches(1.8), Inches(2.6), width=Inches(7.2))
            cap = sl.shapes.add_textbox(Inches(1.8), Inches(6.6), Inches(7.2), Inches(0.5))
            cap.text_frame.text = sec.get("caption", "Figure")

    prs.save(str(FIXTURES / f"{stem}.pptx"))


def main():
    FIXTURES.mkdir(parents=True, exist_ok=True)
    ASSETS.mkdir(parents=True, exist_ok=True)

    fig1 = ASSETS / "lesson_progress.png"
    fig2 = ASSETS / "latency_dist.png"
    fig3 = ASSETS / "layout_pass_rate.png"
    make_chart_png(fig1, "Lesson Activity Completion (%)", [("Intro", 96), ("Lab", 88), ("Quiz", 92), ("Review", 94)], (37, 99, 235))
    make_chart_png(fig2, "Conversion Latency (ms)", [("Doc1", 420), ("Doc2", 610), ("Doc3", 530), ("Doc4", 490)], (16, 185, 129))
    make_chart_png(fig3, "Rubric Checks Passed (F1-F6)", [("Native", 6), ("SummaryAI", 2), ("RawCLI", 4), ("Manual", 6)], (217, 119, 6))

    build_pair(
        "01_bilingual_lesson_plan",
        "Unit 3 Bilingual Lesson Plan / 第三单元双语教学设计",
        "Structured teaching design fixture testing CJK+Latin typography, native rubric table, and inline chart preservation.",
        [
            {
                "heading": "1. Learning Objectives / 教学目标",
                "body": "Students compare linear and quadratic growth patterns using real datasets and bilingual mathematical terms.",
            },
            {
                "heading": "2. Assessment Rubric Table / 表现性评价量表",
                "body": "The rubric below must remain an editable native PowerPoint table rather than flattened bullets.",
                "table": [
                    ["Dimension", "Level 3 (Mastery)", "Level 2 (Developing)", "Weight"],
                    ["Data Modeling 数据建模", "Derives equation with zero error", "Needs step hint", "40%"],
                    ["Visual Reasoning 图示说理", "Links graph slope to context", "Reads single point", "35%"],
                    ["Peer Review 同伴互评", "Gives concrete revision advice", "General comment", "25%"],
                ],
            },
            {
                "heading": "3. Classroom Completion Chart / 课堂达成图",
                "body": "Inline figure must remain paired with its caption in sequence.",
                "image": fig1,
                "caption": "Figure 1: Anonymized classroom stage completion rate across 4 lesson phases.",
            },
        ],
    )

    build_pair(
        "02_clinical_metrics_tables",
        "Quarterly Clinical QA Summary / 临床质量季度复核报告",
        "Multi-table benchmark fixture evaluating table fidelity across consecutive structured slides.",
        [
            {
                "heading": "1. Cohort Screening Summary / 队列筛查指标",
                "body": "All figures below are synthetic benchmark numbers designed to validate multi-column alignment.",
                "table": [
                    ["Site Code", "Enrolled", "Completed", "Retention"],
                    ["SITE-A", "120", "114", "95.0%"],
                    ["SITE-B", "98", "91", "92.9%"],
                    ["SITE-C", "145", "139", "95.9%"],
                ],
            },
            {
                "heading": "2. Protocol Deviation Breakdown / 偏离分类表",
                "body": "Secondary table verifies sequential multi-table preservation without cell merging corruption.",
                "table": [
                    ["Category", "Q1 Count", "Q2 Count", "Action"],
                    ["Visit Window", "4", "2", "Automated reminder"],
                    ["Lab Labeling", "3", "1", "Barcode check"],
                ],
            },
            {
                "heading": "3. Next Quarter Priorities / 下季度改进重点",
                "body": "Standardize intake templates and retain editable slides for cross-department sign-off.",
            },
        ],
    )

    build_pair(
        "03_engineering_figures_brief",
        "Document Pipeline Benchmark Brief / 文档管线压测简报",
        "Multi-figure + table fixture verifying sequential chart placement and deterministic audit metrics.",
        [
            {
                "heading": "1. Pipeline Latency Profile / 转换耗时分布",
                "body": "Measured across four representative .docx structures containing mixed CJK and English text.",
                "image": fig2,
                "caption": "Figure 1: Deterministic conversion latency (ms) by fixture profile.",
            },
            {
                "heading": "2. Fidelity Rubric Score / 保真度评分对照",
                "body": "Native structure-preserving conversion retains all 6 rubric dimensions (F1-F6).",
                "image": fig3,
                "caption": "Figure 2: Rubric dimensions passed out of 6 verifiable fidelity checks.",
            },
            {
                "heading": "3. Summary Checklist / 核心验收清单",
                "body": "Final verification matrix exported as a native table for stakeholder editing.",
                "table": [
                    ["Check", "Target", "Observed"],
                    ["Empty Slides", "0", "0"],
                    ["Editable Tables", "Preserved", "Preserved"],
                    ["Image Captions", "Paired", "Paired"],
                ],
            },
        ],
    )
    print("Generated 3 .docx + 3 .pptx fixtures in", FIXTURES)


if __name__ == "__main__":
    main()
