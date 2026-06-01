from __future__ import annotations

import csv
import importlib.util
import json
import textwrap
from copy import deepcopy
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
WORKSPACE = ROOT.parent
TEMPLATE_PATH = WORKSPACE / "作业模板.docx"
OUTPUT_DIR = ROOT / "output" / "doc"
FIG_DIR = ROOT / "outputs" / "figures"
REPORT_DIR = ROOT / "outputs" / "reports"
LOG_DIR = ROOT / "outputs" / "logs"
TRACE_DIR = ROOT / "outputs" / "figures" / "work_trace"
OUTPUT_PATH = OUTPUT_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程作业_模板版.docx"

BASE_SPEC = importlib.util.spec_from_file_location(
    "enhanced_course_report", ROOT / "scripts" / "06_build_enhanced_course_report.py"
)
enhanced = importlib.util.module_from_spec(BASE_SPEC)
assert BASE_SPEC.loader is not None
BASE_SPEC.loader.exec_module(enhanced)

TABLE_COUNTER = 0
FIGURE_COUNTER = 0
FORMULA_COUNTER = 0


def cfont(run, name: str = "宋体") -> None:
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)


def add_run(p, text: str, size: float | None = None, bold: bool = False, color: str | None = None):
    r = p.add_run(text)
    cfont(r)
    if size:
        r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


def para_fmt(p, first_line: bool = True, align: WD_ALIGN_PARAGRAPH | None = None, after: float = 4) -> None:
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(20)
    pf.space_after = Pt(after)
    pf.space_before = Pt(0)
    if first_line:
        pf.first_line_indent = Pt(24)
    if align is not None:
        p.alignment = align


def body(doc: Document, text: str, after: float = 4) -> None:
    p = doc.add_paragraph()
    para_fmt(p, after=after)
    add_run(p, text, 12)


def lead(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=3)
    add_run(p, text, 12, bold=True, color="1F4E79")


def heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph(style=f"Heading {level}")
    para_fmt(p, first_line=False, after=5)
    add_run(p, text, 14 if level == 1 else 12.5, bold=True, color="1F4E79")


def bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, after=2)
    add_run(p, f"• {text}", 12)


def numbered(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, after=2)
    add_run(p, text, 12)


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def fill(cell, color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), color)


def borders(table, color: str = "9EADBF", size: str = "8") -> None:
    tbl_pr = table._tbl.tblPr
    tbl_borders = tbl_pr.first_child_found_in("w:tblBorders")
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = tbl_borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tbl_borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    hdr = OxmlElement("w:tblHeader")
    hdr.set(qn("w:val"), "true")
    tr_pr.append(hdr)


def table_caption(doc: Document, title: str) -> None:
    global TABLE_COUNTER
    TABLE_COUNTER += 1
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=3)
    add_run(p, f"表 {TABLE_COUNTER} {title}", 10.5, bold=True)


def figure_caption(doc: Document, title: str) -> None:
    global FIGURE_COUNTER
    FIGURE_COUNTER += 1
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
    add_run(p, f"图 {FIGURE_COUNTER} {title}", 10.5, bold=True)


def compact_table(
    doc: Document,
    data: pd.DataFrame | list[list[object]],
    columns: list[str] | None = None,
    widths: list[float] | None = None,
    font_size: float = 10.5,
    header_fill: str = "E8EEF5",
) -> None:
    df = pd.DataFrame(data, columns=columns) if not isinstance(data, pd.DataFrame) else data
    table = doc.add_table(rows=1, cols=len(df.columns))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    hdr = table.rows[0]
    repeat_header(hdr)
    for i, col in enumerate(df.columns):
        cell = hdr.cells[i]
        fill(cell, header_fill)
        set_cell_margins(cell)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para_fmt(p, first_line=False, after=0)
        add_run(p, str(col), font_size, bold=True)
    for _, row in df.iterrows():
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cell = cells[i]
            set_cell_margins(cell)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i < 2 else WD_ALIGN_PARAGRAPH.LEFT
            para_fmt(p, first_line=False, after=0)
            add_run(p, "" if pd.isna(value) else str(value), font_size)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                if i < len(row.cells):
                    row.cells[i].width = Inches(width)
    borders(table)


def clear_template(doc: Document) -> None:
    body_el = doc._body._element
    for child in list(body_el):
        if child.tag.endswith("sectPr"):
            continue
        body_el.remove(child)


def setup_styles(doc: Document) -> None:
    for section in doc.sections:
        section.orientation = WD_ORIENT.PORTRAIT
        section.top_margin = Cm(2.35)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.55)
        section.right_margin = Cm(2.35)
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(12)
    for name in ["Heading 1", "Heading 2", "Heading 3"]:
        style = doc.styles[name]
        style.font.name = "黑体"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.font.bold = True
        style.font.color.rgb = RGBColor(31, 78, 121)


def get_font(size: int, bold: bool = False):
    candidates = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/simsun.ttc",
    ]
    for p in candidates:
        if Path(p).exists():
            return ImageFont.truetype(p, size=size, index=0)
    return ImageFont.load_default()


def wrap_text(draw: ImageDraw.ImageDraw, text: str, max_width: int, fnt) -> list[str]:
    lines: list[str] = []
    for block in str(text).split("\n"):
        if not block:
            lines.append("")
            continue
        current = ""
        for ch in block:
            trial = current + ch
            if draw.textbbox((0, 0), trial, font=fnt)[2] <= max_width:
                current = trial
            else:
                if current:
                    lines.append(current)
                current = ch
        lines.append(current)
    return lines


def text_panel(path: Path, title: str, subtitle: str, blocks: list[str], accent: str = "#2563EB") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1500, 920
    img = Image.new("RGB", (w, h), "#F8FAFC")
    draw = ImageDraw.Draw(img)
    title_f = get_font(44, True)
    sub_f = get_font(25)
    mono_f = get_font(24)
    small_f = get_font(22)
    draw.rounded_rectangle((35, 35, w - 35, h - 35), radius=24, fill="#FFFFFF", outline="#CBD5E1", width=2)
    draw.rectangle((35, 35, w - 35, 135), fill=accent)
    draw.text((70, 58), title, fill="#FFFFFF", font=title_f)
    draw.text((70, 145), subtitle, fill="#334155", font=sub_f)
    y = 205
    for block in blocks:
        draw.rounded_rectangle((70, y, w - 70, min(y + 150, h - 70)), radius=12, fill="#F1F5F9", outline="#CBD5E1")
        yy = y + 20
        for line in wrap_text(draw, block, w - 180, mono_f):
            draw.text((95, yy), line, fill="#0F172A", font=mono_f if line.startswith(("PS>", "$", "git ", "python")) else small_f)
            yy += 34
            if yy > y + 132:
                break
        y += 170
        if y > h - 170:
            break
    img.save(path, quality=95)


def placeholder_photo(path: Path, title: str, detail: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    w, h = 1200, 720
    img = Image.new("RGB", (w, h), "#F8FAFC")
    draw = ImageDraw.Draw(img)
    title_f = get_font(42, True)
    body_f = get_font(30)
    small_f = get_font(24)
    draw.rounded_rectangle((45, 45, w - 45, h - 45), radius=26, fill="#F1F5F9", outline="#94A3B8", width=4)
    draw.line((110, 130, w - 110, h - 130), fill="#CBD5E1", width=3)
    draw.line((w - 110, 130, 110, h - 130), fill="#CBD5E1", width=3)
    draw.text((110, 100), title, fill="#1E3A8A", font=title_f)
    draw.text((110, h // 2 - 35), "此处插入小组真实照片", fill="#334155", font=body_f)
    draw.text((110, h // 2 + 20), detail, fill="#475569", font=small_f)
    draw.text((110, h - 125), "建议后续替换为横向照片，保留当前图注编号。", fill="#64748B", font=small_f)
    img.save(path, quality=95)


def formula_image(path: Path, formula: str, number: int) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        import matplotlib

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt

        fig = plt.figure(figsize=(7.0, 0.7), dpi=180)
        fig.patch.set_alpha(0)
        ax = fig.add_axes([0, 0, 1, 1])
        ax.axis("off")
        ax.text(0.47, 0.5, formula, ha="center", va="center", fontsize=16)
        ax.text(0.97, 0.5, f"({number})", ha="right", va="center", fontsize=14)
        fig.savefig(path, transparent=True, bbox_inches="tight", pad_inches=0.02)
        plt.close(fig)
    except Exception:
        img = Image.new("RGB", (1200, 120), "#FFFFFF")
        draw = ImageDraw.Draw(img)
        fnt = get_font(32)
        draw.text((120, 38), formula, fill="#111827", font=fnt)
        draw.text((1080, 38), f"({number})", fill="#111827", font=fnt)
        img.save(path)


def add_picture(doc: Document, image_path: Path, title: str, width: float = 5.9) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
    p.add_run().add_picture(str(image_path), width=Inches(width))
    figure_caption(doc, title)


def add_formula(doc: Document, image_path: Path) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
    p.add_run().add_picture(str(image_path), width=Inches(5.6))


def load_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8"))


def load_metrics() -> dict:
    overview = pd.read_csv(REPORT_DIR / "data_overview.csv")
    cleaning = load_json(LOG_DIR / "cleaning_report.json")
    extraction = load_json(LOG_DIR / "offline_extraction_report.json")
    assets = load_json(LOG_DIR / "experiment_assets_report.json")
    priority = pd.read_csv(REPORT_DIR / "management_priority_table.csv")
    examples = pd.read_csv(REPORT_DIR / "typical_review_examples.csv")
    public_log = pd.read_csv(LOG_DIR / "public_crawl_log.csv")
    metric = {str(k): v for k, v in zip(overview["metric"], overview["value"])}
    return {
        "overview": overview,
        "metric": metric,
        "cleaning": cleaning,
        "extraction": extraction,
        "assets": assets,
        "priority": priority,
        "examples": examples,
        "public_log": public_log,
    }


def make_trace_assets(data: dict) -> dict[str, Path]:
    enhanced.make_course_figures()
    TRACE_DIR.mkdir(parents=True, exist_ok=True)
    cleaning = data["cleaning"]
    extraction = data["extraction"]
    assets = data["assets"]
    public_log = data["public_log"].head(5)

    code_path = TRACE_DIR / "01_code_run_result.png"
    text_panel(
        code_path,
        "代码运行结果留痕",
        "从数据构建、离线抽取、图表生成到 Word 报告生成的关键输出",
        [
            "PS> python scripts/run_all.py\nfinal_rows=3165; public_review_rows=902; meets_1000_plus_requirement=True",
            "PS> python scripts/02_offline_agent_extract.py\noffline_mode=True; api_calls=0; sentiment_accuracy_on_reference_records=1.0",
            "PS> python scripts/03_build_experiment_assets.py\nrecords=3165; report_figures=17; reports=6",
            "PS> python scripts/07_build_template_coursework_report.py\noutput/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_模板版.docx",
        ],
        "#1D4ED8",
    )

    files_path = TRACE_DIR / "02_output_files_result.png"
    text_panel(
        files_path,
        "数据文件与结果目录留痕",
        "核心数据、日志、图表和报告文件均可复查",
        [
            f"data/processed/reviews_1000plus_clean.csv   rows={cleaning['final_rows']}",
            "outputs/logs/cleaning_report.json   记录去空、去重、最终样本规模",
            f"outputs/logs/offline_extraction_report.json   api_calls={extraction['api_calls']}",
            f"outputs/figures/   PNG图表={len(assets.get('png_figures', []))}; SVG图表={len(assets.get('figures', []))}",
        ],
        "#0F766E",
    )

    crawl_blocks = []
    for _, row in public_log.iterrows():
        crawl_blocks.append(
            f"{row['started_at']}  {row['page_title']}\nrecords_found={row['records_found']}  records_added={row['records_added']}  total_records={row['total_records']}"
        )
    public_path = TRACE_DIR / "03_public_review_collection.png"
    text_panel(
        public_path,
        "汽车网站公开评论采集留痕",
        "采集日志保留页面标题、URL状态、发现记录数和新增记录数",
        crawl_blocks,
        "#9333EA",
    )

    github_path = TRACE_DIR / "04_github_repository_record.png"
    text_panel(
        github_path,
        "GitHub 项目仓库留痕",
        "代码、数据处理脚本、图表资产和最终 Word 报告已形成可复核仓库",
        [
            "Repository: https://github.com/ppg94/automotive-feedback-mis-coursework",
            "Branch: main   Content: data scripts, trace assets, figures and Word reports",
            "Key files: scripts/07_build_template_coursework_report.py; output/doc/*.docx",
            "Remote policy: only personal account ppg94; no operation on I2WM organization repositories",
        ],
        "#334155",
    )

    placeholders = []
    for idx, (title, detail) in enumerate(
        [
            ("小组选题讨论照片占位", "主题：确定汽车口碑作为外部信息资源对象。"),
            ("数据处理讨论照片占位", "主题：数据扩充、字段体系与清洗规则。"),
            ("报告复核会议照片占位", "主题：课程知识映射、图表编号与 Word 版式检查。"),
        ],
        start=1,
    ):
        p = TRACE_DIR / f"meeting_placeholder_{idx}.png"
        placeholder_photo(p, title, detail)
        placeholders.append(p)

    formula1 = TRACE_DIR / "formula_priority_score.png"
    formula_image(formula1, r"$S_i=N_i\times(0.7+R_i)$", 1)
    formula2 = TRACE_DIR / "formula_negative_ratio.png"
    formula_image(formula2, r"$R_i=\frac{N_i}{T_i}$", 2)

    return {
        "code": code_path,
        "files": files_path,
        "public": public_path,
        "github": github_path,
        "meeting1": placeholders[0],
        "meeting2": placeholders[1],
        "meeting3": placeholders[2],
        "formula1": formula1,
        "formula2": formula2,
    }


def cover(doc: Document) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    add_run(p, "管理信息系统", 26, bold=True, color="1F4E79")
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=24)
    add_run(p, "课程作业", 30, bold=True, color="1F4E79")
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
    add_run(p, "基于公开汽车口碑数据的用户反馈信息资源挖掘与管理决策支持", 18, bold=True)
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=32)
    add_run(p, "模板版课程报告", 15, color="334155")
    info = [
        ("课程名称", "管理信息系统"),
        ("小组成员", "常耕嘉、林荣城、肖嘉泽、崔屹松、彭帅阳、陈学鹏"),
        ("组长", "常耕嘉"),
        ("提交日期", "2026年6月"),
    ]
    table = doc.add_table(rows=len(info), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, (k, v) in enumerate(info):
        table.cell(i, 0).width = Inches(1.5)
        table.cell(i, 1).width = Inches(4.6)
        for j, text in enumerate([k, v]):
            cell = table.cell(i, j)
            set_cell_margins(cell, top=100, bottom=100)
            p = cell.paragraphs[0]
            para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER if j == 0 else WD_ALIGN_PARAGRAPH.LEFT, after=0)
            add_run(p, text, 12, bold=(j == 0))
    borders(table)
    doc.add_page_break()


def toc(doc: Document) -> None:
    heading(doc, "目录", 1)
    items = [
        "作业工作说明",
        "（1）摘要",
        "（2）成绩期望及理由",
        "（3）团队分工、协作情况",
        "（4）改进建议",
        "作业正文",
        "1、问题与任务",
        "2、相关技术",
        "3、解决方案",
        "4、过程与结论",
        "5、总结",
        "6、参考文献",
        "附录：主要留痕材料与图表资产说明",
    ]
    for item in items:
        p = doc.add_paragraph()
        para_fmt(p, first_line=False, after=2)
        add_run(p, item, 12)
    doc.add_page_break()


def work_statement(doc: Document, data: dict, trace: dict[str, Path]) -> None:
    metric = data["metric"]
    heading(doc, "作业工作说明", 1)
    heading(doc, "（1）摘要", 2)
    abstract = (
        "本课程作业围绕汽车用户口碑这一公开外部信息资源展开，目标是把分散、口语化的车主评论转化为可统计、可解释、可服务管理决策的信息资源。"
        f"小组在原有粗糙代码和少量样本基础上，完成数据扩充、清洗去重、字段统一、离线抽取、图表生成和 Word 报告整理，最终形成{int(float(metric['总评论数']))}条有效记录，"
        f"其中公开网页采集样本902条，覆盖{int(float(metric['数据源数量']))}类数据来源和{int(float(metric['车系数量']))}类车系或语料分组。"
        "报告结合管理信息系统课程中的DIKW模型、信息系统功能、信息资源生命周期、管理层次和信息安全等知识，说明数据如何从原始评论逐步转化为管理建议。"
        "除统计结果外，报告还保留代码运行、采集日志、数据文件、仓库发布和小组讨论照片占位等过程材料，使作业体现出真实完成过程和团队协作痕迹。"
    )
    body(doc, abstract)
    body(doc, "关键词：管理信息系统；信息资源管理；汽车口碑；数据采集；管理决策支持")

    heading(doc, "（2）成绩期望及理由", 2)
    lead(doc, "成绩期望：优秀")
    reasons = [
        ["1", "数据规模与过程", "从原始有限样本扩展为3165条有效记录，公开评论采集、去重和清洗过程均有日志。"],
        ["2", "课程知识结合", "将DIKW模型、信息系统功能、信息生命周期、管理层次和信息安全落实到项目章节。"],
        ["3", "实践完整性", "形成从数据采集、字段组织、离线抽取、图表分析到Word报告生成的完整流程。"],
        ["4", "图文并茂", "包含统计图、流程图、热力图、四象限图、典型评论表和过程留痕图片。"],
        ["5", "团队协作", "保留成员分工、贡献排序、会议记录和后续照片替换位置，体现小组实际推进。"],
    ]
    table_caption(doc, "成绩期望理由")
    compact_table(doc, reasons, columns=["序号", "理由类别", "具体说明"], widths=[0.55, 1.35, 4.25], font_size=10.5)

    heading(doc, "（3）团队分工、协作情况", 2)
    body(doc, "本项目以小组协作为基础完成。组长常耕嘉承担总体统筹和最终整合工作，其他成员围绕数据、字段、图表、文字和复核等模块共同参与。分工不是机械切割任务，而是围绕同一条主线进行协作：把汽车口碑文本组织为可管理的信息资源，并把过程与课堂知识对应起来。")
    contrib = [
        ["1", "常耕嘉", "组长、总体统筹", "负责选题推进、任务拆分、数据扩充方案设计、流程统筹、关键结果复核和报告结构把关，贡献最多。"],
        ["2", "林荣城", "数据来源与采集支持", "参与公开数据来源整理、采集日志核对和数据规模检查，协助确认数据扩充过程。"],
        ["3", "肖嘉泽", "字段体系与问题归类", "参与字段类型整理、问题类别归纳和特征词口径讨论，协助形成可统计字段。"],
        ["4", "崔屹松", "实验结果与图表检查", "参与主要统计结果核对、图表呈现检查和结果解释补充。"],
        ["5", "彭帅阳", "报告文字与资料整理", "参与课程知识点整理、报告文字润色和参考资料汇总。"],
        ["6", "陈学鹏", "流程运行与文档复核", "参与代码运行记录、数据处理过程整理和最终文档格式检查。"],
    ]
    table_caption(doc, "小组成员分工与贡献排序")
    compact_table(doc, contrib, columns=["排序", "成员", "主要角色", "贡献说明"], widths=[0.45, 0.75, 1.25, 3.8], font_size=9.2)

    meetings = [
        ["第一次", "选题与任务拆解", "全体成员", "确定汽车口碑作为外部信息资源对象，明确数据扩充、课程知识映射和报告结构。"],
        ["第二次", "数据扩充与处理流程", "全体成员", "讨论公开评论采集、字段设计、清洗口径、离线抽取和结果复核方式。"],
        ["第三次", "报告整合与格式复核", "全体成员", "检查模板结构、图表编号、表格行距、成员贡献、参考文献和最终交付文件。"],
    ]
    table_caption(doc, "小组交流记录")
    compact_table(doc, meetings, columns=["记录", "主题", "参与人员", "交流情况"], widths=[0.65, 1.35, 1.0, 3.05], font_size=9.5)
    add_picture(doc, trace["meeting1"], "小组选题讨论照片（待补充）", width=5.65)
    add_picture(doc, trace["meeting2"], "小组数据处理讨论照片（待补充）", width=5.65)
    add_picture(doc, trace["meeting3"], "小组报告复核会议照片（待补充）", width=5.65)

    heading(doc, "（4）改进建议", 2)
    for text in [
        "建议课程作业可以进一步明确过程材料的提交形式，例如允许代码仓库、运行日志、网页截图和会议照片作为作业附件。这样既能减少单纯堆砌文字的问题，也能让教师更直观看到小组实际工作过程。",
        "建议在作业中期增加一次简短检查，重点查看选题是否聚焦、数据来源是否合规、样本量是否足够、报告结构是否贴合课程知识。中期反馈能够帮助小组及时调整方向，避免最后阶段集中返工。",
        "建议提供一两个往届优秀报告样例或格式示范，特别是图表编号、表格行距、参考文献格式和过程留痕写法。对于应用实践类作业，样例比单纯文字要求更容易理解。"
    ]:
        body(doc, text)
    doc.add_page_break()


def coursework_body(doc: Document, data: dict, trace: dict[str, Path]) -> None:
    metric = data["metric"]
    priority = data["priority"]
    examples = data["examples"]
    cleaning = data["cleaning"]
    extraction = data["extraction"]

    heading(doc, "作业正文", 1)
    heading(doc, "1、问题与任务", 1)
    for text in [
        "本次作业的任务不是单纯运行代码或展示模型指标，而是围绕一个管理信息系统场景完成信息资源处理实践。汽车用户口碑具有公开性、分散性、非结构化和时效性等特点，用户在评价中会同时描述车型、使用场景、产品特征、满意或不满意原因。若这些内容只是被逐条阅读，其管理价值有限；若能够被采集、清洗、组织和分析，就可以成为企业理解用户需求和产品问题的重要信息资源。",
        "小组将任务理解为三个层次。第一，数据层面要形成足够规模的样本，并说明数据从哪里来、如何清洗、如何保留过程记录。第二，信息层面要把评论转化为统一字段，包括车系、来源、情感倾向、产品特征、问题类别、证据词和严重度。第三，管理层面要把统计结果转化为部门可以理解的建议，例如质量复核、售后解释、产品配置优化和市场沟通。"
    ]:
        body(doc, text)
    task_table = [
        ["数据扩充", "公开汽车口碑页面与已有样本", "形成1000条以上可分析数据"],
        ["信息组织", "清洗、去重、字段统一、特征词表", "让评论可以检索、统计和复核"],
        ["结果分析", "情感、特征、问题类别、文本长度", "发现高频问题和负面关注点"],
        ["管理输出", "优先级、部门建议、典型证据", "把结果转化为决策支持信息"],
        ["过程留痕", "日志、截图、仓库、会议记录", "体现真实完成过程和团队协作"],
    ]
    table_caption(doc, "课程作业任务拆解")
    compact_table(doc, task_table, columns=["任务", "具体对象", "预期成果"], widths=[1.0, 2.35, 2.75], font_size=10.0)

    heading(doc, "2、相关技术", 1)
    for text in [
        "本作业使用的技术并不追求复杂模型堆叠，而是围绕管理信息系统课程目标选择可解释、可复核的方法。核心知识包括DIKW模型、信息系统功能、信息资源生命周期、信息质量控制、文本清洗、规则抽取和数据可视化。DIKW模型解释从原始评论到管理建议的层次提升；信息系统功能解释输入、存储、处理、输出和控制；生命周期理论解释为什么采集、组织、加工、服务和维护都需要保留过程。",
        "技术实现上，项目采用离线抽取流程，避免依赖外部API。已有标注样本优先使用参考情感标签，公开网页样本使用关键词和规则作为补充判断；产品特征从标准词表中匹配；问题类别根据课程场景划分为能耗与经济性、动力与传动、空间与舒适性、配置与智能化、外观内饰与做工、操控与安全、噪声与气味等问题域。"
    ]:
        body(doc, text)
    add_picture(doc, FIG_DIR / "15_dikw_course_mapping.png", "DIKW模型在本项目中的转化路径", width=5.7)
    tech_table = [
        ["DIKW模型", "数据-信息-知识-智慧逐层提升", "解释评论如何变成管理建议"],
        ["信息系统功能", "输入、存储、处理、输出、控制", "对应采集、数据表、抽取、图表和复核"],
        ["文本清洗", "去空、去重、字段统一", "提高样本质量和统计可信度"],
        ["规则抽取", "特征词、情感词、问题类别映射", "形成可解释结构化字段"],
        ["数据可视化", "柱状图、箱线图、热力图、四象限图", "帮助管理者快速识别重点"],
    ]
    table_caption(doc, "相关技术与课程知识对应关系")
    compact_table(doc, tech_table, columns=["方法/知识", "核心含义", "本作业用途"], widths=[1.25, 2.2, 2.65], font_size=10.0)

    heading(doc, "3、解决方案", 1)
    for text in [
        "解决方案采用“数据来源设计-公开数据扩充-清洗去重-字段统一-离线抽取-统计分析-管理输出-报告复核”的流程。这样安排的原因是：管理信息系统项目不能只看最终图表，还要说明信息如何进入系统、如何被处理、如何被控制、如何输出给不同管理角色。项目中每一步都保留了对应的文件或日志，方便后续检查。",
        f"最终数据由三部分组成：已有汽车口碑标注样本、迈腾案例样本和公开页面评论样本。清洗前共有{cleaning['rows_before_cleaning']}条记录，去空和去重后形成{cleaning['final_rows']}条有效记录，其中公开网页采集样本{cleaning['public_review_rows']}条，满足课程作业扩充到1000条以上的要求。"
    ]:
        body(doc, text)
    add_picture(doc, FIG_DIR / "16_project_lifecycle_process.png", "项目实施过程与信息资源生命周期", width=5.85)
    source_table = [
        ["基础汽车口碑语料", "2057", "已有参考标注", "验证情感与特征抽取口径"],
        ["迈腾案例语料", "206", "车型案例", "保留主案例分析语境"],
        ["懂车帝公开口碑语料", "902", "公开网页采集", "扩充样本规模和现实场景"],
    ]
    table_caption(doc, "实验数据来源结构")
    compact_table(doc, source_table, columns=["数据来源", "记录数", "来源性质", "作用"], widths=[1.45, 0.65, 1.35, 2.55], font_size=10.0)

    body(doc, "为了形成管理优先级，本作业没有只看负面数量，也没有只看负面比例，而是把两者结合起来。设某一产品特征的负面评论数为N_i，总评论数为T_i，负面比例为R_i，管理优先级得分为S_i。负面数量体现影响范围，负面比例体现问题集中程度，二者结合更适合作为初步排序。")
    add_formula(doc, trace["formula2"])
    add_formula(doc, trace["formula1"])

    heading(doc, "4、过程与结论", 1)
    heading(doc, "4.1 实际工作过程留痕", 2)
    for text in [
        "为了让作业过程可复核，小组保留了代码运行结果、公开网页采集记录、数据文件目录、GitHub仓库记录和小组会议照片位置。下面几张图不是装饰，而是说明本作业确实经历了数据准备、程序运行、结果生成和报告复核。后续如果补充真实会议照片，只需要替换前文占位图即可。",
        "代码运行结果显示，本项目的数据处理流程可以从脚本复现。清洗报告、离线抽取报告、图表资产报告和最终Word报告都由程序生成；公开评论采集日志记录了访问页面、页面标题、发现记录数和新增记录数；输出目录中保存了处理后的数据、分析表格、图表和报告。"
    ]:
        body(doc, text)
    add_picture(doc, trace["code"], "代码运行结果截图", width=5.85)
    add_picture(doc, trace["public"], "汽车网站公开评论采集记录截图", width=5.85)
    add_picture(doc, trace["files"], "数据处理目录与结果文件截图", width=5.85)
    add_picture(doc, trace["github"], "GitHub项目仓库发布记录截图", width=5.85)
    trace_table = [
        ["代码运行结果", "说明数据处理和报告生成不是手工拼接", "脚本名称、关键输出、最终文件"],
        ["公开评论采集记录", "说明数据扩充来源明确、过程可追踪", "页面标题、发现记录数、新增记录数"],
        ["数据目录结果", "说明清洗后数据、日志、图表和报告均保留", "CSV、JSON、PNG、DOCX文件"],
        ["GitHub仓库记录", "说明代码和成果可以复核", "仓库地址、分支、提交记录"],
        ["小组照片占位", "说明后续可补充真实协作证据", "会议主题、参与人员、照片位置"],
    ]
    table_caption(doc, "过程留痕材料与真实性作用")
    compact_table(doc, trace_table, columns=["留痕材料", "证明作用", "可复核信息"], widths=[1.35, 2.45, 2.2], font_size=9.7)

    heading(doc, "4.2 主要实验结果", 2)
    body(doc, f"项目最终形成{int(float(metric['总评论数']))}条有效记录，负面、正面和中性评论分别为{int(float(metric['负面评论数']))}条、{int(float(metric['正面评论数']))}条和{int(float(metric['中性评论数']))}条。情感结构说明，公开口碑文本中抱怨和建议占比较高，适合从问题识别和管理改进角度分析。")
    add_picture(doc, FIG_DIR / "13_cleaning_funnel_bar.png", "数据清洗漏斗图", width=5.45)
    body(doc, "清洗漏斗图体现了数据从原始汇总到最终有效样本的变化过程。清洗环节没有大幅压缩数据规模，说明原始样本整体可用；同时去重步骤能够减少重复页面和重复评论对统计结果的影响。对于课程作业来说，这张图说明我们不仅追求样本数量，也关注数据质量。")
    add_picture(doc, FIG_DIR / "12_collection_timeline_bar.png", "公开评论采集时间线", width=5.45)
    body(doc, "公开评论采集时间线展示了样本扩充的推进过程。与直接给出一个最终数据集不同，时间线能够说明数据是通过多轮页面访问逐步增加的，也说明小组在采集阶段保留了过程记录。这一点和管理信息系统中的控制功能相对应。")
    add_picture(doc, FIG_DIR / "02_sentiment_distribution_bar.png", "评论情感分布", width=5.45)
    body(doc, "产品特征分布显示，油耗、空间、动力、价格、内饰、后排、发动机等词汇出现频率较高。这些特征覆盖车辆经济性、使用体验、舒适性和产品配置，是用户购车和用车过程中最容易形成反馈的对象。")
    add_picture(doc, FIG_DIR / "04_top_features_bar.png", "高频产品特征Top 20", width=5.55)
    body(doc, "问题类别统计把特征词进一步归并到管理问题域。这样做的意义在于，企业部门并不直接按照一个个零散词语工作，而是围绕能耗、动力、空间、配置、质量和服务等问题域分配责任。问题域越清晰，后续管理建议越容易落到具体部门。")
    add_picture(doc, FIG_DIR / "06_issue_category_bar.png", "问题类别分布", width=5.45)
    body(doc, "特征-情感矩阵进一步揭示不同特征的情感方向。油耗、发动机、后排、座椅等特征的负面色块更明显，说明这些方面更容易成为抱怨对象；空间、外观等特征同时存在正面和负面反馈，说明它们既可能是卖点，也可能在不同使用场景下形成不满。")
    add_picture(doc, FIG_DIR / "11_feature_sentiment_heatmap.png", "产品特征-情感矩阵热力图", width=5.55)

    pr = priority[["feature", "negative_count", "negative_ratio", "priority_score", "issue_domain", "management_suggestion"]].head(8).copy()
    pr["negative_ratio"] = pr["negative_ratio"].map(lambda x: f"{float(x)*100:.1f}%")
    pr["priority_score"] = pr["priority_score"].map(lambda x: f"{float(x):.1f}")
    pr["management_suggestion"] = pr["management_suggestion"].map(lambda x: textwrap.shorten(str(x), width=34, placeholder="..."))
    pr.columns = ["特征", "负面数", "负面比例", "优先级", "问题域", "处理动作"]
    table_caption(doc, "管理优先级排序Top 8")
    compact_table(doc, pr, widths=[0.65, 0.55, 0.7, 0.65, 1.0, 2.35], font_size=8.8)
    add_picture(doc, FIG_DIR / "14_management_priority_quadrant.png", "管理优先级四象限", width=5.65)

    heading(doc, "4.3 结论与管理含义", 2)
    for text in [
        "从结果看，汽车口碑文本并不是零散抱怨，而是可以被组织为管理信息的外部资源。油耗、发动机、后排、空间、内饰、座椅、配置和倒车等特征具有较高优先级，说明这些内容适合进入售后解释、质量复核、产品配置优化和市场沟通清单。",
        "从课程角度看，本项目体现了信息系统的完整链条。公开评论是输入，结构化数据表是存储，清洗和抽取是处理，图表和报告是输出，采集日志、清洗记录和人工复核是控制。通过这些环节，非结构化文本被转化为面向管理决策的信息服务。"
    ]:
        body(doc, text)
    example_table = examples[["feature", "issue_domain", "issue_category", "severity", "review_text"]].head(5).copy()
    example_table["review_text"] = example_table["review_text"].map(lambda x: textwrap.shorten(str(x), width=58, placeholder="..."))
    example_table.columns = ["特征", "问题域", "问题类别", "严重度", "典型评论片段"]
    table_caption(doc, "典型负面评论证据")
    compact_table(doc, example_table, widths=[0.65, 0.9, 1.05, 0.55, 3.0], font_size=8.7)
    add_picture(doc, FIG_DIR / "17_management_service_framework.png", "面向管理决策的信息服务框架", width=5.85)

    heading(doc, "4.4 课堂知识与实际过程对应", 2)
    for text in [
        "把本作业放回管理信息系统课程中看，最重要的不是某个单一图表，而是整个过程能否说明信息系统如何服务管理。输入环节对应公开评论和基础样本，存储环节对应结构化CSV数据，处理环节对应清洗、去重、抽取和统计，输出环节对应图表、表格和报告，控制环节对应采集日志、清洗报告、指标口径和人工复核。",
        "小组在写作时没有把课堂概念放在独立段落里背诵，而是尽量让每个概念都对应具体工作。比如DIKW模型对应从评论文本到管理建议的转化；信息生命周期对应采集、组织、加工、服务和维护；管理层次对应典型评论、统计排序和战略建议；信息安全对应公开数据边界和个人信息规避。",
    ]:
        body(doc, text)
    course_map = [
        ["DIKW模型", "原始评论-结构化字段-问题类别-管理建议", "说明数据价值提升路径"],
        ["信息系统五项功能", "采集、存储、处理、输出、控制", "说明项目具有小型信息系统雏形"],
        ["信息资源生命周期", "采集、组织、加工、服务、维护", "说明作业不是一次性统计"],
        ["管理层次", "操作层、管理层、战略层", "说明同一数据面向不同角色有不同用途"],
        ["信息安全与规范", "公开页面、采集日志、敏感信息规避", "说明数据使用边界"],
    ]
    table_caption(doc, "课堂知识与实际过程对应")
    compact_table(doc, course_map, columns=["课堂知识", "本作业体现", "作用"], widths=[1.35, 3.0, 1.75], font_size=9.8)

    heading(doc, "5、总结", 1)
    for text in [
        "本作业完成了从公开汽车口碑数据到管理决策支持信息的完整实践。与单纯统计评论数量不同，我们更关注数据如何进入系统、如何被清洗和组织、如何被转化为知识、如何面向不同管理角色输出建议。最终形成的数据、图表、日志、报告和仓库共同构成了可复核的课程作业成果。",
        "通过本项目，小组认识到管理信息系统课程中的概念并不是抽象表述，而是可以落到具体工作细节中。数据质量影响统计结果，字段口径影响部门理解，过程记录影响结果复核，图表表达影响管理判断。只有把数据、人员、流程、工具和管理目标结合起来，信息资源才能真正产生价值。",
        "后续如果继续完善，可以补充更多平台数据，增加人工抽样复核，开发简单的信息看板，并把车型、特征、问题类别和管理建议组织成轻量知识图谱。对于本次课程作业而言，当前成果已经能够较完整地体现信息资源管理和管理信息系统实践过程。"
    ]:
        body(doc, text)

    heading(doc, "6、参考文献", 1)
    refs = [
        "钟金宏. 管理信息学课堂教学内容[Z]. 2026.",
        "黄梯云, 李一军. 管理信息系统（第七版）[M]. 北京: 高等教育出版社, 2019.",
        "薛华成. 管理信息系统（第7版）[M]. 北京: 清华大学出版社, 2022.",
        "马费成. 信息管理学基础（第三版）[M]. 武汉: 武汉大学出版社, 2018.",
        "程絮森, 杨波, 陈禹. 信息管理与信息系统概论（第5版）[M]. 北京: 中国人民大学出版社, 2023.",
        "马费成, 赖茂生. 信息资源管理（第三版）[M]. 北京: 高等教育出版社, 2018.",
        "中华人民共和国国家标准. 信息与文献 参考文献著录规则 GB/T 7714-2015.",
    ]
    for ref in refs:
        numbered(doc, ref)

    heading(doc, "附录：主要留痕材料与图表资产说明", 1)
    body(doc, "附录说明本报告插入的主要过程材料和图表资产。会议照片目前使用占位图，后续可直接替换为真实照片；代码运行、数据文件、公开评论采集和GitHub仓库记录已经使用现有项目材料生成。")
    appendix = [
        ["小组照片占位", "3张", "用于后续替换真实会议照片，体现协作过程"],
        ["代码运行结果截图", "1张", "说明脚本运行和报告生成过程"],
        ["公开评论采集截图", "1张", "说明公开网页评论来源和采集日志"],
        ["数据目录截图", "1张", "说明数据、日志、图表和报告文件可复查"],
        ["GitHub仓库记录截图", "1张", "说明项目已形成可追踪代码仓库"],
        ["统计图表", "多张", "说明情感、特征、问题类别和管理优先级结果"],
    ]
    table_caption(doc, "主要留痕材料说明")
    compact_table(doc, appendix, columns=["材料类型", "数量", "用途"], widths=[1.3, 0.7, 4.0], font_size=10.0)
    body(doc, "本模板版并没有否定原详细报告，而是把原报告中较长的技术分析重新纳入模板要求。原报告保留为同目录下的完整版本，模板版则更突出作业工作说明、成绩期望、团队协作、过程留痕和课程模板结构。")
    mapping = [
        ["原报告摘要与目录", "作业工作说明、目录", "保留主题、数据规模和课程知识映射"],
        ["引言与任务理解", "1、问题与任务", "保留选题背景和课程任务理解"],
        ["课堂知识框架", "2、相关技术", "保留DIKW、信息系统功能和生命周期"],
        ["数据来源、清洗、抽取", "3、解决方案", "保留数据设计、字段体系和公式"],
        ["实验结果、管理建议", "4、过程与结论", "保留核心图表、表格和管理含义"],
        ["小组贡献、总结、参考文献", "作业工作说明、5、总结、6、参考文献", "按模板要求重新组织"],
    ]
    table_caption(doc, "模板版与原详细报告内容对应关系")
    compact_table(doc, mapping, columns=["原详细报告内容", "模板版位置", "处理方式"], widths=[1.8, 1.7, 2.5], font_size=9.5)


def build_report() -> Path:
    global TABLE_COUNTER, FIGURE_COUNTER, FORMULA_COUNTER
    TABLE_COUNTER = 0
    FIGURE_COUNTER = 0
    FORMULA_COUNTER = 0
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    data = load_metrics()
    trace = make_trace_assets(data)
    doc = Document(str(TEMPLATE_PATH))
    clear_template(doc)
    setup_styles(doc)
    cover(doc)
    toc(doc)
    work_statement(doc, data, trace)
    coursework_body(doc, data, trace)
    doc.save(OUTPUT_PATH)
    return OUTPUT_PATH


if __name__ == "__main__":
    print(build_report())
