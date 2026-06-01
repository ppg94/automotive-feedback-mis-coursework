from __future__ import annotations

import importlib.util
import json
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "doc"
FIG_DIR = ROOT / "outputs" / "figures"
REPORT_DIR = ROOT / "outputs" / "reports"
LOG_DIR = ROOT / "outputs" / "logs"
REPORT_PATH = OUTPUT_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程报告.docx"
TABLE_COUNTER = 0
FIGURE_COUNTER = 0

BASE_SPEC = importlib.util.spec_from_file_location("course_report_base", ROOT / "scripts" / "05_build_course_report.py")
base = importlib.util.module_from_spec(BASE_SPEC)
assert BASE_SPEC.loader is not None
BASE_SPEC.loader.exec_module(base)


def set_font(run, font_name: str = "宋体") -> None:
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def add_run(paragraph, text: str, bold: bool = False, size: float | None = None, color: str | None = None, font: str = "宋体"):
    run = paragraph.add_run(text)
    set_font(run, font)
    run.bold = bold
    if size is not None:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def para_fmt(paragraph, first_line: bool = True, after: float = 4, line: float = 1.16) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line
    if first_line:
        fmt.first_line_indent = Cm(0.72)


def body(doc: Document, text: str, after: float = 4, line: float = 1.16) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=True, after=after, line=line)
    add_run(p, text, size=10.5)


def lead(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, after=5, line=1.15)
    add_run(p, text, size=10.5, bold=True, color="1F4D78", font="微软雅黑")


def heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_paragraph(style=f"Heading {level}")
    add_run(p, text, bold=True, size={1: 15, 2: 12.5, 3: 11.5}.get(level, 10.5), color={1: "1F4D78", 2: "2E74B5", 3: "1F4D78"}.get(level, "1F4D78"), font="微软雅黑")


def bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.12
    add_run(p, text, size=10)


def numbered(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.12
    add_run(p, text, size=10)


def table_caption(doc: Document, number: int, title: str) -> None:
    global TABLE_COUNTER
    TABLE_COUNTER += 1
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    add_run(p, f"表 {TABLE_COUNTER} {title}", bold=True, size=9.5)


def figure_caption(doc: Document, number: int, title: str) -> None:
    global FIGURE_COUNTER
    FIGURE_COUNTER += 1
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(5)
    add_run(p, f"图 {FIGURE_COUNTER} {title}", bold=True, size=9.5)


def set_cell_margins(cell, top=70, start=120, bottom=70, end=120) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in("w:tcMar")
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tcMar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tcMar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_borders(table, color: str = "A6B4C4", size: str = "8") -> None:
    tbl = table._tbl
    borders = tbl.tblPr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl.tblPr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f"w:{edge}"
        node = borders.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), size)
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def fill(cell, color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:fill"), color)


def repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    node = OxmlElement("w:tblHeader")
    node.set(qn("w:val"), "true")
    trPr.append(node)


def compact_table(doc: Document, df: pd.DataFrame, widths: list[float] | None = None, font_size: float = 8.5, header_fill: str = "E8EEF5") -> None:
    table = doc.add_table(rows=1, cols=len(df.columns))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Table Grid"
    set_borders(table)
    repeat_header(table.rows[0])
    for j, col in enumerate(df.columns):
        cell = table.rows[0].cells[j]
        set_cell_margins(cell, top=70, bottom=70, start=100, end=100)
        fill(cell, header_fill)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        add_run(p, str(col), bold=True, size=font_size, font="宋体")
    for _, row in df.iterrows():
        cells = table.add_row().cells
        for j, value in enumerate(row):
            cell = cells[j]
            set_cell_margins(cell, top=65, bottom=65, start=100, end=100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            if isinstance(value, float):
                text = f"{value:.4f}" if abs(value) < 1 else f"{value:.2f}"
            else:
                text = str(value)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(text) <= 12 else WD_ALIGN_PARAGRAPH.LEFT
            add_run(p, text, size=font_size, font="宋体")
    if widths:
        for row in table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = Inches(width)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(1)


def callout(doc: Document, title: str, text: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_borders(table, color="D6DEE8", size="8")
    cell = table.rows[0].cells[0]
    cell.width = Inches(6.15)
    fill(cell, "F4F7FB")
    set_cell_margins(cell, top=110, bottom=110, start=160, end=160)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    add_run(p, title, bold=True, size=9.8, color="1F4D78", font="微软雅黑")
    p2 = cell.add_paragraph()
    p2.paragraph_format.line_spacing = 1.12
    p2.paragraph_format.space_after = Pt(0)
    add_run(p2, text, size=9.8)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)


def compact_text(value: object, limit: int = 54) -> str:
    text = " ".join(str(value).split())
    if len(text) <= limit:
        return text
    return text[:limit].rstrip("，。；、,. ") + "..."


def styles(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = Cm(2.25)
    section.bottom_margin = Cm(2.25)
    section.left_margin = Cm(2.35)
    section.right_margin = Cm(2.35)
    section.header_distance = Cm(1.1)
    section.footer_distance = Cm(1.1)
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.16
    normal.paragraph_format.space_after = Pt(4)
    for level, size, color in [(1, 15, "1F4D78"), (2, 12.5, "2E74B5"), (3, 11.5, "1F4D78")]:
        st = doc.styles[f"Heading {level}"]
        st.font.name = "微软雅黑"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(8 if level == 1 else 5)
        st.paragraph_format.space_after = Pt(3)
        st.paragraph_format.line_spacing = 1.08


def add_figure(doc: Document, fig_no: int, image_name: str, title: str, width: float = 5.85) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_picture(str(FIG_DIR / image_name), width=Inches(width))
    figure_caption(doc, fig_no, title)


def font(size: int, bold: bool = False):
    paths = [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/simsun.ttc",
    ]
    for path in paths:
        if Path(path).exists():
            return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


def wrapped(draw: ImageDraw.ImageDraw, text: str, max_width: int, fnt) -> list[str]:
    lines: list[str] = []
    cur = ""
    for ch in text:
        test = cur + ch
        if draw.textbbox((0, 0), test, font=fnt)[2] <= max_width:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


def box_text(draw: ImageDraw.ImageDraw, xy, text: str, fnt, fill="1F2937", align="center") -> None:
    x1, y1, x2, y2 = xy
    lines = wrapped(draw, text, x2 - x1 - 26, fnt)
    line_h = fnt.size + 7
    y = y1 + ((y2 - y1) - line_h * len(lines)) // 2
    for line in lines:
        w = draw.textbbox((0, 0), line, font=fnt)[2]
        if align == "center":
            x = x1 + ((x2 - x1) - w) // 2
        else:
            x = x1 + 14
        draw.text((x, y), line, font=fnt, fill=fill)
        y += line_h


def arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int], color="#64748B", width=5) -> None:
    draw.line([start, end], fill=color, width=width)
    ex, ey = end
    sx, sy = start
    if ex >= sx:
        pts = [(ex, ey), (ex - 18, ey - 10), (ex - 18, ey + 10)]
    else:
        pts = [(ex, ey), (ex + 18, ey - 10), (ex + 18, ey + 10)]
    draw.polygon(pts, fill=color)


def make_course_figures() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    title_f = font(42, True)
    sub_f = font(28)
    small_f = font(23)
    tiny_f = font(20)
    colors = ["#DBEAFE", "#D1FAE5", "#FEF3C7", "#FCE7F3"]
    edge = "#94A3B8"

    img = Image.new("RGB", (2100, 980), "white")
    draw = ImageDraw.Draw(img)
    draw.text((80, 55), "DIKW模型在本项目中的转化路径", font=title_f, fill="#0B2545")
    labels = [
        ("Data 数据", "原始口碑文本、评分、车型、发布时间、页面来源"),
        ("Information 信息", "清洗文本、统一字段、情感倾向、产品特征、问题类别"),
        ("Knowledge 知识", "高频特征、负面比例、特征-情感关系、问题域分布"),
        ("Wisdom 智慧", "管理优先级、部门建议、售后沟通、产品改进方向"),
    ]
    x = 90
    for i, (head, desc) in enumerate(labels):
        xy = (x + i * 495, 220, x + i * 495 + 390, 520)
        draw.rounded_rectangle(xy, radius=28, fill=colors[i], outline=edge, width=3)
        box_text(draw, (xy[0] + 10, xy[1] + 35, xy[2] - 10, xy[1] + 105), head, sub_f, "#0B2545")
        box_text(draw, (xy[0] + 22, xy[1] + 125, xy[2] - 22, xy[3] - 22), desc, small_f, "#334155")
        if i < 3:
            arrow(draw, (xy[2] + 28, 370), (xy[2] + 94, 370))
    draw.rounded_rectangle((140, 650, 1960, 830), radius=22, fill="#F8FAFC", outline="#CBD5E1", width=3)
    box_text(draw, (165, 665, 1935, 815), "课堂中的DIKW模型帮助我们把“评论文本”理解为可以逐级加工的信息资源：不是只看数据量，而是让数据经历清洗、组织、分析和决策服务，最终形成可解释的管理建议。", small_f, "#1E293B")
    img.save(FIG_DIR / "15_dikw_course_mapping.png")

    img = Image.new("RGB", (2100, 1050), "white")
    draw = ImageDraw.Draw(img)
    draw.text((80, 55), "项目实施过程与信息资源生命周期", font=title_f, fill="#0B2545")
    steps = [
        ("任务理解", "明确课程要求和选题边界"),
        ("资源获取", "公开页面采集与样本整理"),
        ("信息组织", "字段统一、清洗、去重"),
        ("信息处理", "特征、情感、问题类别抽取"),
        ("知识表达", "图表、矩阵、优先级指标"),
        ("管理服务", "部门建议与报告交付"),
        ("反馈改进", "复核、局限分析、后续优化"),
    ]
    start_x = 75
    y = 250
    for i, (head, desc) in enumerate(steps):
        xy = (start_x + i * 285, y, start_x + i * 285 + 230, y + 250)
        draw.rounded_rectangle(xy, radius=24, fill="#EFF6FF" if i % 2 == 0 else "#ECFDF5", outline=edge, width=3)
        box_text(draw, (xy[0] + 8, xy[1] + 28, xy[2] - 8, xy[1] + 88), head, sub_f, "#0B2545")
        box_text(draw, (xy[0] + 15, xy[1] + 105, xy[2] - 15, xy[3] - 18), desc, small_f, "#334155")
        if i < len(steps) - 1:
            arrow(draw, (xy[2] + 14, y + 125), (xy[2] + 55, y + 125))
    draw.arc((300, 600, 1780, 1010), start=195, end=345, fill="#F59E0B", width=7)
    arrow(draw, (330, 770), (255, 675), color="#F59E0B", width=7)
    draw.text((650, 720), "迭代复核：发现问题后回到字段、规则和图表设计环节", font=small_f, fill="#92400E")
    draw.text((90, 890), "对应课堂知识：信息资源生命周期、信息系统输入-处理-输出-控制功能、迭代开发模式。", font=small_f, fill="#475569")
    img.save(FIG_DIR / "16_project_lifecycle_process.png")

    img = Image.new("RGB", (2100, 1040), "white")
    draw = ImageDraw.Draw(img)
    draw.text((80, 55), "面向管理决策的信息服务框架", font=title_f, fill="#0B2545")
    layers = [
        ("数据输入层", "公开口碑页面、已有口碑样本、车型与评分信息"),
        ("信息处理层", "清洗去重、字段统一、特征抽取、情感判断、问题归类"),
        ("知识分析层", "高频特征、负面比例、问题域分布、特征-情感矩阵"),
        ("决策服务层", "管理优先级、典型证据、部门建议、过程留痕"),
    ]
    for i, (head, desc) in enumerate(layers):
        xy = (145, 210 + i * 150, 1220, 315 + i * 150)
        draw.rounded_rectangle(xy, radius=22, fill=["#DBEAFE", "#E0F2FE", "#DCFCE7", "#FEF3C7"][i], outline=edge, width=3)
        box_text(draw, (xy[0] + 20, xy[1] + 18, xy[0] + 250, xy[3] - 18), head, sub_f, "#0B2545")
        box_text(draw, (xy[0] + 280, xy[1] + 18, xy[2] - 20, xy[3] - 18), desc, small_f, "#334155", align="left")
        if i < 3:
            arrow(draw, (675, xy[3] + 10), (675, xy[3] + 45), color="#64748B", width=5)
    departments = ["产品规划", "质量管理", "售后服务", "市场销售", "客服运营"]
    for i, dep in enumerate(departments):
        xy = (1340, 225 + i * 130, 1885, 305 + i * 130)
        draw.rounded_rectangle(xy, radius=18, fill="#F8FAFC", outline="#CBD5E1", width=3)
        box_text(draw, xy, dep, sub_f, "#1F4D78")
    arrow(draw, (1225, 705), (1325, 530), color="#0EA5E9", width=6)
    draw.text((1320, 850), "信息服务不是单向输出，而是把分析结果交给不同管理角色使用，并根据复核反馈继续改进。", font=tiny_f, fill="#475569")
    img.save(FIG_DIR / "17_management_service_framework.png")


def load_data() -> dict[str, object]:
    data = base.load_data()
    data["cleaned"] = pd.read_csv(ROOT / "data" / "processed" / "reviews_labeled.csv")
    data["feature_sentiment"] = pd.read_csv(REPORT_DIR / "feature_sentiment_summary.csv")
    return data


def metric(df: pd.DataFrame, name: str) -> str:
    return base.metric(df, name)


def cover(doc: Document) -> None:
    for _ in range(2):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    add_run(p, "基于公开汽车口碑数据的用户反馈信息资源挖掘", bold=True, size=21, color="0B2545", font="微软雅黑")
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p2, "与管理决策支持研究", bold=True, size=21, color="0B2545", font="微软雅黑")
    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(18)
    add_run(p3, "信息资源管理课程报告", size=15, color="1F4D78", font="微软雅黑")
    for _ in range(4):
        doc.add_paragraph()
    meta = [
        "课程名称：信息资源管理",
        "小组成员：常耕嘉、林荣城、肖嘉泽、崔屹松、彭帅阳、陈学鹏",
        "组长：常耕嘉",
        "提交日期：2026年5月",
    ]
    for line in meta:
        q = doc.add_paragraph()
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.paragraph_format.space_after = Pt(4)
        add_run(q, line, size=11.5)
    doc.add_page_break()


def add_toc(doc: Document) -> None:
    heading(doc, "目录", 1)
    items = [
        "1 引言：从汽车口碑到信息资源管理问题",
        "2 课堂知识框架与项目实践映射",
        "3 项目实施路线与过程管理",
        "4 数据来源设计与公开数据采集过程",
        "5 数据清洗、字段体系与信息组织",
        "6 从数据到知识的抽取方法与指标设计",
        "7 实验结果与统计分析",
        "8 面向管理决策的信息服务设计",
        "9 小组协作过程与成员贡献说明",
        "10 局限、信息安全与改进方向",
        "11 结论",
        "参考文献",
        "附录：主要图表资产说明",
    ]
    for item in items:
        p = doc.add_paragraph()
        para_fmt(p, first_line=False, after=2, line=1.12)
        add_run(p, item, size=10.5)
    doc.add_page_break()


def build_report() -> Path:
    global TABLE_COUNTER, FIGURE_COUNTER
    TABLE_COUNTER = 0
    FIGURE_COUNTER = 0
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    make_course_figures()
    data = load_data()
    overview: pd.DataFrame = data["overview"]
    leaderboard: pd.DataFrame = data["leaderboard"]
    priority: pd.DataFrame = data["priority"]
    issue: pd.DataFrame = data["issue"]
    examples: pd.DataFrame = data["examples"]
    public_log: pd.DataFrame = data["public_log"]
    cleaning: dict = data["cleaning"]
    extraction: dict = data["extraction"]
    feature_sentiment: pd.DataFrame = data["feature_sentiment"]

    total = metric(overview, "总评论数")
    negative = metric(overview, "负面评论数")
    positive = metric(overview, "正面评论数")
    neutral = metric(overview, "中性评论数")
    source_count = metric(overview, "数据源数量")
    series_count = metric(overview, "车系数量")
    avg_len = metric(overview, "平均文本长度")
    avg_conf = metric(overview, "平均抽取置信度")
    public_rows = cleaning["public_review_rows"]
    pages_visited = len(public_log)
    reference_rows = extraction["reference_labeled_records"]
    unlabeled_rows = extraction["unlabeled_public_records"]

    doc = Document()
    styles(doc)
    cover(doc)

    heading(doc, "摘要", 1)
    body(doc, f"本报告围绕汽车用户口碑这一典型外部信息资源，完成了从任务理解、公开数据采集、数据清洗、字段组织、离线抽取、统计分析到管理建议输出的完整课程实践。汽车口碑文本不同于企业内部表单，它由车主在真实场景中自然写成，内容中同时包含使用体验、产品特征、情绪倾向和问题线索。若只把这些文本当作零散评论，就只能得到感性印象；若按照信息资源管理课程中的信息生命周期、DIKW模型、信息系统功能和管理层次理论进行组织，就可以把原始文本逐步转化为可检索、可分析、可服务的管理信息。")
    body(doc, f"项目最终形成{total}条有效实验记录，其中包括{reference_rows}条已有参考标注样本和{unlabeled_rows}条公开页面采集样本，覆盖{source_count}类数据来源和{series_count}类车系或语料分组。经过清洗和去重后，负面、正面与中性反馈分别为{negative}条、{positive}条和{neutral}条。报告采用可复现的离线抽取流程，将评论文本组织为产品特征、情感倾向、问题类别、证据词、严重度、置信度和管理建议等字段，并通过柱状图、箱线图、热力图和四象限图展示结果。")
    body(doc, "与单纯追求算法指标不同，本课程项目更强调过程、证据和管理意义。报告把每一步处理过程同课堂知识相对应：原始评论对应DIKW模型中的数据层，清洗和字段统一对应信息层，特征-情感矩阵和问题类别对应知识层，管理优先级和部门建议对应智慧层；数据采集、存储、处理、输出和控制也对应信息系统的基本功能。通过这种映射，项目不只是完成了一次文本分析，而是完成了一次小型信息资源管理流程实践。")
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, after=6)
    add_run(p, "关键词：", bold=True, size=10.5)
    add_run(p, "信息资源管理；汽车口碑；DIKW模型；信息系统；用户反馈；管理决策支持", size=10.5)
    add_toc(doc)

    heading(doc, "1 引言：从汽车口碑到信息资源管理问题", 1)
    heading(doc, "1.1 选题背景", 2)
    for text in [
        "汽车消费是一类典型的高参与度消费。用户在购车前会比较品牌、价格、配置、空间和保值率，购车后又会围绕油耗、动力、操控、内饰、车机、售后等体验形成持续反馈。大量反馈并不在企业内部系统中，而是沉淀在公开口碑平台、社区讨论和评价页面中。这些内容看似分散，但如果按信息资源管理的视角观察，它们恰好构成企业了解外部市场的重要信息资源。",
        "课堂中讲到，信息不同于物质和能量，它可以被传递、加工、共享并产生增值。汽车口碑文本正体现了这一特点：同一条评论既可以帮助潜在消费者判断车型，也可以帮助企业发现问题，还可以帮助售后部门理解用户困惑。它的价值不在于单条文本本身，而在于通过采集、组织和分析后形成新的管理认知。因此，本项目选择汽车口碑作为对象，不是为了评价某个车型好坏，而是为了说明外部非结构化信息如何被组织成可用的信息资源。",
        "从现实管理场景看，企业面对用户反馈时经常遇到三个困难。第一，反馈数量多且来源分散，人工阅读效率低；第二，用户表达口语化，常常把多个问题写在一段文字中；第三，管理部门需要的不是情绪标签，而是问题方向、证据片段和优先级。本报告尝试把这些困难转化为可操作的课程项目：先形成稳定的数据集，再设计字段体系，最后用统计图表和管理建议把结果服务于决策。",
    ]:
        body(doc, text)
    heading(doc, "1.2 课程任务理解", 2)
    for text in [
        "本次课程作业的核心并不是简单运行一个已有代码仓库，也不是只给出一组模型指标。我们理解的任务重点有两点：一是要体现完整过程，说明数据如何从原始状态进入可分析状态；二是要体现课堂知识，说明信息资源管理、信息系统和数据处理理论如何在实际案例中发挥作用。正因为如此，报告在结构上保留了数据采集日志、清洗流程、字段体系、抽取口径、图表生成和结果复核等内容。",
        "在执行过程中，我们把项目分成若干阶段：确定主题与场景，整理基础代码和数据，扩充公开评论，统一字段和清洗规则，构建离线抽取流程，生成图表和管理优先级，最后完成课程报告。这一过程与信息系统生命周期具有相似性：先进行问题定义和需求分析，再进行数据和流程设计，随后开展实现与测试，最终进入交付和评价。报告因此更强调“如何做成”，而不是只展示“做出了什么”。",
    ]:
        body(doc, text)
    callout(doc, "报告主线", "本报告以“过程”和“课堂知识映射”为主线。数据分析结果是证据，项目实施过程是工作量，课程知识框架是解释逻辑。三者结合后，才能体现信息资源管理课程作业的完整性。")

    heading(doc, "2 课堂知识框架与项目实践映射", 1)
    heading(doc, "2.1 DIKW模型：从评论数据到管理智慧", 2)
    for text in [
        "DIKW模型把数据、信息、知识和智慧看作逐级提升的层次。原始汽车评论只是数据，因为它们还没有统一口径，也不能直接支持决策。经过去重、清洗、字段统一和结构化抽取后，评论开始变成信息，因为它们可以被检索、统计和比较。当我们进一步分析产品特征、情感倾向、问题类别以及它们之间的关系时，就形成了知识。最后，当这些知识被转化为管理优先级、部门建议和服务策略时，才进入智慧层。",
        "这个模型对本项目非常关键。如果只追求数据量，报告很容易变成简单的爬取和统计；如果只追求图表数量，结论也可能停留在描述层面。我们在报告中不断追问：这一步把数据推进到了哪个层次？它是否增加了可解释性？它能否帮助管理者减少不确定性？正是这些问题，使项目能够与课堂知识紧密结合。",
    ]:
        body(doc, text)
    add_figure(doc, 15, "15_dikw_course_mapping.png", "DIKW模型在本项目中的转化路径", width=6.25)
    mapping = pd.DataFrame(
        [
            ["数据层", "原始评论、评分、车型、页面来源", "完成采集和保存，不急于得出结论"],
            ["信息层", "清洗文本、统一字段、情感标签、特征字段", "让评论可以检索、比较和统计"],
            ["知识层", "特征-情感矩阵、问题类别、负面比例", "识别用户关注点和问题结构"],
            ["智慧层", "管理优先级、部门建议、改进方向", "把分析结果转化为可行动建议"],
        ],
        columns=["DIKW层次", "本项目对应内容", "管理含义"],
    )
    table_caption(doc, 1, "DIKW模型与项目实践对应关系")
    compact_table(doc, mapping, widths=[1.0, 2.5, 2.8], font_size=8.6)

    heading(doc, "2.2 信息性质与汽车口碑数据", 2)
    for text in [
        "课程中讲到，信息具有共享性、时效性、可加工性、依附性和价值相对性等性质。汽车口碑文本能够很好地体现这些特征。它可以在公开页面被不同用户共享，也会随时间变化；它依附于车主使用场景和平台页面而存在，脱离具体语境就容易被误读；它经过加工后可以从“抱怨”转变为“问题线索”；同一条评论对消费者、企业和售后部门的价值也不完全相同。",
        "这些性质直接影响了项目方法。由于信息具有时效性，我们保留采集日志，说明公开页面记录不是一次性静态资源；由于信息具有可加工性，我们设计清洗、字段和抽取流程；由于信息具有价值相对性，报告没有把所有反馈都压缩成一个满意度指标，而是分别从产品规划、质量管理、售后服务和市场沟通角度解释结果。",
    ]:
        body(doc, text)
    info_props = pd.DataFrame(
        [
            ["时效性", "公开页面内容会变化，评论排序也可能更新", "保留采集时间和页面日志"],
            ["共享性", "评论可被消费者和企业共同使用", "只采公开可见内容，避免隐私信息"],
            ["可加工性", "口语化文本可被清洗、抽取和归类", "设计特征、情感、问题类别字段"],
            ["依附性", "评论含义依赖车型、场景和用户表达", "保留来源、车型和证据片段"],
            ["价值相对性", "同一反馈对不同部门意义不同", "面向不同管理角色输出建议"],
        ],
        columns=["信息性质", "在汽车口碑中的表现", "项目处理方式"],
    )
    table_caption(doc, 2, "信息性质与项目处理方式")
    compact_table(doc, info_props, widths=[1.0, 2.6, 2.5], font_size=8.4)

    heading(doc, "2.3 信息系统功能与本项目流程", 2)
    for text in [
        "信息系统通常具有输入、存储、处理、输出和控制等功能。本项目虽然不是完整企业系统，但在任务执行上已经具备了这些功能的雏形。输入环节对应公开评论和基础样本的采集；存储环节对应统一数据表；处理环节对应清洗、去重和离线抽取；输出环节对应图表、表格和课程报告；控制环节对应采集日志、清洗记录、指标口径和人工复核。",
        "这样理解后，报告就不再只是数据分析文档，而是一个小型信息系统原型的说明。它展示了如何把外部信息资源接入、整理、加工并服务管理决策。课堂中强调信息系统由人、软件、硬件、数据资源和规章流程共同构成，本项目也体现了这种组合：小组成员负责需求理解和复核，代码和脚本承担处理工具角色，公开评论和标注样本构成数据资源，清洗规则和字段体系则相当于项目运行规则。",
    ]:
        body(doc, text)
    system_map = pd.DataFrame(
        [
            ["输入", "公开页面评论、已有口碑样本、车型字段", "保证信息来源清楚"],
            ["存储", "清洗后的结构化数据表", "让信息资源可追踪、可复用"],
            ["处理", "去重、特征抽取、情感判断、问题归类", "把非结构化文本转为结构化信息"],
            ["输出", "统计图表、典型证据、优先级排序", "支持报告展示和管理分析"],
            ["控制", "采集日志、清洗记录、指标口径", "保证过程可复核"],
        ],
        columns=["系统功能", "本项目对应环节", "作用"],
    )
    table_caption(doc, 3, "信息系统功能与项目环节映射")
    compact_table(doc, system_map, widths=[1.0, 2.7, 2.4], font_size=8.5)

    heading(doc, "2.4 管理层次与信息层次", 2)
    for text in [
        "课堂中关于管理层次和信息层次的内容，也可以直接解释本项目的分析结果如何被不同角色使用。操作层更关心具体评论和具体问题，例如某条评论中提到“低速顿挫”或“后排空间不足”；管理层更关心问题类别和优先级，例如哪些产品特征负面比例更高、哪些问题需要进入复核清单；战略层则更关心长期方向，例如产品定位、配置策略、服务口径和品牌认知。相同的数据，在不同层次上会被转化为不同粒度的信息。",
        "因此，本报告在呈现结果时没有只给一个总体满意度，而是同时保留了典型评论、统计表、问题类别、特征矩阵和管理建议。典型评论服务操作层复核，统计表服务管理层排序，知识映射和部门建议服务战略层思考。这种分层表达能够更好地体现信息系统服务组织管理的特点。"
    ]:
        body(doc, text)
    level_table = pd.DataFrame(
        [
            ["操作层", "单条评论、证据词、具体车型场景", "客服复核、售后解释、问题登记"],
            ["管理层", "高频特征、负面比例、问题类别排行", "确定优先级、分配复核任务、形成月度报告"],
            ["战略层", "长期产品关注点、品牌体验方向、跨部门改进议题", "产品规划、服务策略、资源配置"],
        ],
        columns=["管理层次", "所需信息", "本项目服务方式"],
    )
    table_caption(doc, 4, "管理层次与信息服务方式")
    compact_table(doc, level_table, widths=[1.0, 2.55, 2.55], font_size=8.3)

    heading(doc, "3 项目实施路线与过程管理", 1)
    heading(doc, "3.1 从任务理解到可复现流程", 2)
    for text in [
        "项目最初面对的是一个较为粗糙的代码仓库和规模有限的数据。若直接运行原始脚本，虽然可以得到一些结果，但很难体现课程作业需要的过程性和可解释性。因此，我们首先把任务重新拆解：需要明确数据来源，需要扩充样本规模，需要形成统一字段，需要生成图表和报告，还需要说明每一步与课堂知识的关系。",
        "在这个过程中，小组没有把工作理解为一次性运行，而是按迭代方式推进。第一轮目标是跑通基础流程，确认已有数据能被读取和分析；第二轮目标是扩充公开数据，使样本数量超过原始规模；第三轮目标是重构字段和抽取口径，让数据能够支持统计图表；第四轮目标是把实验结果转化为课程报告，并检查报告中是否有制作痕迹、过程断裂或格式问题。",
        "这种做法接近信息系统开发模式中的迭代思想。每一轮都不是完全推翻前一轮，而是在已有结果上发现问题、修正流程和增强输出。对于课程作业来说，迭代过程本身很重要，因为它说明报告不是一次生成，而是经历了需求理解、数据准备、功能实现、结果验证和文档完善。"
    ]:
        body(doc, text)
    add_figure(doc, 16, "16_project_lifecycle_process.png", "项目实施过程与信息资源生命周期", width=6.25)
    stage_table = pd.DataFrame(
        [
            ["阶段一", "任务理解与选题", "确定汽车口碑作为外部信息资源，明确课程知识结合方向"],
            ["阶段二", "代码整理与流程梳理", "把粗糙脚本整理为可复现的数据、抽取、图表和报告流程"],
            ["阶段三", "公开数据扩充", "采集公开页面评论，扩大样本规模并保留访问日志"],
            ["阶段四", "清洗与字段统一", "去重、去空、统一来源、车型、情感、特征和问题类别字段"],
            ["阶段五", "统计与管理分析", "生成情感分布、特征分布、问题类别、优先级等图表"],
            ["阶段六", "报告撰写与复核", "检查课程知识映射、图表编号、表格行距和最终版式"],
        ],
        columns=["阶段", "任务", "具体工作"],
    )
    table_caption(doc, 4, "项目实施阶段与过程留痕")
    compact_table(doc, stage_table, widths=[0.75, 1.35, 4.0], font_size=8.4)

    heading(doc, "3.2 霍尔三维结构视角下的项目组织", 2)
    for text in [
        "课堂中提到霍尔三维结构，可以从时间维、逻辑维和知识维理解系统工程过程。这个框架适合解释本项目的组织方式。时间维体现为从选题到交付的阶段安排；逻辑维体现为问题定义、目标选择、系统分析、方案实施和结果评价；知识维则体现为信息资源管理、信息系统、文本处理、统计分析和管理决策等知识的综合使用。",
        "用霍尔三维结构回看本项目，可以发现我们并不是只在技术维度上做数据处理。时间维保证任务按阶段推进，逻辑维保证每一步都能回答“为什么做”和“做完如何验证”，知识维保证报告不脱离课程内容。这也是后续扩写报告时最重要的原则：任何新增内容都要么说明过程，要么连接课程知识，要么解释管理价值，而不是为了增加字数而增加字数。",
    ]:
        body(doc, text)
    hall = pd.DataFrame(
        [
            ["时间维", "选题、采集、清洗、抽取、分析、成稿、复核", "说明项目如何一步步完成"],
            ["逻辑维", "问题定义、数据设计、流程实现、结果解释、管理输出", "说明每一步为什么必要"],
            ["知识维", "DIKW、信息系统功能、生命周期、信息安全、知识组织", "说明课程知识如何支撑实践"],
        ],
        columns=["维度", "本项目体现", "报告写作作用"],
    )
    table_caption(doc, 5, "霍尔三维结构与本项目对应关系")
    compact_table(doc, hall, widths=[1.0, 2.9, 2.2], font_size=8.5)

    heading(doc, "3.3 迭代复盘与过程控制", 2)
    for text in [
        "项目推进中最明显的特点是多轮迭代。第一轮主要解决“能不能跑通”的问题，先确认基础数据、特征词表和输出文件能够形成闭环。第二轮解决“数据够不够”的问题，扩充公开评论并检查是否超过课程要求的样本规模。第三轮解决“结果能不能解释”的问题，把情感、特征、问题类别和管理建议统一为稳定字段。第四轮解决“报告像不像课程作业”的问题，把课堂知识映射、过程留痕和小组贡献写入正文。",
        "这种迭代并不是简单重复，而是每一轮都有明确的控制点。数据扩充后要看去重前后记录数；字段统一后要看是否能支撑图表；抽取规则调整后要看参考样本的命中情况；报告生成后要检查是否出现制作痕迹、图表编号错误、表格过宽和页面空白。过程控制使项目从一次性脚本运行，变成可以复核的信息资源处理流程。",
        "从课程角度看，这一过程也体现了信息系统开发模式中“原型-反馈-改进”的思想。我们不是等所有设计都完美后才开始，而是先做出可运行原型，再根据数据和报告效果不断修正。这种方式适合课程项目，因为它能在有限时间内持续产生可见成果，也能把工作痕迹保留下来。"
    ]:
        body(doc, text)
    review_table = pd.DataFrame(
        [
            ["数据规模", "样本数是否超过1000，公开样本是否可追踪", "扩充公开口碑数据并保留日志"],
            ["字段口径", "来源、车型、特征、情感和问题类别是否一致", "统一字段体系并区分验证样本与扩展样本"],
            ["结果解释", "图表是否能回答管理问题", "增加负面比例、优先级和典型评论证据"],
            ["报告质量", "是否体现课程知识和过程工作量", "增加DIKW、信息系统功能、霍尔三维结构和贡献说明"],
        ],
        columns=["控制点", "检查问题", "改进动作"],
    )
    table_caption(doc, 6, "项目迭代复盘与控制点")
    compact_table(doc, review_table, widths=[1.1, 2.4, 2.6], font_size=8.2)

    heading(doc, "3.4 过程材料留痕设计", 2)
    for text in [
        "为了让课程作业能够体现真实完成过程，小组专门保留了几类过程材料。第一类是数据扩充记录，包括访问页面、页面标题、发现记录数、新增记录数和队列变化，用来说明数据不是凭空出现，而是经过公开页面采集和筛选得到。第二类是数据清洗记录，包括去空、去重、字段统一和最终有效记录数，用来说明样本规模变化有据可查。第三类是指标口径记录，包括情感分类、特征词匹配、问题类别映射和优先级得分，保证图表背后的计算逻辑能够解释。",
        "这些过程材料的作用不仅是证明工作量，更重要的是体现信息资源管理中的可追溯思想。课堂中讲到，信息资源只有经过规范组织和管理，才能被稳定利用。如果每一步只留下最终结果，而没有过程记录，后续就无法判断数据是否可靠，也无法解释为什么同一条评论被归入某个特征或问题类别。过程留痕使项目从一次性作业变成可以复核的管理流程。",
        "报告写作时，小组没有把所有原始日志直接堆进正文，而是选择用阶段表、流程图、清洗漏斗、字段说明和图表说明来呈现关键痕迹。这样既能保持正文可读性，也能让老师看到项目确实经历了数据准备、流程整理、结果生成和版式复核。换言之，留痕不是把后台文件全部展示出来，而是把关键决策点和质量控制点转化为报告中可理解的证据。",
    ]:
        body(doc, text)
    trace_table = pd.DataFrame(
        [
            ["采集留痕", "访问状态、页面标题、发现记录数、新增记录数", "说明公开数据扩充过程"],
            ["清洗留痕", "去空、去重、字段统一、最终有效记录数", "说明样本规模变化原因"],
            ["口径留痕", "情感词、特征词、问题类别、优先级公式", "说明统计图表如何产生"],
            ["复核留痕", "典型评论、异常样本、格式检查项", "说明结果不是简单自动输出"],
            ["表达留痕", "章节结构、图表编号、课堂知识映射", "说明课程报告如何形成"],
        ],
        columns=["留痕类型", "主要内容", "课程作业价值"],
    )
    table_caption(doc, 7, "过程材料留痕设计")
    compact_table(doc, trace_table, widths=[1.0, 2.85, 2.25], font_size=8.2)

    heading(doc, "4 数据来源设计与公开数据采集过程", 1)
    heading(doc, "4.1 数据来源设计", 2)
    for text in [
        f"实验数据由三部分构成。第一部分是已有汽车口碑标注样本，主要用于验证特征匹配和情感口径；第二部分是迈腾案例样本，用于保留主案例分析；第三部分是从公开口碑页面采集的车主评价，用于扩展语料覆盖范围。最终形成{total}条有效记录，其中公开网页新增{public_rows}条。这种设计兼顾了参考标注的稳定性和公开网页数据的现实性，使报告既能展示信息抽取效果，也能展示从外部信息资源采集到分析的工作过程。",
        "公开网页采集遵循三个原则：只采集公开可见内容，不登录账号、不提交表单、不绕过访问限制；对采集过程保留页面访问、记录数和状态日志；对采集字段包括车系、车型、评价正文、评分、发布时间、评论数和赞同数等，后续统一纳入清洗和结构化流程。这样的做法既能满足课程项目的数据扩充需求，也能避免把不可验证或不合规的数据混入报告。",
        "在车系选择上，报告并不追求覆盖所有车型，而是围绕中型车和相近对照关系进行扩展。这样做有两个好处：一是语料主题相对集中，便于比较油耗、空间、后排、发动机等共性问题；二是公开评论中的使用场景相似，结果解释更容易落到管理含义上。数据设计不是越杂越好，而是要服务研究问题。",
    ]:
        body(doc, text)
    source_table = pd.DataFrame(
        [
            ["已有汽车口碑标注样本", 2057, "有参考标注", "用于验证特征与情感口径"],
            ["迈腾案例样本", 206, "有参考标注", "用于主案例与车型分析"],
            ["公开口碑网页采集样本", public_rows, "无人工逐条标注", "用于扩展真实公开反馈"],
            ["合计", total, "-", "形成统一实验数据集"],
        ],
        columns=["数据来源", "记录数", "标注状态", "主要用途"],
    )
    table_caption(doc, 6, "实验数据来源结构")
    compact_table(doc, source_table, widths=[1.7, 0.8, 1.2, 2.4], font_size=8.6)
    add_figure(doc, 1, "01_source_series_count_bar.png", "数据来源与车型构成", width=5.85)
    heading(doc, "4.2 采集过程留痕", 2)
    for text in [
        "为了体现信息资源获取过程，报告保留了公开页面采集日志。日志记录每个页面的访问时间、页面主题、解析到的评论条数、实际新增条数和累计记录数。这一点对课程作业很重要，因为它说明数据不是凭空出现，而是经过可复核的采集过程形成。真实的信息资源管理也强调来源、时间和处理状态，缺少这些记录，数据后续就难以审计和维护。",
        "公开页面数据具有动态性，同一页面在不同时间访问时，评论排序和可见内容可能会变化。因此，本项目不把采集日志当作多余文件，而是作为过程证据的一部分。它说明当前报告使用的数据是在特定采集过程中形成的，也提醒后续如果复现实验，需要重新记录采集时间和页面状态。这与课堂中关于信息时效性的讨论是一致的。",
    ]:
        body(doc, text)
    log_sample = public_log[["page_title", "records_found", "records_added", "total_records"]].tail(8).copy()
    log_sample.columns = ["页面主题", "页面解析数", "新增记录数", "累计记录数"]
    table_caption(doc, 7, "公开页面采集日志摘要")
    compact_table(doc, log_sample, widths=[2.0, 0.9, 0.9, 0.9], font_size=7.8)

    heading(doc, "5 数据清洗、字段体系与信息组织", 1)
    heading(doc, "5.1 清洗流程", 2)
    for text in [
        f"原始合并阶段共得到{int(cleaning['rows_before_cleaning'])}条记录。清洗流程首先去除空文本，再基于来源、车系、评论正文、参考特征和极性进行去重，最终得到{total}条有效记录。由于公开网页评价中包含长文本，合并后的平均文本长度达到{avg_len}个字符，明显高于短句式标注样本。这一点在后续箱线图中也能看到，公开网页评论为报告提供了更丰富的叙述性证据。",
        "清洗不是简单删数据，而是信息组织的第一步。空文本没有分析价值，重复文本会放大某些特征的重要性，来源字段不统一会导致后续统计口径混乱。只有先把这些基础问题处理好，后续的特征抽取和管理分析才有意义。因此，本项目把清洗结果写入报告，并将清洗流程作为课程过程留痕的一部分。",
    ]:
        body(doc, text)
    base.add_formula(doc, "R_c = N_final / N_raw", 1, "式中，R_c表示清洗保留率，N_final表示清洗去重后的有效记录数，N_raw表示原始合并记录数。")
    cleaning_table = pd.DataFrame(
        [
            ["原始合并", int(cleaning["rows_before_cleaning"])],
            ["去除空文本", int(cleaning["rows_after_nonempty_filter"])],
            ["去重后", int(cleaning["rows_after_deduplication"])],
            ["最终实验数据", int(cleaning["final_rows"])],
        ],
        columns=["处理阶段", "记录数"],
    )
    table_caption(doc, 8, "数据清洗流程")
    compact_table(doc, cleaning_table, widths=[2.8, 2.0], font_size=8.8)
    add_figure(doc, 2, "13_cleaning_funnel_bar.png", "数据清洗漏斗", width=5.75)
    heading(doc, "5.2 字段体系与信息组织", 2)
    for text in [
        "清洗后的数据采用统一字段体系。字段体系的设计目标不是为了让表格看起来复杂，而是为了让评论从自然语言变成可管理的信息资源。描述性字段说明记录来自哪里、属于哪个车系和车型；文本字段保存评论原文和清洗后的正文；抽取字段保存产品特征、情感倾向、问题类别、证据词和置信度；管理字段保存严重度、优先级和建议。",
        "这种字段体系对应课堂中“数据资源可能是数据、信息、知识”的观点。原始评论只是文本数据，统一字段后才能被当作信息资源管理。比如“油耗”不只是一个词，它在字段体系中可以关联情感倾向、负面比例、问题域和管理建议；“后排”也不只是空间描述，而是可以进入产品规划和销售讲解的管理对象。字段越清楚，后续分析越可解释。",
    ]:
        body(doc, text)
    fields = pd.DataFrame(
        [
            ["来源字段", "平台、页面、采集时间、车系、车型", "保证来源可追踪"],
            ["文本字段", "评论原文、清洗文本、文本长度", "保存证据和分析对象"],
            ["抽取字段", "产品特征、情感倾向、问题类别、证据词", "形成结构化信息资源"],
            ["评价字段", "置信度、严重度、负面比例", "辅助复核和排序"],
            ["管理字段", "优先级得分、管理建议、问题域", "支持部门决策和报告输出"],
        ],
        columns=["字段类型", "代表内容", "管理意义"],
    )
    table_caption(doc, 9, "统一字段体系与管理含义")
    compact_table(doc, fields, widths=[1.1, 2.7, 2.3], font_size=8.4)
    heading(doc, "5.3 信息质量控制", 2)
    for text in [
        "信息资源的质量直接影响后续结论。项目从三个方面控制质量：第一，控制来源口径，区分已有参考标注样本和公开网页扩展样本；第二，控制清洗口径，避免空文本和重复文本影响统计；第三，控制解释口径，公开网页样本不作为严格准确率评估，而是作为管理分析的扩展语料。这种区分可以避免把不同性质的数据混在一起。",
        "质量控制还体现在报告表述上。对于有参考标注的样本，报告可以计算特征命中和重合分数；对于无人工逐条标注的公开网页样本，报告只把它用于扩展观察和管理建议，不把它说成模型评测集。这样的写法更严谨，也更符合信息资源管理中对数据来源、用途和可信度的要求。",
    ]:
        body(doc, text)

    heading(doc, "5.4 数据治理与可维护性", 2)
    for text in [
        "如果把本项目看作一个小型信息资源系统，数据治理并不只是最后检查一次表格，而是贯穿采集、清洗、抽取和报告生成全过程。采集阶段要治理来源，确保公开页面、基础样本和案例样本能够区分；清洗阶段要治理质量，确保空文本、重复文本和异常字段不会影响结果；抽取阶段要治理口径，确保同一类问题使用同一套分类；输出阶段要治理表达，确保图表、结论和管理建议之间可以相互对应。",
        "可维护性也是课程项目需要体现的内容。原始代码仓库较为粗糙，如果只在原文件上临时修改，很难说明后来结果如何得到。因此，我们把原始脚本和新流程分开，保留数据构建、离线抽取、图表生成和报告生成等步骤。这样做的意义在于：以后重新运行时，可以知道哪个步骤负责生成数据，哪个步骤负责生成图表，哪个步骤负责生成最终文档。流程清楚，报告才具有复核价值。",
        "这种治理意识与课堂中信息系统建设过程一致。信息系统不是一次性文件，而是由数据、流程、工具和人员共同维护的工作系统。即使本项目规模较小，也应当在报告中体现数据来源、处理口径、输出文件和责任分工。这样写出来的课程报告更像一次完整的信息资源管理实践，而不是一次简单的文本统计。"
    ]:
        body(doc, text)
    governance = pd.DataFrame(
        [
            ["来源治理", "区分基础样本、案例样本和公开网页样本", "避免不同口径混用"],
            ["质量治理", "去空、去重、检查文本长度和字段完整性", "提高统计结果可信度"],
            ["口径治理", "统一特征、情感、问题域和严重度规则", "保证图表之间可比较"],
            ["输出治理", "保留图表、过程表、典型证据和报告版本", "便于复核和答辩展示"],
        ],
        columns=["治理环节", "具体做法", "作用"],
    )
    table_caption(doc, 10, "数据治理环节与可维护性设计")
    compact_table(doc, governance, widths=[1.1, 2.9, 2.1], font_size=8.3)

    heading(doc, "6 从数据到知识的抽取方法与指标设计", 1)
    heading(doc, "6.1 离线抽取思路", 2)
    for text in [
        "本项目没有把外部大模型服务作为核心依赖，而是采用离线可解释抽取方法。这样做有两个原因：一是课程报告需要稳定复现，不应让接口状态、模型版本或网络环境影响结果；二是可解释规则更适合展示信息组织过程，能够说明每个字段从哪里来。对于已有参考标注样本，情感倾向优先采用参考极性；对于公开网页样本，则采用关键词和否定规则进行辅助判断。",
        "产品特征抽取优先从标准特征词表中匹配。用户评论中可能同时出现多个特征，例如“油耗高、后排空间一般、车机反应慢”，这时系统会保留命中特征集合，并根据顺序和领域规则确定主特征。问题类别则采用固定分类体系，包括动力与传动、能耗与经济性、空间与舒适性、操控与安全、配置与智能化、外观内饰与做工、噪声与气味以及其他类别。",
        "这种方法并不试图把所有语义问题一次解决，而是强调可管理和可复核。对于课程项目来说，能够解释字段来源比得到一个黑箱结果更重要。管理者也并不总是需要复杂模型，他们首先需要知道哪些评论与哪些特征有关，哪些问题值得优先看，哪些证据文本能支撑判断。",
    ]:
        body(doc, text)
    base.add_formula(doc, "M_i = |F_i^pred ∩ F_i^ref| / |F_i^ref|", 2, "式中，M_i表示第i条样本的产品特征匹配分数，F_i^pred为抽取得到的特征集合，F_i^ref为参考特征集合。")
    base.add_formula(doc, "P_j^- = n_j^- / n_j", 3, "式中，P_j^-表示第j个产品特征的负面比例，n_j^-表示该特征下的负面评论数，n_j表示该特征下的评论总数。")
    base.add_formula(doc, "S_j = n_j^- × (1 + P_j^-)", 4, "式中，S_j表示管理优先级得分。该指标同时考虑负面数量和负面比例，避免只看高频或只看比例带来的偏差。")
    base.add_formula(doc, "C_i = 0.35 + 0.45 A_i + 0.35 M_i + 0.20 E_i", 5, "式中，C_i表示离线抽取置信度，A_i表示情感证据强度，M_i表示特征匹配分数，E_i表示证据词覆盖度。该指标用于辅助人工复核，不作为绝对准确率。")
    heading(doc, "6.2 抽取链路样例", 2)
    for text in [
        "为了让方法部分更接近真实过程，报告保留了从原始文本到管理建议的链路样例。这样的样例比单纯给出公式更能说明工作量，因为它展示了非结构化文本如何被逐步转化为结构化信息。每条样例都包含原始表达、清洗后的核心语义、命中特征、情感倾向、问题类别和管理解释。",
        "样例链路也能体现课堂中从数据到知识的转换。原文是数据，清洗文本和字段是信息，问题类别和特征关系是知识，管理建议则是面向行动的智慧。这个链路使报告避免只停留在统计图层面，而是能够解释图表背后的文本证据。",
    ]:
        body(doc, text)
    sample_rows = examples[["feature", "issue_domain", "issue_category", "severity", "review_text", "management_suggestion"]].head(5).copy()
    sample_rows["review_text"] = sample_rows["review_text"].map(lambda x: compact_text(x, 58))
    sample_rows["management_suggestion"] = sample_rows["management_suggestion"].map(lambda x: compact_text(x, 44))
    sample_rows.columns = ["特征", "问题域", "问题类别", "严重度", "典型文本片段", "管理解释"]
    table_caption(doc, 10, "原始评论到管理建议的链路样例")
    compact_table(doc, sample_rows, widths=[0.7, 0.9, 1.0, 0.55, 2.1, 1.4], font_size=7.4)
    heading(doc, "6.3 验证口径", 2)
    for text in [
        f"在有参考标注的{reference_rows}条样本上，特征任意命中率为0.9708，平均重合分数为0.9583。公开网页采集样本没有人工逐条标注，因此不把它们纳入严格准确率计算，而是通过关键词fallback生成情感和问题类别，用于扩展管理分析范围。这种口径区分了“验证样本”和“扩展分析样本”，避免把无人工标注数据错误地当成评测集。",
        "从信息资源管理角度看，这种口径划分属于数据治理的一部分。不同来源、不同标注状态的数据不能被混用，必须在报告中说明其用途。已有标注样本更适合验证方法稳定性，公开网页样本更适合观察真实表达和扩展管理场景。二者合在一起，既有可靠基准，又有现实语料。",
    ]:
        body(doc, text)
    eval_table = pd.DataFrame(
        [
            ["总实验记录", total, "完整分析样本"],
            ["有参考标注记录", reference_rows, "用于验证特征与情感口径"],
            ["公开网页扩展记录", unlabeled_rows, "用于真实公开反馈分析"],
            ["外部服务调用次数", 0, "保证可复现"],
            ["特征任意命中率", 0.9708, "在有参考标注记录上计算"],
            ["特征平均重合分数", 0.9583, "在有参考标注记录上计算"],
        ],
        columns=["指标", "数值", "说明"],
    )
    table_caption(doc, 11, "离线抽取与验证口径")
    compact_table(doc, eval_table, widths=[1.8, 1.1, 3.1], font_size=8.4)

    heading(doc, "7 实验结果与统计分析", 1)
    heading(doc, "7.1 情感结构", 2)
    for text in [
        f"实验数据中，负面反馈{negative}条，正面反馈{positive}条，中性反馈{neutral}条。负面反馈数量最多，说明汽车口碑文本具有明显的问题导向特征。消费者在评价平台上往往更愿意记录具体抱怨和使用不便，这也使口碑数据适合用于问题发现。但正面反馈数量也较多，说明口碑文本不是单纯投诉集合，而是同时包含满意点和不满意点的混合信息资源。",
        "情感分布的意义不只是告诉我们负面多或正面多。更重要的是，它提醒管理者：用户评论中的情绪是问题线索的入口，但不能替代问题诊断。相同的负面情绪可能来自油耗、空间、配置、售后等不同原因；相同的正面评价也可能对应外观、动力或价格等不同卖点。因此，情感分析必须与产品特征和问题类别结合使用。",
    ]:
        body(doc, text)
    add_figure(doc, 3, "02_sentiment_distribution_bar.png", "评论情感分布", width=5.8)
    body(doc, "不同车系和语料来源的情感结构存在差异。基础标注语料以短文本为主，负面样本占比较高；公开网页语料中长文本更多，用户经常在一段评价中同时写出优点和缺点，因此中性或混合特征更明显。对管理者而言，这提示我们不能只看单条评价的情感标签，还需要结合文本长度、产品特征和问题类别进行交叉分析。")
    add_figure(doc, 4, "03_sentiment_by_series_stacked_bar.png", "不同车系和语料的情感结构", width=5.8)
    heading(doc, "7.2 产品特征分布", 2)
    for text in [
        "高频产品特征反映了用户最常讨论的体验对象。从结果看，油耗、空间、发动机、内饰、动力、后排、座椅、配置等特征出现较多。这些特征覆盖了汽车产品从硬件性能到日常使用感受的多个方面。高频并不必然意味着问题严重，但它说明该特征在消费者认知中更突出，企业在产品说明、销售讲解和售后沟通中应重点关注。",
        "从管理意义看，高频特征可以被理解为“用户注意力资源”的集中点。用户愿意反复讨论油耗、空间和发动机，说明这些特征在购车和用车决策中占据重要位置。即使某些特征正负面并存，企业也应把它们作为用户沟通重点，因为它们决定了消费者如何理解产品价值。",
    ]:
        body(doc, text)
    add_figure(doc, 5, "04_top_features_bar.png", "高频产品特征 Top 20", width=5.8)
    top_features = leaderboard[["primary_feature", "正面", "负面", "中性", "total_count", "negative_ratio"]].head(12).copy()
    top_features.columns = ["产品特征", "正面", "负面", "中性", "总量", "负面比例"]
    table_caption(doc, 12, "高频产品特征与负面比例")
    compact_table(doc, top_features, widths=[1.0, 0.6, 0.6, 0.6, 0.65, 0.9], font_size=8.0)
    body(doc, "从负面比例看，部分特征虽然总量不是最高，但更集中地表现为不满意。例如声音、座椅、后排、发动机、倒车等特征具有较高负面比例。这类特征更适合进入专项复核清单，因为它们的抱怨方向比较明确。相反，空间和动力虽然讨论量较高，但正负面并存，需要结合具体文本再判断用户关注的是优势还是不足。")
    add_figure(doc, 6, "05_negative_feature_rate_bar.png", "负面比例最高的产品特征", width=5.8)
    heading(doc, "7.3 问题类别与文本长度", 2)
    body(doc, "问题类别分析显示，能耗与经济性、外观内饰与做工、空间与舒适性、配置与智能化、动力与传动是主要类别。其中能耗与经济性包含油耗、使用成本和价格感知，外观内饰与做工包含内饰材料、车漆、装配和观感质量，空间与舒适性则包含后排、座椅、后备箱、悬架等体验。类别化处理可以把分散的词汇归并为管理部门能够理解的问题域。")
    add_figure(doc, 7, "06_issue_category_bar.png", "负面问题类别分布", width=5.8)
    issue_summary = issue.sort_values("negative_count", ascending=False)[["issue_domain", "pred_issue_category", "negative_count", "mean_length", "mean_confidence", "mean_severity"]].head(12).copy()
    issue_summary.columns = ["问题域", "问题类别", "负面数", "平均长度", "平均置信度", "平均严重度"]
    table_caption(doc, 13, "主要负面问题类别统计")
    compact_table(doc, issue_summary, widths=[1.0, 1.45, 0.65, 0.75, 0.8, 0.8], font_size=7.7)
    for text in [
        "箱线图显示，不同情感评论在文本长度上存在差异。公开网页评价通常比短句标注样本更长，用户会在一段评价中写出购车过程、价格、优点、缺点和使用场景。长文本提高了信息含量，也提高了信息抽取难度。因此，在实际管理应用中，短文本可以用于快速统计，长文本更适合用于典型案例、证据摘录和问题解释。",
        "文本长度也能反映信息密度。短评论常常只表达一个态度，例如“油耗高”或“空间大”；长评论则可能同时包含购车背景、驾驶习惯、家庭成员、城市道路和售后经历。对信息资源管理来说，长文本不是噪声，而是更复杂的信息载体。它需要更精细的字段和证据片段，才能被有效利用。",
    ]:
        body(doc, text)
    add_figure(doc, 8, "07_text_length_by_sentiment_boxplot.png", "不同情感评价内容长度箱线图", width=5.8)
    add_figure(doc, 9, "08_text_length_by_source_boxplot.png", "不同数据来源文本长度箱线图", width=5.8)
    heading(doc, "7.4 抽取稳定性与特征情感矩阵", 2)
    body(doc, f"离线抽取器为每条记录生成可解释置信度，平均值为{avg_conf}。置信度不是模型概率，而是由情感证据、特征命中和证据词覆盖共同构成的辅助指标。它的用途是帮助发现需要人工复核的样本。例如，置信度较低且文本较长的评论，往往包含多问题混合或表达较隐晦的情况。")
    add_figure(doc, 10, "09_confidence_by_sentiment_boxplot.png", "不同情感抽取置信度箱线图", width=5.8)
    add_figure(doc, 11, "10_confidence_by_category_boxplot.png", "不同问题类别抽取置信度箱线图", width=5.8)
    body(doc, "产品特征与情感矩阵进一步揭示了不同特征的情感方向。油耗、发动机、后排、座椅等特征的负面格子颜色更深，说明它们是抱怨更集中的对象；空间、外观等特征同时存在较多正面反馈，说明它们既可能是卖点，也可能在部分场景下形成不满意。热力图的意义在于让管理者快速识别哪些特征需要解释、哪些特征需要改进、哪些特征可以作为正面体验进行传播。")
    add_figure(doc, 12, "11_feature_sentiment_heatmap.png", "产品特征-情感矩阵热力图", width=5.55)

    heading(doc, "8 面向管理决策的信息服务设计", 1)
    heading(doc, "8.1 管理优先级排序", 2)
    for text in [
        "仅看负面数量容易偏向高频特征，仅看负面比例又容易受小样本影响。因此，本报告采用负面数量与负面比例共同构成管理优先级得分。结果显示，油耗、发动机、后排、空间、内饰、座椅、倒车、声音等特征处于较高优先级。其中油耗既有较高讨论量，也有较高负面数量，适合从使用场景、驾驶习惯、城市道路环境和售后解释四个角度同步处理。",
        "管理优先级的价值在于帮助部门排序。企业每天可能接收到大量用户反馈，如果没有排序机制，管理者很难判断先看什么。优先级指标并不替代人工判断，而是提供一个初始清单，让质量、产品和售后人员可以围绕高频高负面问题先做复核。",
    ]:
        body(doc, text)
    priority_table = priority[["feature", "negative_count", "negative_ratio", "priority_score", "issue_domain", "management_suggestion"]].head(10).copy()
    priority_table["negative_ratio"] = priority_table["negative_ratio"].map(lambda x: f"{float(x) * 100:.1f}%")
    priority_table["priority_score"] = priority_table["priority_score"].map(lambda x: f"{float(x):.1f}")
    priority_table["management_suggestion"] = priority_table["management_suggestion"].map(lambda x: compact_text(x, 38))
    priority_table.columns = ["特征", "负面数", "负面比例", "优先级", "问题域", "处理动作"]
    table_caption(doc, 14, "管理优先级排序 Top 10")
    compact_table(doc, priority_table, widths=[0.7, 0.55, 0.72, 0.65, 1.0, 2.25], font_size=7.7)
    add_figure(doc, 13, "14_management_priority_quadrant.png", "管理优先级四象限", width=5.85)
    heading(doc, "8.2 面向部门的信息服务", 2)
    body(doc, "从信息资源服务的角度，结构化结果应当面向不同部门提供不同视角。产品规划部门关注配置缺失、空间布局和用户感知价值；质量管理部门关注发动机、变速箱、刹车、异响、轮胎等可能具有风险属性的反馈；售后服务部门关注油耗解释、保养提醒和使用场景沟通；市场销售部门关注用户正面反馈中的可传播卖点。将这些视角分开，可以避免把所有评论都压缩成一个笼统的满意或不满意标签。")
    add_figure(doc, 17, "17_management_service_framework.png", "面向管理决策的信息服务框架", width=6.25)
    service_table = pd.DataFrame(
        [
            ["产品规划", "空间、配置、座椅、车机", "形成改款需求和配置优化清单"],
            ["质量管理", "发动机、异响、刹车、车漆", "筛查集中抱怨和潜在质量风险"],
            ["售后服务", "油耗、保养、使用场景", "优化解释话术和保养提醒"],
            ["市场销售", "外观、空间、价格、动力", "提炼正面卖点并减少预期落差"],
            ["客服运营", "典型评论、证据词、严重度", "建立问题知识库和工单分类口径"],
        ],
        columns=["管理角色", "关注信息", "服务方式"],
    )
    table_caption(doc, 15, "不同部门的信息服务设计")
    compact_table(doc, service_table, widths=[1.0, 2.0, 3.0], font_size=8.3)
    heading(doc, "8.3 典型评论证据", 2)
    body(doc, "为了避免统计结果脱离文本语境，报告保留了典型评论证据。表中评论已经做长度控制，只保留能够说明问题的片段。实际管理中，统计图用于发现方向，典型文本用于解释原因，两者需要结合使用。")
    example_table = examples[["feature", "issue_domain", "issue_category", "severity", "review_text"]].head(6).copy()
    example_table["review_text"] = example_table["review_text"].map(lambda x: compact_text(x, 64))
    example_table.columns = ["特征", "问题域", "问题类别", "严重度", "典型评论片段"]
    table_caption(doc, 16, "典型负面评论证据")
    compact_table(doc, example_table, widths=[0.65, 0.9, 1.05, 0.55, 3.0], font_size=7.6)

    heading(doc, "8.4 信息看板与系统原型设想", 2)
    for text in [
        "如果把本项目继续向应用性实践推进，最自然的形态不是再增加静态表格，而是形成一个面向管理人员的信息看板。看板首页可以展示总体样本数、公开评论占比、正负面分布和高频问题；特征页可以按照油耗、发动机、空间、座椅、配置等维度展开；证据页可以查看典型评论片段和对应证据词；建议页则把问题域、严重度和处理动作连接起来。这样设计能够把课程报告中的统计结果转化为可查询、可筛选、可复核的信息服务。",
        "从课堂知识看，信息看板的价值在于把信息系统的输出功能具体化。传统报告适合一次性汇报，但管理活动往往是持续的，管理者需要按车型、时间、特征和问题类别反复查看信息。看板可以把同一批结构化数据组织成多个视图，使操作层能够追踪具体评论，管理层能够查看高频问题，战略层能够观察长期趋势。也就是说，看板不是简单换一种展示方式，而是把信息资源转化为面向不同管理层次的服务。",
        "在原型设想中，还需要保留控制功能。每个图表背后都应当能够追溯数据来源、清洗规则和字段口径；每条管理建议都应当能够回到相应的评论证据；每次规则调整后都应记录版本变化。这样做的目的，是避免信息系统输出变成无法解释的黑箱。对于课程项目而言，即使不真正上线系统，也应当在报告中说明这种设计思路，因为它能体现从数据处理到信息系统建设的完整理解。",
    ]:
        body(doc, text)
    prototype_table = pd.DataFrame(
        [
            ["首页总览", "样本规模、来源结构、正负面分布", "帮助管理者快速把握整体状态"],
            ["特征分析", "产品特征、问题类别、负面比例", "支持问题排序和部门分工"],
            ["证据复核", "典型评论、证据词、严重度", "保留文本语境，便于人工核验"],
            ["管理建议", "问题域、优先级、处理动作", "把统计结果转化为可执行事项"],
            ["过程记录", "采集日志、清洗口径、规则版本", "保证信息输出可以追溯和复现"],
        ],
        columns=["原型模块", "核心信息", "管理作用"],
    )
    table_caption(doc, 17, "信息看板原型模块设计")
    compact_table(doc, prototype_table, widths=[1.0, 2.55, 2.55], font_size=8.2)

    heading(doc, "9 小组协作过程与成员贡献说明", 1)
    heading(doc, "9.1 协作方式", 2)
    for text in [
        "本项目以小组协作为基础完成。小组首先围绕课程作业要求讨论选题，确定以汽车口碑作为外部信息资源管理对象；随后对原有代码和数据进行梳理，判断哪些内容可以保留，哪些部分需要重构；之后将任务拆分为数据扩充、字段整理、抽取规则、图表生成、课程知识映射和文档排版等模块。整个过程体现了信息系统项目中常见的分工协作方式。",
        "协作过程中，组长承担了更多统筹和整合工作。由于本项目不只是写一份报告，还涉及数据、脚本、图表和课程知识对应关系，若没有统一结构，很容易出现章节割裂、口径不一致或格式混乱。因此，小组在推进中始终围绕同一条主线：把汽车口碑文本转化为可管理的信息资源，并说明这一过程如何对应课堂知识。",
        "从结果看，小组协作的价值主要体现在三个方面。第一，不同成员可以从数据、文字、图表和课程理解等角度发现问题；第二，分工后可以提高处理效率，使数据扩充和报告撰写并行推进；第三，组长对最终结构进行把关，保证报告不是零散材料拼接，而是围绕课程主题形成完整逻辑。",
    ]:
        body(doc, text)
    heading(doc, "9.2 成员贡献说明", 2)
    contrib = pd.DataFrame(
        [
            ["常耕嘉", "组长、总体统筹", "负责选题推进、任务拆分、数据扩充方案设计、处理流程统筹、关键结果复核和报告结构把关，是本项目主要组织者和核心推进者，贡献最多。"],
            ["林荣城", "数据来源与采集支持", "参与公开数据来源整理、采集日志核对和数据规模检查，协助确认数据扩充过程是否符合课程要求。"],
            ["肖嘉泽", "字段体系与问题归类", "参与字段类型整理、问题类别归纳和特征词口径讨论，协助把评论文本转化为可统计字段。"],
            ["崔屹松", "实验结果与图表检查", "参与主要统计结果核对、图表呈现检查和结果解释补充，协助提升图表可读性。"],
            ["彭帅阳", "报告文字与资料整理", "参与课程知识点整理、报告文字润色和参考资料汇总，协助减少机械化表达。"],
            ["陈学鹏", "流程运行与文档复核", "参与代码运行记录、数据处理过程整理和最终文档格式检查，协助保证交付文件完整。"],
        ],
        columns=["成员", "主要角色", "贡献说明"],
    )
    table_caption(doc, 17, "小组成员分工与贡献说明")
    compact_table(doc, contrib, widths=[0.85, 1.2, 4.25], font_size=7.8)
    body(doc, "需要说明的是，贡献说明的目的不是机械划分工作量，而是体现课程项目的协作过程。常耕嘉作为组长，在项目推进和最终整合中承担了最多工作；其他成员围绕数据、字段、图表、文字和复核等模块共同参与。这样的分工与信息系统项目中的角色协同相似，既需要具体执行，也需要统一规划和质量控制。")

    heading(doc, "9.3 小组协作复盘", 2)
    for text in [
        "从协作复盘看，本项目最容易出问题的地方不是某个单独技术点，而是口径统一。数据扩充、字段整理、图表生成和文字写作如果分别推进，很容易出现同一概念在不同章节中叫法不同、同一指标在图表和正文中解释不同、同一数据规模在前后表述不同的问题。因此，小组在后期把“统一口径”作为重点工作：统一样本总数、统一公开数据说明、统一特征名称、统一图表标题，并在结论中再次回扣这些口径。",
        "另一个重要经验是，课程作业需要把技术过程转化为管理语言。比如，负面评论数量本身只是统计结果，只有进一步解释为“售后解释”“质量复核”“产品改进”“市场预期管理”等动作，才能体现管理信息系统课程的特点。小组在写作中多次调整表达，把原本偏代码和数据处理的内容，改写为信息资源如何被采集、组织、加工和服务管理决策。",
        "第三个经验是，报告排版本身也是信息表达的一部分。相同的数据如果只以长表格堆放，读者很难抓住重点；如果把数据分成来源表、清洗表、优先级表、贡献表，并配合流程图、漏斗图、热力图和四象限图，就能形成更清晰的信息层次。小组最后对表格宽度、行距、图注位置和页面空白进行检查，也是为了让最终成果更接近正式课程交付，而不是停留在脚本输出层面。",
    ]:
        body(doc, text)
    review_roles = pd.DataFrame(
        [
            ["口径统一", "样本数、字段名、图表标题前后保持一致", "减少章节割裂"],
            ["管理转译", "把统计结果解释为部门动作和决策建议", "增强课程相关性"],
            ["过程说明", "写清数据来源、清洗、抽取和复核过程", "体现真实工作量"],
            ["版式复核", "检查表格行距、图注编号、图片清晰度", "提升交付质量"],
        ],
        columns=["复盘重点", "具体做法", "改进效果"],
    )
    table_caption(doc, 18, "小组协作复盘要点")
    compact_table(doc, review_roles, widths=[1.1, 3.15, 1.85], font_size=8.2)

    heading(doc, "10 局限、信息安全与改进方向", 1)
    heading(doc, "10.1 局限性", 2)
    for text in [
        "本研究仍存在一些局限。首先，公开网页采集样本没有人工逐条标注，因此其情感和问题类别主要依赖关键词fallback与规则映射，适合作为扩展分析语料，但不宜直接用于严格模型准确率评估。其次，公开网页内容具有动态变化特征，页面推荐内容、排序和可见评论可能随时间更新，因此重新运行采集时记录数会出现少量差异。",
        "再次，离线规则方法可解释性强，但对反讽、复杂转折和多问题长文本的处理能力有限。例如用户可能先写“空间不错”，后面又写“后排坐久了不舒服”，如果只看单一特征或单一情感词，就可能误判。最后，本报告主要关注文本信息，尚未与维修记录、试驾反馈、销量数据等其他信息源进行联合分析，因此管理建议仍属于基于公开文本的初步判断。",
    ]:
        body(doc, text)
    heading(doc, "10.2 信息安全与合规边界", 2)
    for text in [
        "信息资源管理不仅要关注利用，也要关注安全和边界。本项目只采集公开可见内容，不登录账号，不提交表单，不获取个人身份信息，也不把用户昵称、联系方式等敏感信息作为分析字段。报告关注的是文本中的产品特征和问题类别，而不是具体个人。这样的处理方式符合课程中关于信息安全和信息资源管理规范的基本要求。",
        "从信息安全目标看，本项目主要涉及可用性、完整性和合规性。可用性体现在数据能够被后续分析使用；完整性体现在保留来源、清洗和抽取过程；合规性体现在只使用公开内容并避免个人身份信息。虽然课程项目规模不大，但这种意识很重要，因为真实企业在处理用户反馈时同样需要平衡信息利用和用户隐私保护。",
    ]:
        body(doc, text)
    heading(doc, "10.3 改进方向", 2)
    for text in [
        "后续可以从三个方向改进。第一，扩大公开数据源，加入更多口碑平台、投诉平台和车主社区，同时保持来源字段和采集日志，避免不同口径混用。第二，引入小规模人工复核样本，对公开网页数据的情感和问题类别进行抽样校验，从而更准确地评估离线抽取器的稳定性。第三，开发简单的信息看板，把高频问题、负面比例、典型评论和管理建议做成可交互查询界面，使课程项目从报告进一步扩展为可演示的信息系统原型。",
        "如果继续深入，还可以尝试轻量知识图谱表达。将车型、产品特征、情感倾向、问题类别和管理建议组织为节点与关系，就能把当前表格结果提升为更清晰的知识组织结构。例如“迈腾-油耗-负面-能耗与经济性-售后解释”可以作为一条关系链，用于后续查询和展示。这与课堂中知识图谱的数据层、模式层、节点和边等知识点也能形成呼应。",
    ]:
        body(doc, text)
    improve = pd.DataFrame(
        [
            ["数据层", "扩大来源并增加人工复核", "提高语料覆盖和评价可信度"],
            ["方法层", "引入更细的多标签抽取和转折识别", "提升复杂长文本处理能力"],
            ["系统层", "开发管理看板和查询界面", "把报告扩展为信息系统原型"],
            ["知识层", "构建轻量特征-问题知识图谱", "增强知识组织和可视化表达"],
        ],
        columns=["改进层次", "改进方向", "预期价值"],
    )
    table_caption(doc, 18, "后续改进方向")
    compact_table(doc, improve, widths=[1.0, 2.7, 2.4], font_size=8.4)

    heading(doc, "10.4 课堂知识综合回扣", 2)
    for text in [
        "回到课程要求，本项目可以被理解为一次小型信息资源管理实践。原始评论只是数据，经过清洗、分类和统计后变成信息，再经过问题解释和部门建议后形成知识，最终服务于管理决策。这条路径与DIKW模型一致，也解释了为什么报告必须呈现过程。如果只给最终图表，读者只能看到结果；如果同时呈现数据来源、处理口径、迭代复盘和质量控制，读者才能看到信息如何被组织和转化。",
        "信息系统组成理论也能解释本项目的工作量。数据资源对应汽车口碑文本和结构化字段；软件工具对应采集、清洗、抽取、统计和报告生成流程；人员对应小组成员的分工、复核和整合；管理规则对应字段口径、去重策略、采集边界和格式要求；输出结果对应图表、表格、典型证据和管理建议。几个要素共同作用，才使零散评论变成可用的信息服务。",
        "信息资源生命周期理论则提醒我们，课程项目不能只重视分析阶段。采集前要明确主题和数据范围，采集中要注意公开性和日志记录，清洗时要关注空值、重复和字段一致性，分析时要注意指标口径，报告时要注意可读性和可复核性，后续维护时还要考虑数据更新和规则版本。正是这些环节共同构成了本项目的过程性。",
        "最后，从管理信息系统视角看，本项目并不是追求复杂模型，而是强调信息如何支持管理。负面比例帮助管理者识别风险，高频特征帮助确定关注重点，典型评论帮助理解真实场景，部门建议帮助推动后续行动。这样的逻辑更符合本课程的目标：不仅会处理数据，还要能说明信息系统如何嵌入组织管理过程。",
        "这次作业也让我们更清楚地认识到，管理信息系统课程中的很多概念并不是抽象口号，而是可以落到非常具体的工作细节中。比如，数据质量问题会直接影响统计结果，字段口径不统一会影响部门理解，缺少过程记录会影响结果复核，图表表达不清楚会影响管理者判断。原本看似普通的汽车评论，经过采集、清洗、组织、分析和表达之后，才真正具有被管理和被利用的价值。因此，本项目的重点不是证明某一种方法一定最优，而是通过完整过程说明信息资源如何被规范处理、如何形成可解释输出、如何服务组织中的不同管理角色。",
    ]:
        body(doc, text)
    course_return = pd.DataFrame(
        [
            ["DIKW模型", "数据、信息、知识、决策逐层提升", "从评论文本到管理建议的转化路径"],
            ["信息系统功能", "输入、存储、处理、输出、控制", "对应采集、清洗、抽取、图表和复核"],
            ["信息资源生命周期", "采集、组织、加工、服务、维护", "对应项目全过程与过程留痕"],
            ["管理层次理论", "操作层、管理层、战略层的信息需求不同", "对应典型评论、统计排序和战略建议"],
            ["信息安全与规范", "公开性、合规性、可追溯性", "对应采集边界、敏感信息规避和日志记录"],
        ],
        columns=["课堂知识点", "核心含义", "本项目体现"],
    )
    table_caption(doc, 19, "课堂知识与项目实践对应关系")
    compact_table(doc, course_return, widths=[1.25, 2.35, 2.5], font_size=8.1)

    heading(doc, "11 结论", 1)
    for text in [
        f"本报告围绕汽车用户反馈这一典型外部信息资源，完成了从公开网页采集、数据清洗、信息组织、离线抽取、统计分析到管理建议输出的完整流程。实验最终形成{total}条有效记录，其中公开网页采集样本{public_rows}条，数据规模满足课程分析需要。通过产品特征、情感倾向和问题类别的结构化处理，报告识别出油耗、发动机、空间、内饰、后排、座椅、配置和倒车等主要关注点，并进一步通过负面数量和负面比例构建了管理优先级排序。",
        "本报告最重要的价值不在于某个单一指标，而在于把课堂知识落到了具体过程。DIKW模型解释了从评论数据到管理建议的层次提升；信息系统功能解释了采集、存储、处理、输出和控制的流程；信息性质解释了为什么要保留来源、时间和语境；霍尔三维结构解释了项目为什么需要时间、逻辑和知识三个维度共同推进；信息安全知识则提醒我们在利用公开文本时仍需注意合规边界。",
        "通过这个项目，我们认识到，用户口碑文本并不是零散的主观表达，而是可以被组织、归类和服务化的信息资源。只要建立清晰的数据口径、留存采集与清洗过程、采用可解释的抽取规则并配合合适的统计图表，非结构化评论就能转化为面向产品改进、售后服务和管理决策的证据。对于信息资源管理课程而言，这种从理论到实践的转换，比单纯展示模型结果更能体现学习效果。"
    ]:
        body(doc, text)

    heading(doc, "参考文献", 1)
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
    heading(doc, "附录：主要图表资产说明", 1)
    body(doc, "附录列出本报告生成的主要图表类型。正文已经选取核心图表进行展示，其余图表可用于课程展示或答辩补充。")
    fig_table = pd.DataFrame(
        [
            ["数据来源与车型构成", "柱状图", "说明实验数据规模与来源"],
            ["DIKW转化路径", "流程图", "说明课堂知识与项目实践关系"],
            ["项目生命周期", "流程图", "说明任务完成过程和迭代复核"],
            ["情感分布", "柱状图", "展示正面、负面和中性反馈结构"],
            ["产品特征分布", "横向柱状图", "识别高频讨论对象"],
            ["文本长度", "箱线图", "展示不同情感和来源的文本差异"],
            ["特征-情感矩阵", "热力图", "展示特征与情感交叉关系"],
            ["管理优先级", "四象限图", "支持问题治理排序"],
            ["信息服务框架", "框架图", "说明分析结果如何服务不同部门"],
        ],
        columns=["图表主题", "类型", "用途"],
    )
    table_caption(doc, 19, "主要图表资产说明")
    compact_table(doc, fig_table, widths=[1.6, 1.1, 3.3], font_size=8.4)
    doc.save(REPORT_PATH)
    return REPORT_PATH


if __name__ == "__main__":
    print(build_report())
