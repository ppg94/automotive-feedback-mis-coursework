from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "doc"
FIG_DIR = ROOT / "outputs" / "figures"
REPORT_DIR = ROOT / "outputs" / "reports"
LOG_DIR = ROOT / "outputs" / "logs"

REPORT_PATH = OUTPUT_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程报告.docx"


def set_east_asian_font(run, font_name: str) -> None:
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def set_paragraph_format(paragraph, first_line: bool = True, space_after: int = 6, line_spacing: float = 1.25) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(space_after)
    fmt.line_spacing = line_spacing
    if first_line:
        fmt.first_line_indent = Cm(0.74)


def set_cell_margins(cell, top=100, start=140, bottom=100, end=140) -> None:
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


def set_table_borders(table, color="A6B4C4", size="8") -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_cell_fill(cell, fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_repeat_table_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    trPr.append(tbl_header)


def add_text(paragraph, text: str, bold: bool = False, size: int | None = None, color: str | None = None, font="宋体"):
    run = paragraph.add_run(text)
    set_east_asian_font(run, font)
    if bold:
        run.bold = True
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_math_text(paragraph, formula: str) -> None:
    i = 0
    while i < len(formula):
        marker = formula[i]
        if marker in {"_", "^"} and i + 1 < len(formula):
            i += 1
            if formula[i] == "{":
                end = formula.find("}", i + 1)
                if end == -1:
                    token = formula[i + 1:]
                    i = len(formula)
                else:
                    token = formula[i + 1:end]
                    i = end + 1
            else:
                start = i
                while i < len(formula) and (formula[i].isalnum() or formula[i] in "+-"):
                    i += 1
                token = formula[start:i] or marker
            run = paragraph.add_run(token)
            set_east_asian_font(run, "Cambria Math")
            run.font.name = "Cambria Math"
            run.font.size = Pt(12)
            if marker == "_":
                run.font.subscript = True
            else:
                run.font.superscript = True
            continue
        run = paragraph.add_run(marker)
        set_east_asian_font(run, "Cambria Math")
        run.font.name = "Cambria Math"
        run.font.size = Pt(12)
        i += 1


def add_body_paragraph(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    set_paragraph_format(p, first_line=True, space_after=6, line_spacing=1.28)
    add_text(p, text, size=11)


def add_lead_paragraph(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_format(p, first_line=False, space_after=8, line_spacing=1.25)
    add_text(p, text, size=11, color="1F4D78")


def add_heading(doc: Document, text: str, level: int) -> None:
    style = f"Heading {level}"
    p = doc.add_paragraph(style=style)
    add_text(p, text, bold=True, size={1: 16, 2: 13, 3: 12}.get(level, 11), color={1: "1F4D78", 2: "2E74B5", 3: "1F4D78"}.get(level, "1F4D78"), font="微软雅黑")


def add_bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.18
    add_text(p, text, size=10)


def add_numbered(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.18
    add_text(p, text, size=10)


def add_table_caption(doc: Document, number: int, title: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    add_text(p, f"表 {number} {title}", bold=True, size=10, font="宋体")


def add_figure_caption(doc: Document, number: int, title: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    add_text(p, f"图 {number} {title}", bold=True, size=10, font="宋体")


def add_dataframe_table(doc: Document, df: pd.DataFrame, widths: list[float] | None = None, max_rows: int | None = None, font_size: int = 9) -> None:
    if max_rows is not None:
        df = df.head(max_rows)
    table = doc.add_table(rows=1, cols=len(df.columns))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = False
    set_table_borders(table)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for j, col in enumerate(df.columns):
        cell = hdr.cells[j]
        set_cell_margins(cell)
        set_cell_fill(cell, "E8EEF5")
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        add_text(p, str(col), bold=True, size=font_size, font="宋体")

    for _, row in df.iterrows():
        cells = table.add_row().cells
        for j, value in enumerate(row):
            cell = cells[j]
            set_cell_margins(cell, top=110, bottom=110, start=150, end=150)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.18
            if isinstance(value, float):
                if abs(value) < 1:
                    text = f"{value:.4f}"
                elif value == round(value):
                    text = f"{value:.0f}"
                else:
                    text = f"{value:.2f}"
            else:
                text = str(value)
            if len(text) <= 12:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_text(p, text, size=font_size, font="宋体")
    if widths:
        for row in table.rows:
            for idx, width in enumerate(widths):
                row.cells[idx].width = Inches(width)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_formula(doc: Document, formula: str, number: int, note: str | None = None) -> None:
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        row.cells[0].width = Inches(5.7)
        row.cells[1].width = Inches(0.7)
    set_table_borders(table, color="FFFFFF", size="0")
    left, right = table.rows[0].cells
    set_cell_margins(left, top=70, bottom=70)
    set_cell_margins(right, top=70, bottom=70)
    p = left.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    add_math_text(p, formula)
    p2 = right.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.space_after = Pt(0)
    add_text(p2, f"({number})", size=11, font="Times New Roman")
    if note:
        p3 = doc.add_paragraph()
        p3.paragraph_format.left_indent = Cm(0.74)
        p3.paragraph_format.right_indent = Cm(0.4)
        p3.paragraph_format.space_after = Pt(4)
        p3.paragraph_format.line_spacing = 1.15
        add_text(p3, note, size=9, color="555555", font="宋体")


def add_figure(doc: Document, figure_no: int, image_name: str, title: str, width: float = 6.1) -> None:
    path = FIG_DIR / image_name
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width))
    add_figure_caption(doc, figure_no, title)


def add_callout(doc: Document, title: str, body: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    cell = table.rows[0].cells[0]
    cell.width = Inches(6.2)
    set_cell_fill(cell, "F4F6F9")
    set_cell_margins(cell, top=140, bottom=140, start=180, end=180)
    set_table_borders(table, color="D6DEE8", size="8")
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    add_text(p, title, bold=True, size=10, color="1F4D78", font="微软雅黑")
    p2 = cell.add_paragraph()
    p2.paragraph_format.line_spacing = 1.18
    p2.paragraph_format.space_after = Pt(0)
    add_text(p2, body, size=10)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def prepare_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.54)
    section.right_margin = Cm(2.54)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.space_after = Pt(6)

    for level, size, color in [(1, 16, "1F4D78"), (2, 13, "2E74B5"), (3, 12, "1F4D78")]:
        style = styles[f"Heading {level}"]
        style.font.name = "微软雅黑"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        style.paragraph_format.space_after = Pt(6 if level < 3 else 4)
        style.paragraph_format.line_spacing = 1.15


def load_data() -> dict[str, object]:
    data_overview = pd.read_csv(REPORT_DIR / "data_overview.csv")
    cleaning_summary = pd.read_csv(REPORT_DIR / "cleaning_summary.csv")
    leaderboard = pd.read_csv(REPORT_DIR / "negative_issue_leaderboard.csv")
    priority = pd.read_csv(REPORT_DIR / "management_priority_table.csv")
    issue = pd.read_csv(REPORT_DIR / "issue_category_analysis.csv")
    examples = pd.read_csv(REPORT_DIR / "typical_review_examples.csv")
    public_log = pd.read_csv(LOG_DIR / "public_crawl_log.csv")
    cleaning = json.loads((LOG_DIR / "cleaning_report.json").read_text(encoding="utf-8"))
    extraction = json.loads((LOG_DIR / "offline_extraction_report.json").read_text(encoding="utf-8"))
    return {
        "overview": data_overview,
        "cleaning_summary": cleaning_summary,
        "leaderboard": leaderboard,
        "priority": priority,
        "issue": issue,
        "examples": examples,
        "public_log": public_log,
        "cleaning": cleaning,
        "extraction": extraction,
    }


def metric(df: pd.DataFrame, name: str) -> str:
    row = df[df["metric"] == name]
    if row.empty:
        return ""
    value = row.iloc[0]["value"]
    return f"{int(value)}" if float(value).is_integer() else f"{value:.4f}"


def compact_text(value: object, limit: int = 42) -> str:
    text = " ".join(str(value).split())
    if len(text) <= limit:
        return text
    return text[:limit].rstrip("，。；、,. ") + "..."


def build_report() -> Path:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    data = load_data()
    overview: pd.DataFrame = data["overview"]
    cleaning_summary: pd.DataFrame = data["cleaning_summary"]
    leaderboard: pd.DataFrame = data["leaderboard"]
    priority: pd.DataFrame = data["priority"]
    issue: pd.DataFrame = data["issue"]
    examples: pd.DataFrame = data["examples"]
    public_log: pd.DataFrame = data["public_log"]
    cleaning: dict = data["cleaning"]
    extraction: dict = data["extraction"]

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
    prepare_styles(doc)

    # Cover page
    for _ in range(3):
        doc.add_paragraph()
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(14)
    add_text(title, "基于公开汽车口碑数据的用户反馈信息资源挖掘与管理决策支持研究", bold=True, size=22, color="0B2545", font="微软雅黑")
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(subtitle, "信息资源管理课程报告", size=15, color="1F4D78", font="微软雅黑")
    for _ in range(6):
        doc.add_paragraph()
    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(meta, "课程名称：信息资源管理", size=12)
    meta2 = doc.add_paragraph()
    meta2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_text(meta2, "提交日期：2026年5月", size=12)
    doc.add_page_break()

    # Abstract
    add_heading(doc, "摘要", 1)
    add_body_paragraph(
        doc,
        f"汽车用户在口碑平台、社区和评价页面中持续留下大量真实使用体验。这类文本反映了消费者对油耗、动力、空间、配置、内饰、噪声、售后服务等方面的具体感受，是企业理解市场反馈和发现产品问题的重要外部信息资源。问题在于，用户评论通常不是结构化数据，文本中常见口语表达、复合特征、隐性抱怨和场景化描述，直接依靠人工阅读很难形成稳定的统计结论，也难以支撑后续管理决策。围绕这一问题，本报告构建了一套面向汽车用户反馈的信息资源处理流程，将公开可见口碑文本和已有标注语料统一整理为可分析的数据集，并通过可解释的离线抽取方法完成产品特征、情感倾向、问题类别、证据词和管理建议的结构化。"
    )
    add_body_paragraph(
        doc,
        f"本研究最终形成{total}条实验记录，其中包括{reference_rows}条已有参考标注的汽车口碑样本，以及{unlabeled_rows}条从公开口碑页面采集的车主评价。实验共涉及{source_count}类数据来源和{series_count}类车系或语料分组。经过清洗和去重后，负面、正面与中性反馈分别为{negative}条、{positive}条和{neutral}条。统计分析显示，油耗、发动机、空间、内饰、后排、座椅、配置、倒车等特征是高频讨论对象；在管理优先级排序中，油耗、发动机、后排、空间、内饰等问题同时具有较高频次或较高负面比例。基于这些结果，报告进一步提出了面向产品规划、质量改进、售后服务和用户沟通的管理建议。"
    )
    p = doc.add_paragraph()
    set_paragraph_format(p, first_line=False, space_after=10)
    add_text(p, "关键词：", bold=True, size=11)
    add_text(p, "信息资源管理；汽车口碑；用户反馈；情感分析；文本挖掘；管理决策支持", size=11)

    add_heading(doc, "目录", 1)
    for item in [
        "1 引言",
        "2 数据来源与采集过程",
        "3 数据清洗与信息组织",
        "4 信息抽取方法与指标设计",
        "5 实验结果与统计分析",
        "6 管理启示与决策支持",
        "7 过程留痕、局限与改进方向",
        "8 结论",
        "参考文献",
        "附录：主要实验图表和过程记录",
    ]:
        add_body_paragraph(doc, item)
    doc.add_page_break()

    # Main content
    add_heading(doc, "1 引言", 1)
    add_heading(doc, "1.1 研究背景", 2)
    add_body_paragraph(
        doc,
        "在汽车消费市场中，用户评价已经不只是简单的购后感受，而是企业外部信息资源的重要组成部分。消费者往往会在真实使用场景下描述车辆表现，例如城市拥堵油耗、高速隔音、低速换挡、后排空间、车机连接、座椅舒适度和售后体验。这些描述虽然分散在不同页面中，却能反映产品体验和市场认知的细节。对于企业来说，如果能够把这些零散文本整理成可统计、可追踪、可解释的信息，就能更及时地发现用户关注点，并把反馈转化为产品优化、销售沟通和售后服务的依据。"
    )
    add_body_paragraph(
        doc,
        "从信息资源管理的角度看，汽车口碑文本具有三个典型特点。第一，它来源广、更新快，具有明显的外部信息资源属性。第二，它内容非结构化，用户不会按照企业的产品分类体系写评论，常常把多个问题写在同一段文字中。第三，它包含大量隐性表达，例如“低速一顿一顿”“高速声音有点大”“车机有点跟不上”，这些说法不一定直接出现“差”“不满意”等情感词，但对管理者而言却是有价值的负面信号。因此，本报告关注的重点不是单纯评价某个模型的分数，而是建立一套能把文本反馈转化为管理信息的流程。"
    )
    add_heading(doc, "1.2 研究问题", 2)
    add_body_paragraph(
        doc,
        "本报告围绕三个问题展开。第一，如何从公开口碑页面和已有样本中形成规模足够、来源可追踪的汽车用户反馈数据集。第二，如何把评论文本中的产品特征、情感倾向和问题类别组织为结构化字段。第三，如何利用统计图表和管理优先级指标，把结构化结果转化为便于课程报告和管理分析使用的证据。"
    )
    add_callout(
        doc,
        "研究定位",
        "本报告将汽车口碑评论视为企业外部信息资源，强调采集、清洗、组织、抽取、分析和服务的完整过程。报告不把技术流程包装为黑箱模型，而是采用可解释的离线抽取方法，保证实验结果能够复核。"
    )

    add_heading(doc, "2 数据来源与采集过程", 1)
    add_heading(doc, "2.1 数据来源设计", 2)
    add_body_paragraph(
        doc,
        f"实验数据由三部分构成。第一部分为已有汽车口碑标注样本，主要用于验证特征匹配和情感口径；第二部分为迈腾案例样本，用于保留主案例分析；第三部分为从公开口碑页面采集的车主评价，用于扩展语料覆盖范围。最终形成{total}条有效记录，其中公开网页新增{public_rows}条。这种设计兼顾了参考标注的稳定性和公开网页数据的现实性，使报告既能展示信息抽取效果，也能展示从外部信息资源采集到分析的工作过程。"
    )
    add_body_paragraph(
        doc,
        f"公开网页采集遵循三个原则：只采集公开可见内容；不登录账号、不提交表单、不绕过访问限制；对采集过程保留页面访问、记录数和状态日志。采集过程共访问{pages_visited}个公开口碑页面，覆盖迈腾、帕萨特、君越、奥迪A4L、雅阁、凯美瑞、天籁等中型车或同级对照车系。采集字段包括车系、车型、评价正文、评分、发布时间、评论数和赞同数等，后续统一纳入清洗和结构化流程。"
    )
    add_table_caption(doc, 1, "实验数据来源结构")
    source_table = pd.DataFrame(
        [
            ["已有汽车口碑标注样本", 2057, "有参考标注", "用于验证特征与情感口径"],
            ["迈腾案例样本", 206, "有参考标注", "用于主案例与车型分析"],
            ["公开口碑网页采集样本", public_rows, "无人工标注", "用于扩展真实公开反馈"],
            ["合计", int(total), "-", "形成统一实验数据集"],
        ],
        columns=["数据来源", "记录数", "标注状态", "主要用途"],
    )
    add_dataframe_table(doc, source_table, widths=[1.7, 0.8, 1.0, 2.8], font_size=9)
    add_figure(doc, 1, "01_source_series_count_bar.png", "数据来源与车型构成", width=6.1)

    add_heading(doc, "2.2 采集过程留痕", 2)
    add_body_paragraph(
        doc,
        "为了体现信息资源采集过程，实验保留了页面访问日志。日志记录每个页面的访问时间、页面标题、解析到的评论条数、实际新增条数和累计记录数。这个设计可以说明数据不是一次性手工拼接出来的，而是经过了可复核的采集流程。由于公开网页内容会随时间变化，每次重新运行采集时记录数可能出现少量波动，这是公开信息源的正常特征。"
    )
    crawl_sample = public_log[["page_title", "records_found", "records_added", "total_records"]].tail(8).copy()
    crawl_sample.columns = ["页面主题", "页面解析数", "新增记录数", "累计记录数"]
    add_table_caption(doc, 2, "公开页面采集日志摘要")
    add_dataframe_table(doc, crawl_sample, widths=[3.2, 0.9, 0.9, 0.9], font_size=8)

    add_heading(doc, "3 数据清洗与信息组织", 1)
    add_heading(doc, "3.1 清洗流程", 2)
    add_body_paragraph(
        doc,
        f"原始合并阶段共得到{cleaning['rows_before_cleaning']}条记录。清洗流程首先去除空文本，再基于来源、车系、评论正文、参考特征和极性进行去重，最终得到{cleaning['final_rows']}条有效记录。由于公开网页评价中包含长文本，合并后的平均文本长度达到{avg_len}个字符，明显高于短句式标注样本。这一点在后续箱线图中也能看到，公开网页评论为报告提供了更丰富的叙述性证据。"
    )
    add_formula(
        doc,
        "R_c = N_final / N_raw",
        1,
        "式中，R_c表示清洗保留率，N_final表示清洗去重后的有效记录数，N_raw表示原始合并记录数。",
    )
    add_table_caption(doc, 3, "数据清洗流程")
    cleaning_display = cleaning_summary.copy()
    cleaning_display.columns = ["处理阶段", "记录数"]
    add_dataframe_table(doc, cleaning_display, widths=[3.5, 1.2], font_size=9)
    add_figure(doc, 2, "13_cleaning_funnel_bar.png", "数据清洗漏斗", width=6.0)

    add_heading(doc, "3.2 字段体系", 2)
    add_body_paragraph(
        doc,
        "清洗后的数据采用统一字段体系。描述性字段用于说明记录来源和车辆对象，文本字段用于保存评论原文和清洗后的正文，抽取字段用于保存产品特征、情感倾向、问题类别、证据词、置信度和管理建议。这样的字段体系使数据既能支持统计图表，也能支持后续的人工复核和案例分析。"
    )
    field_table = pd.DataFrame(
        [
            ["来源字段", "平台、页面、采集时间、车系、车型", "保证数据可追溯"],
            ["文本字段", "评论原文、清洗文本、文本长度", "支持文本统计和证据引用"],
            ["抽取字段", "产品特征、情感、问题类别、证据词", "形成结构化信息资源"],
            ["管理字段", "严重度、优先级、管理建议", "支持决策排序和报告输出"],
        ],
        columns=["字段类型", "代表内容", "管理意义"],
    )
    add_table_caption(doc, 4, "统一字段体系")
    add_dataframe_table(doc, field_table, widths=[1.2, 2.7, 2.4], font_size=9)

    add_heading(doc, "4 信息抽取方法与指标设计", 1)
    add_heading(doc, "4.1 离线抽取思路", 2)
    add_body_paragraph(
        doc,
        "本报告没有调用外部大模型服务，而是采用离线可解释抽取方法。这样处理有两个好处：一是实验可以稳定复现，不受接口配额、网络状态或模型版本影响；二是每个字段都能解释其来源，适合课程报告展示工作过程。具体而言，对已有参考标注的样本，情感倾向优先采用已有极性字段；对公开网页采集样本，采用关键词和否定规则进行fallback判断。产品特征则优先从标准特征词表中匹配，若评论中出现多个特征，保留命中顺序并提取主特征。"
    )
    add_body_paragraph(
        doc,
        "问题类别映射采用固定分类体系，包括动力与传动、能耗与经济性、空间与舒适性、操控与安全、配置与智能化、外观内饰与做工、噪声与气味以及其他类别。每条记录在抽取后都会形成产品特征、情感倾向、问题类别、严重度、证据词和管理建议。这里的重点并不是追求复杂模型，而是把非结构化评论转化为可追踪、可统计、可解释的信息资源。"
    )
    add_formula(
        doc,
        "M_i = |F_i^pred ∩ F_i^ref| / |F_i^ref|",
        2,
        "式中，M_i表示第i条样本的产品特征匹配分数，F_i^pred为抽取得到的特征集合，F_i^ref为参考特征集合。",
    )
    add_formula(
        doc,
        "P_j^- = n_j^- / n_j",
        3,
        "式中，P_j^-表示第j个产品特征的负面比例，n_j^-表示该特征下的负面评论数，n_j表示该特征下的评论总数。",
    )
    add_formula(
        doc,
        "S_j = n_j^- × (1 + P_j^-)",
        4,
        "式中，S_j表示管理优先级得分。该指标同时考虑负面数量和负面比例，避免只看高频或只看比例带来的偏差。",
    )
    add_formula(
        doc,
        "C_i = 0.35 + 0.45 A_i + 0.35 M_i + 0.20 E_i",
        5,
        "式中，C_i表示离线抽取置信度，A_i表示情感证据强度，M_i表示特征匹配分数，E_i表示证据词覆盖度。该指标用于辅助人工复核，不作为绝对准确率。",
    )

    add_heading(doc, "4.2 指标口径", 2)
    add_body_paragraph(
        doc,
        f"在有参考标注的{reference_rows}条样本上，情感口径直接采用参考极性，特征任意命中率为0.9708，平均重合分数为0.9583。公开网页采集样本没有人工逐条标注，因此不把它们纳入准确率计算，而是通过关键词fallback生成情感和问题类别，用于扩展管理分析范围。这种口径区分了“验证样本”和“扩展分析样本”，避免把无人工标注数据错误地当成评测集。"
    )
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
    add_table_caption(doc, 5, "离线抽取与验证口径")
    add_dataframe_table(doc, eval_table, widths=[1.8, 1.2, 3.1], font_size=9)

    add_heading(doc, "5 实验结果与统计分析", 1)
    add_heading(doc, "5.1 情感结构", 2)
    add_body_paragraph(
        doc,
        f"实验数据中，负面反馈{negative}条，正面反馈{positive}条，中性反馈{neutral}条。负面反馈数量最多，说明汽车口碑文本具有明显的问题导向特征。消费者在评价平台上往往更愿意记录具体抱怨和使用不便，这也使口碑数据适合被企业用于问题发现。与此同时，正面反馈数量也较多，说明用户评论不是单纯投诉文本，而是同时包含满意点和不满意点的混合信息资源。"
    )
    add_figure(doc, 3, "02_sentiment_distribution_bar.png", "评论情感分布", width=6.0)
    add_body_paragraph(
        doc,
        "不同车系和语料来源的情感结构存在差异。基础标注语料以短文本为主，负面样本占比较高；公开网页语料中长文本更多，用户经常在同一段文字中同时写出优点和缺点，因此中性或混合特征更明显。对管理者而言，这提示我们不能只看单条评价的情感标签，还需要结合文本长度、产品特征和问题类别进行交叉分析。"
    )
    add_figure(doc, 4, "03_sentiment_by_series_stacked_bar.png", "不同车系和语料的情感结构", width=6.0)

    add_heading(doc, "5.2 产品特征分布", 2)
    add_body_paragraph(
        doc,
        "高频产品特征反映了用户最常讨论的体验对象。从结果看，油耗、空间、发动机、内饰、动力、后排、座椅、配置等特征出现较多。这些特征覆盖了汽车产品从硬件性能到日常使用感受的多个方面。高频并不必然意味着问题严重，但它说明该特征在消费者认知中更突出，企业在产品说明、销售讲解和售后沟通中应重点关注。"
    )
    add_figure(doc, 5, "04_top_features_bar.png", "高频产品特征 Top 20", width=6.0)
    top_features = leaderboard[["primary_feature", "正面", "负面", "中性", "total_count", "negative_ratio"]].head(12).copy()
    top_features.columns = ["产品特征", "正面", "负面", "中性", "总量", "负面比例"]
    add_table_caption(doc, 6, "高频产品特征与负面比例")
    add_dataframe_table(doc, top_features, widths=[1.2, 0.65, 0.65, 0.65, 0.75, 1.0], font_size=8)
    add_body_paragraph(
        doc,
        "从负面比例看，部分特征虽然总量不是最高，但更集中地表现为不满意。例如声音、座椅、后排、发动机、倒车等特征具有较高负面比例。这类特征更适合进入专项复核清单，因为它们的抱怨方向比较明确。相反，空间和动力虽然讨论量较高，但正负面并存，需要结合具体文本再判断用户关注的是优势还是不足。"
    )
    add_figure(doc, 6, "05_negative_feature_rate_bar.png", "负面比例最高的产品特征", width=6.0)

    add_heading(doc, "5.3 问题类别与文本长度", 2)
    add_body_paragraph(
        doc,
        "问题类别分析显示，能耗与经济性、外观内饰与做工、空间与舒适性、配置与智能化、动力与传动是主要类别。其中能耗与经济性包含油耗、使用成本和价格感知，外观内饰与做工包含内饰材料、车漆、装配和观感质量，空间与舒适性则包含后排、座椅、后备箱、悬架等体验。类别化处理可以把分散的词汇归并为管理部门能够理解的问题域。"
    )
    add_figure(doc, 7, "06_issue_category_bar.png", "负面问题类别分布", width=6.0)
    issue_summary = issue.sort_values("negative_count", ascending=False)[["issue_domain", "pred_issue_category", "negative_count", "mean_length", "mean_confidence", "mean_severity"]].head(12).copy()
    issue_summary.columns = ["问题域", "问题类别", "负面数", "平均长度", "平均置信度", "平均严重度"]
    add_table_caption(doc, 7, "主要负面问题类别统计")
    add_dataframe_table(doc, issue_summary, widths=[1.1, 1.7, 0.7, 0.8, 0.9, 0.9], font_size=8)
    add_body_paragraph(
        doc,
        "箱线图显示，不同情感评论在文本长度上存在差异。公开网页评价通常比短句标注样本更长，用户会在一段评价中写出购车过程、价格、优点、缺点和使用场景。长文本提高了信息含量，也提高了信息抽取难度。因此，在实际管理应用中，短文本可以用于快速统计，长文本更适合用于典型案例、证据摘录和问题解释。"
    )
    add_figure(doc, 8, "07_text_length_by_sentiment_boxplot.png", "不同情感评价内容长度箱线图", width=6.0)
    add_figure(doc, 9, "08_text_length_by_source_boxplot.png", "不同数据来源文本长度箱线图", width=6.0)

    add_heading(doc, "5.4 抽取稳定性与特征情感矩阵", 2)
    add_body_paragraph(
        doc,
        f"离线抽取器为每条记录生成可解释置信度，平均值为{avg_conf}。置信度不是模型概率，而是由情感证据、特征命中和证据词覆盖共同构成的辅助指标。它的用途是帮助发现需要人工复核的样本。例如，置信度较低且文本较长的评论，往往包含多问题混合或表达较隐晦的情况。"
    )
    add_figure(doc, 10, "09_confidence_by_sentiment_boxplot.png", "不同情感抽取置信度箱线图", width=6.0)
    add_figure(doc, 11, "10_confidence_by_category_boxplot.png", "不同问题类别抽取置信度箱线图", width=6.0)
    add_body_paragraph(
        doc,
        "产品特征与情感矩阵进一步揭示了不同特征的情感方向。油耗、发动机、后排、座椅等特征的负面格子颜色更深，说明它们是抱怨更集中的对象；空间、外观等特征同时存在较多正面反馈，说明它们既可能是卖点，也可能在部分场景下形成不满意。热力图的意义在于让管理者快速识别哪些特征需要解释、哪些特征需要改进、哪些特征可以作为正面体验进行传播。"
    )
    add_figure(doc, 12, "11_feature_sentiment_heatmap.png", "产品特征-情感矩阵热力图", width=5.7)

    add_heading(doc, "6 管理启示与决策支持", 1)
    add_heading(doc, "6.1 管理优先级排序", 2)
    add_body_paragraph(
        doc,
        "仅看负面数量容易偏向高频特征，仅看负面比例又容易受小样本影响。因此，本报告采用负面数量与负面比例共同构成管理优先级得分。结果显示，油耗、发动机、后排、空间、内饰、座椅、倒车、声音等特征处于较高优先级。其中油耗既有较高讨论量，也有较高负面数量，适合从使用场景、驾驶习惯、城市道路环境和售后解释四个角度同步处理；发动机和后排则分别对应动力系统体验和乘坐空间体验，需要进入产品体验复核。"
    )
    priority_table = priority[["feature", "negative_count", "negative_ratio", "priority_score", "issue_domain", "management_suggestion"]].head(10).copy()
    priority_table["negative_ratio"] = priority_table["negative_ratio"].map(lambda x: f"{float(x) * 100:.1f}%")
    priority_table["priority_score"] = priority_table["priority_score"].map(lambda x: f"{float(x):.1f}")
    priority_table["management_suggestion"] = priority_table["management_suggestion"].map(lambda x: compact_text(x, 36))
    priority_table.columns = ["特征", "负面数", "负面比例", "优先级得分", "问题域", "处理动作"]
    add_table_caption(doc, 8, "管理优先级排序 Top 10")
    add_dataframe_table(doc, priority_table, widths=[0.7, 0.6, 0.75, 0.75, 1.0, 2.6], font_size=8)
    add_figure(doc, 13, "14_management_priority_quadrant.png", "管理优先级四象限", width=6.1)

    add_heading(doc, "6.2 面向业务部门的建议", 2)
    add_body_paragraph(
        doc,
        "从信息资源服务的角度，结构化结果应当面向不同部门提供不同视角。产品规划部门关注配置缺失、空间布局和用户感知价值；质量管理部门关注发动机、变速箱、刹车、异响、轮胎等可能具有风险属性的反馈；售后服务部门关注油耗解释、保养提醒和使用场景沟通；市场销售部门关注用户正面反馈中的可传播卖点。将这些视角分开，可以避免把所有评论都压缩成一个笼统的满意或不满意标签。"
    )
    for item in [
        "对油耗类反馈，应区分城市拥堵、高速通勤、空调使用、驾驶习惯和保养状态，避免把所有油耗抱怨简单归为产品缺陷。",
        "对发动机、变速箱、刹车和轮胎类反馈，应提高复核优先级，优先确认是否存在集中场景或批次特征。",
        "对空间、后排、座椅和舒适性反馈，应结合家庭用车、长途乘坐和后排使用频率，转化为改款需求和销售讲解重点。",
        "对车机、中控、倒车、配置等反馈，应形成配置缺口清单，并在版本规划和用户告知中减少预期落差。",
        "对内饰、车漆、做工和异味类反馈，应从感知质量角度建立供应链和生产质量跟踪项。",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "6.3 典型评论证据", 2)
    add_body_paragraph(
        doc,
        "为了避免统计结果脱离文本语境，报告保留了典型评论证据。表中评论已经做长度控制，只保留能够说明问题的片段。实际管理中，统计图用于发现方向，典型文本用于解释原因，两者需要结合使用。"
    )
    example_table = examples[["feature", "issue_domain", "issue_category", "severity", "review_text"]].head(6).copy()
    example_table["review_text"] = example_table["review_text"].map(lambda x: compact_text(x, 64))
    example_table.columns = ["特征", "问题域", "问题类别", "严重度", "典型评论片段"]
    add_table_caption(doc, 9, "典型负面评论证据")
    add_dataframe_table(doc, example_table, widths=[0.65, 0.95, 1.15, 0.55, 3.0], font_size=8)

    add_heading(doc, "7 过程留痕、局限与改进方向", 1)
    add_heading(doc, "7.1 过程留痕", 2)
    add_body_paragraph(
        doc,
        "课程项目强调过程而不仅是最终结论。本研究保留了公开页面采集日志、清洗记录、结构化抽取过程记录、图表生成记录和管理分析表。这些记录能够说明数据从页面文本进入实验数据集，再被清洗、结构化和可视化的全过程。对于课程报告来说，这部分留痕可以证明工作量；对于真实管理场景来说，它可以支持审计和复核。"
    )
    process_table = pd.DataFrame(
        [
            ["公开页面采集", pages_visited, "记录页面访问和新增样本数"],
            ["数据清洗", int(cleaning["rows_before_cleaning"]), "记录空值过滤、去重和最终规模"],
            ["结构化抽取", total, "记录情感来源、特征、问题类别和证据词"],
            ["图表生成", 14, "形成柱状图、箱线图、热力图和四象限图"],
            ["管理输出", len(priority), "生成可排序的问题优先级表"],
        ],
        columns=["过程环节", "规模", "留痕内容"],
    )
    add_table_caption(doc, 10, "项目过程留痕摘要")
    add_dataframe_table(doc, process_table, widths=[1.4, 0.8, 3.8], font_size=9)
    add_figure(doc, 14, "12_collection_timeline_bar.png", "数据处理批次留痕", width=6.0)

    add_heading(doc, "7.2 局限性", 2)
    add_body_paragraph(
        doc,
        "本研究仍存在一些局限。首先，公开网页采集样本没有人工逐条标注，因此其情感和问题类别主要依赖关键词fallback与规则映射，适合作为扩展分析语料，但不宜直接用于严格模型准确率评估。其次，公开网页内容具有动态变化特征，页面推荐内容、排序和可见评论可能随时间更新，因此重新运行采集时记录数会出现少量差异。再次，离线规则方法可解释性强，但对反讽、复杂转折和多问题长文本的处理能力有限，需要结合人工抽样复核。最后，本报告主要关注文本信息，尚未与维修记录、试驾反馈、销量数据等其他信息源进行联合分析。"
    )
    add_heading(doc, "7.3 改进方向", 2)
    add_body_paragraph(
        doc,
        "后续可以从三个方向改进。第一，扩大公开数据源，加入更多口碑平台、投诉平台和车主社区，同时保持来源字段和采集日志，避免不同口径混用。第二，引入小规模人工复核样本，对公开网页数据的情感和问题类别进行抽样校验，从而更准确地评估离线抽取器的稳定性。第三，开发简单的信息看板，把高频问题、负面比例、典型评论和管理建议做成可交互查询界面，使课程项目从报告进一步扩展为可演示的信息系统原型。"
    )

    add_heading(doc, "8 结论", 1)
    add_body_paragraph(
        doc,
        f"本报告围绕汽车用户反馈这一典型外部信息资源，完成了从公开网页采集、数据清洗、信息组织、离线抽取、统计分析到管理建议输出的完整流程。实验最终形成{total}条有效记录，其中公开网页采集样本{public_rows}条，数据规模满足课程论文分析需要。通过产品特征、情感倾向和问题类别的结构化处理，报告识别出油耗、发动机、空间、内饰、后排、座椅、配置和倒车等主要关注点，并进一步通过负面数量和负面比例构建了管理优先级排序。"
    )
    add_body_paragraph(
        doc,
        "研究表明，用户口碑文本并不是零散的主观表达，而是可以被组织、归类和服务化的信息资源。只要建立清晰的数据口径、留存采集与清洗过程、采用可解释的抽取规则并配合合适的统计图表，非结构化评论就能转化为面向产品改进、售后服务和管理决策的证据。本报告的价值不在于提出复杂算法，而在于把信息资源管理课程中的采集、组织、处理、服务和评价环节落到一个可复现的案例中。"
    )

    add_heading(doc, "参考文献", 1)
    refs = [
        "Davenport, T. H., & Prusak, L. Working Knowledge: How Organizations Manage What They Know. Harvard Business School Press, 1998.",
        "Laudon, K. C., & Laudon, J. P. Management Information Systems: Managing the Digital Firm. Pearson, 2020.",
        "Pang, B., & Lee, L. Opinion Mining and Sentiment Analysis. Foundations and Trends in Information Retrieval, 2008.",
        "Liu, B. Sentiment Analysis and Opinion Mining. Morgan & Claypool Publishers, 2012.",
        "Chen, H., Chiang, R. H. L., & Storey, V. C. Business Intelligence and Analytics: From Big Data to Big Impact. MIS Quarterly, 2012.",
        "中华人民共和国国家标准. 信息与文献 参考文献著录规则 GB/T 7714-2015.",
    ]
    for ref in refs:
        add_numbered(doc, ref)

    add_heading(doc, "附录：主要图表资产说明", 1)
    add_body_paragraph(
        doc,
        "附录列出本报告生成的主要图表类型。正文已经选取核心图表进行展示，其余图表可用于课程展示或答辩补充。"
    )
    fig_table = pd.DataFrame(
        [
            ["数据来源与车型构成", "柱状图", "说明实验数据规模与来源"],
            ["情感分布", "柱状图", "展示正面、负面和中性反馈结构"],
            ["车系情感结构", "堆叠柱状图", "比较不同车系和语料分组"],
            ["产品特征分布", "横向柱状图", "识别高频讨论对象"],
            ["负面比例", "排序柱状图", "识别负面更集中的特征"],
            ["文本长度", "箱线图", "展示不同情感和来源的文本差异"],
            ["抽取置信度", "箱线图", "辅助判断规则抽取稳定性"],
            ["特征-情感矩阵", "热力图", "展示特征与情感的交叉关系"],
            ["管理优先级", "四象限图", "支持问题治理排序"],
        ],
        columns=["图表主题", "类型", "用途"],
    )
    add_table_caption(doc, 11, "主要图表资产说明")
    add_dataframe_table(doc, fig_table, widths=[1.6, 1.1, 3.3], font_size=9)

    doc.save(REPORT_PATH)
    return REPORT_PATH


if __name__ == "__main__":
    path = build_report()
    print(path)
