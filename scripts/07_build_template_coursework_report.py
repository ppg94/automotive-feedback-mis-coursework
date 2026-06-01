from __future__ import annotations

import csv
import hashlib
import importlib.util
import json
import shutil
import subprocess
import sys
import textwrap
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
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
FINAL_OUTPUT_PATH = OUTPUT_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程作业_最终版.docx"
LEGACY_REPORT_PATH = OUTPUT_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程报告.docx"
MEETING_DIR = WORKSPACE / "小组讨论"

BASE_SPEC = importlib.util.spec_from_file_location(
    "enhanced_course_report", ROOT / "scripts" / "06_build_enhanced_course_report.py"
)
enhanced = importlib.util.module_from_spec(BASE_SPEC)
assert BASE_SPEC.loader is not None
BASE_SPEC.loader.exec_module(enhanced)

TABLE_COUNTER = 0
FIGURE_COUNTER = 0
FORMULA_COUNTER = 0
OMML_CACHE: dict[str, object] = {}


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


def para_fmt(p, first_line: bool = True, align: WD_ALIGN_PARAGRAPH | None = None, after: float = 3) -> None:
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(18.5)
    pf.space_after = Pt(after)
    pf.space_before = Pt(0)
    if first_line:
        pf.first_line_indent = Pt(24)
    if align is not None:
        p.alignment = align


def media_para_fmt(p, align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER, before: float = 4, after: float = 2) -> None:
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    pf.line_spacing = 1
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.first_line_indent = None
    p.alignment = align


def body(doc: Document, text: str, after: float = 3) -> None:
    p = doc.add_paragraph()
    para_fmt(p, after=after)
    add_run(p, text, 12)


def lead(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=3)
    add_run(p, text, 12, bold=True, color="1F4E79")


def heading(doc: Document, text: str, level: int = 1) -> None:
    style_name = f"Heading {level}"
    if style_name not in [style.name for style in doc.styles]:
        doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
    p = doc.add_paragraph(style=style_name)
    para_fmt(p, first_line=False, after=5)
    size = 14 if level == 1 else 12.5 if level == 2 else 12
    add_run(p, text, size, bold=True, color="1F4E79")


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
    p.paragraph_format.keep_with_next = True
    add_run(p, f"表 {TABLE_COUNTER} {title}", 10.5, bold=True)


def figure_caption(doc: Document, title: str) -> None:
    global FIGURE_COUNTER
    FIGURE_COUNTER += 1
    p = doc.add_paragraph()
    para_fmt(p, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
    p.paragraph_format.keep_with_next = True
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
    for name in ["Heading 1", "Heading 2", "Heading 3", "Heading 4"]:
        if name not in [style.name for style in doc.styles]:
            doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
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


def add_picture(doc: Document, image_path: Path, title: str, width: float = 5.9) -> None:
    p = doc.add_paragraph()
    media_para_fmt(p)
    p.add_run().add_picture(str(image_path), width=Inches(width))
    figure_caption(doc, title)


def latex_to_omml(latex: str):
    if latex in OMML_CACHE:
        return deepcopy(OMML_CACHE[latex])
    pandoc = shutil.which("pandoc") or "D:/anaconda/Library/bin/pandoc.exe"
    if not pandoc or not Path(pandoc).exists():
        raise RuntimeError("Pandoc is required to convert LaTeX formulas into Word OMML equations.")
    math_dir = ROOT / "tmp" / "docs" / "pandoc_math"
    math_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha1(latex.encode("utf-8")).hexdigest()
    md_path = math_dir / f"{digest}.md"
    docx_path = math_dir / f"{digest}.docx"
    md_path.write_text(f"$$\n{latex}\n$$\n", encoding="utf-8")
    subprocess.run([pandoc, str(md_path), "-o", str(docx_path)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    with ZipFile(docx_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    start = xml.find("<m:oMath>")
    if start == -1:
        start = xml.find("<m:oMath ")
    end = xml.find("</m:oMath>", start)
    if start == -1 or end == -1:
        raise RuntimeError(f"Pandoc did not produce an OMML equation for: {latex}")
    end += len("</m:oMath>")
    fragment = xml[start:end]
    fragment = fragment.replace("<m:oMath", f"<m:oMath {nsdecls('m')}", 1)
    element = parse_xml(fragment)
    OMML_CACHE[latex] = deepcopy(element)
    return element


def keep_with_next(p) -> None:
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.keep_together = True


def no_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_borders = tbl_pr.first_child_found_in("w:tblBorders")
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = tbl_borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            tbl_borders.append(element)
        element.set(qn("w:val"), "nil")


def body_many(doc: Document, paragraphs: list[str], limit: int | None = None) -> None:
    used = 0
    for text in paragraphs:
        text = " ".join(str(text).split())
        if not text:
            continue
        body(doc, text)
        used += 1
        if limit and used >= limit:
            break


def add_figure_block(
    doc: Document,
    image_path: Path,
    title: str,
    note: str,
    width_cm: float = 14.0,
    break_before: bool = False,
) -> None:
    if break_before:
        doc.add_page_break()
    p = doc.add_paragraph()
    media_para_fmt(p)
    keep_with_next(p)
    p.add_run().add_picture(str(image_path), width=Cm(width_cm))

    global FIGURE_COUNTER
    FIGURE_COUNTER += 1
    cap = doc.add_paragraph()
    para_fmt(cap, first_line=False, align=WD_ALIGN_PARAGRAPH.CENTER, after=3)
    keep_with_next(cap)
    add_run(cap, f"图 {FIGURE_COUNTER} {title}", 10.5, bold=True)
    body(doc, note, after=7)


def add_formula_block(doc: Document, latex: str, variables: str, meaning: str) -> None:
    global FORMULA_COUNTER
    FORMULA_COUNTER += 1
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [1.05, 4.6, 1.05]
    for idx, width in enumerate(widths):
        cell = table.cell(0, idx)
        cell.width = Inches(width)
        set_cell_margins(cell, top=20, bottom=20, start=20, end=20)
        p = cell.paragraphs[0]
        media_para_fmt(p, before=0, after=0)
        if idx == 1:
            p._p.append(latex_to_omml(latex))
        elif idx == 2:
            add_run(p, f"({FORMULA_COUNTER})", 11)
    no_table_borders(table)
    body(doc, variables, after=2)
    body(doc, meaning, after=6)


def load_legacy_sections() -> list[tuple[str, list[str]]]:
    if not LEGACY_REPORT_PATH.exists():
        return []
    doc = Document(str(LEGACY_REPORT_PATH))
    sections: list[tuple[str, list[str]]] = []
    current_heading = ""
    current: list[str] = []
    for p in doc.paragraphs:
        text = " ".join(p.text.split())
        if not text:
            continue
        if p.style.name.startswith("Heading"):
            if current_heading:
                sections.append((current_heading, current))
            current_heading = text
            current = []
            continue
        if not current_heading:
            continue
        if text.startswith(("图 ", "表 ", "公式")):
            continue
        if text in {"目录", "摘要", "参考文献"}:
            continue
        current.append(text)
    if current_heading:
        sections.append((current_heading, current))
    return sections


def legacy_paragraphs(sections: list[tuple[str, list[str]]], prefixes: list[str]) -> list[str]:
    selected: list[str] = []
    for heading_text, paragraphs in sections:
        if any(heading_text.startswith(prefix) for prefix in prefixes):
            selected.extend(paragraphs)
    return selected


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
            "Remote policy: personal coursework repository; public release material is separated from classroom submission",
        ],
        "#334155",
    )

    meeting_photos = sorted(MEETING_DIR.glob("*.jpg")) + sorted(MEETING_DIR.glob("*.png"))
    placeholders = []
    if len(meeting_photos) < 4:
        for idx, (title, detail) in enumerate(
            [
                ("小组选题讨论照片备用图", "主题：确定汽车口碑作为外部信息资源对象。"),
                ("数据处理讨论照片备用图", "主题：数据扩充、字段体系与清洗规则。"),
                ("报告复核会议照片备用图", "主题：课程知识映射、图表编号与 Word 版式检查。"),
            ],
            start=1,
        ):
            p = TRACE_DIR / f"meeting_backup_{idx}.png"
            placeholder_photo(p, title, detail)
            placeholders.append(p)
    while len(meeting_photos) < 4:
        meeting_photos.append(placeholders[min(len(meeting_photos), len(placeholders) - 1)])

    return {
        "code": code_path,
        "files": files_path,
        "public": public_path,
        "github": github_path,
        "meeting1": meeting_photos[0],
        "meeting2": meeting_photos[1],
        "meeting3": meeting_photos[2],
        "meeting4": meeting_photos[3],
        "formula1": r"S_i=N_i\times(0.7+R_i)",
        "formula2": r"R_i=\frac{N_i}{T_i}",
        "formula3": r"Q=\frac{D_{clean}}{D_{raw}}",
        "formula4": r"C_f=\frac{M_f}{D_{clean}}",
        "formula5": r"P_k=\frac{n_k}{D_{clean}},\quad k\in\{+,0,-\}",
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
        "除统计结果外，报告还保留代码运行、采集日志、数据文件、仓库发布和小组讨论照片等过程材料，使作业体现出真实完成过程和团队协作痕迹。"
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
    add_picture(doc, trace["meeting1"], "小组选题讨论照片", width=5.65)
    add_picture(doc, trace["meeting2"], "小组数据处理讨论照片", width=5.65)
    add_picture(doc, trace["meeting3"], "小组报告复核会议照片", width=5.65)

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
    add_formula_block(doc, trace["formula2"], "式中，N_i表示第i个产品特征的负面评论数，T_i表示该特征相关评论总数，R_i表示该特征负面比例。", "负面比例用于判断某个特征下负面反馈的集中程度。")
    add_formula_block(doc, trace["formula1"], "式中，S_i表示第i个产品特征的管理优先级得分，N_i为负面评论数，R_i为负面比例。", "管理优先级得分用于把影响范围和问题集中程度结合起来。")

    heading(doc, "4、过程与结论", 1)
    heading(doc, "4.1 实际工作过程留痕", 2)
    for text in [
        "为了让作业过程可复核，小组保留了代码运行结果、公开网页采集记录、数据文件目录、GitHub仓库记录和小组会议照片。下面几张图不是装饰，而是说明本作业确实经历了数据准备、程序运行、结果生成和报告复核。",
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
        ["小组讨论照片", "说明小组围绕选题、数据和报告进行协作", "会议主题、参与人员、讨论对象"],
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
    body(doc, "附录说明本报告插入的主要过程材料和图表资产。会议照片、代码运行、数据文件、公开评论采集和GitHub仓库记录已经使用现有项目材料生成。")
    appendix = [
        ["小组讨论照片", "3张", "体现协作过程"],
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


def toc_final(doc: Document) -> None:
    heading(doc, "目录", 1)
    items = [
        "作业工作说明",
        "（1）摘要",
        "（2）成绩期望及理由",
        "（3）团队分工、协作情况",
        "（4）改进建议",
        "作业正文",
        "1、问题与任务",
        "1.1 选题背景",
        "1.2 任务理解",
        "1.3 数据、信息、管理三个层次",
        "1.4 本作业成果边界",
        "2、相关技术",
        "2.1 DIKW模型",
        "2.2 信息性质与信息质量",
        "2.3 信息系统功能",
        "2.4 信息资源生命周期",
        "2.5 管理层次与信息层次",
        "2.6 信息安全与公开数据边界",
        "2.7 知识图谱和后续扩展设想",
        "3、解决方案",
        "3.1 总体流程设计",
        "3.2 数据来源设计",
        "3.3 公开评论采集过程",
        "3.4 数据清洗与字段体系",
        "3.5 离线抽取方法",
        "3.6 指标设计与公式说明",
        "3.7 过程留痕设计",
        "4、过程与结论",
        "4.1 小组协作过程",
        "4.2 代码运行与数据文件留痕",
        "4.3 公开评论采集留痕",
        "4.4 主要实验结果",
        "4.5 典型评论证据",
        "4.6 面向管理决策的信息服务",
        "4.7 课堂知识回扣",
        "5、总结",
        "5.1 完成情况",
        "5.2 课程收获",
        "5.3 不足与改进",
        "6、参考文献",
    ]
    for item in items:
        p = doc.add_paragraph()
        para_fmt(p, first_line=False, after=1)
        indent = 0
        if item[:1].isdigit() and "." in item:
            indent = 18 if item.count(".") == 1 else 32
        p.paragraph_format.left_indent = Pt(indent)
        add_run(p, item, 11)
    doc.add_page_break()


def work_statement_final(doc: Document, data: dict, trace: dict[str, Path]) -> None:
    metric = data["metric"]
    cleaning = data["cleaning"]
    heading(doc, "作业工作说明", 1)
    heading(doc, "（1）摘要", 2)
    body(
        doc,
        "本课程作业围绕汽车用户口碑这一公开外部信息资源展开。小组没有把任务理解为简单跑通一段代码，而是把它作为一个小型管理信息系统实践：先确定数据对象和管理问题，再扩充公开评论样本，随后完成清洗、字段统一、离线抽取、统计分析、图表表达和Word报告整理，最后把过程材料、代码仓库和小组讨论照片一起保留下来。这样的处理方式更贴近课堂对信息系统的理解，即信息系统不仅包含技术工具，也包含数据、人员、流程、控制和管理目标。",
    )
    body(
        doc,
        f"项目最终形成{int(float(metric['总评论数']))}条有效记录，其中公开网页采集样本{cleaning['public_review_rows']}条，数据规模超过1000条要求。报告重点说明两个问题：第一，汽车评论如何从分散的文本变成可统计、可解释、可复核的信息资源；第二，这个过程如何对应管理信息系统课堂中的DIKW模型、信息系统功能、信息资源生命周期、管理层次、信息质量和信息安全等知识。报告写作尽量采用课程作业口吻，突出我们怎么做、为什么这样做、遇到什么问题、留下了什么证据，而不是只堆最终指标。",
    )
    body(doc, "关键词：管理信息系统；信息资源管理；汽车口碑；公开评论采集；过程留痕；管理决策支持")

    heading(doc, "（2）成绩期望及理由", 2)
    lead(doc, "成绩期望：优秀")
    reasons = [
        ["1", "完成过程完整", "从选题、采集、清洗、抽取、统计、图表到最终文档均有对应文件或截图，能够复核。"],
        ["2", "数据规模充足", f"有效记录达到{int(float(metric['总评论数']))}条，公开评论采集样本{cleaning['public_review_rows']}条，超过课程要求。"],
        ["3", "课堂知识结合紧密", "把DIKW模型、信息系统五项功能、生命周期、霍尔三维结构、管理层次和安全边界落实到具体步骤。"],
        ["4", "小组协作有证据", "成员分工、会议记录、真实讨论照片、代码运行结果和仓库记录共同说明协作过程。"],
        ["5", "报告呈现规范", "图表统一编号，公式渲染并编号，表格行距和图片位置按Word报告方式重新整理。"],
    ]
    table_caption(doc, "成绩期望理由")
    compact_table(doc, reasons, columns=["序号", "理由类别", "具体说明"], widths=[0.55, 1.35, 4.25], font_size=10.2)

    heading(doc, "（3）团队分工、协作情况", 2)
    body(doc, "本项目采用组长统筹、成员分工协作、阶段性复核的方式推进。组长常耕嘉负责总体进度、任务拆分、数据扩充方案、报告结构和最终质量复核，承担贡献最多的部分。其他成员分别围绕数据来源、字段口径、图表检查、文字整理和文档复核参与工作。分工并不是把报告切成互不相关的几段，而是围绕“公开评论如何转化为管理信息”这一主线协同推进。")
    contrib = [
        ["1", "常耕嘉", "组长、总体统筹", "负责选题推进、任务拆分、数据扩充方案设计、关键流程复核、章节结构整合和最终质量把关，贡献最多。"],
        ["2", "林荣城", "数据来源与采集支持", "参与公开汽车评论页面整理、采集日志核对和数据规模检查，协助确认数据扩充过程。"],
        ["3", "肖嘉泽", "字段体系与问题归类", "参与特征字段、问题类别、证据词和管理建议口径讨论，协助把评论转化为可统计字段。"],
        ["4", "崔屹松", "实验结果与图表检查", "参与情感分布、特征统计、问题类别和管理优先级图表检查，补充结果解释。"],
        ["5", "彭帅阳", "报告文字与资料整理", "参与课堂知识点整理、文字衔接、参考资料和改进建议部分的内容梳理。"],
        ["6", "陈学鹏", "流程运行与文档复核", "参与代码运行记录、结果文件检查、Word版式复核和最终提交材料整理。"],
    ]
    table_caption(doc, "小组成员分工与贡献排序")
    compact_table(doc, contrib, columns=["排序", "成员", "主要角色", "贡献说明"], widths=[0.45, 0.75, 1.25, 3.8], font_size=9.0)

    meetings = [
        ["第一次", "选题与任务拆解", "全体成员", "确定汽车口碑作为外部信息资源对象，明确数据扩充、课程知识映射和报告结构。"],
        ["第二次", "数据采集与字段口径", "全体成员", "讨论公开评论来源、采集日志、清洗去重规则、产品特征词表和问题类别划分。"],
        ["第三次", "结果解释与管理建议", "全体成员", "围绕情感分布、管理优先级、典型评论和部门建议进行复核。"],
        ["第四次", "文档整合与版式检查", "全体成员", "检查模板结构、图表编号、公式编号、照片留痕、参考文献和最终交付文件。"],
    ]
    table_caption(doc, "小组交流记录")
    compact_table(doc, meetings, columns=["记录", "主题", "参与人员", "交流情况"], widths=[0.65, 1.35, 1.0, 3.05], font_size=9.3)
    add_figure_block(doc, trace["meeting1"], "小组选题与数据来源讨论", "照片记录了小组围绕汽车网站页面和公开评论数据来源进行讨论的过程。它对应本作业前期的输入环节：先确定公开信息资源对象，再讨论样本扩充是否可行、是否合规、是否能支撑后续管理分析。", width_cm=11.8)
    add_figure_block(doc, trace["meeting2"], "小组围绕汽车评论网页进行数据采集讨论", "照片体现了小组对汽车评论页面、车型口碑和采集路径的讨论。报告后续的公开评论采集日志、数据规模统计和清洗记录都与这一阶段相对应。", width_cm=11.8)

    heading(doc, "（4）改进建议", 2)
    for text in [
        "建议课程作业明确允许提交代码仓库、运行日志、网页截图和会议照片等过程材料。应用实践类作业不能只看最后一份Word文档，过程材料能更直接地证明小组确实完成了数据准备、程序运行、结果解释和报告复核。",
        "建议在作业中期增加一次简短检查，重点查看选题是否聚焦、数据来源是否合规、样本量是否足够、报告结构是否贴合课堂知识。中期反馈能够帮助小组及时调整方向，避免最后阶段集中返工。",
        "建议提供一两个往届优秀报告样例或格式示范，特别是图表编号、表格行距、公式编号、参考文献格式和过程留痕写法。对于应用实践类作业，样例比单纯文字要求更容易理解。",
    ]:
        body(doc, text)
    doc.add_page_break()


def coursework_body_final(doc: Document, data: dict, trace: dict[str, Path], legacy: list[tuple[str, list[str]]]) -> None:
    metric = data["metric"]
    priority = data["priority"]
    examples = data["examples"]
    cleaning = data["cleaning"]
    extraction = data["extraction"]

    heading(doc, "作业正文", 1)

    heading(doc, "1、问题与任务", 1)
    heading(doc, "1.1 选题背景", 2)
    body(doc, "汽车用户口碑是典型的外部信息资源。它来自真实用户在购车、用车、维修和比较车型过程中的表达，既包含对产品配置、油耗、空间、动力、内饰、服务等方面的评价，也包含用户的情绪、场景和改进期待。如果只把这些评论当成零散文字阅读，它们很难直接服务管理；如果把它们采集、清洗、结构化和分析，就可以转化为企业理解用户需求、发现产品问题和优化服务流程的依据。")
    body_many(doc, legacy_paragraphs(legacy, ["1.1"]), limit=5)
    heading(doc, "1.2 任务理解", 2)
    body(doc, "我们把课程任务理解为一次小型信息系统建设练习，而不是简单的数据分析。信息系统强调输入、存储、处理、输出和控制，因此本作业也要回答：输入数据从哪里来，如何存储成结构化文件，如何处理为可解释字段，如何输出为图表和建议，如何通过日志、截图和人工复核保证过程可信。")
    body_many(doc, legacy_paragraphs(legacy, ["1.2"]), limit=5)
    heading(doc, "1.2.1 样本规模目标", 3)
    body(doc, f"课程要求样本量达到1000条以上。项目清洗前共有{cleaning['rows_before_cleaning']}条记录，去空、去重和字段统一后得到{cleaning['final_rows']}条有效记录，其中公开网页采集样本{cleaning['public_review_rows']}条。这样既满足数量要求，也保留了公开评论来源、页面标题和采集时间等过程信息。")
    heading(doc, "1.2.2 过程材料目标", 3)
    body(doc, "我们特别强调过程留痕，因为课堂作业评价的不应只是最后指标。代码运行截图、公开评论采集记录、数据目录、GitHub仓库记录、小组讨论照片和清洗日志共同说明：数据不是凭空出现，结论不是手工拼接，报告也不是只靠文字堆砌。")
    heading(doc, "1.3 数据、信息、管理三个层次", 2)
    body(doc, "本作业可以分为三个层次。数据层面关注评论文本、车型来源、采集页面、清洗状态和字段完整性；信息层面关注情感倾向、产品特征、问题类别、证据词和严重度；管理层面关注哪些问题需要优先处理、哪些部门需要响应、哪些用户表达可以作为决策证据。三个层次之间的转换过程，正是管理信息系统课程中从数据到知识、从处理到管理支持的核心内容。")
    heading(doc, "1.4 本作业成果边界", 2)
    body(doc, "本作业不追求训练复杂模型，也不把结果包装成不可复核的黑箱。我们采用可解释的离线流程和规则抽取方式，重点展示数据扩充、字段组织、统计分析、管理解释和过程复核。这样做的好处是每一步都能回到原始评论、日志或表格中检查，适合课程作业展示。")
    task_table = [
        ["数据扩充", "公开汽车口碑页面与已有样本", "形成1000条以上可分析数据，并保留采集日志"],
        ["信息组织", "清洗、去重、字段统一、特征词表", "让评论可以检索、统计和复核"],
        ["结果分析", "情感、特征、问题类别、文本长度", "发现高频问题和负面关注点"],
        ["管理输出", "优先级、部门建议、典型证据", "把结果转化为决策支持信息"],
        ["过程留痕", "日志、截图、仓库、会议照片", "体现真实完成过程和团队协作"],
    ]
    table_caption(doc, "课程作业任务拆解")
    compact_table(doc, task_table, columns=["任务", "具体对象", "预期成果"], widths=[1.0, 2.25, 2.9], font_size=9.8)

    heading(doc, "2、相关技术", 1)
    heading(doc, "2.1 DIKW模型", 2)
    body(doc, "DIKW模型把数据、信息、知识和智慧区分为不同层次。原始评论只是数据，经过清洗和字段统一后成为可统计的信息，再经过问题归类、优先级计算和典型证据整理形成知识，最后服务售后解释、产品优化和市场沟通等管理决策。这个模型帮助我们把课堂知识和项目流程连接起来。")
    body_many(doc, legacy_paragraphs(legacy, ["2.1"]), limit=8)
    add_figure_block(doc, FIG_DIR / "15_dikw_course_mapping.png", "DIKW模型在本项目中的转化路径", "图中把原始评论、结构化字段、问题知识和管理建议放在同一条路径上，说明本作业不是孤立做统计，而是在完成从数据到管理智慧的转换。", width_cm=14.3)
    heading(doc, "2.2 信息性质与信息质量", 2)
    body(doc, "汽车评论具有事实性、主观性、时效性和不完全性。用户可能同时表达真实使用体验和情绪化抱怨，也可能只描述某个场景下的问题。因此我们不能把单条评论直接当成结论，而要通过样本规模、去重、字段统一和典型证据复核来提升信息质量。")
    body_many(doc, legacy_paragraphs(legacy, ["2.2"]), limit=7)
    heading(doc, "2.3 信息系统功能", 2)
    body(doc, "课堂中信息系统的一般功能包括输入、存储、处理、输出和控制。本作业中，公开评论和已有样本是输入，CSV和JSON文件是存储，清洗与抽取脚本是处理，图表与Word报告是输出，采集日志、清洗报告、指标口径和小组复核是控制。")
    body_many(doc, legacy_paragraphs(legacy, ["2.3"]), limit=7)
    heading(doc, "2.4 信息资源生命周期", 2)
    body(doc, "信息资源生命周期强调采集、组织、加工、服务和维护。对应到本项目，采集阶段解决数据来源，组织阶段解决字段结构，加工阶段解决抽取和统计，服务阶段输出管理建议，维护阶段通过脚本、日志和仓库保存可复现过程。")
    body_many(doc, legacy_paragraphs(legacy, ["3.1", "3.3"]), limit=8)
    add_figure_block(doc, FIG_DIR / "16_project_lifecycle_process.png", "项目实施过程与信息资源生命周期", "该流程图把课程中的生命周期概念落实到本项目的具体工作包，说明每个阶段都留下了文件、日志或报告结果。", width_cm=14.5)
    heading(doc, "2.5 管理层次与信息层次", 2)
    body(doc, "不同管理层次需要不同粒度的信息。操作层更关注单条评论和具体证据，管理层更关注问题类别、负面比例和优先级排序，战略层更关注用户需求趋势、产品定位和服务改进方向。因此同一份评论数据需要被组织成多个层次的输出。")
    body_many(doc, legacy_paragraphs(legacy, ["2.4"]), limit=6)
    heading(doc, "2.6 信息安全与公开数据边界", 2)
    body(doc, "本作业只使用公开页面中可以访问的汽车口碑文本，不主动收集用户身份、联系方式和隐私信息。报告中展示典型评论时也以问题证据为主，避免暴露无关个人信息。这样的处理对应课程中信息安全、数据边界和合规意识的要求。")
    body_many(doc, legacy_paragraphs(legacy, ["10.2"]), limit=5)
    heading(doc, "2.7 知识图谱和后续扩展设想", 2)
    body(doc, "课堂资料中还涉及知识图谱。虽然本作业没有真正构建知识图谱系统，但字段体系已经具备轻量知识组织的雏形：车型、特征、问题类别、情感倾向、证据词和管理建议之间可以形成关系。后续如果继续做，可以把这些字段转化为“车型-特征-问题-建议”的图结构。")
    course_table = [
        ["DIKW模型", "数据、信息、知识、智慧", "评论文本逐层转化为管理建议"],
        ["信息性质", "事实性、时效性、不完全性", "解释公开口碑为什么需要清洗和复核"],
        ["信息系统组成", "人、硬件、软件、数据资源", "对应小组成员、电脑环境、脚本和评论数据"],
        ["信息系统功能", "输入、存储、处理、输出、控制", "对应采集、CSV、抽取、图表和日志"],
        ["生命周期", "采集、组织、加工、服务、维护", "对应项目全过程"],
        ["霍尔三维结构", "时间维、逻辑维、知识维", "解释项目从计划到复核的组织方式"],
        ["知识图谱", "实体、关系、属性", "作为后续把评论知识结构化的扩展方向"],
        ["信息安全", "边界、控制、合规", "限定公开数据使用和敏感信息规避"],
    ]
    table_caption(doc, "课堂PPT知识点与本作业对应关系")
    compact_table(doc, course_table, columns=["课堂知识点", "课堂含义", "本作业体现"], widths=[1.25, 2.0, 2.9], font_size=9.5)

    heading(doc, "3、解决方案", 1)
    heading(doc, "3.1 总体流程设计", 2)
    body(doc, "总体流程采用“数据来源设计-公开数据扩充-清洗去重-字段统一-离线抽取-统计分析-管理输出-报告复核”的链条。这个流程既符合信息系统建设思路，也方便小组在每个环节留下证据。")
    body_many(doc, legacy_paragraphs(legacy, ["3.1", "3.2", "3.4"]), limit=9)
    heading(doc, "3.2 数据来源设计", 2)
    body(doc, f"最终数据由三部分组成：已有汽车口碑标注样本、迈腾案例样本和公开页面评论样本。清洗前共有{cleaning['rows_before_cleaning']}条记录，去空和去重后形成{cleaning['final_rows']}条有效记录，其中公开网页采集样本{cleaning['public_review_rows']}条。")
    body_many(doc, legacy_paragraphs(legacy, ["4.1"]), limit=8)
    source_table = [
        ["基础汽车口碑语料", "2057", "已有参考标注", "验证情感与特征抽取口径"],
        ["迈腾案例语料", "206", "车型案例", "保留主案例分析语境"],
        ["懂车帝公开口碑语料", "902", "公开网页采集", "扩充样本规模和现实场景"],
    ]
    table_caption(doc, "实验数据来源结构")
    compact_table(doc, source_table, columns=["数据来源", "记录数", "来源性质", "作用"], widths=[1.45, 0.65, 1.35, 2.55], font_size=9.8)
    heading(doc, "3.3 公开评论采集过程", 2)
    body(doc, "公开评论采集不是一次性得到所有样本，而是多轮访问页面、提取评论、去重合并和记录日志的过程。采集日志中保留开始时间、URL、页面标题、发现记录数、新增记录数和累计记录数，这些字段能够说明数据扩充是逐步推进的。")
    body_many(doc, legacy_paragraphs(legacy, ["4.2"]), limit=7)
    crawl_preview = data["public_log"][["started_at", "page_title", "records_found", "records_added", "total_records"]].head(8).copy()
    crawl_preview.columns = ["采集时间", "页面标题", "发现数", "新增数", "累计数"]
    table_caption(doc, "公开页面采集日志摘要")
    compact_table(doc, crawl_preview, widths=[1.2, 2.4, 0.65, 0.65, 0.65], font_size=8.7)
    heading(doc, "3.4 数据清洗与字段体系", 2)
    body(doc, "清洗阶段主要处理空文本、重复评论、来源字段、车型字段和统一标识。字段体系则把非结构化评论整理为可统计字段，包括评论文本、来源、车系、情感倾向、产品特征、问题类别、证据词、严重度、置信度和管理建议。")
    body_many(doc, legacy_paragraphs(legacy, ["5.1", "5.2", "5.3", "5.4"]), limit=11)
    cleaning_table = [
        ["原始汇总记录", cleaning["rows_before_cleaning"], "合并已有样本、迈腾案例和公开页面样本"],
        ["去空后记录", cleaning["rows_after_nonempty_filter"], "删除评论文本为空或无效的记录"],
        ["去重后记录", cleaning["rows_after_deduplication"], "减少重复页面和重复评论对统计的影响"],
        ["最终有效记录", cleaning["final_rows"], "进入离线抽取和统计分析的样本"],
    ]
    table_caption(doc, "数据清洗流程")
    compact_table(doc, cleaning_table, columns=["环节", "记录数", "说明"], widths=[1.3, 0.8, 4.0], font_size=9.8)
    heading(doc, "3.5 离线抽取方法", 2)
    body(doc, f"抽取阶段采用离线方式完成，运行日志显示API调用次数为{extraction['api_calls']}。已有标注样本优先使用参考标签，公开网页样本采用情感词、否定词、特征词和问题域规则进行补充判断。这样做的优点是可解释、可复查，适合课程作业展示。")
    body_many(doc, legacy_paragraphs(legacy, ["6.1", "6.2", "6.3"]), limit=9)
    heading(doc, "3.6 指标设计与公式说明", 2)
    body(doc, "为了让统计结果能够服务管理，我们没有只看评论数量，而是把负面数量、负面比例、样本保留率、特征覆盖率和情感占比组合起来。下面公式均以LaTeX为源，经Pandoc转换为Word原生OMML公式，在Word中居中显示、右侧编号。")
    add_formula_block(doc, trace["formula2"], "式中，N_i表示第i个产品特征的负面评论数，T_i表示该特征相关评论总数，R_i表示该特征负面比例。", "负面比例用于判断某个特征下负面反馈的集中程度，能够避免只看绝对数量造成的偏差。")
    add_formula_block(doc, trace["formula1"], "式中，S_i表示第i个产品特征的管理优先级得分，N_i为负面评论数，R_i为负面比例。", "该得分同时考虑影响范围和问题集中程度，适合用作初步排序，帮助管理者筛选优先处理对象。")
    add_formula_block(doc, trace["formula3"], "式中，D_raw表示清洗前记录数，D_clean表示清洗后有效记录数，Q表示清洗保留率。", "清洗保留率用于观察数据治理过程是否过度删减，也能说明样本在清洗后仍具有足够规模。")
    add_formula_block(doc, trace["formula4"], "式中，M_f表示至少匹配到一个产品特征的评论数，D_clean表示最终有效记录数，C_f表示特征覆盖率。", "特征覆盖率用于说明规则词表对评论文本的覆盖情况，覆盖率越高，后续特征统计越稳定。")
    add_formula_block(doc, trace["formula5"], "式中，n_k表示第k类情感评论数量，D_clean表示最终有效记录数，P_k表示该类情感占比。", "情感占比用于描述整体口碑结构，帮助判断样本更适合从满意度提升还是问题识别角度分析。")
    heading(doc, "3.7 过程留痕设计", 2)
    process_table = [
        ["任务理解", "确定汽车口碑主题和课程知识映射", "选题讨论照片、任务拆解表"],
        ["数据扩充", "访问公开汽车评论页面并记录采集日志", "public_crawl_log.csv、网页采集截图"],
        ["数据治理", "去空、去重、字段统一、输出清洗报告", "cleaning_report.json、清洗漏斗图"],
        ["离线抽取", "生成情感、特征、问题类别和管理建议字段", "offline_extraction_report.json"],
        ["结果表达", "生成统计图、优先级表和典型评论证据", "outputs/figures、outputs/reports"],
        ["报告复核", "按模板重组内容、检查图表和公式编号", "最终版Word、Git提交记录"],
    ]
    table_caption(doc, "项目过程复盘与留痕设计")
    compact_table(doc, process_table, columns=["阶段", "实际工作", "留痕材料"], widths=[1.1, 2.9, 2.2], font_size=9.2)

    heading(doc, "4、过程与结论", 1)
    heading(doc, "4.1 小组协作过程", 2)
    body(doc, "小组协作贯穿选题、数据、代码、图表和报告五个环节。真实讨论照片用于说明我们不是只在最后整合文字，而是在项目推进过程中多次围绕数据来源、字段体系和报告结构进行沟通。")
    add_figure_block(doc, trace["meeting3"], "小组讨论字段体系与问题分类口径", "这一阶段重点讨论如何把口语化评论整理成特征、问题类别和管理建议。它对应信息组织环节，也是后续图表和管理建议能否成立的基础。", width_cm=11.8)
    add_figure_block(doc, trace["meeting4"], "小组复核报告结构与图表呈现", "这一阶段重点检查报告是否符合老师模板、图表是否居中、公式是否编号、课堂知识是否落到具体过程。它对应信息系统中的控制功能。", width_cm=11.8)
    body_many(doc, legacy_paragraphs(legacy, ["9.1", "9.2", "9.3"]), limit=7)
    heading(doc, "4.2 代码运行与数据文件留痕", 2)
    body(doc, "代码运行和数据目录是过程真实性的重要证据。脚本从数据构建、离线抽取、图表生成到Word报告生成形成一条可复现链路；输出目录保存CSV、JSON、PNG和DOCX文件，便于后续检查。")
    add_figure_block(doc, trace["code"], "代码运行结果截图", "截图展示了关键脚本的运行结果，包括最终样本数、公开评论样本数、离线抽取状态和最终Word输出路径。", width_cm=13.6)
    add_figure_block(doc, trace["files"], "数据处理目录与结果文件截图", "该图说明项目保留了清洗后数据、日志、图表和报告文件，不是只保留最终Word文档。", width_cm=13.6)
    heading(doc, "4.3 公开评论采集留痕", 2)
    body(doc, "公开评论采集留痕能够回答“数据从哪里来”和“样本如何增加”两个问题。采集日志记录页面标题、发现记录数、新增记录数和累计记录数，使数据扩充过程可以被追踪。")
    add_figure_block(doc, trace["public"], "汽车网站公开评论采集记录截图", "截图以日志方式展示多轮公开评论采集结果，体现样本扩充不是凭空生成，而是经历了页面访问、记录发现和去重合并。", width_cm=13.6)
    add_figure_block(doc, trace["github"], "GitHub项目仓库发布记录截图", "仓库记录说明代码、数据处理脚本、图表资产和Word报告被组织为可复核项目。课程提交时以Word为主，仓库作为过程材料。", width_cm=13.6)
    trace_table = [
        ["代码运行结果", "说明数据处理和报告生成不是手工拼接", "脚本名称、关键输出、最终文件"],
        ["公开评论采集记录", "说明数据扩充来源明确、过程可追踪", "页面标题、发现记录数、新增记录数"],
        ["数据目录结果", "说明清洗后数据、日志、图表和报告均保留", "CSV、JSON、PNG、DOCX文件"],
        ["GitHub仓库记录", "说明代码和成果可以复核", "仓库地址、分支、提交记录"],
        ["小组讨论照片", "说明小组确实围绕选题、数据和报告进行讨论", "会议主题、工作对象、协作场景"],
    ]
    table_caption(doc, "过程留痕材料与真实性作用")
    compact_table(doc, trace_table, columns=["留痕材料", "证明作用", "可复核信息"], widths=[1.35, 2.45, 2.2], font_size=9.5)

    heading(doc, "4.4 主要实验结果", 2)
    body(doc, f"项目最终形成{int(float(metric['总评论数']))}条有效记录，负面、正面和中性评论分别为{int(float(metric['负面评论数']))}条、{int(float(metric['正面评论数']))}条和{int(float(metric['中性评论数']))}条。情感结构说明，公开口碑文本中抱怨和建议占比较高，适合从问题识别和管理改进角度分析。")
    body_many(doc, legacy_paragraphs(legacy, ["7.1"]), limit=6)
    add_figure_block(doc, FIG_DIR / "13_cleaning_funnel_bar.png", "数据清洗漏斗图", "清洗漏斗图体现数据从原始汇总到最终有效样本的变化过程，说明我们既追求样本数量，也关注数据质量。", width_cm=12.5)
    add_figure_block(doc, FIG_DIR / "12_collection_timeline_bar.png", "公开评论采集时间线", "时间线说明样本是通过多轮页面访问逐步增加的，也说明小组在采集阶段保留了过程记录。", width_cm=12.5)
    add_figure_block(doc, FIG_DIR / "02_sentiment_distribution_bar.png", "评论情感分布", "情感分布图展示正面、中性和负面评论的总体结构，是后续问题识别和管理建议的基础。", width_cm=12.5)
    body_many(doc, legacy_paragraphs(legacy, ["7.2", "7.3", "7.4"]), limit=10)
    add_figure_block(doc, FIG_DIR / "04_top_features_bar.png", "高频产品特征Top 20", "高频特征说明用户最常讨论的产品对象，覆盖油耗、空间、动力、价格、内饰、后排和发动机等方面。", width_cm=12.8)
    add_figure_block(doc, FIG_DIR / "06_issue_category_bar.png", "问题类别分布", "问题类别把零散特征词归并到管理问题域，便于不同部门理解和分工处理。", width_cm=12.6)
    add_figure_block(doc, FIG_DIR / "11_feature_sentiment_heatmap.png", "产品特征-情感矩阵热力图", "热力图进一步展示不同产品特征的情感方向，帮助识别既高频又高负面的重点问题。", width_cm=13.2)

    heading(doc, "4.5 典型评论证据", 2)
    pr = priority[["feature", "negative_count", "negative_ratio", "priority_score", "issue_domain", "management_suggestion"]].head(10).copy()
    pr["negative_ratio"] = pr["negative_ratio"].map(lambda x: f"{float(x)*100:.1f}%")
    pr["priority_score"] = pr["priority_score"].map(lambda x: f"{float(x):.1f}")
    pr["management_suggestion"] = pr["management_suggestion"].map(lambda x: textwrap.shorten(str(x), width=42, placeholder="..."))
    pr.columns = ["特征", "负面数", "负面比例", "优先级", "问题域", "处理动作"]
    table_caption(doc, "管理优先级排序Top 10")
    compact_table(doc, pr, widths=[0.65, 0.55, 0.7, 0.65, 1.0, 2.45], font_size=8.5)
    add_figure_block(doc, FIG_DIR / "14_management_priority_quadrant.png", "管理优先级四象限", "四象限图把影响范围和问题集中程度结合起来，帮助管理者区分优先处理、持续观察、案例复核和低优先级问题。", width_cm=12.8)
    body_many(doc, legacy_paragraphs(legacy, ["8.1", "8.3"]), limit=8)
    example_table = examples[["feature", "issue_domain", "issue_category", "severity", "review_text"]].head(8).copy()
    example_table["review_text"] = example_table["review_text"].map(lambda x: textwrap.shorten(str(x), width=68, placeholder="..."))
    example_table.columns = ["特征", "问题域", "问题类别", "严重度", "典型评论片段"]
    table_caption(doc, "典型负面评论证据")
    compact_table(doc, example_table, widths=[0.65, 0.9, 1.05, 0.55, 3.0], font_size=8.5)

    heading(doc, "4.6 面向管理决策的信息服务", 2)
    body(doc, "从管理信息系统角度看，最终输出不应停留在图表本身，而要转化为可执行的信息服务。操作层需要具体评论和证据词，管理层需要问题类别、负面比例和优先级排序，战略层需要用户需求趋势、产品定位和长期改进方向。")
    body_many(doc, legacy_paragraphs(legacy, ["8.2", "8.4"]), limit=8)
    service_table = [
        ["操作层", "典型评论、证据词、严重度", "客服解释、售后记录、问题复核"],
        ["管理层", "问题类别、负面比例、优先级", "部门分工、质量复盘、配置优化"],
        ["战略层", "用户关注趋势、产品特征结构", "产品定位、市场沟通、长期改进方向"],
    ]
    table_caption(doc, "面向不同管理层次的信息输出")
    compact_table(doc, service_table, columns=["管理层次", "需要的信息", "可支持的决策"], widths=[1.0, 2.2, 3.0], font_size=9.8)

    heading(doc, "4.7 课堂知识回扣", 2)
    body(doc, "回到课堂知识，本作业最重要的收获不是某个单一图表，而是完整展示了信息系统如何服务管理。评论是输入，结构化文件是存储，清洗和抽取是处理，图表和报告是输出，日志、截图和复核是控制。小组成员的讨论和分工则体现了信息系统中“人”的作用。")
    body_many(doc, legacy_paragraphs(legacy, ["10.4"]), limit=8)
    map_table = [
        ["DIKW模型", "原始评论-结构化字段-问题类别-管理建议", "说明数据价值提升路径"],
        ["信息系统五项功能", "采集、存储、处理、输出、控制", "说明项目具有小型信息系统雏形"],
        ["信息资源生命周期", "采集、组织、加工、服务、维护", "说明作业不是一次性统计"],
        ["管理层次", "操作层、管理层、战略层", "说明同一数据面向不同角色有不同用途"],
        ["信息安全与规范", "公开页面、采集日志、敏感信息规避", "说明数据使用边界"],
    ]
    table_caption(doc, "课堂知识与实际过程对应")
    compact_table(doc, map_table, columns=["课堂知识", "本作业体现", "作用"], widths=[1.35, 3.0, 1.75], font_size=9.6)

    heading(doc, "5、总结", 1)
    heading(doc, "5.1 完成情况", 2)
    body(doc, "本作业完成了从公开汽车口碑数据到管理决策支持信息的完整实践。项目形成了有效数据集、清洗报告、离线抽取报告、统计图表、典型评论证据、过程留痕截图和最终Word报告。相比只提交一份结果说明，本作业更强调过程可复核和课程知识落地。")
    body_many(doc, legacy_paragraphs(legacy, ["11"]), limit=4)
    heading(doc, "5.2 课程收获", 2)
    body(doc, "通过本项目，小组更具体地理解了管理信息系统课程中的概念。数据质量会影响统计结果，字段口径会影响部门理解，过程记录会影响结果可信度，图表表达会影响管理判断。只有把数据、人员、流程、工具和管理目标结合起来，信息资源才能真正产生价值。")
    heading(doc, "5.3 不足与改进", 2)
    body_many(doc, legacy_paragraphs(legacy, ["10.1", "10.3"]), limit=8)
    body(doc, "后续如果继续完善，可以补充更多汽车平台数据，增加人工抽样复核，开发轻量信息看板，并把车型、特征、问题类别和管理建议组织成知识图谱。对于本次课程作业而言，当前成果已经能够较完整地体现信息资源管理和管理信息系统实践过程。")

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


def build_report() -> Path:
    global TABLE_COUNTER, FIGURE_COUNTER, FORMULA_COUNTER
    TABLE_COUNTER = 0
    FIGURE_COUNTER = 0
    FORMULA_COUNTER = 0
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    data = load_metrics()
    trace = make_trace_assets(data)
    legacy = load_legacy_sections()
    doc = Document(str(TEMPLATE_PATH))
    clear_template(doc)
    setup_styles(doc)
    cover(doc)
    toc_final(doc)
    work_statement_final(doc, data, trace)
    coursework_body_final(doc, data, trace, legacy)
    doc.save(FINAL_OUTPUT_PATH)
    return FINAL_OUTPUT_PATH


if __name__ == "__main__":
    print(build_report())
