from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Cm, Pt


ROOT = Path(__file__).resolve().parents[1]
DOC_DIR = ROOT / "output" / "doc"
FIG_DIR = ROOT / "outputs" / "figures" / "real_trace"
SOURCE_DOC = DOC_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程作业_优化版.docx"
OUTPUT_DOC = DOC_DIR / "汽车用户反馈信息资源挖掘与管理决策支持课程作业_优化版_真实留痕版.docx"


REPLACEMENTS = {
    "图 7 代码运行结果截图": [
        (
            FIG_DIR / "07-1_actual_run_output.png",
            "图 7-1 数据处理脚本实际运行结果截图",
            "截图来自本地实际命令输出，展示了报告生成脚本的执行结果，以及对优化版Word文档结构的复核结果。它能够证明最终文档不是手工拼接，而是由项目脚本和可检查文件共同支撑。",
        ),
        (
            FIG_DIR / "07-2_git_and_doc_check.png",
            "图 7-2 最终报告与Git提交核验截图",
            "截图展示了本地Git状态、最近提交记录和Word报告文件清单，说明代码、报告与文档版本之间存在清晰对应关系。",
        ),
    ],
    "图 8 数据处理目录与结果文件截图": [
        (
            FIG_DIR / "08-1_output_files_listing.png",
            "图 8-1 数据文件与结果目录真实清单截图",
            "截图列出了数据处理后的关键文件、日志文件和报告文件，说明本作业保留了数据、日志、图表和中间结果，而不是只保留最终Word文档。",
        ),
        (
            FIG_DIR / "08-2_overview_and_cleaning_log.png",
            "图 8-2 数据概览与清洗日志核验截图",
            "截图读取了data_overview.csv和cleaning_report.json中的真实字段，展示最终样本数、公开评论样本数、去重后记录数和数据来源分布。",
        ),
    ],
    "图 9 汽车网站公开评论采集记录截图": [
        (
            FIG_DIR / "09-1_public_crawl_log_first12.png",
            "图 9-1 公开评论采集日志前12条截图",
            "截图直接读取public_crawl_log.csv前12条记录，展示采集时间、页面标题、发现记录数、新增记录数和累计记录数，能够说明公开评论样本的扩充过程。",
        ),
        (
            FIG_DIR / "09-2_public_crawl_log_summary.png",
            "图 9-2 公开评论采集状态与末尾记录截图",
            "截图展示采集状态统计和日志末尾记录，用于补充说明采集过程的完整性，以及样本累计过程不是一次性填充得到。",
        ),
    ],
    "图 10 GitHub项目仓库发布记录截图": [
        (
            FIG_DIR / "10-1_github_repository_page.png",
            "图 10-1 GitHub仓库真实页面截图",
            "截图来自实际浏览器访问的GitHub仓库页面，展示仓库名称、目录结构和公开页面状态。课程提交以Word文档为主，仓库页面作为过程材料和代码组织证据。",
        ),
        (
            FIG_DIR / "10-2_git_remote_branch_log.png",
            "图 10-2 Git远端与本地提交记录核验截图",
            "截图展示本地remote、branch和log输出。它补充说明本地最终版成果与远端仓库之间的关系，并保留了提交记录作为过程留痕。",
        ),
    ],
}


def set_picture_paragraph_format(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    fmt.line_spacing = 1
    fmt.space_before = Pt(3)
    fmt.space_after = Pt(2)
    fmt.first_line_indent = None
    fmt.keep_with_next = True


def set_caption_format(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(18)
    fmt.space_before = Pt(2)
    fmt.space_after = Pt(3)
    fmt.first_line_indent = None
    fmt.keep_with_next = True
    for run in paragraph.runs:
        run.bold = True
        run.font.size = Pt(10.5)
        run.font.name = "宋体"
        run._element.rPr.rFonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", "宋体")


def set_note_format(paragraph) -> None:
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(18.5)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(5)
    fmt.first_line_indent = Pt(24)
    for run in paragraph.runs:
        run.font.size = Pt(12)
        run.font.name = "宋体"
        run._element.rPr.rFonts.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia", "宋体")


def make_block(doc: Document, image_path: Path, caption: str, note: str, width_cm: float = 14.2):
    if not image_path.exists():
        raise FileNotFoundError(image_path)
    image_para = doc.add_paragraph()
    set_picture_paragraph_format(image_para)
    image_para.add_run().add_picture(str(image_path), width=Cm(width_cm))

    caption_para = doc.add_paragraph()
    caption_para.add_run(caption)
    set_caption_format(caption_para)

    note_para = doc.add_paragraph()
    note_para.add_run(note)
    set_note_format(note_para)

    return [image_para._p, caption_para._p, note_para._p]


def find_caption_paragraphs(doc: Document) -> dict[str, int]:
    found: dict[str, int] = {}
    for idx, paragraph in enumerate(doc.paragraphs):
        text = " ".join(paragraph.text.split())
        if text in REPLACEMENTS:
            found[text] = idx
    missing = [caption for caption in REPLACEMENTS if caption not in found]
    if missing:
        raise RuntimeError(f"Cannot find target captions: {missing}")
    return found


def replace_block(doc: Document, caption_text: str, caption_idx: int) -> None:
    body = doc._body._element
    paragraphs = doc.paragraphs
    caption_para = paragraphs[caption_idx]
    image_para = paragraphs[caption_idx - 1]
    note_para = paragraphs[caption_idx + 1]
    insert_idx = list(body).index(image_para._p)

    for element in [image_para._p, caption_para._p, note_para._p]:
        body.remove(element)

    new_elements = []
    for item in REPLACEMENTS[caption_text]:
        new_elements.extend(make_block(doc, *item))

    for element in new_elements:
        body.remove(element)
    for offset, element in enumerate(new_elements):
        body.insert(insert_idx + offset, element)


def main() -> Path:
    if not SOURCE_DOC.exists():
        raise FileNotFoundError(SOURCE_DOC)
    doc = Document(str(SOURCE_DOC))
    found = find_caption_paragraphs(doc)
    for caption_text, caption_idx in sorted(found.items(), key=lambda item: item[1], reverse=True):
        replace_block(doc, caption_text, caption_idx)
    doc.save(OUTPUT_DOC)
    return OUTPUT_DOC


if __name__ == "__main__":
    print(main())
