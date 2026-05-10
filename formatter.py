"""Word .docx formatting engine — applies style presets without modifying content."""

from dataclasses import dataclass, field
from docx import Document
from docx.shared import Pt, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import re


@dataclass
class FormatOptions:
    sci_preset: bool = False
    font_name: str | None = None
    font_size: float | None = None
    title_font_name: str | None = None
    title_font_size: float | None = None
    title_bold: bool = True
    title_centered: bool = True
    heading_font_name: str | None = None
    heading_bold: bool = True
    heading_font_size: float | None = None
    margin_top: float | None = None
    margin_bottom: float | None = None
    margin_left: float | None = None
    margin_right: float | None = None
    line_spacing: float | None = None
    paper_size: str | None = None
    page_number_position: str | None = None
    header_text: str | None = None
    header_position: str | None = None
    header_rule: bool = False
    first_line_indent: float | None = None


CHINESE_JOURNAL_OPTIONS = FormatOptions(
    sci_preset=True,
    font_name="宋体",
    font_size=10.5,
    title_font_name="黑体",
    title_font_size=16.0,
    title_bold=True,
    title_centered=True,
    heading_font_name="黑体",
    heading_bold=True,
    heading_font_size=12.0,
    margin_top=2.54,
    margin_bottom=2.54,
    margin_left=3.17,
    margin_right=3.17,
    line_spacing=1.5,
    paper_size="A4",
    page_number_position="bottom-center",
    first_line_indent=0.74,
)


def _set_run_font(run, font_name: str) -> None:
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def apply_page_setup(doc: Document, opts: FormatOptions) -> None:
    for section in doc.sections:
        if opts.margin_top is not None:
            section.top_margin = Cm(opts.margin_top)
        if opts.margin_bottom is not None:
            section.bottom_margin = Cm(opts.margin_bottom)
        if opts.margin_left is not None:
            section.left_margin = Cm(opts.margin_left)
        if opts.margin_right is not None:
            section.right_margin = Cm(opts.margin_right)
        if opts.paper_size == "A4":
            section.page_width = Cm(21.0)
            section.page_height = Cm(29.7)
        elif opts.paper_size == "Letter":
            section.page_width = Cm(21.59)
            section.page_height = Cm(27.94)


def apply_normal_style(doc: Document, opts: FormatOptions) -> None:
    style = doc.styles["Normal"]
    if opts.font_name:
        style.font.name = opts.font_name
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:eastAsia"), opts.font_name)
        rFonts.set(qn("w:cs"), opts.font_name)
    if opts.font_size is not None:
        style.font.size = Pt(opts.font_size)
    if opts.line_spacing is not None:
        style.paragraph_format.line_spacing = opts.line_spacing
    if opts.first_line_indent is not None:
        style.paragraph_format.first_line_indent = Cm(opts.first_line_indent)


def _find_first_text_paragraph(doc: Document):
    """Return the first paragraph in the document body that contains text."""
    for p in doc.element.body:
        if p.tag == qn("w:p"):
            texts = [node.text or "" for node in p.iter() if node.tag in (qn("w:t"),)]
            if "".join(texts).strip():
                return p
    return None


def apply_title_formatting(doc: Document, opts: FormatOptions) -> None:
    p_elem = _find_first_text_paragraph(doc)
    if p_elem is None:
        return
    # Wrap in python-docx Paragraph
    from docx.text.paragraph import Paragraph
    paragraph = Paragraph(p_elem, doc)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_after = Pt(12)
    title_font = opts.title_font_name or opts.font_name
    for run in paragraph.runs:
        if opts.title_font_size is not None:
            run.font.size = Pt(opts.title_font_size)
        run.bold = opts.title_bold
        if title_font:
            _set_run_font(run, title_font)


def _is_heading_candidate(paragraph) -> bool:
    """Heuristic: detect if a paragraph is likely a section heading."""
    text = paragraph.text.strip()
    if not text:
        return False
    style_name = paragraph.style.name if paragraph.style else ""
    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        return False
    if style_name and style_name.startswith("Heading"):
        return True
    if len(text) <= 120 and not text.endswith("."):
        return True
    if re.match(r"^[\d.I]+\.?\s+\w", text):
        return True
    # Common academic section headings
    if text.lower() in {"abstract", "introduction", "methods", "results",
                        "discussion", "conclusion", "references",
                        "acknowledgments", "acknowledgements", "appendix",
                        "supplementary", "background", "related work",
                        "methodology", "experiment", "evaluation"}:
        return True
    if text in {"摘要", "引言", "绪论", "前言", "方法", "研究方法", "实验方法",
                "结果", "结果与讨论", "讨论", "结论", "总结", "参考文献",
                "致谢", "附录", "背景", "相关工作", "研究方法", "实验",
                "评价", "综述", "关键词", "Abstract", "引言与背景",
                "一、引言", "二、", "三、", "四、", "五、", "六、",
                "1 引言", "2", "3", "4", "5", "6"}:
        return True
    if re.match(r"^[一二三四五六七八九十]、", text):
        return True
    return False


def apply_heading_formatting(doc: Document, opts: FormatOptions) -> None:
    from docx.text.paragraph import Paragraph
    first_p = _find_first_text_paragraph(doc)
    for p_elem in doc.element.body:
        if p_elem.tag != qn("w:p"):
            continue
        if p_elem is first_p:
            continue
        paragraph = Paragraph(p_elem, doc)
        if not _is_heading_candidate(paragraph):
            continue
        paragraph.paragraph_format.first_line_indent = Cm(0)
        heading_font = opts.heading_font_name or opts.font_name
        for run in paragraph.runs:
            run.bold = opts.heading_bold
            if opts.heading_font_size is not None:
                run.font.size = Pt(opts.heading_font_size)
            if heading_font:
                _set_run_font(run, heading_font)


def apply_page_numbers(doc: Document, opts: FormatOptions) -> None:
    if not opts.page_number_position:
        return
    position = opts.page_number_position
    alignment = WD_ALIGN_PARAGRAPH.CENTER
    if "left" in position:
        alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif "right" in position:
        alignment = WD_ALIGN_PARAGRAPH.RIGHT

    for section in doc.sections:
        if "top" in position:
            target = section.header
        else:
            target = section.footer
        target.is_linked_to_previous = False
        if target.paragraphs:
            p = target.paragraphs[0]
        else:
            p = target.add_paragraph()
        p.alignment = alignment
        p.clear()

        run1 = p.add_run()
        run1.font.size = Pt(10)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        run1._r.append(fld_begin)

        run2 = p.add_run()
        run2.font.size = Pt(10)
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = " PAGE "
        run2._r.append(instr)

        run3 = p.add_run()
        run3.font.size = Pt(10)
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        run3._r.append(fld_end)

        if opts.font_name:
            _set_run_font(run2, opts.font_name)


def apply_header(doc: Document, opts: FormatOptions) -> None:
    if not opts.header_text:
        return
    alignment = WD_ALIGN_PARAGRAPH.CENTER
    if opts.header_position:
        if "left" in opts.header_position:
            alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif "right" in opts.header_position:
            alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for section in doc.sections:
        header = section.header
        header.is_linked_to_previous = False
        if header.paragraphs:
            p = header.paragraphs[0]
        else:
            p = header.add_paragraph()
        p.alignment = alignment
        p.clear()

        pPr = p._p.get_or_add_pPr()
        existing_bdr = pPr.find(qn("w:pBdr"))
        if existing_bdr is not None:
            pPr.remove(existing_bdr)
        if opts.header_rule:
            pBdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "4")
            bottom.set(qn("w:space"), "4")
            bottom.set(qn("w:color"), "000000")
            pBdr.append(bottom)
            pPr.append(pBdr)

        run = p.add_run(opts.header_text)
        run.font.size = Pt(9)
        if opts.font_name:
            _set_run_font(run, opts.font_name)


def extract_preview(filepath: str) -> dict:
    """Extract full text and formatting info from a .docx file."""
    doc = Document(filepath)

    sections = doc.sections
    page_info = {}
    if sections:
        s = sections[0]
        page_info = {
            "margin_top": round(s.top_margin.cm, 2) if s.top_margin else None,
            "margin_bottom": round(s.bottom_margin.cm, 2) if s.bottom_margin else None,
            "margin_left": round(s.left_margin.cm, 2) if s.left_margin else None,
            "margin_right": round(s.right_margin.cm, 2) if s.right_margin else None,
            "page_width": round(s.page_width.cm, 2) if s.page_width else None,
            "page_height": round(s.page_height.cm, 2) if s.page_height else None,
        }

    paragraphs = []
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        para_info = {
            "text": text[:500] + ("..." if len(text) > 500 else ""),
            "alignment": str(p.alignment) if p.alignment else "JUSTIFY",
            "runs": [],
        }
        for run in p.runs[:3]:
            para_info["runs"].append({
                "text": run.text[:200] if run.text else "",
                "font_name": run.font.name,
                "font_size": round(run.font.size.pt, 1) if run.font.size else None,
                "bold": run.bold,
            })
        paragraphs.append(para_info)

    return {
        "page_info": page_info,
        "paragraphs": paragraphs,
        "total_paragraphs": len(doc.paragraphs),
    }


def apply_formatting(filepath: str, opts: FormatOptions) -> str:
    """Apply formatting options to a .docx file. Returns the output file path."""
    doc = Document(filepath)
    apply_page_setup(doc, opts)
    apply_normal_style(doc, opts)
    apply_title_formatting(doc, opts)
    apply_heading_formatting(doc, opts)
    apply_page_numbers(doc, opts)
    apply_header(doc, opts)
    outpath = filepath + ".formatted.docx"
    doc.save(outpath)
    return outpath
