from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def apply_page_margins(document):
    section = document.sections[0]
    section.top_margin = Cm(1.84)
    section.bottom_margin = Cm(1.84)
    section.left_margin = Cm(1.91)
    section.right_margin = Cm(1.91)


def style_title(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run("")
    font = run.font
    font.bold = True
    font.size = Pt(14)  # 四号 14pt
    font.name = "SimSun"
    # Set East Asia font explicitly to 宋体
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def style_subtitle(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run("")
    font = run.font
    font.bold = True
    font.size = Pt(12)  # 小四 12pt
    font.name = "SimSun"
    r = run._element
    r.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def style_body(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = paragraph.paragraph_format
    pf.first_line_indent = Pt(24)  # approx 2 chars at 12pt
    pf.line_spacing = 1.15
    # Apply font to all runs
    for run in paragraph.runs:
        font = run.font
        font.size = Pt(12)  # 小四
        font.name = "Cambria" if _is_mostly_ascii(run.text) else "SimSun"
        # Ensure East Asia font for CJK
        r = run._element
        r.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def _is_mostly_ascii(text: str) -> bool:
    if not text:
        return True
    ascii_count = sum(1 for ch in text if ord(ch) < 128)
    return ascii_count >= max(1, int(len(text) * 0.6))