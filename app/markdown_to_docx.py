from docx import Document
from docx.text.paragraph import Paragraph
from typing import List

from .formatting import apply_page_margins, style_title, style_subtitle, style_body


def markdown_to_docx(title: str, markdown_text: str, out_path: str) -> None:
    doc = Document()
    apply_page_margins(doc)

    # Title
    p = doc.add_paragraph(title)
    style_title(p)

    lines = markdown_text.splitlines()
    buffer: List[str] = []

    def flush_paragraph(buf: List[str]):
        text = " ".join(s.strip() for s in buf if s.strip()).strip()
        if not text:
            return
        para = doc.add_paragraph(text)
        style_body(para)
        buf.clear()

    for line in lines:
        if line.startswith("## "):
            flush_paragraph(buffer)
            sub = doc.add_paragraph(line[3:].strip())
            style_subtitle(sub)
        elif line.startswith("# "):
            # Treat as subtitle too (we already wrote document title)
            flush_paragraph(buffer)
            sub2 = doc.add_paragraph(line[2:].strip())
            style_subtitle(sub2)
        elif line.strip() == "":
            flush_paragraph(buffer)
        else:
            buffer.append(line)

    flush_paragraph(buffer)

    # Apply body style to all non-title paragraphs
    for idx, para in enumerate(doc.paragraphs[1:], start=1):  # skip first title paragraph
        style_body(para)

    doc.save(out_path)