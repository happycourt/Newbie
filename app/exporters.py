import os
import subprocess
from typing import List, Dict
from docx import Document

from .formatting import apply_page_margins, style_title, style_subtitle, style_body
from .markdown_to_docx import markdown_to_docx


def build_raw_docx(items: List[Dict[str, str]], out_path: str) -> None:
    doc = Document()
    apply_page_margins(doc)

    # Title: use first item's title
    title_text = items[0]["title"] if items else "原文整理"
    p_title = doc.add_paragraph(title_text)
    style_title(p_title)

    # Each item: subtitle as original title, then original content without modification
    for it in items:
        sub = doc.add_paragraph(it["title"])  # original title
        style_subtitle(sub)
        # original text
        for block in it["content"].split("\n\n"):
            para = doc.add_paragraph(block.strip())
            style_body(para)

    doc.save(out_path)


def build_ai_docx_from_markdown(title: str, markdown_text: str, out_path: str) -> None:
    markdown_to_docx(title, markdown_text, out_path)


def export_pdf_via_libreoffice(docx_path: str, out_pdf_path: str) -> None:
    out_dir = os.path.dirname(out_pdf_path)
    os.makedirs(out_dir, exist_ok=True)
    cmd = [
        "libreoffice",
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        out_dir,
        docx_path,
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    # LibreOffice outputs to out_dir with same base name
    base = os.path.splitext(os.path.basename(docx_path))[0]
    produced_pdf = os.path.join(out_dir, base + ".pdf")
    if produced_pdf != out_pdf_path and os.path.exists(produced_pdf):
        os.replace(produced_pdf, out_pdf_path)