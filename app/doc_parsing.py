from typing import Optional
from docx import Document as DocxDocument
from pdfminer.high_level import extract_text


def extract_text_from_docx(path: str) -> str:
    doc = DocxDocument(path)
    parts = []
    for para in doc.paragraphs:
        text = para.text
        if text is not None:
            parts.append(text)
    return "\n\n".join(p.strip() for p in parts if p and p.strip())


def extract_text_from_pdf(path: str) -> str:
    text = extract_text(path)
    # Normalize spacing a bit
    lines = [ln.strip() for ln in text.splitlines()]
    cleaned = []
    for ln in lines:
        if ln:
            cleaned.append(ln)
    return "\n\n".join(cleaned)