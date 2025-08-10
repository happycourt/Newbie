from fastapi import FastAPI, Request, UploadFile, File, Form
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from typing import List, Optional
import shutil
import os
import tempfile
from datetime import datetime

from .utils import sanitize_filename, ensure_dir
from .content_extraction import fetch_and_extract_url
from .doc_parsing import extract_text_from_docx, extract_text_from_pdf
from .exporters import (
    build_raw_docx,
    build_ai_docx_from_markdown,
    export_pdf_via_libreoffice,
)
from .ai_providers import generate_integrated_markdown

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_ROOT = os.path.dirname(BASE_DIR)
OUTPUT_ROOT = os.path.join(PROJECT_ROOT, "output")
ensure_dir(OUTPUT_ROOT)

app = FastAPI()

app.mount("/static", StaticFiles(directory=os.path.join(BASE_DIR, "static")), name="static")
app.mount("/output", StaticFiles(directory=OUTPUT_ROOT), name="output")
templates = Jinja2Templates(directory=os.path.join(BASE_DIR, "templates"))


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/process", response_class=HTMLResponse)
async def process(
    request: Request,
    urls: Optional[str] = Form(None),
    use_ai: str = Form("only_extract"),  # values: only_extract | use_ai
    provider: Optional[str] = Form(None),  # openai_compat | gemini | custom_openai
    openai_base_url: Optional[str] = Form(None),
    openai_model: Optional[str] = Form(None),
    openai_api_key: Optional[str] = Form(None),
    gemini_api_key: Optional[str] = Form(None),
    outputs: Optional[List[str]] = Form(["word"]),  # word, pdf, markdown
    files: Optional[List[UploadFile]] = File(None),
):
    # Gather inputs
    url_list = []
    if urls:
        for line in urls.splitlines():
            line = line.strip()
            if line:
                url_list.append(line)

    temp_dir = tempfile.mkdtemp(prefix="job_")
    job_ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    job_dir = os.path.join(OUTPUT_ROOT, job_ts)
    ensure_dir(job_dir)

    # Extract content from URLs
    items = []  # list of dicts: {title, content, source}
    url_errors = []
    for url in url_list:
        try:
            title, text = fetch_and_extract_url(url)
            if not title:
                title = url
            items.append({"title": title.strip(), "content": text, "source": url})
        except Exception as e:
            url_errors.append(f"{url}: {e}")

    # Extract content from uploaded files
    file_errors = []
    if files:
        for f in files:
            try:
                suffix = os.path.splitext(f.filename)[1].lower()
                tmp_path = os.path.join(temp_dir, sanitize_filename(f.filename))
                with open(tmp_path, "wb") as out:
                    shutil.copyfileobj(f.file, out)
                if suffix == ".docx":
                    title = os.path.splitext(os.path.basename(f.filename))[0]
                    text = extract_text_from_docx(tmp_path)
                    items.append({"title": title, "content": text, "source": f.filename})
                elif suffix == ".pdf":
                    title = os.path.splitext(os.path.basename(f.filename))[0]
                    text = extract_text_from_pdf(tmp_path)
                    items.append({"title": title, "content": text, "source": f.filename})
                else:
                    file_errors.append(f"暂不支持的文件类型: {f.filename}")
            except Exception as e:
                file_errors.append(f"{f.filename}: {e}")

    if not items:
        return templates.TemplateResponse(
            "result.html",
            {
                "request": request,
                "message": "未获取到任何内容，请检查输入链接或上传的文件。",
                "errors": url_errors + file_errors,
                "downloads": [],
            },
        )

    # Build raw (unmodified) docx combining all items
    first_title = items[0]["title"] if items else "未命名"
    base_name = f"{datetime.now().strftime('%Y%m%d')}_{sanitize_filename(first_title)[:60]}"
    raw_docx_path = os.path.join(job_dir, f"{base_name}.docx")
    build_raw_docx(items, raw_docx_path)

    downloads = [("Word 原文整理", os.path.relpath(raw_docx_path, PROJECT_ROOT))]
    notes = []

    # If only extract, skip AI
    if use_ai == "use_ai":
        # Prepare AI configuration
        ai_conf = {
            "provider": provider,
            "openai_base_url": openai_base_url,
            "openai_model": openai_model,
            "openai_api_key": openai_api_key,
            "gemini_api_key": gemini_api_key,
        }
        try:
            generated_list = generate_integrated_markdown(items, ai_conf)
            # generated_list: List[ {"title": str, "markdown": str} ]
            for gen in generated_list:
                out_base = f"{datetime.now().strftime('%Y%m%d')}_{sanitize_filename(gen['title'])[:60]}"
                # Word
                out_docx = os.path.join(job_dir, f"{out_base}.docx")
                build_ai_docx_from_markdown(gen["title"], gen["markdown"], out_docx)
                downloads.append((f"Word 整合：{gen['title']}", os.path.relpath(out_docx, PROJECT_ROOT)))
                # Markdown
                if "markdown" in (outputs or []):
                    out_md = os.path.join(job_dir, f"{out_base}.md")
                    with open(out_md, "w", encoding="utf-8") as w:
                        w.write(f"# {gen['title']}\n\n" + gen["markdown"].strip() + "\n")
                    downloads.append((f"Markdown：{gen['title']}", os.path.relpath(out_md, PROJECT_ROOT)))
                # PDF
                if "pdf" in (outputs or []):
                    if shutil.which("libreoffice"):
                        out_pdf = os.path.join(job_dir, f"{out_base}.pdf")
                        try:
                            export_pdf_via_libreoffice(out_docx, out_pdf)
                            downloads.append((f"PDF：{gen['title']}", os.path.relpath(out_pdf, PROJECT_ROOT)))
                        except Exception as e:
                            notes.append(f"PDF 导出失败（{gen['title']}）：{e}")
                    else:
                        notes.append("未检测到 libreoffice，已跳过 PDF 导出。")
        except Exception as e:
            notes.append(f"AI 整合失败：{e}")

    # If markdown export selected for raw
    if "markdown" in (outputs or []):
        raw_md_path = os.path.join(job_dir, f"{base_name}.md")
        with open(raw_md_path, "w", encoding="utf-8") as w:
            for idx, it in enumerate(items, 1):
                w.write(f"# {it['title']}\n\n{it['content'].strip()}\n\n")
        downloads.append(("Markdown 原文整理", os.path.relpath(raw_md_path, PROJECT_ROOT)))

    # If pdf export selected for raw
    if "pdf" in (outputs or []):
        if shutil.which("libreoffice"):
            raw_pdf = os.path.join(job_dir, f"{base_name}.pdf")
            try:
                export_pdf_via_libreoffice(raw_docx_path, raw_pdf)
                downloads.append(("PDF 原文整理", os.path.relpath(raw_pdf, PROJECT_ROOT)))
            except Exception as e:
                notes.append(f"PDF 导出失败（原文整理）：{e}")
        else:
            notes.append("未检测到 libreoffice，已跳过 PDF 导出。")

    return templates.TemplateResponse(
        "result.html",
        {
            "request": request,
            "message": "处理完成",
            "errors": url_errors + file_errors,
            "notes": notes,
            "downloads": downloads,
        },
    )