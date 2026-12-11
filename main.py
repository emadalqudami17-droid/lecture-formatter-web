import io
import os
import re
from typing import Literal, Optional

from docx import Document
from docx.shared import Pt
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from google import genai
from google.genai import types
from pydantic import BaseModel

app = FastAPI(title="Lecture Study Formatter API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def clean_unrelated_symbols(text: str) -> str:
    if not text:
        return ""
    cleaned = re.sub(r"[★☆✦✧❖◆◇■□●○•▪▫►◄▲▼]+", " ", text)
    cleaned = re.sub(r"[ \t]{2,}", " ", cleaned)
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def extract_text_from_upload(file: UploadFile, raw_bytes: bytes) -> str:
    filename = (file.filename or "").lower()
    if filename.endswith(".docx"):
        doc = Document(io.BytesIO(raw_bytes))
        parts = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_txt:
                    parts.append(row_txt)
        return "\n\n".join(parts)
    return raw_bytes.decode("utf-8", errors="ignore")


class FormatResponse(BaseModel):
    formatted_markdown: str
    summary_section: str


def call_gemini_formatter(
    content: str,
    summary_mode: str,
    summary_placement: str,
    preserve_core_facts: bool,
) -> FormatResponse:
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=500, detail="GEMINI_API_KEY غير مضبوط في متغيرات البيئة.")

    client = genai.Client(api_key=api_key)

    facts_rule = (
        "حافظ بشكل صارم على جميع الحقائق والتعريفات والمصطلحات والقوانين والمعادلات والأرقام دون حذف أو تحريف."
        if preserve_core_facts
        else "نظّم المحتوى بوضوح مع الحفاظ على المعنى العام."
    )

    prompt = f"""
أنت منسق أكاديمي للمحاضرات والملاحظات الدراسية.
قم بتنظيف النص وإعادة ترتيب أفكاره منطقياً وتقسيمه إلى عناوين واضحة ونقاط دراسية وتعريفات وأسئلة مراجعة دون الإخلال بالمحتوى العلمي.
{facts_rule}

إعدادات التلخيص:
- نمط التلخيص (summary_mode): {summary_mode}
- موضع التلخيص (summary_placement): {summary_placement}

أعد النتيجة بصيغة JSON مطابقة للمخطط المطلوب:
- formatted_markdown: المحاضرة كاملة منسقة ومرتبة منطقياً.
- summary_section: قسم الملخص وفق الإعدادات المطلوبة.

النص المدخل:
\"\"\"
{content[:35000]}
\"\"\"
"""
    resp = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=FormatResponse,
            temperature=0.1,
        ),
    )
    return FormatResponse.model_validate_json(resp.text)


def build_docx_bytes(title: str, body_text: str) -> bytes:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(12)

    doc.add_heading(title or "محاضرة منسقة", level=1)
    for line in body_text.splitlines():
        line_s = line.strip()
        if not line_s:
            continue
        if line_s.startswith("### "):
            doc.add_heading(line_s[4:].strip(), level=3)
        elif line_s.startswith("## "):
            doc.add_heading(line_s[3:].strip(), level=2)
        elif line_s.startswith("# "):
            doc.add_heading(line_s[2:].strip(), level=1)
        else:
            doc.add_paragraph(line_s)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/format-lecture")
async def format_lecture_endpoint(
    raw_text: str = Form(""),
    file: Optional[UploadFile] = File(None),
    summary_mode: Literal["concise", "structured", "exam_focused"] = Form("structured"),
    summary_placement: Literal["top", "bottom", "both"] = Form("bottom"),
    preserve_core_facts: bool = Form(True),
    download_docx: bool = Form(False),
):
    extracted = (raw_text or "").strip()
    if file is not None:
        data = await file.read()
        if data:
            file_text = extract_text_from_upload(file, data)
            extracted = f"{extracted}\n\n{file_text}".strip() if extracted else file_text

    cleaned = clean_unrelated_symbols(extracted)
    if not cleaned:
        raise HTTPException(status_code=400, detail="يرجى إدخال نص المحاضرة أو رفع ملف .docx أو .txt.")

    result = call_gemini_formatter(
        content=cleaned,
        summary_mode=summary_mode,
        summary_placement=summary_placement,
        preserve_core_facts=preserve_core_facts,
    )

    if summary_placement == "top":
        final_md = f"## الملخص\n\n{result.summary_section}\n\n---\n\n{result.formatted_markdown}"
    elif summary_placement == "both":
        final_md = (
            f"## ملخص سريع\n\n{result.summary_section}\n\n---\n\n"
            f"{result.formatted_markdown}\n\n---\n\n## خلاصة ختامية\n\n{result.summary_section}"
        )
    else:
        final_md = f"{result.formatted_markdown}\n\n---\n\n## الملخص\n\n{result.summary_section}"

    if download_docx:
        docx_bytes = build_docx_bytes("محاضرة دراسية منسقة", final_md)
        return StreamingResponse(
            io.BytesIO(docx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": 'attachment; filename="formatted_lecture.docx"'},
        )

    return {"formatted_markdown": final_md}
