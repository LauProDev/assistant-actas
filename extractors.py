"""Extrae texto plano de los archivos que el usuario sube (modelo de acta y transcripción)."""
from __future__ import annotations
import io
from docx import Document


def extract_docx_text(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    chunks = []
    for para in doc.paragraphs:
        if para.text.strip():
            chunks.append(para.text)
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                chunks.append(" | ".join(cells))
    return "\n".join(chunks)


def extract_pdf_text(file_bytes: bytes) -> str:
    from pypdf import PdfReader
    reader = PdfReader(io.BytesIO(file_bytes))
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def extract_text_generic(filename: str, file_bytes: bytes) -> str:
    """Router simple por extensión. Soporta .docx, .pdf, .txt/.vtt/.srt (texto plano)."""
    name = filename.lower()
    if name.endswith(".docx"):
        return extract_docx_text(file_bytes)
    if name.endswith(".pdf"):
        return extract_pdf_text(file_bytes)
    # txt, vtt, srt, md -> texto plano
    try:
        return file_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return file_bytes.decode("latin-1", errors="ignore")