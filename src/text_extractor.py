from __future__ import annotations

import tempfile
from pathlib import Path

import fitz
from docx import Document

from .converter import convert_doc_to_cached_docx, convert_doc_to_docx, get_cached_docx
from .utils import normalize_text


def _extract_docx_text(path: Path) -> str:
    doc = Document(path)
    lines: list[str] = []

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            lines.append(text)

    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                lines.append("\t".join(cells))

    return normalize_text("\n".join(lines))


def _extract_pdf_text(path: Path) -> str:
    doc = fitz.open(path)
    try:
        text = "\n".join(page.get_text("text") for page in doc)
    finally:
        doc.close()
    return normalize_text(text)


def extract_text(
    file_path: str | Path,
    doc_mode: str = "auto",
    cache_dir: str | Path = "./cache/docx",
) -> str:
    path = Path(file_path)
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return _extract_docx_text(path)
    if suffix == ".pdf":
        return _extract_pdf_text(path)
    if suffix == ".doc":
        if doc_mode == "word":
            with tempfile.TemporaryDirectory(prefix="daily_report_doc_") as temp_dir:
                converted = convert_doc_to_docx(path, temp_dir)
                return _extract_docx_text(converted)
        converted = _resolve_doc_source(path, doc_mode=doc_mode, cache_dir=cache_dir)
        if converted.suffix.lower() == ".pdf":
            return _extract_pdf_text(converted)
        return _extract_docx_text(converted)
    raise ValueError(f"不支持的文件类型：{path.suffix}")


def _resolve_doc_source(path: Path, doc_mode: str, cache_dir: str | Path) -> Path:
    if doc_mode not in {"pdf", "auto"}:
        raise ValueError(f"不支持的 DOC 解析模式：{doc_mode}")

    if doc_mode == "pdf":
        sibling_pdf = path.with_suffix(".pdf")
        if sibling_pdf.exists():
            return sibling_pdf
        cached = get_cached_docx(path, cache_dir)
        if cached:
            return cached
        return convert_doc_to_cached_docx(path, cache_dir)

    if doc_mode == "auto":
        cached = get_cached_docx(path, cache_dir)
        if cached:
            return cached
        return convert_doc_to_cached_docx(path, cache_dir)

    raise ValueError(f"不支持的 DOC 解析模式：{doc_mode}")
