"""Bounded text extraction for PDF and DOCX document inspection.

Extracted document text is returned only to the caller for in-memory analysis;
it should not be persisted in inspection reports or activity logs.
"""
from __future__ import annotations

import io
import zipfile
from xml.etree import ElementTree

MAX_TEXT_CHARS = 2_000_000
MAX_PDF_PAGES = 500
MAX_DOCX_MEMBERS = 2_000
MAX_DOCX_UNCOMPRESSED = 128 * 1024 * 1024


def _result(status: str, text: str = "", **details) -> dict:
    return {
        "status": status,
        "text": text[:MAX_TEXT_CHARS],
        "characters": min(len(text), MAX_TEXT_CHARS),
        **details,
    }


def extract_pdf_text(data: bytes) -> dict:
    """Extract selectable text from a PDF byte string."""
    try:
        from pypdf import PdfReader
    except ImportError:
        return _result("unavailable", reason="PDF extraction dependency is not installed")

    try:
        reader = PdfReader(io.BytesIO(data), strict=False)
        if reader.is_encrypted:
            try:
                if reader.decrypt("") == 0:
                    return _result("password_protected")
            except Exception:
                return _result("password_protected")

        page_count = len(reader.pages)
        if page_count > MAX_PDF_PAGES:
            return _result("limit_exceeded", pages=page_count, limit_pages=MAX_PDF_PAGES)

        chunks = []
        partial = False
        for page in reader.pages:
            try:
                value = page.extract_text() or ""
                if value:
                    chunks.append(value)
            except Exception:
                partial = True
            if sum(len(item) for item in chunks) >= MAX_TEXT_CHARS:
                partial = True
                break

        text = "\n".join(chunks)[:MAX_TEXT_CHARS]
        if not text.strip():
            return _result("no_text", pages=page_count)
        return _result("partial" if partial else "ok", text, pages=page_count)
    except Exception as exc:
        return _result("error", reason=type(exc).__name__)


def extract_docx_text(data: bytes) -> dict:
    """Extract visible paragraph and table text from a DOCX byte string."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            members = archive.infolist()
            if len(members) > MAX_DOCX_MEMBERS:
                return _result("limit_exceeded", members=len(members))
            total_size = sum(item.file_size for item in members)
            if total_size > MAX_DOCX_UNCOMPRESSED:
                return _result("limit_exceeded", uncompressed_bytes=total_size)
            try:
                xml = archive.read("word/document.xml")
            except KeyError:
                return _result("error", reason="document_xml_missing")

        root = ElementTree.fromstring(xml)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = []
        for paragraph in root.findall(".//w:p", ns):
            pieces = []
            for node in paragraph.iter():
                if node.tag.endswith("}t") and node.text:
                    pieces.append(node.text)
                elif node.tag.endswith("}tab"):
                    pieces.append("\t")
                elif node.tag.endswith("}br"):
                    pieces.append("\n")
            value = "".join(pieces).strip()
            if value:
                paragraphs.append(value)
            if sum(len(item) for item in paragraphs) >= MAX_TEXT_CHARS:
                break

        text = "\n".join(paragraphs)[:MAX_TEXT_CHARS]
        if not text.strip():
            return _result("no_text")
        return _result("ok", text)
    except zipfile.BadZipFile:
        return _result("error", reason="invalid_docx_archive")
    except Exception as exc:
        return _result("error", reason=type(exc).__name__)


def extract_document_text(data: bytes, file_format: str) -> dict:
    """Dispatch supported document formats to bounded extractors."""
    fmt = (file_format or "").lower().lstrip(".")
    if fmt == "pdf":
        return extract_pdf_text(data)
    if fmt == "docx":
        return extract_docx_text(data)
    return _result("unsupported", reason="format_not_supported")
