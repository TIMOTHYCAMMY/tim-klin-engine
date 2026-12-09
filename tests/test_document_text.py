from __future__ import annotations

import io
import sys
import zipfile
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "service" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from document_text import extract_docx_text, extract_document_text


def _docx_bytes(paragraphs: list[str]) -> bytes:
    body = "".join(
        f"<w:p><w:r><w:t>{value}</w:t></w:r></w:p>" for value in paragraphs
    )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("word/document.xml", xml)
    return buffer.getvalue()


def test_docx_extracts_paragraph_text():
    result = extract_docx_text(_docx_bytes(["A first paragraph.", "A second paragraph."]))
    assert result["status"] == "ok"
    assert result["text"] == "A first paragraph.\nA second paragraph."
    assert result["characters"] == len(result["text"])


def test_dispatch_rejects_unsupported_format():
    result = extract_document_text(b"hello", ".txt")
    assert result["status"] == "unsupported"


def test_invalid_docx_is_reported_not_raised():
    result = extract_docx_text(b"not a zip archive")
    assert result["status"] == "error"
    assert result["reason"] == "invalid_docx_archive"
