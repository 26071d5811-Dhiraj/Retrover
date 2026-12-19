"""PDF inspection and page-indexed text extraction using PyMuPDF (fitz)."""

from dataclasses import dataclass
import fitz


@dataclass
class ParsedPDF:
    """Metadata and page-tagged text extracted from a research paper PDF."""

    filename: str
    page_count: int
    pdf_bytes: bytes
    page_indexed_text: str
    is_scanned_likely: bool
    pdf_title_meta: str


def parse_pdf_bytes(pdf_bytes: bytes, filename: str = "paper.pdf") -> ParsedPDF:
    """Validate a PDF from bytes and extract page-tagged text for citations/fallback."""
    if not pdf_bytes:
        raise ValueError("Uploaded PDF file is empty.")

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        page_count = doc.page_count
        if page_count == 0:
            raise ValueError("Uploaded PDF contains 0 pages.")

        meta = doc.metadata or {}
        pdf_title_meta = (meta.get("title") or "").strip()

        pages_text: list[str] = []
        total_chars = 0
        for idx in range(page_count):
            page = doc.load_page(idx)
            text = page.get_text("text").strip()
            total_chars += len(text)
            pages_text.append(f"--- [PAGE {idx + 1}] ---\n{text}")

        is_scanned_likely = (total_chars / max(page_count, 1)) < 120
        page_indexed_text = "\n\n".join(pages_text)

        return ParsedPDF(
            filename=filename,
            page_count=page_count,
            pdf_bytes=pdf_bytes,
            page_indexed_text=page_indexed_text,
            is_scanned_likely=is_scanned_likely,
            pdf_title_meta=pdf_title_meta,
        )
    finally:
        doc.close()
