from __future__ import annotations

from pathlib import Path

from pypdf import PdfReader

from .models import PageText, ProcessingIssue


def extract_pdf_pages(
    pdf_path: Path,
    ocr_engine: object | None = None,
) -> tuple[list[PageText], list[ProcessingIssue]]:
    reader = PdfReader(str(pdf_path))
    pages: list[PageText] = []
    issues: list[ProcessingIssue] = []

    for index, page in enumerate(reader.pages, start=1):
        text = (page.extract_text() or "").strip()
        used_ocr = False

        if not text and ocr_engine is not None:
            text = ocr_engine.extract_page(pdf_path, index).strip()
            used_ocr = True

        pages.append(PageText(page_number=index, text=text, used_ocr=used_ocr))

        if not text:
            issues.append(
                ProcessingIssue(
                    level="warning",
                    code="empty_page",
                    message=f"Страница {index}: не удалось извлечь текст.",
                )
            )

    return pages, issues
