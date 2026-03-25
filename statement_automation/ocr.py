from __future__ import annotations

from pathlib import Path


class OcrDependencyError(RuntimeError):
    pass


class TesseractOcrEngine:
    def __init__(self, language: str = "rus+eng") -> None:
        try:
            from pdf2image import convert_from_path
            import pytesseract
        except ImportError as exc:
            raise OcrDependencyError(
                "OCR не готов к работе. Установите зависимости `pip install -e .[ocr]` "
                "и убедитесь, что установлен Poppler и Tesseract."
            ) from exc

        self._convert_from_path = convert_from_path
        self._pytesseract = pytesseract
        self.language = language

    def extract_page(self, pdf_path: Path, page_number: int) -> str:
        images = self._convert_from_path(
            str(pdf_path),
            first_page=page_number,
            last_page=page_number,
        )
        if not images:
            return ""
        return self._pytesseract.image_to_string(images[0], lang=self.language).strip()


def build_ocr_engine(enable_ocr: bool) -> TesseractOcrEngine | None:
    if not enable_ocr:
        return None
    return TesseractOcrEngine()
