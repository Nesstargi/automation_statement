from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .config import load_config
from .excel_export import export_results
from .extractors import RuleBasedExtractor
from .models import ProcessingIssue
from .ocr import build_ocr_engine
from .pdf_reader import extract_pdf_pages
from .segmentation import segment_statements


@dataclass(slots=True)
class RunResult:
    input_path: Path
    output_path: Path
    total_pages: int
    total_statements: int
    review_items: int


def process_pdf(
    input_pdf: Path,
    output_xlsx: Path | None = None,
    config_path: Path | None = None,
    enable_ocr: bool = False,
) -> RunResult:
    if not input_pdf.exists():
        raise FileNotFoundError(f"Не найден PDF-файл: {input_pdf}")

    if input_pdf.suffix.lower() != ".pdf":
        raise ValueError("Входной файл должен быть в формате PDF.")

    output_path = output_xlsx or input_pdf.with_name(f"{input_pdf.stem}_output.xlsx")
    config = load_config(config_path)
    ocr_engine = build_ocr_engine(enable_ocr)

    pages, document_issues = extract_pdf_pages(input_pdf, ocr_engine=ocr_engine)
    statements = segment_statements(pages, config.statement_start_patterns)

    extractor = RuleBasedExtractor(config)
    records = [extractor.extract(statement) for statement in statements]

    if not records:
        document_issues.append(
            ProcessingIssue(
                level="error",
                code="no_statements",
                message="Не удалось выделить ни одного заявления из PDF.",
            )
        )

    export_results(
        records=records,
        document_issues=document_issues,
        output_path=output_path,
        columns=config.excel_columns,
    )

    review_items = len(document_issues) + sum(len(record.issues) for record in records)
    return RunResult(
        input_path=input_pdf,
        output_path=output_path,
        total_pages=len(pages),
        total_statements=len(records),
        review_items=review_items,
    )
