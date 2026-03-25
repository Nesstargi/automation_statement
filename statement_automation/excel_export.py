from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .models import ExtractedStatement, ProcessingIssue


def export_results(
    records: list[ExtractedStatement],
    document_issues: list[ProcessingIssue],
    output_path: Path,
    columns: list[str],
) -> None:
    workbook = Workbook()
    statements_sheet = workbook.active
    statements_sheet.title = "statements"

    statements_sheet.append(columns)
    _style_header(statements_sheet)

    for record in records:
        statements_sheet.append(record.to_row(columns))

    if statements_sheet.max_row > 1:
        statements_sheet.auto_filter.ref = statements_sheet.dimensions
    statements_sheet.freeze_panes = "A2"
    _autofit(statements_sheet)

    review_sheet = workbook.create_sheet("review")
    review_headers = ["statement_id", "source_pages", "level", "code", "message"]
    review_sheet.append(review_headers)
    _style_header(review_sheet)

    for record in records:
        for issue in record.issues:
            review_sheet.append(
                [
                    record.statement_id,
                    record.source_pages,
                    issue.level,
                    issue.code,
                    issue.message,
                ]
            )

    for issue in document_issues:
        review_sheet.append(["", "", issue.level, issue.code, issue.message])

    if review_sheet.max_row == 1:
        review_sheet.append(["", "", "info", "no_issues", "Ошибок и предупреждений не найдено."])

    if review_sheet.max_row > 1:
        review_sheet.auto_filter.ref = review_sheet.dimensions
    review_sheet.freeze_panes = "A2"
    _autofit(review_sheet)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def _style_header(sheet: Worksheet) -> None:
    fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    font = Font(bold=True)

    for cell in sheet[1]:
        cell.fill = fill
        cell.font = font


def _autofit(sheet: Worksheet) -> None:
    for column_cells in sheet.columns:
        values = [str(cell.value) for cell in column_cells if cell.value is not None]
        max_length = max((len(value) for value in values), default=10)
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(
            max(max_length + 2, 12),
            60,
        )
