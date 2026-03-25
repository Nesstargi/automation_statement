from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(slots=True)
class PageText:
    page_number: int
    text: str
    used_ocr: bool = False


@dataclass(slots=True)
class StatementChunk:
    statement_id: str
    pages: list[PageText]
    text: str


@dataclass(slots=True)
class ProcessingIssue:
    level: str
    code: str
    message: str


@dataclass(slots=True)
class ExtractedStatement:
    statement_id: str
    service_code: str
    service_type: str
    fields: dict[str, str]
    source_pages: str
    confidence: float
    issues: list[ProcessingIssue] = field(default_factory=list)

    def to_row(self, columns: list[str]) -> list[str | float]:
        row = {
            "statement_id": self.statement_id,
            "service_code": self.service_code,
            "service_type": self.service_type,
            "source_pages": self.source_pages,
            "confidence": self.confidence,
            **self.fields,
        }
        return [row.get(column, "") for column in columns]
