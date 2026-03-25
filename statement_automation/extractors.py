from __future__ import annotations

import re

from .config import AppConfig, ServiceTypeConfig
from .models import ExtractedStatement, ProcessingIssue, StatementChunk


class RuleBasedExtractor:
    def __init__(self, config: AppConfig) -> None:
        self.config = config

    def extract(self, statement: StatementChunk) -> ExtractedStatement:
        service_code, service_label, service_score = self._detect_service_type(statement.text)
        fields = self._extract_fields(self.config.global_field_patterns, statement.text)

        service_config = self.config.service_types.get(service_code)
        if service_config is not None:
            fields.update(self._extract_fields(service_config.field_patterns, statement.text))

        issues = self._build_issues(fields, service_code)
        confidence = self._calculate_confidence(fields, service_score)

        return ExtractedStatement(
            statement_id=statement.statement_id,
            service_code=service_code,
            service_type=service_label,
            fields=fields,
            source_pages=_format_page_range([page.page_number for page in statement.pages]),
            confidence=confidence,
            issues=issues,
        )

    def _detect_service_type(self, text: str) -> tuple[str, str, float]:
        lowered_text = text.lower()
        best_code = "unknown"
        best_label = "Не определен"
        best_score = 0.0

        for code, service in self.config.service_types.items():
            score = _score_keywords(lowered_text, service)
            if score > best_score:
                best_code = code
                best_label = service.label
                best_score = score

        return best_code, best_label, best_score

    def _extract_fields(
        self,
        pattern_map: dict[str, list[str]],
        text: str,
    ) -> dict[str, str]:
        extracted: dict[str, str] = {}
        for field_name, patterns in pattern_map.items():
            value = _find_first_match(patterns, text)
            if value:
                extracted[field_name] = value
        return extracted

    def _build_issues(
        self,
        fields: dict[str, str],
        service_code: str,
    ) -> list[ProcessingIssue]:
        issues: list[ProcessingIssue] = []

        if service_code == "unknown":
            issues.append(
                ProcessingIssue(
                    level="warning",
                    code="unknown_service",
                    message="Не удалось определить тип услуги.",
                )
            )

        for required_field in self.config.required_fields:
            if not fields.get(required_field):
                issues.append(
                    ProcessingIssue(
                        level="warning",
                        code="missing_field",
                        message=f"Не найдено обязательное поле: {required_field}.",
                    )
                )

        if not fields:
            issues.append(
                ProcessingIssue(
                    level="error",
                    code="empty_statement",
                    message="Не удалось извлечь ни одного поля из заявления.",
                )
            )

        return issues

    def _calculate_confidence(
        self,
        fields: dict[str, str],
        service_score: float,
    ) -> float:
        required_found = sum(1 for field in self.config.required_fields if fields.get(field))
        required_score = required_found / max(len(self.config.required_fields), 1)
        field_score = len(fields) / max(len(self.config.excel_columns) - 4, 1)
        total_score = (0.55 * required_score) + (0.35 * service_score) + (0.10 * field_score)
        return round(min(total_score, 1.0), 2)


def _score_keywords(text: str, service: ServiceTypeConfig) -> float:
    if not service.keywords:
        return 0.0
    hits = sum(1 for keyword in service.keywords if keyword.lower() in text)
    return hits / len(service.keywords)


def _find_first_match(patterns: list[str], text: str) -> str | None:
    for pattern in patterns:
        match = re.search(pattern, text)
        if not match:
            continue

        if "value" in match.groupdict():
            raw_value = match.group("value")
        elif match.groups():
            raw_value = match.group(1)
        else:
            raw_value = match.group(0)

        value = re.sub(r"\s+", " ", raw_value).strip(" \t:;-")
        if value:
            return value

    return None


def _format_page_range(page_numbers: list[int]) -> str:
    if not page_numbers:
        return ""

    ranges: list[str] = []
    start = page_numbers[0]
    previous = page_numbers[0]

    for page_number in page_numbers[1:]:
        if page_number == previous + 1:
            previous = page_number
            continue

        ranges.append(_range_to_text(start, previous))
        start = page_number
        previous = page_number

    ranges.append(_range_to_text(start, previous))
    return ", ".join(ranges)


def _range_to_text(start: int, end: int) -> str:
    if start == end:
        return str(start)
    return f"{start}-{end}"
