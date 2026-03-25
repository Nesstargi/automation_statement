from __future__ import annotations

import re

from .models import PageText, StatementChunk


def segment_statements(
    pages: list[PageText],
    start_patterns: list[str],
) -> list[StatementChunk]:
    non_empty_pages = [page for page in pages if page.text.strip()]
    if not non_empty_pages:
        return []

    patterns = [re.compile(pattern) for pattern in start_patterns]
    chunks: list[StatementChunk] = []
    current_pages: list[PageText] = []

    for page in non_empty_pages:
        is_start = any(pattern.search(page.text) for pattern in patterns) if patterns else True
        if current_pages and is_start:
            chunks.append(_build_chunk(current_pages, len(chunks) + 1))
            current_pages = [page]
            continue

        current_pages.append(page)

    if current_pages:
        chunks.append(_build_chunk(current_pages, len(chunks) + 1))

    return chunks


def _build_chunk(pages: list[PageText], index: int) -> StatementChunk:
    statement_id = f"ST-{index:04d}"
    text = "\n\n".join(page.text for page in pages)
    return StatementChunk(statement_id=statement_id, pages=list(pages), text=text)
