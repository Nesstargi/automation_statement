from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Sequence

from .life_registry import list_ocr_processing_profiles, process_life_registry_pdf
from .pipeline import process_pdf


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Обрабатывает PDF с заявлениями и формирует Excel."
    )
    parser.add_argument("input_pdf", help="Путь к входному PDF-файлу")
    parser.add_argument(
        "--output",
        help="Путь к итоговому Excel. По умолчанию создается рядом с PDF.",
    )
    parser.add_argument(
        "--config",
        help="Путь к JSON-конфигу с правилами извлечения",
    )
    parser.add_argument(
        "--mode",
        choices=["generic", "life-registry"],
        default="generic",
        help="Режим обработки PDF",
    )
    parser.add_argument(
        "--profile",
        help="Путь к JSON-профилю для специализированного режима",
    )
    parser.add_argument(
        "--template-workbook",
        help="Путь к Excel-шаблону реестра для режима life-registry",
    )
    parser.add_argument(
        "--ocr-mode",
        choices=[profile.code for profile in list_ocr_processing_profiles()],
        default="fast",
        help="Профиль OCR для режима life-registry",
    )
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="Включить OCR для страниц без извлекаемого текста",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        if args.mode == "life-registry":
            result = process_life_registry_pdf(
                input_pdf=Path(args.input_pdf),
                output_xlsx=Path(args.output) if args.output else None,
                profile_path=Path(args.profile) if args.profile else None,
                template_workbook=Path(args.template_workbook)
                if args.template_workbook
                else None,
                ocr_mode=args.ocr_mode,
            )
        else:
            result = process_pdf(
                input_pdf=Path(args.input_pdf),
                output_xlsx=Path(args.output) if args.output else None,
                config_path=Path(args.config) if args.config else None,
                enable_ocr=args.ocr,
            )
    except Exception as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1

    print(f"Готово. Excel сохранен в: {result.output_path}")
    print(f"Страниц обработано: {result.total_pages}")
    print(f"Заявлений выделено: {result.total_statements}")
    print(f"Строк для ручной проверки: {result.review_items}")
    return 0
