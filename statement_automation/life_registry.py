from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .models import ExtractedStatement, ProcessingIssue
from .pipeline import RunResult

MONTHS = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}

FIO_LABEL_PATTERN = re.compile(r"ф\W*и\W*[о0]\W*", re.IGNORECASE)
PHONE_PATTERN = re.compile(r"(?<!\d)(?:\+?375\d{9}|80\d{9})(?!\d)")
NUMERIC_DATE_PATTERN = re.compile(r"(?<!\d)(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?!\d)")
_OCR_READERS: dict[tuple[str, ...], EasyOcrImageReader] = {}


@dataclass(frozen=True)
class CropBox:
    left: float
    top: float
    right: float
    bottom: float

    def to_pixels(self, width: int, height: int) -> tuple[int, int, int, int]:
        return (
            int(width * self.left),
            int(height * self.top),
            int(width * self.right),
            int(height * self.bottom),
        )


@dataclass(frozen=True)
class TemplateProfile:
    code: str
    match_any: list[str]
    name_box: CropBox
    phone_box: CropBox


@dataclass(frozen=True)
class ServiceTypeProfile:
    label: str
    patterns: list[str]


@dataclass(frozen=True)
class RegistryExportProfile:
    sheet_name: str
    data_start_row: int
    column_map: dict[str, str]
    headers: dict[str, str]


@dataclass(frozen=True)
class ResolvedRegistryLayout:
    sheet_name: str
    data_start_row: int
    column_map: dict[str, str]


@dataclass(frozen=True)
class LifeRegistryProfile:
    ocr_languages: list[str]
    registry_export: RegistryExportProfile
    service_types: list[ServiceTypeProfile]
    templates: dict[str, TemplateProfile]


@dataclass(frozen=True)
class OcrProcessingProfile:
    code: str
    label: str
    render_scale: float
    page_canvas_size: int | None = None


OCR_PROCESSING_PROFILES = {
    "accurate": OcrProcessingProfile(
        code="accurate",
        label="Точный",
        render_scale=2.0,
        page_canvas_size=1600,
    ),
    "fast": OcrProcessingProfile(
        code="fast",
        label="Быстрый",
        render_scale=1.6,
        page_canvas_size=1600,
    ),
    "turbo": OcrProcessingProfile(
        code="turbo",
        label="Турбо",
        render_scale=1.5,
        page_canvas_size=1500,
    ),
}


class EasyOcrImageReader:
    def __init__(self, languages: list[str]) -> None:
        try:
            import easyocr
            import numpy
        except ImportError as exc:
            raise RuntimeError(
                "Для режима life-registry нужны зависимости сканов. "
                "Установите `pip install -e .[scan]`."
            ) from exc

        self._easyocr = easyocr
        self._numpy = numpy
        self._reader = self._easyocr.Reader(languages, gpu=False, verbose=False)

    def read_lines(
        self,
        image: Any,
        paragraph: bool = True,
        canvas_size: int | None = None,
    ) -> list[str]:
        kwargs: dict[str, Any] = {
            "detail": 0,
            "paragraph": paragraph,
        }
        if canvas_size is not None:
            kwargs["canvas_size"] = canvas_size

        results = self._reader.readtext(
            self._numpy.array(image),
            **kwargs,
        )
        return [text.strip() for text in results if text and text.strip()]


def _get_cached_easyocr_reader(languages: list[str]) -> EasyOcrImageReader:
    key = tuple(languages)
    reader = _OCR_READERS.get(key)
    if reader is None:
        reader = EasyOcrImageReader(list(key))
        _OCR_READERS[key] = reader
    return reader


def get_default_life_profile_path() -> Path:
    return Path(__file__).resolve().parents[1] / "config" / "life_registry_profile.json"


def load_life_registry_profile(
    profile_path: str | Path | None = None,
) -> LifeRegistryProfile:
    path = Path(profile_path) if profile_path else get_default_life_profile_path()
    if not path.exists():
        raise FileNotFoundError(f"Не найден профиль life-registry: {path}")

    raw = json.loads(path.read_text(encoding="utf-8"))
    registry = raw["registry_export"]
    templates = {
        code: TemplateProfile(
            code=code,
            match_any=[_normalize_text(item) for item in data["match_any"]],
            name_box=CropBox(*data["name_box"]),
            phone_box=CropBox(*data["phone_box"]),
        )
        for code, data in raw["templates"].items()
    }
    service_types = [
        ServiceTypeProfile(
            label=item["label"],
            patterns=[_normalize_text(pattern) for pattern in item["patterns"]],
        )
        for item in raw["service_types"]
    ]

    return LifeRegistryProfile(
        ocr_languages=list(raw["ocr_languages"]),
        registry_export=RegistryExportProfile(
            sheet_name=registry["sheet_name"],
            data_start_row=int(registry["data_start_row"]),
            column_map={key: value for key, value in registry["column_map"].items()},
            headers={key: value for key, value in registry["headers"].items()},
        ),
        service_types=service_types,
        templates=templates,
    )


def process_life_registry_pdf(
    input_pdf: Path,
    output_xlsx: Path | None = None,
    profile_path: Path | None = None,
    template_workbook: Path | None = None,
    ocr_mode: str = "accurate",
) -> RunResult:
    profile, records = extract_life_registry_records(
        input_pdf=input_pdf,
        profile_path=profile_path,
        ocr_mode=ocr_mode,
    )

    output_path = output_xlsx or input_pdf.with_name(f"{input_pdf.stem}_registry.xlsx")
    export_life_registry_records(
        records=records,
        output_path=output_path,
        template_workbook=template_workbook,
        profile=profile,
    )

    review_items = sum(len(record.issues) for record in records)
    return RunResult(
        input_path=input_pdf,
        output_path=output_path,
        total_pages=len(records),
        total_statements=len(records),
        review_items=review_items,
    )


def extract_life_registry_records(
    input_pdf: Path,
    profile_path: Path | None = None,
    ocr_mode: str = "accurate",
) -> tuple[LifeRegistryProfile, list[ExtractedStatement]]:
    if not input_pdf.exists():
        raise FileNotFoundError(f"Не найден PDF-файл: {input_pdf}")

    if input_pdf.suffix.lower() != ".pdf":
        raise ValueError("Входной файл должен быть в формате PDF.")

    profile = load_life_registry_profile(profile_path)
    processing_profile = get_ocr_processing_profile(ocr_mode)
    reader = _get_cached_easyocr_reader(profile.ocr_languages)
    records: list[ExtractedStatement] = []

    try:
        import fitz
        from PIL import Image
    except ImportError as exc:
        raise RuntimeError(
            "Для режима life-registry нужны зависимости сканов. "
            "Установите `pip install -e .[scan]`."
        ) from exc

    document = fitz.open(str(input_pdf))
    for page_index in range(document.page_count):
        page = document.load_page(page_index)
        image = _render_page(
            page,
            fitz,
            Image,
            scale=processing_profile.render_scale,
        )
        page_lines = reader.read_lines(
            image,
            paragraph=False,
            canvas_size=processing_profile.page_canvas_size,
        )
        page_text = "\n".join(page_lines)

        template = _detect_template(page_text, profile)
        name = _extract_name_from_page_lines(page_lines, template)
        if not name:
            name = _extract_name(
                reader.read_lines(_crop_image(image, template.name_box), paragraph=False)
            )

        phone = _extract_phone_from_page_lines(page_lines)
        if not phone:
            phone = _extract_phone(
                reader.read_lines(_crop_image(image, template.phone_box), paragraph=False)
            )
        request_date = _extract_request_date(page_text, page_lines)
        service_type = _detect_service_type(page_text, profile)

        issues = _build_issues(name, phone, request_date, service_type)
        confidence = round(
            sum(
                1
                for value in (
                    bool(name),
                    bool(phone),
                    request_date is not None,
                    service_type != "Не определен",
                )
            )
            / 4,
            2,
        )

        fields = {
            "client_name": name,
            "request_date": request_date.isoformat() if request_date else "",
            "phone": phone,
        }
        records.append(
            ExtractedStatement(
                statement_id=f"ST-{page_index + 1:04d}",
                service_code=_slugify(service_type),
                service_type=service_type,
                fields=fields,
                source_pages=str(page_index + 1),
                confidence=confidence,
                issues=issues,
            )
        )

    return profile, records


def export_life_registry_records(
    records: list[ExtractedStatement],
    output_path: Path,
    template_workbook: Path | None = None,
    profile: LifeRegistryProfile | None = None,
    profile_path: Path | None = None,
) -> None:
    export_profile = profile or load_life_registry_profile(profile_path)
    _export_registry(
        records=records,
        output_path=output_path,
        profile=export_profile,
        template_workbook=template_workbook,
    )


def update_life_registry_record(
    record: ExtractedStatement,
    *,
    client_name: str,
    request_date_value: str,
    phone: str,
    service_type: str,
) -> ExtractedStatement:
    normalized_name = re.sub(r"\s+", " ", client_name).strip()
    normalized_phone = _normalize_phone_value(phone)
    parsed_date = _parse_request_date_value(request_date_value)
    normalized_service = re.sub(r"\s+", " ", service_type).strip() or "Не определен"
    issues = _build_issues(
        normalized_name,
        normalized_phone,
        parsed_date,
        normalized_service,
    )
    confidence = round(
        sum(
            1
            for value in (
                bool(normalized_name),
                bool(normalized_phone),
                parsed_date is not None,
                normalized_service != "Не определен",
            )
        )
        / 4,
        2,
    )
    return ExtractedStatement(
        statement_id=record.statement_id,
        service_code=_slugify(normalized_service),
        service_type=normalized_service,
        fields={
            **record.fields,
            "client_name": normalized_name,
            "request_date": parsed_date.isoformat() if parsed_date else "",
            "phone": normalized_phone,
        },
        source_pages=record.source_pages,
        confidence=confidence,
        issues=issues,
    )


def warmup_life_registry_reader(profile_path: Path | None = None) -> None:
    profile = load_life_registry_profile(profile_path)
    _get_cached_easyocr_reader(profile.ocr_languages)


def get_ocr_processing_profile(mode: str) -> OcrProcessingProfile:
    try:
        return OCR_PROCESSING_PROFILES[mode]
    except KeyError as exc:
        supported = ", ".join(sorted(OCR_PROCESSING_PROFILES))
        raise ValueError(f"Неизвестный OCR-режим `{mode}`. Доступно: {supported}.") from exc


def list_ocr_processing_profiles() -> list[OcrProcessingProfile]:
    return [
        OCR_PROCESSING_PROFILES["accurate"],
        OCR_PROCESSING_PROFILES["fast"],
        OCR_PROCESSING_PROFILES["turbo"],
    ]


def _render_page(
    page: Any,
    fitz_module: Any,
    image_module: Any,
    scale: float = 2.0,
) -> Any:
    pixmap = page.get_pixmap(matrix=fitz_module.Matrix(scale, scale), alpha=False)
    return image_module.frombytes("RGB", [pixmap.width, pixmap.height], pixmap.samples)


def _crop_image(image: Any, crop_box: CropBox) -> Any:
    return image.crop(crop_box.to_pixels(*image.size))


def _detect_template(page_text: str, profile: LifeRegistryProfile) -> TemplateProfile:
    normalized = _normalize_text(page_text)
    best_template = profile.templates["service_form"]
    best_hits = -1

    for template in profile.templates.values():
        hits = sum(1 for pattern in template.match_any if pattern in normalized)
        if hits > best_hits:
            best_template = template
            best_hits = hits

    return best_template


def _detect_service_type(page_text: str, profile: LifeRegistryProfile) -> str:
    normalized = _normalize_text(page_text)
    for service_type in profile.service_types:
        if any(pattern in normalized for pattern in service_type.patterns):
            return service_type.label
    return "Не определен"


def _extract_name(lines: list[str]) -> str:
    cleaned_lines: list[str] = []
    for line in lines:
        normalized = _normalize_text(line)
        if any(
            label in normalized
            for label in ("фамилия", "имя", "отчество", "фио", "бест", "zao")
        ):
            continue

        value = re.sub(r"[^A-Za-zА-Яа-яЁё\-\s]", " ", line)
        value = re.sub(r"\s+", " ", value).strip()
        if value:
            cleaned_lines.append(value)

    joined = " ".join(cleaned_lines)
    joined = re.sub(r"\s+", " ", joined).strip()
    alpha_only = re.sub(r"[^A-Za-zА-Яа-яЁё]", "", joined)
    if len(alpha_only) < 8 or len(joined.split()) < 2:
        return ""
    return joined


def _extract_name_from_page_lines(
    lines: list[str],
    template: TemplateProfile,
) -> str:
    normalized_lines = [_normalize_text(line) for line in lines]

    if template.code == "service_form":
        parts: list[str] = []
        for label in ("фамилия", "имя", "отчество"):
            index = _find_line_index(normalized_lines, label)
            if index == -1:
                continue
            value = _next_value_after_label(lines, normalized_lines, index + 1)
            if value:
                parts.append(value)

        candidate = " ".join(parts).strip()
        if _is_valid_name(candidate):
            return candidate

    fio_index = _find_fio_line_index(lines)
    if fio_index == -1:
        return ""

    parts: list[str] = []
    same_line = _clean_name_fragment(_strip_fio_label(lines[fio_index]))
    if same_line:
        parts.append(same_line)

    for index in range(fio_index + 1, min(len(lines), fio_index + 5)):
        normalized = normalized_lines[index]
        if _is_name_stop_line(normalized):
            break
        candidate = _clean_name_fragment(lines[index])
        if candidate:
            parts.append(candidate)

    candidate = " ".join(parts).strip()
    if _is_valid_name(candidate):
        return candidate
    return ""


def _extract_phone(lines: list[str]) -> str:
    for line in lines:
        numbers = _extract_phone_numbers(line)
        if numbers:
            return numbers[0]
    return ""


def _extract_phone_from_page_lines(lines: list[str]) -> str:
    normalized_lines = [_normalize_text(line) for line in lines]

    for index in range(len(lines)):
        if _is_contact_phone_label(normalized_lines, index):
            labeled_phone = _extract_phone_in_window(lines, index, window_size=4)
            if labeled_phone:
                return labeled_phone

    search_start = _find_person_block_start_index(lines)
    if search_start == -1:
        search_start = 0

    for line in lines[search_start:]:
        numbers = _extract_phone_numbers(line)
        if numbers:
            return numbers[0]
    return ""


def _extract_request_date(page_text: str, page_lines: list[str] | None = None) -> date | None:
    normalized = _normalize_text(page_text)
    matches = list(
        re.finditer(
        r"[«\"]?\s*(\d{1,2})\D{0,3}(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)\s*(20\d{2})",
        normalized,
    )
    )
    found_dates: list[date] = []
    for match in matches:
        parsed = _build_date(int(match.group(1)), MONTHS[match.group(2)], int(match.group(3)))
        if parsed is not None:
            found_dates.append(parsed)

    if found_dates:
        return max(found_dates)

    if page_lines:
        line_dates = _extract_numeric_dates_near_request_labels(page_lines)
        if line_dates:
            return max(line_dates)

    return None


def _build_issues(
    name: str,
    phone: str,
    request_date: date | None,
    service_type: str,
) -> list[ProcessingIssue]:
    issues: list[ProcessingIssue] = []
    if not name:
        issues.append(
            ProcessingIssue(
                level="warning",
                code="missing_name",
                message="Не удалось извлечь Ф.И.О.",
            )
        )
    if not phone:
        issues.append(
            ProcessingIssue(
                level="warning",
                code="missing_phone",
                message="Не удалось извлечь номер телефона.",
            )
        )
    if request_date is None:
        issues.append(
            ProcessingIssue(
                level="warning",
                code="missing_date",
                message="Не удалось извлечь дату оформления.",
            )
        )
    if service_type == "Не определен":
        issues.append(
            ProcessingIssue(
                level="warning",
                code="unknown_service",
                message="Не удалось определить вид услуги.",
            )
        )
    return issues


def _export_registry(
    records: list[ExtractedStatement],
    output_path: Path,
    profile: LifeRegistryProfile,
    template_workbook: Path | None = None,
) -> None:
    if template_workbook:
        workbook = load_workbook(template_workbook)
        layout = resolve_registry_layout(workbook, profile, prefer_first_sheet=True)
        worksheet = workbook[layout.sheet_name]
        _clear_sheet_data(worksheet, layout)
        _fill_registry_rows(worksheet, records, layout)
        _clear_duplicate_registry_sheets(workbook, profile, keep_sheet_name=layout.sheet_name)
        workbook.active = workbook.worksheets.index(worksheet)
        _upsert_review_sheet(workbook, records)
    else:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = profile.registry_export.sheet_name
        headers_in_order = list(profile.registry_export.headers.keys())
        worksheet.append([profile.registry_export.headers[key] for key in headers_in_order])
        _style_header(worksheet)

        for record in records:
            worksheet.append(
                [
                    record.fields.get("client_name", ""),
                    _date_from_iso(record.fields.get("request_date", "")),
                    record.fields.get("phone", ""),
                    record.service_type,
                ]
            )

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        _autofit(worksheet)
        _add_review_sheet(workbook, records)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def resolve_registry_layout(
    workbook: Workbook,
    profile: LifeRegistryProfile,
    prefer_first_sheet: bool = False,
) -> ResolvedRegistryLayout:
    expected_headers = {
        field_name: _normalize_text(header)
        for field_name, header in profile.registry_export.headers.items()
    }

    candidate_sheets = workbook.worksheets[:1] if prefer_first_sheet else workbook.worksheets
    for worksheet in candidate_sheets:
        layout = _build_registry_layout_from_sheet(worksheet, expected_headers)
        if layout is not None:
            return layout

    if not prefer_first_sheet and profile.registry_export.sheet_name in workbook.sheetnames:
        return ResolvedRegistryLayout(
            sheet_name=profile.registry_export.sheet_name,
            data_start_row=profile.registry_export.data_start_row,
            column_map=dict(profile.registry_export.column_map),
        )

    if prefer_first_sheet:
        raise ValueError(
            "На первом листе шаблона не найдены колонки "
            "`Ф.И.О.`, `Дата оформления`, `Номер телефона`, `Вид услуги`."
        )

    raise ValueError(
        "Не удалось найти в шаблоне лист с колонками "
        "`Ф.И.О.`, `Дата оформления`, `Номер телефона`, `Вид услуги`."
    )


def _build_registry_layout_from_sheet(
    worksheet: Worksheet,
    expected_headers: dict[str, str],
) -> ResolvedRegistryLayout | None:
    found_headers = _find_registry_headers(worksheet, expected_headers)
    if len(found_headers) != len(expected_headers):
        return None

    header_row = max(row for row, _ in found_headers.values())
    data_start_row = header_row + (2 if _row_has_values(worksheet, header_row + 1) else 1)
    column_map = {
        field_name: get_column_letter(column)
        for field_name, (_, column) in found_headers.items()
    }
    return ResolvedRegistryLayout(
        sheet_name=worksheet.title,
        data_start_row=data_start_row,
        column_map=column_map,
    )


def _find_registry_headers(
    worksheet: Worksheet,
    expected_headers: dict[str, str],
) -> dict[str, tuple[int, int]]:
    found: dict[str, tuple[int, int]] = {}
    for row in worksheet.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            normalized_value = _normalize_text(str(cell.value))
            for field_name, expected in expected_headers.items():
                if field_name in found:
                    continue
                if normalized_value == expected:
                    found[field_name] = (cell.row, cell.column)
    return found


def _row_has_values(worksheet: Worksheet, row_number: int) -> bool:
    if row_number > worksheet.max_row:
        return False
    return any(
        worksheet.cell(row=row_number, column=column).value not in (None, "")
        for column in range(1, worksheet.max_column + 1)
    )


def _clear_sheet_data(sheet: Worksheet, layout: ResolvedRegistryLayout) -> None:
    stop_row = _find_data_stop_row(sheet, layout)
    if stop_row < layout.data_start_row:
        return

    write_columns = {
        column_index_from_string(column_letter)
        for column_letter in layout.column_map.values()
    }
    for row in range(layout.data_start_row, stop_row + 1):
        for column in write_columns:
            sheet.cell(row=row, column=column).value = None


def _find_data_stop_row(sheet: Worksheet, layout: ResolvedRegistryLayout) -> int:
    write_columns = {
        column_index_from_string(column_letter)
        for column_letter in layout.column_map.values()
    }

    last_clearable_row = layout.data_start_row - 1
    for row in range(layout.data_start_row, sheet.max_row + 1):
        row_has_values = False
        row_has_non_target_values = False
        for column in range(1, sheet.max_column + 1):
            value = sheet.cell(row=row, column=column).value
            if value in (None, ""):
                continue
            row_has_values = True
            if column not in write_columns:
                row_has_non_target_values = True
                break

        if row_has_non_target_values:
            break
        if row_has_values:
            last_clearable_row = row

    return last_clearable_row


def _clear_duplicate_registry_sheets(
    workbook: Workbook,
    profile: LifeRegistryProfile,
    keep_sheet_name: str,
) -> None:
    expected_headers = {
        field_name: _normalize_text(header)
        for field_name, header in profile.registry_export.headers.items()
    }
    for worksheet in workbook.worksheets:
        if worksheet.title == keep_sheet_name:
            continue
        layout = _build_registry_layout_from_sheet(worksheet, expected_headers)
        if layout is None:
            continue
        _clear_sheet_data(worksheet, layout)


def _fill_registry_rows(
    sheet: Worksheet,
    records: list[ExtractedStatement],
    export_profile: RegistryExportProfile | ResolvedRegistryLayout,
) -> None:
    for offset, record in enumerate(records):
        row = export_profile.data_start_row + offset
        for field_name, column_letter in export_profile.column_map.items():
            if field_name == "service_type":
                value = record.service_type
            elif field_name == "request_date":
                value = _date_from_iso(record.fields.get("request_date", ""))
            else:
                value = record.fields.get(field_name, "")
            sheet[f"{column_letter}{row}"] = value


def _upsert_review_sheet(workbook: Workbook, records: list[ExtractedStatement]) -> None:
    if "review_auto" in workbook.sheetnames:
        existing = workbook["review_auto"]
        workbook.remove(existing)
    _add_review_sheet(workbook, records)


def _add_review_sheet(workbook: Workbook, records: list[ExtractedStatement]) -> None:
    sheet = workbook.create_sheet("review_auto")
    sheet.append(["statement_id", "page", "level", "code", "message"])
    _style_header(sheet)

    for record in records:
        for issue in record.issues:
            sheet.append(
                [
                    record.statement_id,
                    record.source_pages,
                    issue.level,
                    issue.code,
                    issue.message,
                ]
            )

    if sheet.max_row == 1:
        sheet.append(["", "", "info", "no_issues", "Ошибок и предупреждений не найдено."])

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    _autofit(sheet)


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


def _date_from_iso(value: object) -> date | str:
    if not value or not isinstance(value, str):
        return ""
    return date.fromisoformat(value)


def _normalize_text(text: str) -> str:
    normalized = text.lower().replace("ё", "е")
    normalized = normalized.replace("«", " ").replace("»", " ")
    normalized = normalized.replace("_", " ").replace("/", " ")
    normalized = normalized.replace("`", " ").replace("’", " ")
    normalized = re.sub(r"\s+", " ", normalized)
    return normalized.strip()


def _compact_text(text: str) -> str:
    compact = _normalize_text(text).replace("0", "о")
    compact = re.sub(r"[^a-zа-я0-9]+", "", compact)
    return compact


def _slugify(value: str) -> str:
    slug = _normalize_text(value)
    slug = re.sub(r"[^a-zа-я0-9]+", "_", slug)
    return slug.strip("_") or "unknown"


def _find_line_index(lines: list[str], label: str) -> int:
    for index, line in enumerate(lines):
        if label in line:
            return index
    return -1


def _find_fio_line_index(lines: list[str]) -> int:
    for index, line in enumerate(lines):
        if "фио" in _compact_text(line):
            return index
    return -1


def _find_person_block_start_index(lines: list[str]) -> int:
    fio_index = _find_fio_line_index(lines)
    surname_index = _find_line_index([_normalize_text(line) for line in lines], "фамилия")
    indices = [index for index in (fio_index, surname_index) if index != -1]
    if not indices:
        return -1
    return min(indices)


def _next_value_after_label(
    lines: list[str],
    normalized_lines: list[str],
    start_index: int,
) -> str:
    for index in range(start_index, len(lines)):
        normalized = normalized_lines[index]
        if _is_name_stop_line(normalized):
            return ""
        candidate = _clean_name_fragment(lines[index])
        if candidate:
            return candidate
    return ""


def _clean_name_fragment(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-zА-Яа-яЁё\-\s]", " ", value)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if cleaned and _looks_like_name_fragment(cleaned):
        return cleaned
    return ""


def _is_name_stop_line(normalized: str) -> bool:
    stop_tokens = (
        "фамилия",
        "имя",
        "отчество",
        "паспорт",
        "выдан",
        "личный номер",
        "контакт",
        "телефон",
        "email",
        "e-mail",
        "заявление",
        "документ",
        "серия и номер",
        "срок действия",
        "адрес",
        "подпись",
        "пользователя",
        "специалист",
        "дата",
    )
    return any(token in normalized for token in stop_tokens)


def _is_valid_name(value: str) -> bool:
    alpha_only = re.sub(r"[^A-Za-zА-Яа-яЁё]", "", value)
    if len(alpha_only) < 8 or len(value.split()) < 2:
        return False

    normalized = _normalize_text(value)
    invalid_tokens = (
        "пункта",
        "продаж",
        "подпись",
        "заявления",
        "специалиста",
        "контактный",
        "телефон",
        "дата",
        "минск",
        "бест",
    )
    return not any(token in normalized for token in invalid_tokens)


def _looks_like_name_fragment(value: str) -> bool:
    normalized = _normalize_text(value)
    if any(
        token in normalized
        for token in (
            "пункта",
            "продаж",
            "подпись",
            "заявления",
            "специалиста",
            "контактный",
            "телефон",
            "дата",
            "паспорт",
            "минск",
            "бест",
        )
    ):
        return False
    return True


def _strip_fio_label(value: str) -> str:
    return FIO_LABEL_PATTERN.sub(" ", value)


def _extract_phone_numbers(value: str) -> list[str]:
    numbers: list[str] = []
    for match in PHONE_PATTERN.findall(value.replace(" ", "")):
        compact = re.sub(r"[^\d]", "", match)
        if compact.startswith("375") and len(compact) == 12:
            numbers.append(compact)
        elif compact.startswith("80") and len(compact) == 11:
            numbers.append(compact)
    return numbers


def _is_contact_phone_label(normalized_lines: list[str], index: int) -> bool:
    window = _compact_text(" ".join(normalized_lines[index : index + 4]))
    return "контакт" in window and "тел" in window


def _extract_phone_in_window(
    lines: list[str],
    start_index: int,
    window_size: int,
) -> str:
    for index in range(start_index, min(len(lines), start_index + window_size)):
        numbers = _extract_phone_numbers(lines[index])
        if numbers:
            return numbers[0]
    return ""


def _extract_numeric_dates_near_request_labels(lines: list[str]) -> list[date]:
    normalized_lines = [_normalize_text(line) for line in lines]
    labels = ("дата написания", "дата принятия")
    found_dates: list[date] = []

    for index, normalized in enumerate(normalized_lines):
        if not any(label in normalized for label in labels):
            continue

        window_start = max(0, index - 2)
        window_end = min(len(lines), index + 3)
        window_text = " ".join(lines[window_start:window_end])
        for day_raw, month_raw, year_raw in NUMERIC_DATE_PATTERN.findall(window_text):
            year = int(year_raw)
            if year < 100:
                year += 2000
            parsed = _build_date(int(day_raw), int(month_raw), year)
            if parsed is not None:
                found_dates.append(parsed)

    return found_dates


def _build_date(day: int, month: int, year: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _parse_request_date_value(value: str) -> date | None:
    text = value.strip()
    if not text:
        return None

    for parser in (date.fromisoformat,):
        try:
            return parser(text)
        except ValueError:
            continue

    numeric_match = NUMERIC_DATE_PATTERN.search(text)
    if numeric_match:
        year = int(numeric_match.group(3))
        if year < 100:
            year += 2000
        parsed = _build_date(
            int(numeric_match.group(1)),
            int(numeric_match.group(2)),
            year,
        )
        if parsed is not None:
            return parsed

    return _extract_request_date(text)


def _normalize_phone_value(value: str) -> str:
    numbers = _extract_phone_numbers(value)
    if numbers:
        return numbers[0]
    return re.sub(r"[^\d]", "", value)
