from __future__ import annotations

import unittest
from datetime import date

from openpyxl import Workbook

from statement_automation.life_registry import (
    _detect_service_type,
    _extract_name_from_page_lines,
    _extract_phone_from_page_lines,
    _extract_request_date,
    get_ocr_processing_profile,
    load_life_registry_profile,
    resolve_registry_layout,
)


class LifeRegistryTests(unittest.TestCase):
    def setUp(self) -> None:
        self.profile = load_life_registry_profile()

    def test_detects_tariff_change_service(self) -> None:
        text = "ЗАЯВЛЕНИЕ Прошу изменить тарифный план с Безлимит Ультра на Безлимит Стандарт."
        service = _detect_service_type(text, self.profile)
        self.assertEqual(service, "Смена тарифа")

    def test_detects_passport_update_service(self) -> None:
        text = "Прошу по всем заключенным договорам актуализировать персональные данные согласно указанным в заявлении."
        service = _detect_service_type(text, self.profile)
        self.assertEqual(service, "Изменение паспортных данных")

    def test_detects_number_replacement_service(self) -> None:
        text = "Заявление на замену номера. Прошу заменить номер 375259712841 на номер 375257111255."
        service = _detect_service_type(text, self.profile)
        self.assertEqual(service, "Замена номера")

    def test_fast_ocr_profile_uses_smaller_render_scale(self) -> None:
        processing_profile = get_ocr_processing_profile("fast")
        self.assertEqual(processing_profile.code, "fast")
        self.assertLess(processing_profile.render_scale, 2.0)

    def test_turbo_ocr_profile_is_more_aggressive_than_fast(self) -> None:
        fast_profile = get_ocr_processing_profile("fast")
        turbo_profile = get_ocr_processing_profile("turbo")
        self.assertEqual(turbo_profile.code, "turbo")
        self.assertLess(turbo_profile.render_scale, fast_profile.render_scale)

    def test_parses_russian_date_from_ocr_text(self) -> None:
        parsed = _extract_request_date("Дата написания заявления абонентом 20 марта 2026г")
        self.assertEqual(parsed, date(2026, 3, 20))

    def test_prefers_latest_statement_date_when_page_has_passport_date(self) -> None:
        parsed = _extract_request_date(
            "Паспорт выдан 14 апреля 2010. Дата написания заявления 13 марта 2026г."
        )
        self.assertEqual(parsed, date(2026, 3, 13))

    def test_does_not_extract_phone_from_long_contract_number(self) -> None:
        phone = _extract_phone_from_page_lines(
            ["893750301243214936", "375259959659", "2024"]
        )
        self.assertEqual(phone, "375259959659")

    def test_prefers_customer_phone_after_contact_label(self) -> None:
        phone = _extract_phone_from_page_lines(
            [
                "Конт: Тел.",
                "375255004035",
                "Ф И.О",
                "Вишняков Антон Александрович",
                "контактный",
                "телефон",
                "+375296902962",
                "Ng тел",
                "375259712841",
            ]
        )
        self.assertEqual(phone, "375296902962")

    def test_extracts_phone_when_contact_label_is_split_by_ocr_noise(self) -> None:
        phone = _extract_phone_from_page_lines(
            [
                "Фамилия",
                "Левковец",
                "контактный",
                "Пполяж",
                "телефон",
                "Ng тел:",
                "375256425320",
            ]
        )
        self.assertEqual(phone, "375256425320")

    def test_extracts_name_from_fio_label_with_zero_ocr(self) -> None:
        template = self.profile.templates["passport_form"]
        name = _extract_name_from_page_lines(
            [
                "ЗАО <БеСТ>",
                "Ф И.0",
                "Михайлов Виктор",
                "Александрович",
                "личный номер",
            ],
            template,
        )
        self.assertEqual(name, "Михайлов Виктор Александрович")

    def test_prefers_first_sheet_when_it_contains_registry_headers(self) -> None:
        workbook = Workbook()
        first = workbook.active
        first.title = "Первый"
        first["D10"] = "Ф.И.О."
        first["I10"] = "Дата оформления"
        first["J10"] = "Номер телефона"
        first["K10"] = "Вид услуги"
        first["E11"] = "принят"

        second = workbook.create_sheet("Второй")
        second["C1"] = "Ф.И.О."
        second["H1"] = "Дата оформления"
        second["I1"] = "Номер телефона"
        second["J1"] = "Вид услуги"

        layout = resolve_registry_layout(workbook, self.profile)

        self.assertEqual(layout.sheet_name, "Первый")
        self.assertEqual(layout.data_start_row, 12)
        self.assertEqual(layout.column_map["client_name"], "D")
        self.assertEqual(layout.column_map["request_date"], "I")


if __name__ == "__main__":
    unittest.main()
