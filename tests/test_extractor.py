from __future__ import annotations

import unittest

from statement_automation.config import load_config
from statement_automation.extractors import RuleBasedExtractor
from statement_automation.models import PageText, StatementChunk


class RuleBasedExtractorTests(unittest.TestCase):
    def setUp(self) -> None:
        self.config = load_config()
        self.extractor = RuleBasedExtractor(self.config)

    def test_extracts_typical_statement_fields(self) -> None:
        text = """
        Заявление на подключение
        ФИО: Иванов Иван Иванович
        Номер договора: D-12345
        Дата заявления: 15.03.2026
        Адрес: г. Москва, ул. Ленина, д. 1
        Телефон: +7 999 123-45-67
        """
        statement = StatementChunk(
            statement_id="ST-0001",
            pages=[PageText(page_number=1, text=text)],
            text=text,
        )

        result = self.extractor.extract(statement)

        self.assertEqual(result.service_code, "new_connection")
        self.assertEqual(result.service_type, "Подключение")
        self.assertEqual(result.fields["client_name"], "Иванов Иван Иванович")
        self.assertEqual(result.fields["contract_number"], "D-12345")
        self.assertEqual(result.fields["request_date"], "15.03.2026")
        self.assertEqual(result.source_pages, "1")

    def test_marks_unknown_service_when_keywords_do_not_match(self) -> None:
        text = """
        Документ без понятного типа услуги
        ФИО: Петров Петр Петрович
        Дата заявления: 01.03.2026
        """
        statement = StatementChunk(
            statement_id="ST-0002",
            pages=[PageText(page_number=2, text=text)],
            text=text,
        )

        result = self.extractor.extract(statement)

        self.assertEqual(result.service_code, "unknown")
        self.assertTrue(any(issue.code == "unknown_service" for issue in result.issues))


if __name__ == "__main__":
    unittest.main()
