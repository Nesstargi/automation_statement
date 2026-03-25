from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

import statement_automation.web as web_module
from statement_automation.web import create_app


class WebAppTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temp_dir = tempfile.TemporaryDirectory()
        self._original_artifacts_dir = web_module.ARTIFACTS_DIR
        web_module.ARTIFACTS_DIR = Path(self._temp_dir.name) / "web_runs"
        web_module.ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)
        self.app = create_app()
        self.client = self.app.test_client()

    def tearDown(self) -> None:
        web_module.ARTIFACTS_DIR = self._original_artifacts_dir
        self._temp_dir.cleanup()

    def test_index_page_is_available(self) -> None:
        response = self.client.get("/")
        body = response.get_data(as_text=True)
        self.assertEqual(response.status_code, 200)
        self.assertIn("Загрузка заявлений", body)
        self.assertIn("Профиль OCR", body)
        self.assertIn("value=\"turbo\"", body)
        self.assertNotIn("generic", body)
        self.assertNotIn("Использовать OCR для generic-режима", body)

    def test_missing_run_returns_404(self) -> None:
        response = self.client.get("/download/does-not-exist")
        self.assertEqual(response.status_code, 404)

    def test_download_uses_template_filename(self) -> None:
        run_dir = self._create_life_run(
            run_id="download-run",
            records=[],
            output_name="Реестр лайф.xlsx",
        )
        (run_dir / "Реестр лайф.xlsx").write_bytes(b"demo")

        response = self.client.get("/download/download-run")

        self.assertEqual(response.status_code, 200)
        disposition = response.headers["Content-Disposition"]
        self.assertIn("filename*=UTF-8''", disposition)
        self.assertIn("%D0%A0%D0%B5%D0%B5%D1%81%D1%82%D1%80%20%D0%BB%D0%B0%D0%B9%D1%84.xlsx", disposition)
        response.close()

    def test_result_page_renders_editable_life_preview(self) -> None:
        self._create_life_run(
            run_id="life-run",
            records=[
                {
                    "statement_id": "ST-0001",
                    "service_code": "zamena_sim",
                    "service_type": "Замена сим",
                    "fields": {
                        "client_name": "Иванов Иван Иванович",
                        "request_date": "2026-03-24",
                        "phone": "",
                    },
                    "source_pages": "1",
                    "confidence": 0.75,
                    "issues": [
                        {
                            "level": "warning",
                            "code": "missing_phone",
                            "message": "Не удалось извлечь номер телефона.",
                        }
                    ],
                }
            ],
        )

        response = self.client.get("/result/life-run")
        body = response.get_data(as_text=True)

        self.assertEqual(response.status_code, 200)
        self.assertIn("Сохранить правки", body)
        self.assertIn("Иванов Иван Иванович", body)
        self.assertIn("Не удалось извлечь номер телефона.", body)

    def test_update_route_rebuilds_excel_from_manual_edits(self) -> None:
        run_dir = self._create_life_run(
            run_id="edit-run",
            records=[
                {
                    "statement_id": "ST-0001",
                    "service_code": "unknown",
                    "service_type": "Не определен",
                    "fields": {
                        "client_name": "",
                        "request_date": "",
                        "phone": "",
                    },
                    "source_pages": "3",
                    "confidence": 0.25,
                    "issues": [
                        {
                            "level": "warning",
                            "code": "missing_name",
                            "message": "Не удалось извлечь Ф.И.О.",
                        }
                    ],
                }
            ],
        )

        response = self.client.post(
            "/result/edit-run/update",
            data={
                "statement_id": ["ST-0001"],
                "client_name": ["Петров Петр Петрович"],
                "request_date": ["2026-03-25"],
                "phone": ["+375 (29) 111-22-33"],
                "service_type": ["Смена тарифа"],
            },
            follow_redirects=True,
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn("Правки сохранены", response.get_data(as_text=True))

        workbook = load_workbook(run_dir / "result.xlsx", data_only=True)
        sheet = workbook["Лист1"]
        self.assertEqual(sheet["A2"].value, "Петров Петр Петрович")
        self.assertEqual(sheet["C2"].value, "375291112233")
        self.assertEqual(sheet["D2"].value, "Смена тарифа")

        payload = json.loads((run_dir / "life_records.json").read_text(encoding="utf-8"))
        updated = payload["records"][0]
        self.assertEqual(updated["fields"]["client_name"], "Петров Петр Петрович")
        self.assertEqual(updated["fields"]["request_date"], "2026-03-25")
        self.assertEqual(updated["fields"]["phone"], "375291112233")
        self.assertEqual(updated["issues"], [])

    def _create_life_run(
        self,
        run_id: str,
        records: list[dict[str, object]],
        output_name: str = "result.xlsx",
    ) -> Path:
        run_dir = web_module.ARTIFACTS_DIR / run_id
        run_dir.mkdir(parents=True, exist_ok=True)
        (run_dir / "run.json").write_text(
            json.dumps(
                {
                    "mode": "life-registry",
                    "output_name": output_name,
                    "input_pdf_name": "demo.pdf",
                    "template_workbook_name": None,
                    "ocr_mode": "fast",
                    "ocr_mode_label": "Быстрый",
                    "result": {
                        "total_pages": len(records),
                        "total_statements": len(records),
                        "review_items": sum(len(record.get("issues", [])) for record in records),
                    },
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        (run_dir / "life_records.json").write_text(
            json.dumps({"records": records}, ensure_ascii=False),
            encoding="utf-8",
        )
        return run_dir


if __name__ == "__main__":
    unittest.main()
