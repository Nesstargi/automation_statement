from __future__ import annotations

import argparse
import json
import re
import threading
from pathlib import Path
from typing import Any
from uuid import uuid4

from flask import Flask, abort, jsonify, redirect, render_template, request, send_file, url_for
from openpyxl import load_workbook

from .config import load_config
from .life_registry import (
    export_life_registry_records,
    extract_life_registry_records,
    get_ocr_processing_profile,
    list_ocr_processing_profiles,
    load_life_registry_profile,
    update_life_registry_record,
    warmup_life_registry_reader,
)
from .pipeline import RunResult

ARTIFACTS_DIR = Path(__file__).resolve().parents[1] / "artifacts" / "web_runs"
ALLOWED_UPLOADS = {".pdf", ".xlsx"}
RUN_META_FILENAME = "run.json"
LIFE_RECORDS_FILENAME = "life_records.json"
WEB_MODE = "life-registry"


def create_app() -> Flask:
    app = Flask(
        __name__,
        template_folder=str(Path(__file__).resolve().parent / "templates"),
        static_folder=str(Path(__file__).resolve().parent / "static"),
    )
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

    @app.get("/")
    def index() -> str:
        return render_template(
            "index.html",
            defaults=_default_form_values(),
            ocr_profiles=list_ocr_processing_profiles(),
            recent_runs=_list_recent_runs(),
        )

    @app.post("/process")
    def process():
        mode = WEB_MODE
        ocr_mode = request.form.get("ocr_mode", "fast")
        pdf_file = request.files.get("input_pdf")
        template_file = request.files.get("template_workbook")

        if pdf_file is None or not pdf_file.filename:
            return _error_response(
                "Выбери PDF-файл с заявлениями.",
                ocr_mode=ocr_mode,
                status_code=400,
            )

        try:
            run_dir = ARTIFACTS_DIR / uuid4().hex
            run_dir.mkdir(parents=True, exist_ok=True)

            input_pdf_path = run_dir / _safe_name(pdf_file.filename, ".pdf")
            pdf_file.save(input_pdf_path)

            template_path: Path | None = None
            output_name = "result.xlsx"
            if template_file is not None and template_file.filename:
                output_name = _safe_name(template_file.filename, ".xlsx")
                template_path = run_dir / f"source_{output_name}"
                template_file.save(template_path)

            output_path = run_dir / output_name
            _result, metadata = _run_pipeline(
                input_pdf=input_pdf_path,
                output_xlsx=output_path,
                template_workbook=template_path,
                run_dir=run_dir,
                ocr_mode=ocr_mode,
            )
            _save_run_metadata(run_dir, metadata)
        except Exception as exc:
            return _error_response(
                str(exc),
                ocr_mode=ocr_mode,
            )

        return _success_response(url_for("result_page", run_id=run_dir.name))

    @app.get("/result/<run_id>")
    def result_page(run_id: str) -> str:
        success_message = None
        if request.args.get("saved") == "1":
            success_message = "Правки сохранены. Excel уже пересобран."
        return _render_run_result(run_id=run_id, success_message=success_message)

    @app.post("/result/<run_id>/update")
    def update_result(run_id: str):
        run_dir = ARTIFACTS_DIR / run_id
        if not run_dir.exists():
            abort(404)

        metadata = _load_run_metadata(run_dir)
        if metadata.get("mode") != "life-registry":
            abort(400)

        records = _load_life_records(run_dir)
        updated_records = _apply_life_registry_updates(records, request.form)
        template_name = metadata.get("template_workbook_name")
        template_path = run_dir / template_name if template_name else None
        output_path = run_dir / metadata.get("output_name", "result.xlsx")

        export_life_registry_records(
            records=updated_records,
            output_path=output_path,
            template_workbook=template_path if template_path and template_path.exists() else None,
            profile=load_life_registry_profile(),
        )
        metadata["result"]["review_items"] = sum(len(record.issues) for record in updated_records)
        _save_life_records(run_dir, updated_records)
        _save_run_metadata(run_dir, metadata)
        return _success_response(url_for("result_page", run_id=run_id, saved=1))

    @app.get("/download/<run_id>")
    def download(run_id: str):
        run_dir = ARTIFACTS_DIR / run_id
        if not run_dir.exists():
            abort(404)

        metadata = _load_run_metadata(run_dir)
        output_path = run_dir / metadata.get("output_name", "result.xlsx")
        if not output_path.exists():
            abort(404)
        return send_file(output_path, as_attachment=True, download_name=output_path.name)

    return app


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Запускает веб-интерфейс для statement automation.")
    parser.add_argument("--host", default="127.0.0.1", help="Host для локального сервера")
    parser.add_argument("--port", type=int, default=8000, help="Port для локального сервера")
    parser.add_argument("--debug", action="store_true", help="Включить debug-режим Flask")
    args = parser.parse_args(argv)

    app = create_app()
    threading.Thread(target=_warmup_web_dependencies, daemon=True).start()
    app.run(host=args.host, port=args.port, debug=args.debug)
    return 0


def _run_pipeline(
    input_pdf: Path,
    output_xlsx: Path,
    template_workbook: Path | None,
    run_dir: Path,
    ocr_mode: str,
) -> tuple[RunResult, dict[str, Any]]:
    processing_profile = get_ocr_processing_profile(ocr_mode)
    profile, records = extract_life_registry_records(
        input_pdf=input_pdf,
        ocr_mode=ocr_mode,
    )
    export_life_registry_records(
        records=records,
        output_path=output_xlsx,
        template_workbook=template_workbook,
        profile=profile,
    )
    _save_life_records(run_dir, records)
    result = RunResult(
        input_path=input_pdf,
        output_path=output_xlsx,
        total_pages=len(records),
        total_statements=len(records),
        review_items=sum(len(record.issues) for record in records),
    )
    return result, {
        "mode": WEB_MODE,
        "output_name": output_xlsx.name,
        "input_pdf_name": input_pdf.name,
        "template_workbook_name": template_workbook.name if template_workbook else None,
        "ocr_mode": processing_profile.code,
        "ocr_mode_label": processing_profile.label,
        "result": _serialize_run_result(result),
    }


def _build_preview(output_path: Path, mode: str) -> dict[str, object]:
    config = load_config()
    rows = _read_generic_rows(output_path, "statements", config.excel_columns)
    review_rows = _read_review_rows(output_path, "review")
    return {
        "title": "Предпросмотр результата",
        "headers": config.excel_columns,
        "rows": rows,
        "review_headers": ["ID", "Страница", "Уровень", "Код", "Сообщение"],
        "review_rows": review_rows,
    }


def _read_generic_rows(
    output_path: Path,
    sheet_name: str,
    headers: list[str],
) -> list[list[str]]:
    workbook = load_workbook(output_path, data_only=True)
    worksheet = workbook[sheet_name]
    rows: list[list[str]] = []
    for row in worksheet.iter_rows(min_row=2, max_row=min(worksheet.max_row, 16), values_only=True):
        rows.append([_format_cell(value) for value in row[: len(headers)]])
    return rows


def _read_review_rows(output_path: Path, sheet_name: str) -> list[list[str]]:
    workbook = load_workbook(output_path, data_only=True)
    if sheet_name not in workbook.sheetnames:
        return []
    worksheet = workbook[sheet_name]
    rows: list[list[str]] = []
    for row in worksheet.iter_rows(min_row=2, max_row=min(worksheet.max_row, 16), values_only=True):
        if all(value in (None, "") for value in row):
            continue
        rows.append([_format_cell(value) for value in row[:5]])
    return rows


def _format_cell(value: object) -> str:
    if value is None:
        return ""
    if hasattr(value, "strftime"):
        try:
            return value.strftime("%d.%m.%Y")
        except (TypeError, ValueError):
            return str(value)
    if hasattr(value, "isoformat"):
        try:
            return value.isoformat()
        except TypeError:
            return str(value)
    return str(value)


def _safe_name(filename: str, default_suffix: str) -> str:
    candidate = Path(filename).name.strip()
    if not candidate:
        return f"upload{default_suffix}"

    suffix = Path(candidate).suffix.lower()
    if suffix not in ALLOWED_UPLOADS:
        suffix = default_suffix

    stem = Path(candidate).stem.strip()
    stem = re.sub(r'[<>:"/\\\\|?*\x00-\x1f]+', "_", stem).strip(" .")
    if not stem:
        stem = "upload"
    return f"{stem}{suffix}"


def _default_form_values(
    ocr_mode: str = "fast",
) -> dict[str, object]:
    return {"ocr_mode": ocr_mode}


def _list_recent_runs() -> list[dict[str, str]]:
    if not ARTIFACTS_DIR.exists():
        return []

    recent_runs: list[dict[str, str]] = []
    for run_dir in sorted(ARTIFACTS_DIR.iterdir(), key=lambda path: path.stat().st_mtime, reverse=True)[:5]:
        metadata_path = run_dir / RUN_META_FILENAME
        if not metadata_path.exists():
            continue
        metadata = _load_json(metadata_path)
        recent_runs.append({"id": run_dir.name, "name": metadata.get("input_pdf_name", run_dir.name)})
    return recent_runs


def _render_run_result(run_id: str, success_message: str | None = None) -> str:
    run_dir = ARTIFACTS_DIR / run_id
    if not run_dir.exists():
        abort(404)

    metadata = _load_run_metadata(run_dir)
    mode = metadata.get("mode", "life-registry")
    output_name = metadata.get("output_name", "result.xlsx")
    result = metadata.get("result", {})
    preview = _load_preview_for_run(run_dir, metadata)
    return render_template(
        "result.html",
        run_id=run_id,
        mode=mode,
        ocr_mode_label=metadata.get("ocr_mode_label", "Точный"),
        output_name=output_name,
        result=result,
        preview=preview,
        success_message=success_message,
    )


def _load_preview_for_run(run_dir: Path, metadata: dict[str, Any]) -> dict[str, object]:
    mode = metadata.get("mode", "life-registry")
    if mode == "life-registry" and (run_dir / LIFE_RECORDS_FILENAME).exists():
        return _build_life_preview(_load_life_records(run_dir))
    return _build_preview(run_dir / metadata.get("output_name", "result.xlsx"), mode)


def _build_life_preview(records: list[Any]) -> dict[str, object]:
    profile = load_life_registry_profile()
    service_options = [service.label for service in profile.service_types]
    if "Не определен" not in service_options:
        service_options.append("Не определен")

    rows: list[dict[str, object]] = []
    review_rows: list[list[str]] = []
    for record in records:
        issue_messages = [issue.message for issue in record.issues]
        rows.append(
            {
                "statement_id": record.statement_id,
                "source_pages": record.source_pages,
                "client_name": record.fields.get("client_name", ""),
                "request_date": record.fields.get("request_date", ""),
                "phone": record.fields.get("phone", ""),
                "service_type": record.service_type,
                "issue_messages": issue_messages,
                "issue_summary": "; ".join(issue_messages),
                "has_issues": bool(issue_messages),
            }
        )
        for issue in record.issues:
            review_rows.append(
                [
                    record.statement_id,
                    record.source_pages,
                    issue.level,
                    issue.code,
                    issue.message,
                ]
            )

    if not review_rows:
        review_rows.append(["", "", "info", "no_issues", "Ошибок и предупреждений не найдено."])

    return {
        "title": "Предпросмотр реестра",
        "editable": True,
        "service_options": service_options,
        "rows": rows,
        "review_headers": ["ID", "Страница", "Уровень", "Код", "Сообщение"],
        "review_rows": review_rows,
    }


def _apply_life_registry_updates(records: list[Any], form: Any) -> list[Any]:
    ids = form.getlist("statement_id")
    names = form.getlist("client_name")
    dates = form.getlist("request_date")
    phones = form.getlist("phone")
    services = form.getlist("service_type")
    updates_by_id: dict[str, dict[str, str]] = {}

    for index, statement_id in enumerate(ids):
        updates_by_id[statement_id] = {
            "client_name": _list_value(names, index),
            "request_date_value": _list_value(dates, index),
            "phone": _list_value(phones, index),
            "service_type": _list_value(services, index),
        }

    updated_records = []
    for record in records:
        payload = updates_by_id.get(record.statement_id)
        if payload is None:
            updated_records.append(record)
            continue
        updated_records.append(update_life_registry_record(record, **payload))
    return updated_records


def _list_value(values: list[str], index: int) -> str:
    if index >= len(values):
        return ""
    return values[index]


def _serialize_run_result(result: RunResult) -> dict[str, int]:
    return {
        "total_pages": result.total_pages,
        "total_statements": result.total_statements,
        "review_items": result.review_items,
    }


def _save_run_metadata(run_dir: Path, metadata: dict[str, Any]) -> None:
    _write_json(run_dir / RUN_META_FILENAME, metadata)


def _load_run_metadata(run_dir: Path) -> dict[str, Any]:
    metadata_path = run_dir / RUN_META_FILENAME
    if not metadata_path.exists():
        abort(404)
    return _load_json(metadata_path)


def _save_life_records(run_dir: Path, records: list[Any]) -> None:
    _write_json(
        run_dir / LIFE_RECORDS_FILENAME,
        {"records": [_serialize_life_record(record) for record in records]},
    )


def _load_life_records(run_dir: Path) -> list[Any]:
    payload = _load_json(run_dir / LIFE_RECORDS_FILENAME)
    return [_deserialize_life_record(item) for item in payload.get("records", [])]


def _serialize_life_record(record: Any) -> dict[str, Any]:
    return {
        "statement_id": record.statement_id,
        "service_code": record.service_code,
        "service_type": record.service_type,
        "fields": dict(record.fields),
        "source_pages": record.source_pages,
        "confidence": record.confidence,
        "issues": [
            {"level": issue.level, "code": issue.code, "message": issue.message}
            for issue in record.issues
        ],
    }


def _deserialize_life_record(payload: dict[str, Any]) -> Any:
    from .models import ExtractedStatement, ProcessingIssue

    return ExtractedStatement(
        statement_id=payload["statement_id"],
        service_code=payload.get("service_code", ""),
        service_type=payload.get("service_type", "Не определен"),
        fields=dict(payload.get("fields", {})),
        source_pages=payload.get("source_pages", ""),
        confidence=float(payload.get("confidence", 0)),
        issues=[
            ProcessingIssue(
                level=item.get("level", "warning"),
                code=item.get("code", ""),
                message=item.get("message", ""),
            )
            for item in payload.get("issues", [])
        ],
    )


def _write_json(path: Path, payload: dict[str, Any]) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def _wants_json_response() -> bool:
    return request.headers.get("X-Requested-With") == "fetch"


def _success_response(redirect_url: str):
    if _wants_json_response():
        return jsonify({"ok": True, "redirect_url": redirect_url})
    return redirect(redirect_url)


def _error_response(
    message: str,
    *,
    ocr_mode: str,
    status_code: int = 500,
):
    if _wants_json_response():
        return jsonify({"error": message}), status_code
    return (
        render_template(
            "index.html",
            defaults=_default_form_values(ocr_mode=ocr_mode),
            ocr_profiles=list_ocr_processing_profiles(),
            recent_runs=_list_recent_runs(),
            error_message=message,
        ),
        status_code,
    )


def _warmup_web_dependencies() -> None:
    try:
        warmup_life_registry_reader()
    except Exception:
        return


if __name__ == "__main__":
    raise SystemExit(main())
