from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class ServiceTypeConfig:
    code: str
    label: str
    keywords: list[str]
    field_patterns: dict[str, list[str]]


@dataclass(frozen=True)
class AppConfig:
    statement_start_patterns: list[str]
    required_fields: list[str]
    excel_columns: list[str]
    global_field_patterns: dict[str, list[str]]
    service_types: dict[str, ServiceTypeConfig]


def get_default_config_path() -> Path:
    return Path(__file__).resolve().parents[1] / "config" / "default_rules.json"


def load_config(config_path: str | Path | None = None) -> AppConfig:
    path = Path(config_path) if config_path else get_default_config_path()
    if not path.exists():
        raise FileNotFoundError(f"Не найден конфиг: {path}")

    data = json.loads(path.read_text(encoding="utf-8"))
    service_types = {
        code: ServiceTypeConfig(
            code=code,
            label=raw["label"],
            keywords=list(raw.get("keywords", [])),
            field_patterns={
                field: list(patterns)
                for field, patterns in raw.get("field_patterns", {}).items()
            },
        )
        for code, raw in data.get("service_types", {}).items()
    }

    return AppConfig(
        statement_start_patterns=list(data.get("statement_start_patterns", [])),
        required_fields=list(data.get("required_fields", [])),
        excel_columns=list(data.get("excel_columns", [])),
        global_field_patterns={
            field: list(patterns)
            for field, patterns in data.get("global_field_patterns", {}).items()
        },
        service_types=service_types,
    )
