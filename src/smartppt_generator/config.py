from __future__ import annotations

import json
from pathlib import Path

from .models import AppSettings


def project_root() -> Path:
    return Path(__file__).resolve().parents[2]


def settings_path() -> Path:
    return project_root() / "config" / "settings.json"


def load_settings() -> AppSettings:
    path = settings_path()
    if not path.exists():
        return AppSettings()

    with path.open("r", encoding="utf-8") as file:
        raw = json.load(file)

    return AppSettings(
        default_template=raw.get("default_template", AppSettings.default_template),
        default_output_dir=raw.get("default_output_dir", AppSettings.default_output_dir),
        image_placeholder_prefix=raw.get(
            "image_placeholder_prefix", AppSettings.image_placeholder_prefix
        ),
        image_missing_behavior=raw.get(
            "image_missing_behavior", AppSettings.image_missing_behavior
        ),
    )


def resolve_from_project(path_value: str) -> Path:
    path = Path(path_value).expanduser()
    if path.is_absolute():
        return path
    return project_root() / path
