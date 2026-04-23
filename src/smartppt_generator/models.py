from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(slots=True)
class AppSettings:
    default_template: str = "examples/template_exemplo.pptx"
    default_output_dir: str = "output"
    image_placeholder_prefix: str = "IMAGE_"
    image_missing_behavior: str = "error"


@dataclass(slots=True)
class SpreadsheetData:
    columns: list[str]
    rows: list[dict[str, str]]


@dataclass(slots=True)
class GenerationResult:
    output_path: Path
    generated_slides: int
    template_path: Path
    spreadsheet_path: Path
