from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from .models import SpreadsheetData


class SpreadsheetValidationError(ValueError):
    """Raised when the Excel file cannot be used for generation."""


@dataclass(slots=True)
class HeaderMap:
    normalized_to_original: dict[str, str]
    ordered_normalized: list[str]


class ExcelReader:
    def read(self, path: str | Path) -> SpreadsheetData:
        excel_path = Path(path)
        if not excel_path.exists():
            raise SpreadsheetValidationError(f"Planilha não encontrada: {excel_path}")

        try:
            dataframe = pd.read_excel(excel_path, dtype=object)
        except Exception as exc:
            raise SpreadsheetValidationError(
                f"Não foi possível ler a planilha Excel: {exc}"
            ) from exc

        if dataframe.empty and len(dataframe.columns) == 0:
            raise SpreadsheetValidationError("A planilha está vazia.")

        header_map = self._build_header_map(dataframe.columns.tolist())
        normalized_rows: list[dict[str, str]] = []

        for _, row in dataframe.iterrows():
            normalized_row: dict[str, str] = {}
            for normalized_name, original_name in header_map.normalized_to_original.items():
                value = row.get(original_name, "")
                normalized_row[normalized_name] = self._normalize_cell(value)
            normalized_rows.append(normalized_row)

        return SpreadsheetData(
            columns=header_map.ordered_normalized,
            rows=normalized_rows,
        )

    def _build_header_map(self, headers: list[object]) -> HeaderMap:
        normalized_to_original: dict[str, str] = {}
        ordered_normalized: list[str] = []

        for header in headers:
            text = self._normalize_header(header)
            if not text:
                raise SpreadsheetValidationError(
                    "Todas as colunas da planilha precisam ter um nome."
                )

            normalized = text.casefold()
            if normalized in normalized_to_original:
                raise SpreadsheetValidationError(
                    f"Há colunas duplicadas na planilha: '{text}'."
                )

            normalized_to_original[normalized] = text
            ordered_normalized.append(normalized)

        return HeaderMap(
            normalized_to_original=normalized_to_original,
            ordered_normalized=ordered_normalized,
        )

    @staticmethod
    def _normalize_header(header: object) -> str:
        return str(header).strip()

    @staticmethod
    def _normalize_cell(value: object) -> str:
        if pd.isna(value):
            return ""
        return str(value)
