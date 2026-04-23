from __future__ import annotations

import io
import re
from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable

from PIL import Image, ImageOps

from .bootstrap import bootstrap_vendor_path
from .config import resolve_from_project
from .excel_reader import ExcelReader, SpreadsheetValidationError
from .models import AppSettings, GenerationResult

bootstrap_vendor_path()

from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE_TYPE  # noqa: E402


PLACEHOLDER_PATTERN = re.compile(r"\{([^{}]+)\}")


class PresentationGenerationError(Exception):
    """Raised when the PPTX generation flow fails."""


@dataclass(slots=True)
class TemplateRequirements:
    text_placeholders: set[str]
    image_placeholders: set[str]


class PowerPointGenerator:
    def __init__(self, settings: AppSettings):
        self.settings = settings
        self.excel_reader = ExcelReader()

    def generate(
        self,
        template_path: str | Path,
        spreadsheet_path: str | Path,
        output_path: str | Path | None = None,
    ) -> GenerationResult:
        template = Path(template_path).expanduser().resolve()
        spreadsheet = Path(spreadsheet_path).expanduser().resolve()
        if not template.exists():
            raise PresentationGenerationError(f"Template não encontrado: {template}")
        if not spreadsheet.exists():
            raise PresentationGenerationError(f"Planilha não encontrada: {spreadsheet}")

        try:
            data = self.excel_reader.read(spreadsheet)
        except SpreadsheetValidationError as exc:
            raise PresentationGenerationError(str(exc)) from exc

        try:
            presentation = Presentation(template)
        except Exception as exc:
            raise PresentationGenerationError(
                f"Não foi possível abrir o template PowerPoint: {exc}"
            ) from exc

        if len(presentation.slides) < 2:
            raise PresentationGenerationError(
                "O template precisa ter pelo menos 2 slides: capa fixa e slide modelo."
            )

        template_slide = presentation.slides[1]
        requirements = self._collect_requirements(template_slide)
        self._validate_columns(requirements, data.columns)

        for row in data.rows:
            slide_copy = self._duplicate_slide(presentation, template_slide)
            self._populate_slide(slide_copy, row)

        self._remove_slide(presentation, 1)
        final_output = self._resolve_output_path(output_path, template, spreadsheet)
        final_output.parent.mkdir(parents=True, exist_ok=True)

        try:
            presentation.save(final_output)
        except Exception as exc:
            raise PresentationGenerationError(
                f"Não foi possível salvar o PowerPoint final: {exc}"
            ) from exc

        return GenerationResult(
            output_path=final_output,
            generated_slides=len(data.rows),
            template_path=template,
            spreadsheet_path=spreadsheet,
        )

    def _collect_requirements(self, slide) -> TemplateRequirements:
        text_placeholders: set[str] = set()
        for text in self._iter_all_texts(slide.shapes):
            for match in PLACEHOLDER_PATTERN.findall(text):
                text_placeholders.add(match.strip().casefold())

        image_placeholders: set[str] = set()
        prefix = self.settings.image_placeholder_prefix.casefold()
        for shape in self._iter_shapes(slide.shapes):
            shape_name = (shape.name or "").strip()
            if shape_name.casefold().startswith(prefix):
                image_placeholders.add(shape_name[len(self.settings.image_placeholder_prefix) :].strip().casefold())

        return TemplateRequirements(
            text_placeholders=text_placeholders,
            image_placeholders=image_placeholders,
        )

    def _validate_columns(
        self,
        requirements: TemplateRequirements,
        available_columns: Iterable[str],
    ) -> None:
        available = set(available_columns)
        required = requirements.text_placeholders | requirements.image_placeholders
        missing = sorted(name for name in required if name and name not in available)
        if missing:
            pretty = ", ".join(missing)
            raise PresentationGenerationError(
                "A planilha não contém todas as colunas exigidas pelo template. "
                f"Colunas faltando: {pretty}"
            )

    def _duplicate_slide(self, presentation, source_slide):
        destination_slide = presentation.slides.add_slide(source_slide.slide_layout)
        self._remove_all_shapes(destination_slide)

        rid_map: dict[str, str] = {}
        for rel in source_slide.part.rels.values():
            if "slideLayout" in rel.reltype or "notesSlide" in rel.reltype:
                continue

            if rel.is_external:
                new_rid = destination_slide.part.relate_to(
                    rel.target_ref,
                    rel.reltype,
                    is_external=True,
                )
            else:
                new_rid = destination_slide.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rel.rId] = new_rid

        inserted_elements = []
        for shape in source_slide.shapes:
            new_element = deepcopy(shape.element)
            self._replace_relationship_ids(new_element, rid_map)
            destination_slide.shapes._spTree.insert_element_before(new_element, "p:extLst")
            inserted_elements.append(new_element)

        if source_slide.name:
            destination_slide.name = source_slide.name

        return destination_slide

    def _populate_slide(self, slide, row: dict[str, str]) -> None:
        self._replace_text_placeholders(slide.shapes, row)
        self._replace_image_placeholders(slide, row)

    def _replace_text_placeholders(self, shapes, row: dict[str, str]) -> None:
        for shape in self._iter_shapes(shapes):
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    self._replace_text_in_paragraph(paragraph, row)
            if getattr(shape, "has_table", False):
                for table_row in shape.table.rows:
                    for cell in table_row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            self._replace_text_in_paragraph(paragraph, row)

    def _replace_text_in_paragraph(self, paragraph, row: dict[str, str]) -> None:
        if not paragraph.runs:
            paragraph.text = self._replace_text(paragraph.text, row)
            return

        changed = False
        for run in paragraph.runs:
            replaced = self._replace_text(run.text, row)
            if replaced != run.text:
                run.text = replaced
                changed = True

        combined = "".join(run.text for run in paragraph.runs)
        replaced_combined = self._replace_text(combined, row)
        if replaced_combined != combined and not changed:
            paragraph.runs[0].text = replaced_combined
            for run in paragraph.runs[1:]:
                run.text = ""

    def _replace_image_placeholders(self, slide, row: dict[str, str]) -> None:
        prefix = self.settings.image_placeholder_prefix.casefold()
        targets = []
        for shape in self._iter_shapes(slide.shapes):
            shape_name = (shape.name or "").strip()
            if not shape_name.casefold().startswith(prefix):
                continue
            column_name = shape_name[len(self.settings.image_placeholder_prefix) :].strip().casefold()
            targets.append((shape, column_name))

        for shape, column_name in targets:
            image_path_text = row.get(column_name, "").strip()
            if not image_path_text:
                self._delete_shape(shape)
                continue

            image_path = Path(image_path_text).expanduser()
            if not image_path.is_absolute():
                image_path = resolve_from_project(image_path_text)

            if not image_path.exists():
                if self.settings.image_missing_behavior == "skip":
                    self._delete_shape(shape)
                    continue
                raise PresentationGenerationError(
                    "Imagem não encontrada para a coluna "
                    f"'{column_name}': {image_path}"
                )

            image_stream = self._prepare_image_stream(
                image_path,
                int(shape.width),
                int(shape.height),
            )
            slide.shapes.add_picture(
                image_stream,
                shape.left,
                shape.top,
                width=shape.width,
                height=shape.height,
            )
            self._delete_shape(shape)

    def _prepare_image_stream(self, image_path: Path, target_width: int, target_height: int) -> io.BytesIO:
        if target_width <= 0 or target_height <= 0:
            raise PresentationGenerationError(
                f"O marcador de imagem '{image_path.name}' possui largura ou altura inválida."
            )

        with Image.open(image_path) as image:
            prepared = ImageOps.fit(
                image.convert("RGBA"),
                self._safe_pixel_size(target_width, target_height),
                method=Image.Resampling.LANCZOS,
                centering=(0.5, 0.5),
            )
            stream = io.BytesIO()
            prepared.save(stream, format="PNG")
            stream.seek(0)
            return stream

    @staticmethod
    def _safe_pixel_size(target_width: int, target_height: int) -> tuple[int, int]:
        emu_per_pixel = 9525
        width = max(1, round(target_width / emu_per_pixel))
        height = max(1, round(target_height / emu_per_pixel))
        return width, height

    def _replace_text(self, text: str, row: dict[str, str]) -> str:
        def replace_match(match: re.Match[str]) -> str:
            placeholder = match.group(1).strip().casefold()
            return row.get(placeholder, "")

        return PLACEHOLDER_PATTERN.sub(replace_match, text or "")

    def _resolve_output_path(
        self,
        output_path: str | Path | None,
        template_path: Path,
        spreadsheet_path: Path,
    ) -> Path:
        if output_path:
            return Path(output_path).expanduser().resolve()

        output_dir = resolve_from_project(self.settings.default_output_dir)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        file_name = (
            f"{template_path.stem}_{spreadsheet_path.stem}_{timestamp}.pptx"
        )
        return output_dir / file_name

    @staticmethod
    def _remove_all_shapes(slide) -> None:
        for shape in list(slide.shapes):
            slide.shapes._spTree.remove(shape.element)

    @staticmethod
    def _replace_relationship_ids(element, rid_map: dict[str, str]) -> None:
        for child in element.iter():
            for attr_name, attr_value in list(child.attrib.items()):
                if attr_value in rid_map:
                    child.attrib[attr_name] = rid_map[attr_value]

    @staticmethod
    def _remove_slide(presentation, slide_index: int) -> None:
        slide_id_list = presentation.slides._sldIdLst
        slide_id = slide_id_list[slide_index]
        relationship_id = slide_id.rId
        presentation.part.drop_rel(relationship_id)
        slide_id_list.remove(slide_id)
        remaining_rids = [item.rId for item in slide_id_list]
        presentation.part.rename_slide_parts(remaining_rids)

    @staticmethod
    def _delete_shape(shape) -> None:
        shape.element.getparent().remove(shape.element)

    def _iter_all_texts(self, shapes) -> Iterable[str]:
        for shape in self._iter_shapes(shapes):
            if shape.has_text_frame:
                yield shape.text_frame.text or ""
            if getattr(shape, "has_table", False):
                for table_row in shape.table.rows:
                    for cell in table_row.cells:
                        yield cell.text or ""

    def _iter_shapes(self, shapes):
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from self._iter_shapes(shape.shapes)
            else:
                yield shape
