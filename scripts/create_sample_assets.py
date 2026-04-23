from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from PIL import Image, ImageDraw

PROJECT_ROOT = Path(__file__).resolve().parents[1]
VENDOR_DIR = PROJECT_ROOT / "vendor_lib"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402


def create_sample_image(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGB", (1200, 800), "#dfefff")
    draw = ImageDraw.Draw(image)
    draw.rectangle((60, 60, 1140, 740), outline="#2e5aac", width=10)
    draw.text((130, 160), "Imagem de exemplo", fill="#1f3c88")
    draw.text((130, 240), "Use este arquivo na coluna fotocidade", fill="#1f3c88")
    draw.text((130, 320), "ou substitua por imagens reais", fill="#1f3c88")
    image.save(path)


def create_sample_workbook(path: Path, image_path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Dados"
    sheet.append(["nome", "cidade", "fotocidade"])
    sheet.append(["João", "São Paulo", str(image_path)])
    sheet.append(["Maria", "Campinas", str(image_path)])
    workbook.save(path)


def create_sample_presentation(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)

    blank_layout = presentation.slide_layouts[6]

    cover = presentation.slides.add_slide(blank_layout)
    title_box = cover.shapes.add_textbox(Inches(0.8), Inches(0.9), Inches(7.5), Inches(1.2))
    p = title_box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "SmartPPT Generator"
    r.font.size = Pt(28)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x1F, 0x3C, 0x88)

    subtitle_box = cover.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(8.8), Inches(1.2))
    p = subtitle_box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Capa fixa do template"
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    model = presentation.slides.add_slide(blank_layout)
    title = model.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(5.5), Inches(0.8))
    title.text_frame.text = "Ficha da cidade"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
    title.text_frame.paragraphs[0].runs[0].font.bold = True

    name_box = model.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(5.5), Inches(0.7))
    name_box.text_frame.text = "Nome: {nome}"
    name_box.text_frame.paragraphs[0].runs[0].font.size = Pt(20)

    city_box = model.shapes.add_textbox(Inches(0.8), Inches(2.6), Inches(5.5), Inches(0.7))
    city_box.text_frame.text = "Cidade: {cidade}"
    city_box.text_frame.paragraphs[0].runs[0].font.size = Pt(20)

    image_placeholder = model.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(7.7),
        Inches(1.4),
        Inches(4.6),
        Inches(3.6),
    )
    image_placeholder.name = "IMAGE_fotocidade"
    image_placeholder.text_frame.text = "IMAGE_fotocidade"
    image_placeholder.fill.solid()
    image_placeholder.fill.fore_color.rgb = RGBColor(0xE6, 0xEE, 0xFF)
    image_placeholder.line.color.rgb = RGBColor(0x4A, 0x6E, 0xB5)
    image_placeholder.text_frame.paragraphs[0].runs[0].font.size = Pt(16)

    note_box = model.shapes.add_textbox(Inches(0.8), Inches(6.0), Inches(11.0), Inches(0.5))
    note_box.text_frame.text = "Nomeie a shape da imagem no Painel de Seleção do PowerPoint."
    note_box.text_frame.paragraphs[0].runs[0].font.size = Pt(12)

    presentation.save(path)


def main() -> None:
    examples_dir = PROJECT_ROOT / "examples"
    image_path = examples_dir / "images" / "cidade_exemplo.png"
    workbook_path = examples_dir / "dados_exemplo.xlsx"
    presentation_path = examples_dir / "template_exemplo.pptx"

    create_sample_image(image_path)
    create_sample_workbook(workbook_path, image_path)
    create_sample_presentation(presentation_path)


if __name__ == "__main__":
    main()
