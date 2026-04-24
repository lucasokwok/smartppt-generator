from __future__ import annotations

import re
import sys
from copy import deepcopy
from pathlib import Path
from typing import Iterable

import pandas as pd

# =====================================================================
# CONFIGURACAO PRINCIPAL
# =====================================================================
#
# Estes 3 caminhos sao os principais pontos de manutencao do exemplo.
# O arquivo foi pensado para ser executado diretamente com:
#
#     python example_generate_ppt.py
#
# Se os arquivos de exemplo do projeto existirem, a execucao ja gera
# um novo PowerPoint final em OUTPUT_PATH.

PROJECT_ROOT = Path(__file__).resolve().parent

# Fallback opcional para ambientes de estudo/teste onde python-pptx foi
# instalado localmente dentro da pasta do projeto.
# Em um ambiente normal com `pip install -r requirements.txt`, isso nao
# sera necessario, mas este bloco ajuda a deixar o exemplo executavel
# mesmo quando as dependencias estiverem em `vendor_lib`.
VENDOR_DIR = PROJECT_ROOT / "vendor_lib"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

TEMPLATE_PATH = PROJECT_ROOT / "examples" / "template_exemplo.pptx"
EXCEL_PATH = PROJECT_ROOT / "examples" / "dados_exemplo.xlsx"
OUTPUT_PATH = PROJECT_ROOT / "output" / "example_generate_ppt_result.pptx"

# ---------------------------------------------------------------------
# IMPORTANTE: como controlar capa e slide modelo
# ---------------------------------------------------------------------
#
# Cenario padrao deste exemplo:
# - slide 0 = capa fixa
# - slide 1 = slide modelo repetivel
#
# Se a sua capa tiver MAIS DE UM SLIDE, altere estas variaveis:
# - COVER_SLIDES_COUNT
# - REPEATED_TEMPLATE_SLIDE_INDEX
#
# Exemplo:
# - se a capa ocupar os slides 0 e 1
# - e o slide modelo for o slide 2
# entao ajuste para:
#
# COVER_SLIDES_COUNT = 2
# REPEATED_TEMPLATE_SLIDE_INDEX = 2
#
# Em outras palavras:
# - COVER_SLIDES_COUNT diz quantos slides iniciais devem ser preservados
# - REPEATED_TEMPLATE_SLIDE_INDEX diz qual slide sera duplicado para
#   cada linha do Excel
#
# Normalmente, quando a capa ocupa N slides, o slide modelo repetivel
# passa a ser o slide seguinte ao ultimo slide da capa.

COVER_SLIDES_COUNT = 1
REPEATED_TEMPLATE_SLIDE_INDEX = 1

# Placeholders de texto no formato {nome_coluna}
PLACEHOLDER_PATTERN = re.compile(r"\{([^{}]+)\}")


def print_step(message: str) -> None:
    print(f"[SmartPPT Example] {message}")


def validate_configuration() -> None:
    """Valida caminhos e configuracoes basicas antes da geracao."""
    print_step("Validando configuracao e existencia dos arquivos de entrada...")

    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f"Template PowerPoint nao encontrado: {TEMPLATE_PATH}")

    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Planilha Excel nao encontrada: {EXCEL_PATH}")

    if COVER_SLIDES_COUNT < 1:
        raise ValueError("COVER_SLIDES_COUNT deve ser pelo menos 1.")

    if REPEATED_TEMPLATE_SLIDE_INDEX < 0:
        raise ValueError("REPEATED_TEMPLATE_SLIDE_INDEX nao pode ser negativo.")


def read_excel_rows(excel_path: Path) -> list[dict[str, str]]:
    """
    Le o Excel e transforma cada linha em um dicionario.

    Exemplo de resultado:
    [
        {"nome": "Joao", "cidade": "Sao Paulo"},
        {"nome": "Maria", "cidade": "Campinas"},
    ]
    """
    print_step(f"Lendo planilha Excel: {excel_path}")

    dataframe = pd.read_excel(excel_path, dtype=object)

    if len(dataframe.columns) == 0:
        raise ValueError("A planilha esta vazia e nao possui colunas.")

    rows: list[dict[str, str]] = []
    normalized_columns: list[str] = []

    for column in dataframe.columns.tolist():
        column_name = str(column).strip()
        if not column_name:
            raise ValueError("Todas as colunas da planilha precisam ter um nome.")
        normalized_columns.append(column_name.casefold())

    if len(set(normalized_columns)) != len(normalized_columns):
        raise ValueError("Ha colunas duplicadas na planilha.")

    for _, dataframe_row in dataframe.iterrows():
        row_dict: dict[str, str] = {}
        for original_column, normalized_column in zip(dataframe.columns.tolist(), normalized_columns):
            value = dataframe_row.get(original_column, "")
            if pd.isna(value):
                row_dict[normalized_column] = ""
            else:
                row_dict[normalized_column] = str(value)
        rows.append(row_dict)

    print_step(f"Total de linhas encontradas no Excel: {len(rows)}")
    print_step("Cada linha foi convertida para um dicionario de dados.")
    return rows


def iter_shapes_recursive(shapes) -> Iterable:
    """Percorre todas as shapes, inclusive as que estao dentro de grupos."""
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes_recursive(shape.shapes)
        else:
            yield shape


def extract_placeholders_from_slide(slide) -> set[str]:
    """
    Localiza placeholders de texto no slide modelo.

    Exemplo:
    - encontra {nome}
    - encontra {cidade}
    - devolve {"nome", "cidade"}
    """
    placeholders: set[str] = set()

    for shape in iter_shapes_recursive(slide.shapes):
        if not getattr(shape, "has_text_frame", False):
            continue

        text = shape.text_frame.text or ""
        for match in PLACEHOLDER_PATTERN.findall(text):
            placeholders.add(match.strip().casefold())

    return placeholders


def validate_required_columns(placeholders: set[str], rows: list[dict[str, str]]) -> None:
    """Garante que todas as colunas pedidas pelo template existem na planilha."""
    print_step("Validando se a planilha possui todas as colunas usadas no template...")

    if not rows:
        print_step("A planilha nao possui linhas de dados. O resultado final mantera apenas a capa.")
        return

    available_columns = set(rows[0].keys())
    missing_columns = sorted(name for name in placeholders if name not in available_columns)

    if missing_columns:
        raise ValueError(
            "A planilha nao possui todas as colunas exigidas pelo template. "
            f"Colunas faltando: {', '.join(missing_columns)}"
        )


def replace_text_placeholders(text: str, row_data: dict[str, str]) -> str:
    """
    Substitui {nome} pelo valor da coluna nome da linha atual.

    Exemplo:
    - texto original: 'Nome: {nome}'
    - row_data['nome'] = 'Joao'
    - resultado: 'Nome: Joao'
    """

    def replace_match(match: re.Match[str]) -> str:
        column_name = match.group(1).strip().casefold()
        return row_data.get(column_name, "")

    return PLACEHOLDER_PATTERN.sub(replace_match, text or "")


def replace_placeholders_in_paragraph(paragraph, row_data: dict[str, str]) -> None:
    """
    Tenta preservar a formatacao do texto.

    Estrategia:
    - se o placeholder estiver inteiro dentro de um run, substitui ali mesmo
    - se o placeholder estiver espalhado em multiplos runs, faz fallback
      para o texto combinado do paragrafo
    """
    if not paragraph.runs:
        paragraph.text = replace_text_placeholders(paragraph.text, row_data)
        return

    changed_run = False
    for run in paragraph.runs:
        new_text = replace_text_placeholders(run.text, row_data)
        if new_text != run.text:
            run.text = new_text
            changed_run = True

    combined_text = "".join(run.text for run in paragraph.runs)
    replaced_combined_text = replace_text_placeholders(combined_text, row_data)

    if replaced_combined_text != combined_text and not changed_run:
        paragraph.runs[0].text = replaced_combined_text
        for run in paragraph.runs[1:]:
            run.text = ""


def replace_placeholders_in_slide(slide, row_data: dict[str, str]) -> None:
    """
    Percorre o slide gerado e substitui placeholders pelos valores
    da linha atual do Excel.
    """
    for shape in iter_shapes_recursive(slide.shapes):
        if getattr(shape, "has_text_frame", False):
            for paragraph in shape.text_frame.paragraphs:
                replace_placeholders_in_paragraph(paragraph, row_data)

        if getattr(shape, "has_table", False):
            for table_row in shape.table.rows:
                for cell in table_row.cells:
                    for paragraph in cell.text_frame.paragraphs:
                        replace_placeholders_in_paragraph(paragraph, row_data)


def remove_all_shapes(slide) -> None:
    """
    Remove shapes padrao do novo slide antes de copiar o slide modelo.

    Isso ajuda a evitar que placeholders do layout fiquem duplicados.
    """
    for shape in list(slide.shapes):
        slide.shapes._spTree.remove(shape.element)


def copy_relationship_ids(element, relationship_map: dict[str, str]) -> None:
    """
    Quando copiamos XML de shapes, alguns elementos continuam apontando para
    rIds do slide antigo. Aqui atualizamos esses rIds para os do novo slide.
    """
    for child in element.iter():
        for attribute_name, attribute_value in list(child.attrib.items()):
            if attribute_value in relationship_map:
                child.attrib[attribute_name] = relationship_map[attribute_value]


def duplicate_template_slide(presentation, template_slide):
    """
    Cria um novo slide baseado no layout do slide modelo e copia as shapes.

    Observacao importante:
    - duplicar slides prontos nao e trivial no python-pptx
    - por isso a estrategia usada aqui e:
      1. criar um novo slide com o mesmo layout
      2. remover shapes padrao desse novo slide
      3. copiar XML das shapes do slide modelo
      4. copiar relacionamentos necessarios do slide modelo
    """
    new_slide = presentation.slides.add_slide(template_slide.slide_layout)
    remove_all_shapes(new_slide)

    relationship_map: dict[str, str] = {}

    for relationship in template_slide.part.rels.values():
        if "slideLayout" in relationship.reltype or "notesSlide" in relationship.reltype:
            continue

        if relationship.is_external:
            new_rid = new_slide.part.relate_to(
                relationship.target_ref,
                relationship.reltype,
                is_external=True,
            )
        else:
            new_rid = new_slide.part.relate_to(
                relationship.target_part,
                relationship.reltype,
            )

        relationship_map[relationship.rId] = new_rid

    for shape in template_slide.shapes:
        new_shape_element = deepcopy(shape.element)
        copy_relationship_ids(new_shape_element, relationship_map)
        new_slide.shapes._spTree.insert_element_before(new_shape_element, "p:extLst")

    return new_slide


def remove_slide_by_index(presentation, slide_index: int) -> None:
    """
    Remove um slide do PowerPoint final.

    Aqui usamos isso para retirar o slide modelo original do resultado,
    porque ele serve apenas como base para criar os slides repetidos.
    """
    slide_id_list = presentation.slides._sldIdLst
    slide_id = slide_id_list[slide_index]
    relationship_id = slide_id.rId

    presentation.part.drop_rel(relationship_id)
    slide_id_list.remove(slide_id)

    remaining_rids = [item.rId for item in slide_id_list]
    presentation.part.rename_slide_parts(remaining_rids)


def generate_powerpoint() -> None:
    """Fluxo principal completo: ler Excel, repetir slide e salvar o arquivo final."""
    validate_configuration()

    rows = read_excel_rows(EXCEL_PATH)

    print_step(f"Abrindo template PowerPoint: {TEMPLATE_PATH}")
    presentation = Presentation(TEMPLATE_PATH)

    if len(presentation.slides) <= REPEATED_TEMPLATE_SLIDE_INDEX:
        raise ValueError(
            "O template nao possui slides suficientes para o indice configurado em "
            "REPEATED_TEMPLATE_SLIDE_INDEX."
        )

    template_slide = presentation.slides[REPEATED_TEMPLATE_SLIDE_INDEX]
    placeholders = extract_placeholders_from_slide(template_slide)

    print_step(f"Placeholders encontrados no slide modelo: {sorted(placeholders)}")
    validate_required_columns(placeholders, rows)

    print_step("Gerando um novo slide para cada linha da planilha...")
    for index, row_data in enumerate(rows, start=1):
        print_step(f"Processando linha {index}: {row_data}")

        # Cada linha do Excel vira um dicionario, e esse dicionario alimenta
        # um novo slide baseado no slide modelo repetivel.
        new_slide = duplicate_template_slide(presentation, template_slide)
        replace_placeholders_in_slide(new_slide, row_data)

    print_step("Removendo o slide modelo original do resultado final...")
    remove_slide_by_index(presentation, REPEATED_TEMPLATE_SLIDE_INDEX)

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    print_step(f"Salvando PowerPoint final em: {OUTPUT_PATH}")
    presentation.save(OUTPUT_PATH)

    print_step("Geracao concluida com sucesso.")
    print_step(
        f"Resumo: {COVER_SLIDES_COUNT} slide(s) de capa preservado(s) e "
        f"{len(rows)} slide(s) gerado(s) a partir da planilha."
    )


if __name__ == "__main__":
    try:
        generate_powerpoint()
    except Exception as exc:
        print_step(f"ERRO: {exc}")
        raise
