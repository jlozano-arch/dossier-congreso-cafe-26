#!/usr/bin/env python3
"""Genera dossier visual (PPTX + PDF) para Congreso Español del Café 2026.

Fase actual: estabilización pipeline Windows (slide de prueba única).
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

AZUL_INDIAN = RGBColor(0x1F, 0x4E, 0x79)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)
BLANCO_ROTO = RGBColor(0xFA, 0xFB, 0xFC)
GRIS_CLARO = RGBColor(0xF4, 0xF6, 0xF8)
MARRON_CAFE = RGBColor(0x8B, 0x5E, 0x3C)
GRIS_TEXTO = RGBColor(0x44, 0x4D, 0x57)

LIBREOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"

EMPRESAS_CSV = DATA_DIR / "empresas.csv"
ASISTENTES_CSV = DATA_DIR / "asistentes.csv"

TEST_PPTX_OUTPUT = OUTPUT_DIR / "test_dossier.pptx"
TEST_PDF_OUTPUT = OUTPUT_DIR / "test_dossier.pdf"
FULL_PPTX_OUTPUT = OUTPUT_DIR / "dossier_congreso_cafe_2026.pptx"
FULL_PDF_OUTPUT = OUTPUT_DIR / "dossier_congreso_cafe_2026.pdf"


@dataclass
class Asistente:
    nombre: str
    empresa: str
    cargo: str
    foto_path: str
    linkedin: str
    fuente: str
    verificado: str


@dataclass
class Empresa:
    empresa: str
    categoria: str
    prioridad: str
    asistentes: str
    perfil_empresa: str
    tamaño_aproximado: str
    marcas: str
    interés_para_indian: str
    riesgos: str
    objetivo_conversación: str
    fuentes: str
    logo_path: str


def _load_csv(path: Path) -> List[Dict[str, str]]:
    if not path.exists():
        return []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def _safe_text(value: str) -> str:
    return value.strip() if value and value.strip() else "pendiente de verificación"


def _add_textbox(slide, left, top, width, height, text, size=14, bold=False, color=GRIS_TEXTO, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    run = p.runs[0]
    run.font.name = "Segoe UI"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def _add_image_or_placeholder(slide, image_path: Path, left, top, width, height, label: str):
    if image_path.exists():
        slide.shapes.add_picture(str(image_path.resolve()), left, top, width=width, height=height)
        return

    rect = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = GRIS_CLARO
    rect.line.color.rgb = RGBColor(0xC6, 0xCC, 0xD3)
    _add_textbox(slide, left + Inches(0.1), top + height / 2 - Inches(0.15), width - Inches(0.2), Inches(0.3), label, size=10, align=PP_ALIGN.CENTER)


def _draw_master_layout(slide, empresa: Empresa):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BLANCO_ROTO

    header = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.95))
    header.fill.solid()
    header.fill.fore_color.rgb = AZUL_INDIAN
    header.line.fill.background()

    logo_indian = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.25), Inches(0.2), Inches(1.1), Inches(0.55))
    logo_indian.fill.solid()
    logo_indian.fill.fore_color.rgb = BLANCO
    logo_indian.line.fill.background()
    _add_textbox(slide, Inches(0.3), Inches(0.34), Inches(1.0), Inches(0.2), "INDIAN", size=11, bold=True, color=AZUL_INDIAN, align=PP_ALIGN.CENTER)

    _add_textbox(slide, Inches(1.5), Inches(0.2), Inches(8.0), Inches(0.3), _safe_text(empresa.empresa), size=24, bold=True, color=BLANCO)
    _add_textbox(slide, Inches(1.5), Inches(0.55), Inches(8.0), Inches(0.25), f"Categoría: {_safe_text(empresa.categoria)}", size=12, color=BLANCO)

    left_panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.35), Inches(1.15), Inches(4.15), Inches(5.75))
    left_panel.fill.solid()
    left_panel.fill.fore_color.rgb = GRIS_CLARO
    left_panel.line.fill.background()

    right_panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(4.75), Inches(1.15), Inches(8.25), Inches(5.75))
    right_panel.fill.solid()
    right_panel.fill.fore_color.rgb = BLANCO
    right_panel.line.color.rgb = RGBColor(0xDF, 0xE4, 0xEA)


def _add_asistente_preview(slide, empresa: Empresa, asistentes: List[Asistente]):
    _add_textbox(slide, Inches(0.6), Inches(1.3), Inches(3.7), Inches(0.35), "Asistentes y representación", size=14, bold=True, color=AZUL_INDIAN)
    logo_path = BASE_DIR / _safe_text(empresa.logo_path)
    _add_image_or_placeholder(slide, logo_path, Inches(0.6), Inches(1.7), Inches(1.5), Inches(0.9), "Logo empresa placeholder")

    if asistentes:
        asistente = asistentes[0]
        photo_path = BASE_DIR / _safe_text(asistente.foto_path)
        _add_image_or_placeholder(slide, photo_path, Inches(0.6), Inches(2.9), Inches(0.95), Inches(0.95), "Foto asistente placeholder")
        verif = "verificado" if asistente.verificado.lower() == "sí" else "pendiente de verificación"
        txt = f"{_safe_text(asistente.nombre)}\n{_safe_text(asistente.cargo)}\n{verif} · {_safe_text(asistente.linkedin) if asistente.linkedin else _safe_text(asistente.fuente)}"
    else:
        _add_image_or_placeholder(slide, Path(""), Inches(0.6), Inches(2.9), Inches(0.95), Inches(0.95), "Foto asistente placeholder")
        txt = "Nombre: pendiente de verificación\nCargo: pendiente de verificación\nFuente: pendiente de verificación"

    _add_textbox(slide, Inches(1.7), Inches(2.9), Inches(2.5), Inches(1.2), txt, size=10)


def _add_right_content(slide, empresa: Empresa):
    _add_textbox(slide, Inches(5.05), Inches(1.35), Inches(7.6), Inches(0.35), "Resumen estratégico", size=14, bold=True, color=AZUL_INDIAN)
    blocks = [
        ("Perfil empresa", empresa.perfil_empresa),
        ("Tamaño / presencia", empresa.tamaño_aproximado),
        ("Marcas relevantes", empresa.marcas),
        ("Interés para Indian", empresa.interés_para_indian),
        ("Riesgos / competencia", empresa.riesgos),
        ("Objetivo recomendado", empresa.objetivo_conversación),
    ]
    y = 1.8
    for title, value in blocks:
        _add_textbox(slide, Inches(5.05), Inches(y), Inches(2.2), Inches(0.28), title, size=11, bold=True, color=MARRON_CAFE)
        _add_textbox(slide, Inches(7.2), Inches(y), Inches(5.35), Inches(0.55), _safe_text(value), size=11)
        y += 0.8


def _add_footer(slide, empresa: Empresa):
    footer = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(6.95), Inches(13.333), Inches(0.55))
    footer.fill.solid()
    footer.fill.fore_color.rgb = GRIS_CLARO
    footer.line.fill.background()

    updated = dt.date.today().strftime("%d/%m/%Y")
    _add_textbox(slide, Inches(0.45), Inches(7.1), Inches(4.2), Inches(0.2), "Dossier interno – Indian Ecotrade", size=10, color=GRIS_TEXTO)
    _add_textbox(slide, Inches(4.9), Inches(7.1), Inches(3.0), Inches(0.2), f"Actualizado: {updated}", size=10, color=GRIS_TEXTO)
    _add_textbox(slide, Inches(9.1), Inches(7.08), Inches(3.7), Inches(0.25), f"Prioridad: {_safe_text(empresa.prioridad)}", size=11, bold=True, color=AZUL_INDIAN, align=PP_ALIGN.RIGHT)


def export_pdf(pptx_path: Path, pdf_path: Path) -> None:
    output_dir = str(pdf_path.parent.resolve())
    subprocess.run([
        LIBREOFFICE_PATH,
        "--headless",
        "--convert-to", "pdf",
        str(pptx_path.resolve()),
        "--outdir",
        output_dir,
    ], check=True)
    generated = pdf_path.parent / f"{pptx_path.stem}.pdf"
    if generated.exists() and generated != pdf_path:
        generated.replace(pdf_path)


def _load_data() -> tuple[list[Empresa], dict[str, list[Asistente]]]:
    empresas = [Empresa(**row) for row in _load_csv(EMPRESAS_CSV)]
    asistentes_rows = [Asistente(**row) for row in _load_csv(ASISTENTES_CSV)]
    asistentes_map: Dict[str, List[Asistente]] = {}
    for asistente in asistentes_rows:
        asistentes_map.setdefault(asistente.empresa, []).append(asistente)
    return empresas, asistentes_map


def build_test_slide() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    empresas, asistentes_map = _load_data()
    empresa = empresas[0] if empresas else Empresa(*(["pendiente de verificación"] * 12))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _draw_master_layout(slide, empresa)
    _add_asistente_preview(slide, empresa, asistentes_map.get(empresa.empresa, []))
    _add_right_content(slide, empresa)
    _add_footer(slide, empresa)

    prs.save(str(TEST_PPTX_OUTPUT.resolve()))
    export_pdf(TEST_PPTX_OUTPUT, TEST_PDF_OUTPUT)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--full", action="store_true")
    args = parser.parse_args()

    if args.full:
        print("Modo full preparado para uso posterior vía CSV.")
    build_test_slide()
    print(f"OK: generado test en {TEST_PPTX_OUTPUT} y {TEST_PDF_OUTPUT}")


if __name__ == "__main__":
    main()
