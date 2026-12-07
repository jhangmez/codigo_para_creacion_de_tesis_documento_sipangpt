"""Reemplaza las Figuras 5, 6 y 7 en el documento Word con las capturas limpias de origen.

Actualiza exclusivamente el elemento gráfico de las Figuras 5, 6 y 7 en
TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx conservando intactos los títulos,
notas, marcadores (_RefFig5..7), tablas y campos dinámicos PAGEREF.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "figures"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

UI_FIGURES: list[tuple[str, str]] = [
    ("Figura 5", "figura_5_ui_chat_citas.png"),
    ("Figura 6", "figura_6_ui_admin_ingesta.png"),
    ("Figura 7", "figura_7_ui_politicas_rag.png"),
]


def _reembed_figure(doc: docx.Document, fig_label: str, png_name: str) -> None:
    """Reemplaza la imagen PNG de `fig_label` manteniendo título, nota y marcador."""
    png_path = FIG_DIR / png_name
    assert png_path.exists(), f"Falta imagen PNG: {png_path}"

    idx = next(
        (i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == fig_label),
        None,
    )
    assert idx is not None, f"No se encontró etiqueta '{fig_label}' en .docx"

    p_img = doc.paragraphs[idx + 2]
    drawings = p_img._p.findall(f".//{{{W_NS}}}drawing")
    assert drawings, f"El párrafo '{fig_label}' (+2) no contiene w:drawing existente"

    p_pr = p_img._p.find(qn("w:pPr"))
    for child in list(p_img._p):
        if child is not p_pr:
            p_img._p.remove(child)

    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(png_path), width=Cm(14.2))
    print(f"[IMG DOCX] {fig_label} <- {png_name} (14,2 cm)")


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)

    doc = docx.Document(str(ws_docx))
    for fig_label, png_name in UI_FIGURES:
        _reembed_figure(doc, fig_label, png_name)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)

    reloaded = docx.Document(str(ws_docx))
    total_drawings = len(reloaded.element.body.findall(f".//{{{W_NS}}}drawing"))
    assert total_drawings == 11, f"Se esperaban 11 imágenes w:drawing, hay {total_drawings}"
    assert len(reloaded.tables) == 14, f"Se esperaban 14 tablas, hay {len(reloaded.tables)}"

    instr_texts = "".join(el.text or "" for el in reloaded.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF\s+_RefFig\d+", instr_texts))
    tab_refs = len(re.findall(r"PAGEREF\s+_RefTab\d+", instr_texts))
    assert fig_refs == 11, f"Se esperaban 11 PAGEREF _RefFig, hay {fig_refs}"
    assert tab_refs == 14, f"Se esperaban 14 PAGEREF _RefTab, hay {tab_refs}"

    print(
        f"[VERIFICACION OK] Drawings={total_drawings}, Tablas={len(reloaded.tables)}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs})"
    )


if __name__ == "__main__":
    main()
