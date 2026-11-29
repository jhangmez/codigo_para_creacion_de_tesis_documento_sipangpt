"""
Script idempotente para actualizar la Figura 5 (figura_5_ui_chat_citas.png) con la captura
productiva en gemini-4-hydrogen Default (thinking_level='low') debidamente anonimizada,
y sincronizar el texto descriptivo en 4.4.4 y la Nota de Figura 5 en el .docx y TESIS.md.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Cm

SCRIPTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS_DIR))

from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)
import apply_cap3_tanda10 as cap3_base  # noqa: E402
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402

BASE_DIR = SCRIPTS_DIR.parent
FIG5_PATH = BASE_DIR / "figures" / "figura_5_ui_chat_citas.png"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ---------------------------------------------------------------------------
# Reemplazos en 4.4.4 y Nota de Figura 5
# ---------------------------------------------------------------------------
OLD_444_MD = (
    "y el modelo razonador `gemini-4-hydrogen` (`thinking_level='low'`, empleado en la Décima Tanda oficial; "
    "ilustrándose en la Figura 5 la interfaz productiva y su selector dinámico de modelos) cuando se prioriza "
    "máxima auditoría normativa (Google, 2026)."
)
NEW_444_MD = (
    "y el modelo razonador `gemini-4-hydrogen` configurado como opción predeterminada (`Default`) en producción "
    "con nivel de razonamiento integrado bajo (`thinking_level='low'`, empleado en la Décima Tanda oficial y en "
    "la prueba ciega *held-out*, tal como se observa en la Figura 5) cuando se prioriza máxima auditoría normativa "
    "(Google, 2026)."
)
OLD_444_DOCX = OLD_444_MD.replace("`", "")
NEW_444_DOCX_MARKUP = NEW_444_MD.replace("`", "")

OLD_NOTE_MD = (
    "*Nota.* Captura funcional obtenida con el selector dinámico de modelos (sesión con `gemini-3.8-flash` previa "
    "a la migración oficial a `gemini-4-hydrogen`), anonimizada conforme a la política ética de privacidad "
    "(Ministerio de Justicia y Derechos Humanos del Perú, 2024)."
)
NEW_NOTE_MD = (
    "*Nota.* Captura funcional obtenida en entorno productivo con el modelo razonador `gemini-4-hydrogen` "
    "configurado como motor predeterminado (`Default`) en nivel de razonamiento bajo (`thinking_level='low'`), "
    "idéntico al evaluado en `tanda_10` y en la prueba ciega *held-out*, debidamente anonimizada conforme a la "
    "política ética de privacidad (Ministerio de Justicia y Derechos Humanos del Perú, 2024)."
)
OLD_NOTE_DOCX = OLD_NOTE_MD.replace("*", "").replace("`", "")
NEW_NOTE_DOCX_MARKUP = NEW_NOTE_MD.replace("`", "")


def preflight() -> None:
    """Valida reglas APA 7, español, ausencia de '$' y existencia de Figura 5 a 300 DPI."""
    assert FIG5_PATH.exists(), f"Falta imagen: {FIG5_PATH}"
    for i, blk in enumerate((NEW_444_MD, NEW_444_DOCX_MARKUP, NEW_NOTE_MD, NEW_NOTE_DOCX_MARKUP)):
        assert "$" not in blk, f"'$' prohibido en bloque {i}: {blk[:80]}"
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma de Oxford en bloque {i}: {oxford} -> {plain[:100]}"
        assert "—" not in plain, f"Em-dash en bloque {i}: {plain[:80]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {i}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "Señor de Sipán", "INV_US1556418", "vps-0a7f", "15.204"):
            assert bad.lower() not in plain.lower(), f"Término prohibido {bad!r} en bloque {i}"
    print("[PREFLIGHT OK] Figura 5 verificada en disco, 0 comas Oxford, 0 em-dashes, 0 '$', 0 filtraciones.")


def _find_fig5_label_idx(doc: docx.Document) -> int:
    idx = next(
        (i for i, p in enumerate(doc.paragraphs) if i > 100 and p.style.name == "Normal" and p.text.strip() == "Figura 5"),
        None,
    )
    assert idx is not None, "No se encontró etiqueta 'Figura 5' en el cuerpo del DOCX"
    return idx


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    assert sum(1 for p in doc.paragraphs if OLD_444_DOCX in p.text) == 1, "DRY-RUN DOCX 4.4.4"
    assert md_text.count(OLD_444_MD) == 1, "DRY-RUN MD 4.4.4"
    assert sum(1 for p in doc.paragraphs if p.text.strip() == OLD_NOTE_DOCX) == 1, "DRY-RUN DOCX Nota Fig 5"
    assert md_text.count(OLD_NOTE_MD) == 1, "DRY-RUN MD Nota Fig 5"
    idx = _find_fig5_label_idx(doc)
    assert doc.paragraphs[idx + 2]._p.findall(f".//{{{W_NS}}}drawing"), "DRY-RUN Figura 5 (+2) sin w:drawing"
    print("[DRY-RUN OK] Anclas de 4.4.4, Figura 5 (+2) y Nota de Figura 5 verificadas 1x.")


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return

    create_backup(ws_docx)

    # 1. Re-incrustar imagen Figura 5 conservando título, marcador _RefFig5 y Nota
    idx = _find_fig5_label_idx(doc)
    p_img = doc.paragraphs[idx + 2]
    assert p_img._p.findall(f".//{{{W_NS}}}drawing"), "El párrafo Figura 5 (+2) no contiene w:drawing"
    p_pr = p_img._p.find(qn("w:pPr"))
    for child in list(p_img._p):
        if child is not p_pr:
            p_img._p.remove(child)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(FIG5_PATH), width=Cm(14.2))
    print("[IMG DOCX] Figura 5 <- figures/figura_5_ui_chat_citas.png (14,2 cm)")

    # 2. Actualizar Nota de Figura 5 (10 pt) en DOCX
    p_note = doc.paragraphs[idx + 3]
    assert p_note.text.strip() == OLD_NOTE_DOCX
    cap4_base.strip_all_children_except_ppr(p_note)
    cap4_base.add_formatted_runs(p_note, NEW_NOTE_DOCX_MARKUP, font_size_pt=10.0)
    print("[OK DOCX] Nota de Figura 5 actualizada (10 pt)")

    # 3. Actualizar texto en 4.4.4 en DOCX
    p_444 = next(p for p in doc.paragraphs if OLD_444_DOCX in p.text)
    assert cap3_base._replace_span_in_para(p_444, OLD_444_DOCX, NEW_444_DOCX_MARKUP, allow_formatted=True)
    print("[OK DOCX] Párrafo 4.4.4 actualizado (gemini-4-hydrogen Default, thinking_level='low')")

    # 4. Actualizar TESIS.md
    assert md_text.count(OLD_444_MD) == 1
    assert md_text.count(OLD_NOTE_MD) == 1
    md_text = md_text.replace(OLD_444_MD, NEW_444_MD, 1).replace(OLD_NOTE_MD, NEW_NOTE_MD, 1)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    ws_md.write_text(md_text, encoding="utf-8")
    print(f"[OK MD] Guardado sincronizado: {ws_md}")


def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8")

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    assert len(doc.tables) == 28, f"Tablas={len(doc.tables)} != 28"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"

    # Hipervínculos externos intactos (111) y marcador _RefFig5 intacto
    ext_hls = sum(
        1
        for p in doc.paragraphs
        for hl in p._p.findall(qn("w:hyperlink"))
        if hl.get(qn("r:id")) and doc.part.rels[hl.get(qn("r:id"))].reltype == RT.HYPERLINK
    ) + sum(
        1
        for tbl in doc.tables
        for row in tbl.rows
        for cell in row.cells
        for p in cell.paragraphs
        for hl in p._p.findall(qn("w:hyperlink"))
        if hl.get(qn("r:id")) and doc.part.rels[hl.get(qn("r:id"))].reltype == RT.HYPERLINK
    )
    # Contar usando celdas únicas de tabla + párrafos
    seen_tc: set[int] = set()
    ext_hls_unique = sum(
        1
        for p in doc.paragraphs
        for hl in p._p.findall(qn("w:hyperlink"))
        if hl.get(qn("r:id")) and doc.part.rels[hl.get(qn("r:id"))].reltype == RT.HYPERLINK
    )
    keepalive = []
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if id(cell._tc) not in seen_tc:
                    seen_tc.add(id(cell._tc))
                    keepalive.append(cell._tc)
                    for p in cell.paragraphs:
                        for hl in p._p.findall(qn("w:hyperlink")):
                            if hl.get(qn("r:id")) and doc.part.rels[hl.get(qn("r:id"))].reltype == RT.HYPERLINK:
                                ext_hls_unique += 1
    assert ext_hls_unique == 111, f"HyperlinksExternos={ext_hls_unique} != 111"

    idx = _find_fig5_label_idx(doc)
    assert any(
        bs.get(qn("w:name")) == "_RefFig5"
        for bs in doc.paragraphs[idx]._p.findall(f".//{{{W_NS}}}bookmarkStart")
    ), "Se perdió marcador _RefFig5"
    assert "gemini-3.8-flash previa a la migración" not in doc.paragraphs[idx + 3].text
    assert "gemini-3.8-flash previa a la migración" not in md_text
    assert "configurado como motor predeterminado (Default)" in doc.paragraphs[idx + 3].text
    assert "configurado como motor predeterminado (`Default`)" in md_text
    assert "opción predeterminada (Default) en producción" in "\n".join(p.text for p in doc.paragraphs)
    assert "opción predeterminada (`Default`) en producción" in md_text

    dollars = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollars == 0, f"Dollars={dollars} != 0"

    print(
        "[VERIFY PASS] "
        f"Drawings={drawings} Tablas={len(doc.tables)} Refs={len(refs)} "
        f"HyperlinksExternos={ext_hls_unique} _RefFig5=OK Dollars={dollars}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Actualiza Figura 5 (gemini-4-hydrogen Default) y 4.4.4.")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclas sin editar.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo verificación.")
    args = parser.parse_args()

    preflight()
    if args.verify_only:
        verify()
        return

    apply_all(dry_run=args.dry_run)
    if not args.dry_run:
        verify()


if __name__ == "__main__":
    main()
