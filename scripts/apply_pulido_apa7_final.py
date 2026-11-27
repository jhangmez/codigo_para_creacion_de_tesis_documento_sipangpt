"""Pulido tipográfico APA 7 final (8. REFERENCIAS alineadas a la izquierda y pesos RAG naturales).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. 8. REFERENCIAS (APA 7 §2.23): establece alineación izquierda (WD_ALIGN_PARAGRAPH.LEFT) en los
   115 párrafos de referencias manteniendo sangría francesa de 1,27 cm, interlineado 1,5 y
   space_after = 6 pt, evitando huecos visuales causados por justificación antes de URLs/DOIs largos.
2. 4.3.2 y 4.3.4: redacta las constantes largas RAG_APPROVAL_RESOLUTION_PENALTY, RAG_COST_TABLE_BOOST
   y RAG_MAX_CHUNKS_PER_DOC en lenguaje técnico natural para evitar estiramientos excesivos de línea.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# (etiqueta, old_md, new_md, old_docx, new_docx)
SPAN_CHANGES: list[tuple[str, str, str, str, str]] = [
    (
        "4.3.2 pesos RAG en prosa natural",
        (
            "penalización explícita a resoluciones aprobatorias de directorio (`RAG_APPROVAL_RESOLUTION_PENALTY = 0,22`) "
            "e impulso a fragmentos que contienen tablas de costos y tarifarios (`RAG_COST_TABLE_BOOST = 0,11`)."
        ),
        (
            "penalización explícita de 0,22 a resoluciones aprobatorias de directorio e impulso de 0,11 a "
            "fragmentos que contienen tablas de costos y tarifarios."
        ),
        (
            "penalización explícita a resoluciones aprobatorias de directorio (RAG_APPROVAL_RESOLUTION_PENALTY = 0,22) "
            "e impulso a fragmentos que contienen tablas de costos y tarifarios (RAG_COST_TABLE_BOOST = 0,11)."
        ),
        (
            "penalización explícita de 0,22 a resoluciones aprobatorias de directorio e impulso de 0,11 a "
            "fragmentos que contienen tablas de costos y tarifarios."
        ),
    ),
    (
        "4.3.4 pesos y diversidad en prosa natural",
        (
            "aplica la penalización a resoluciones aprobatorias (`RAG_APPROVAL_RESOLUTION_PENALTY = 0,22`) e impulso "
            "a tablas tarifarias (`RAG_COST_TABLE_BOOST = 0,11`), ejecuta expansión contextual de fragmentos vecinos "
            "(`chunkIndex ± 1`) para reconstruir artículos contiguos y garantiza diversidad documental por fuente "
            "(`RAG_MAX_CHUNKS_PER_DOC = 3`)"
        ),
        (
            "aplica la penalización de 0,22 a resoluciones aprobatorias e impulso de 0,11 a tablas tarifarias, "
            "ejecuta expansión contextual de fragmentos vecinos (`chunkIndex ± 1`) para reconstruir artículos "
            "contiguos y garantiza diversidad documental con un máximo de 3 fragmentos por fuente"
        ),
        (
            "aplica la penalización a resoluciones aprobatorias (RAG_APPROVAL_RESOLUTION_PENALTY = 0,22) e impulso "
            "a tablas tarifarias (RAG_COST_TABLE_BOOST = 0,11), ejecuta expansión contextual de fragmentos vecinos "
            "(chunkIndex ± 1) para reconstruir artículos contiguos y garantiza diversidad documental por fuente "
            "(RAG_MAX_CHUNKS_PER_DOC = 3)"
        ),
        (
            "aplica la penalización de 0,22 a resoluciones aprobatorias e impulso de 0,11 a tablas tarifarias, "
            "ejecuta expansión contextual de fragmentos vecinos (chunkIndex ± 1) para reconstruir artículos "
            "contiguos y garantiza diversidad documental con un máximo de 3 fragmentos por fuente"
        ),
    ),
]


def _replace_plain_in_para(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` en runs romanos sin alterar formato ni runs vecinos."""
    full_text = p.text
    idx = full_text.find(old_plain)
    if idx == -1:
        return False
    runs = list(p.runs)
    pos = 0
    spans: list[tuple[int, int, int]] = []
    for r_idx, r in enumerate(runs):
        r_len = len(r.text)
        spans.append((r_idx, pos, pos + r_len))
        pos += r_len
    end_target = idx + len(old_plain)
    start_run = next(i for i, s, e in spans if s <= idx < e)
    end_run = next(i for i, s, e in spans if s < end_target <= e)
    for k in range(start_run, end_run + 1):
        assert not runs[k].italic and not runs[k].bold, (
            f"Coincidencia cruzó run formateado en '{p.text[:50]}'"
        )
    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]
    runs[start_run].text = prefix + new_plain + suffix
    for k in range(start_run + 1, end_run + 1):
        runs[k].text = ""
    return True


def apply_docx() -> Path:
    """Aplica alineación izquierda en 8. REFERENCIAS y limpia constantes largas en .docx."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 115, f"Se esperaban 115 referencias, hay {len(refs)}"
    for p in refs:
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.left_indent = Cm(1.27)
        pf.first_line_indent = Cm(-1.27)
        pf.line_spacing = 1.5
        pf.space_after = Pt(6)
    print(f"[OK DOCX] 8. REFERENCIAS alineadas a la izquierda ({len(refs)} entradas APA 7)")

    for label, _, _, old_docx, new_docx in SPAN_CHANGES:
        hits = sum(1 for p in doc.paragraphs if _replace_plain_in_para(p, old_docx, new_docx))
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza los reemplazos de 4.3.2 y 4.3.4 en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_md, new_md, _, _ in SPAN_CHANGES:
        assert text.count(old_md) == 1, f"{label} en TESIS.md"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica alineación izquierda en las 115 referencias, ausencia de constantes y 0 negritas."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 115
    left_count = sum(1 for p in refs if p.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT)
    assert left_count == 115, f"Solo {left_count}/115 referencias con alineación LEFT"

    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )
    for bad in ("RAG_APPROVAL_RESOLUTION_PENALTY", "RAG_COST_TABLE_BOOST", "RAG_MAX_CHUNKS_PER_DOC"):
        assert bad not in full_docx, f"Constante residual en DOCX: {bad!r}"
        assert bad not in md, f"Constante residual en MD: {bad!r}"

    # Cero negritas inline en prosa Cap. 3-4
    in_c34 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading") or re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        for r in p.runs:
            assert not r.bold, f"Negrita inline en prosa Cap. 3-4: {t[:60]!r}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert drawings == 10 and tables == 14 and fig_refs == 10 and tab_refs == 14 and dollars == 0

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT={left_count}/115), Drawings={drawings}, Tablas={tables}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34=0."
    )


def main() -> None:
    ws_docx = apply_docx()
    ws_md = apply_md()
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
