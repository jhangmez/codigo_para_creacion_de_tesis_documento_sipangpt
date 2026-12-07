"""Aplicación quirúrgica de 3 micro-detalles finales en 2.2.2.7, 4.4.1 y Tabla 5.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. 2.2.2.7: reemplaza el dato empírico adelantado ("los trece manuales de la muestra (89 907 palabras) caben")
   por formulación conceptual ("un subconjunto acotado de manuales operativos quepa").
2. 4.4.1: reemplaza "razonamiento profundo (thinking process)" por "razonamiento integrado (thinking_level='low')"
   preservando las cursivas vecinas (serverless, cold start) y formato plano del nuevo tramo.
3. Tabla 5 (fila Nodo Edge): completa especificaciones técnicas con 10 núcleos, 16 GB de memoria
   unificada, aceleración GPU Metal y framework Apple MLX en espejo exacto con la Tabla 9.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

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

# 1. 2.2.2.7 (idéntico en DOCX y MD)
OLD_2227 = "aun cuando los trece manuales de la muestra (89 907 palabras) caben en ventanas de un millón de tokens,"
NEW_2227 = "aun cuando un subconjunto acotado de manuales operativos quepa en ventanas de un millón de tokens,"

# 2. 4.4.1 (DOCX plano vs MD con backticks)
OLD_441_DOCX = "consultas RAG con razonamiento profundo (thinking process), cuya latencia media alcanzó 12,46 s"
NEW_441_DOCX = "consultas RAG con razonamiento integrado (thinking_level='low'), cuya latencia media alcanzó 12,46 s"
OLD_441_MD = "consultas RAG con razonamiento profundo (*thinking process*), cuya latencia media alcanzó 12,46 s"
NEW_441_MD = "consultas RAG con razonamiento integrado (`thinking_level='low'`), cuya latencia media alcanzó 12,46 s"

# 3. Tabla 5 (idéntico en DOCX y MD)
OLD_TAB5 = "Apple Mac Mini con procesador Apple Silicon M4 (arquitectura ARM64 con Memoria Unificada y aceleración Metal Performance Shaders)"
NEW_TAB5 = "Apple Mac Mini con procesador Apple Silicon M4 de 10 núcleos (arquitectura ARM64, 16 GB de memoria unificada, aceleración GPU Metal y framework Apple MLX)"


def _replace_span_as_plain(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` a través de runs dejando el nuevo texto en formato romano normal (sin bold ni italic)."""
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
    assert not any(runs[k].bold for k in range(start_run, end_run + 1)), (
        f"Coincidencia cruzó run en negrita en '{p.text[:50]}'"
    )

    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]

    runs[start_run].text = prefix + new_plain + suffix
    runs[start_run].italic = False
    runs[start_run].bold = False
    for k in range(start_run + 1, end_run + 1):
        runs[k].text = ""
    return True


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Valida los 3 objetivos exactamente una vez en DOCX y TESIS.md."""
    hits_2227_d = sum(1 for p in doc.paragraphs if OLD_2227 in p.text)
    hits_441_d = sum(1 for p in doc.paragraphs if OLD_441_DOCX in p.text)
    hits_t5_d = sum(
        1
        for row in doc.tables[4].rows
        for cell in row.cells
        for p in cell.paragraphs
        if OLD_TAB5 in p.text
    )
    assert hits_2227_d == 1, f"[DRY-RUN] 2.2.2.7 DOCX: {hits_2227_d}"
    assert hits_441_d == 1, f"[DRY-RUN] 4.4.1 DOCX: {hits_441_d}"
    assert hits_t5_d == 1, f"[DRY-RUN] Tabla 5 DOCX: {hits_t5_d}"

    assert md_text.count(OLD_2227) == 1, f"[DRY-RUN] 2.2.2.7 MD: {md_text.count(OLD_2227)}"
    assert md_text.count(OLD_441_MD) == 1, f"[DRY-RUN] 4.4.1 MD: {md_text.count(OLD_441_MD)}"
    assert md_text.count(OLD_TAB5) == 1, f"[DRY-RUN] Tabla 5 MD: {md_text.count(OLD_TAB5)}"
    print("[DRY-RUN OK] 2.2.2.7, 4.4.1 y Tabla 5 localizados (1x cada uno en DOCX y MD)")


def apply_docx(dry_run: bool = False) -> Path | None:
    """Aplica los 3 micro-detalles en .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    if dry_run:
        ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
        md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
        _check_dry_run(doc, md_text)
        return None

    create_backup(ws_docx)

    hits_2227 = sum(1 for p in doc.paragraphs if _replace_span_as_plain(p, OLD_2227, NEW_2227))
    assert hits_2227 == 1, f"2.2.2.7 DOCX: {hits_2227}"
    print("[OK DOCX] 2.2.2.7 dato adelantado reemplazado por formulación conceptual")

    hits_441 = sum(1 for p in doc.paragraphs if _replace_span_as_plain(p, OLD_441_DOCX, NEW_441_DOCX))
    assert hits_441 == 1, f"4.4.1 DOCX: {hits_441}"
    print("[OK DOCX] 4.4.1 razonamiento integrado (thinking_level='low')")

    hits_t5 = sum(
        1
        for row in doc.tables[4].rows
        for cell in row.cells
        for p in cell.paragraphs
        if _replace_span_as_plain(p, OLD_TAB5, NEW_TAB5)
    )
    assert hits_t5 == 1, f"Tabla 5 DOCX: {hits_t5}"
    print("[OK DOCX] Tabla 5 fila Nodo Edge actualizada en espejo con Tabla 9")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza los 3 micro-detalles en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_s, new_s in (
        ("2.2.2.7 conceptual", OLD_2227, NEW_2227),
        ("4.4.1 thinking_level='low'", OLD_441_MD, NEW_441_MD),
        ("Tabla 5 Nodo Edge", OLD_TAB5, NEW_TAB5),
    ):
        assert text.count(old_s) == 1, f"{label} MD count={text.count(old_s)}"
        text = text.replace(old_s, new_s, 1)
        print(f"[OK MD]   {label}")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica presencia/ausencia, cursivas en 4.4.1, Tabla 5 e invariantes globales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for old_d, new_d in ((OLD_2227, NEW_2227), (OLD_441_DOCX, NEW_441_DOCX), (OLD_TAB5, NEW_TAB5)):
        assert old_d not in full_docx, f"Texto antiguo residual en DOCX: {old_d}"
        assert new_d in full_docx, f"Texto nuevo ausente en DOCX: {new_d}"

    for old_m, new_m in ((OLD_2227, NEW_2227), (OLD_441_MD, NEW_441_MD), (OLD_TAB5, NEW_TAB5)):
        assert old_m not in md, f"Texto antiguo residual en MD: {old_m}"
        assert new_m in md, f"Texto nuevo ausente en MD: {new_m}"

    p_441 = [p for p in d.paragraphs if NEW_441_DOCX in p.text]
    assert len(p_441) == 1
    italic_runs = [r.text for r in p_441[0].runs if r.italic]
    assert italic_runs.count("serverless") == 2 and "cold start" in italic_runs, (
        f"Cursivas alteradas en 4.4.1: {italic_runs}"
    )
    assert not any(r.bold for r in p_441[0].runs), "4.4.1 no debe tener negritas inline"

    row_edge = d.tables[4].rows[1].cells[1].text
    for spec in ("10 núcleos", "16 GB de memoria unificada", "Apple MLX"):
        assert spec in row_edge, f"Falta '{spec}' en Tabla 5"

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 115, f"Refs={len(refs)} != 115"
    # None hereda de Normal (izquierda en OpenXML) y WD_ALIGN_PARAGRAPH.LEFT es izquierda explícita
    left_count = sum(
        1 for p in refs if p.paragraph_format.alignment in (WD_ALIGN_PARAGRAPH.LEFT, None)
    )
    assert left_count == 115, f"LEFT={left_count}/115"

    in_c34 = False
    bold_c34 = 0
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading") or re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        if any(r.bold for r in p.runs):
            bold_c34 += 1
    assert bold_c34 == 0, f"BoldProsaCap34={bold_c34}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert drawings == 10 and tables == 14 and fig_refs == 10 and tab_refs == 14 and dollars == 0, (
        f"Invariantes fallaron: Drawings={drawings}, Tablas={tables}, Fig={fig_refs}, Tab={tab_refs}, Dollars={dollars}"
    )

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT={left_count}/115), Drawings={drawings}, Tablas={tables}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34={bold_c34}."
    )


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--verify-only", action="store_true")
    args = parser.parse_args()

    if args.dry_run:
        apply_docx(dry_run=True)
        return

    if args.verify_only:
        verify(
            get_workspace_path(DOCUMENT_DEFAULT_NAME),
            get_workspace_path(MARKDOWN_DEFAULT_NAME),
        )
        return

    ws_docx = apply_docx(dry_run=False)
    ws_md = apply_md()
    assert ws_docx is not None
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
