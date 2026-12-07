"""Precisa el alcance metodológico de SFT compacto (350 diálogos / unseen domain facts) en 4.5.2 y 4.5.3.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Cierre de 4.5.2 (justo antes de 4.5.3): inserta un párrafo metodológico que delimita el alcance
   interpretativo del 2,00% de Gemma-4 Fine-Tuned (incapacidad de un SFT compacto de 350 diálogos
   sin preentrenamiento continuo para generalizar hechos normativos no vistos frente a la
   generalización zero-shot de Sipán-STAIR RAG sobre las 267 secciones reglamentarias).
2. Sección 4.5.3: sustituye "por incompetencia fáctica del modelo sin recuperación)" por la
   formulación técnica precisa sobre el SFT compacto de 350 diálogos y hechos normativos no vistos.
3. Strict Boundary: mantiene intacto el marcador de 5. DISCUSIÓN DE RESULTADOS.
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

HEADING_453_DOCX = "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"
HEADING_453_MD = f"### {HEADING_453_DOCX}"
PREV_NOTE_PREFIX_DOCX = "Nota. Medición de tiempos de respuesta extremo a extremo"
PREV_NOTE_MD = (
    "*Nota.* Medición de tiempos de respuesta extremo a extremo en segundos durante la ejecución de la "
    "Décima Tanda (`N = 50` consultas independientes; media global de `12,46 s` en Sipán-STAIR RAG "
    "frente a `11,28 s` en Gemma-4 Fine-Tuned)."
)

NEW_PARA_452 = (
    "Desde una perspectiva metodológica, corresponde precisar el alcance interpretativo del 2,00% "
    "registrado por Gemma-4 Fine-Tuned: dado que el conjunto de prueba contiene hechos privados específicos "
    "que no figuraron en los 350 diálogos de entrenamiento, este resultado no implica que la adaptación "
    "mediante LoRA sea inútil en términos generales, sino que demuestra la incapacidad del ajuste fino "
    "supervisado compacto (350 diálogos sin preentrenamiento continuo) para generalizar hechos normativos "
    "no vistos (*unseen domain facts*) frente a la recuperación documental (Farahani & Johansson, 2024; "
    "Lewis et al., 2020). Precisamente esta restricción estructural reproduce la realidad operativa de los "
    "servicios de TI universitarios, donde los estudiantes formulan consultas inéditas sobre cualquiera de las "
    "267 secciones reglamentarias sujetas a reformas semestrales. Pretender memorizar cada tarifa, plazo o "
    "interfaz mediante ajuste fino supervisado exigiría generar miles de pares sintéticos exhaustivos con "
    "reentrenamiento periódico cada ciclo académico o ejecutar preentrenamiento continuo en clústeres GPU, "
    "escenarios inviables en infraestructura local de 16 GB y contrarios a los principios de sostenibilidad "
    "computacional (Schwartz et al., 2020). En contraste, la arquitectura Sipán-STAIR RAG generaliza en "
    "*zero-shot* sobre la totalidad del acervo normativo vigente con la sola indexación incremental de los "
    "manuales actualizados (Gao et al., 2023)."
)

OLD_453_PHRASE = "por incompetencia fáctica del modelo sin recuperación)"
NEW_453_PHRASE = (
    "por incapacidad del ajuste fino supervisado compacto de 350 diálogos sin preentrenamiento continuo "
    "para generalizar hechos normativos no vistos frente a la recuperación documental)"
)

CAP5_MARKER = "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]"


def _replace_in_single_run_or_span(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` en runs romanos sin alterar formato ni runs vecinos."""
    full_text = p.text
    idx = full_text.find(old_plain)
    if idx == -1:
        return False

    runs = list(p.runs)
    for r in runs:
        if old_plain in r.text:
            r.text = r.text.replace(old_plain, new_plain, 1)
            return True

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


def _locate_453_docx(doc: docx.Document) -> tuple[int, docx.text.paragraph.Paragraph]:
    """Localiza el encabezado 4.5.3 y verifica la nota previa de la Figura 9."""
    matches = [
        (i, p)
        for i, p in enumerate(doc.paragraphs)
        if p.text.strip() == HEADING_453_DOCX and p.style.name.startswith("Heading")
    ]
    assert len(matches) == 1, f"Encabezado 4.5.3 esperado 1 vez, hallados={len(matches)}"
    idx, h_para = matches[0]
    assert idx > 0
    prev_text = doc.paragraphs[idx - 1].text.strip()
    assert prev_text.startswith(PREV_NOTE_PREFIX_DOCX), (
        f"El párrafo previo a 4.5.3 no inicia con '{PREV_NOTE_PREFIX_DOCX}': '{prev_text[:80]}'"
    )
    plain_new = NEW_PARA_452.replace("*", "")
    assert not any(plain_new in p.text for p in doc.paragraphs), "Párrafo 4.5.2 ya existe en DOCX"
    return idx, h_para


def apply_docx(dry_run: bool = False) -> Path | None:
    """Inserta el matiz en 4.5.2 y corrige 4.5.3 en .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    _, h_453 = _locate_453_docx(doc)
    hits_453_d = sum(1 for p in doc.paragraphs if OLD_453_PHRASE in p.text)
    assert hits_453_d == 1, f"Frase 4.5.3 DOCX esperada 1 vez, halladas={hits_453_d}"

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    old_block_md = f"{PREV_NOTE_MD}\n\n{HEADING_453_MD}"
    assert md_text.count(old_block_md) == 1, f"Ancla MD 4.5.2->4.5.3 count={md_text.count(old_block_md)}"
    assert md_text.count(OLD_453_PHRASE) == 1, f"Frase 4.5.3 MD count={md_text.count(OLD_453_PHRASE)}"
    assert NEW_PARA_452 not in md_text, "Párrafo 4.5.2 ya existe en MD"

    if dry_run:
        print("[DRY-RUN OK] Anclas 4.5.2 -> 4.5.3 y frase 4.5.3 verificadas en DOCX y TESIS.md")
        return None

    create_backup(ws_docx)

    new_p = h_453.insert_paragraph_before("")
    cap4_base.style_body_para(new_p)
    cap4_base.add_formatted_runs(new_p, NEW_PARA_452, font_size_pt=12.0)
    print(f"[OK DOCX] Párrafo metodológico SFT insertado al cierre de 4.5.2 ({len(new_p.text.split())} palabras)")

    hits = sum(1 for p in doc.paragraphs if _replace_in_single_run_or_span(p, OLD_453_PHRASE, NEW_453_PHRASE))
    assert hits == 1, f"Reemplazo 4.5.3 DOCX: {hits}"
    print("[OK DOCX] Ajuste semántico aplicado en 4.5.3")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza ambos cambios en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    old_block_md = f"{PREV_NOTE_MD}\n\n{HEADING_453_MD}"
    new_block_md = f"{PREV_NOTE_MD}\n\n{NEW_PARA_452}\n\n{HEADING_453_MD}"
    assert text.count(old_block_md) == 1, f"Ancla MD 4.5.2 count={text.count(old_block_md)}"
    text = text.replace(old_block_md, new_block_md, 1)
    print("[OK MD]   Párrafo metodológico SFT insertado al cierre de 4.5.2")

    assert text.count(OLD_453_PHRASE) == 1, f"Frase 4.5.3 MD count={text.count(OLD_453_PHRASE)}"
    text = text.replace(OLD_453_PHRASE, NEW_453_PHRASE, 1)
    print("[OK MD]   Ajuste semántico aplicado en 4.5.3")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica ubicación, cursivas, ausencia de 'incompetencia fáctica', Strict Boundary e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    plain_new = NEW_PARA_452.replace("*", "")
    matches_453 = [
        i
        for i, p in enumerate(d.paragraphs)
        if p.text.strip() == HEADING_453_DOCX and p.style.name.startswith("Heading")
    ]
    assert len(matches_453) == 1
    idx_453 = matches_453[0]
    p_inserted = d.paragraphs[idx_453 - 1]
    assert p_inserted.text.strip() == plain_new, "El párrafo previo a 4.5.3 no coincide"
    assert d.paragraphs[idx_453 - 2].text.strip().startswith(PREV_NOTE_PREFIX_DOCX), "Orden previo a 4.5.3 alterado"

    italic_terms = {r.text for r in p_inserted.runs if r.italic}
    for term in ("unseen domain facts", "zero-shot"):
        assert term in italic_terms, f"Falta cursiva '{term}' en párrafo 4.5.2: {italic_terms}"
    assert not any(r.bold for r in p_inserted.runs), "El párrafo 4.5.2 no debe tener negritas inline"

    expected_md_block = f"{PREV_NOTE_MD}\n\n{NEW_PARA_452}\n\n{HEADING_453_MD}"
    assert md.count(expected_md_block) == 1, "Bloque 4.5.2 ausente en TESIS.md"

    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )
    assert "incompetencia fáctica" not in full_docx, "'incompetencia fáctica' residual en DOCX"
    assert "incompetencia fáctica" not in md, "'incompetencia fáctica' residual en MD"
    assert NEW_453_PHRASE in full_docx and NEW_453_PHRASE in md, "Falta ajuste semántico en 4.5.3"
    assert CAP5_MARKER in full_docx and CAP5_MARKER in md, "Marcador Cap. 5 alterado"

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 115, f"Refs={len(refs)} != 115"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment in (WD_ALIGN_PARAGRAPH.LEFT, None))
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
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT/None={left_count}/115), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34={bold_c34}."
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
