"""Acredita integridad de data.jsonl/Parquet (0/400 errores) y aísla defecto hf_loader.py.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Tabla 14, fila #3: reemplaza el rótulo confuso "Contaminación ShareGPT" por la descripción
   precisa del defecto de deserialización multiturno en hf_loader.py y certifica 0/350 errores
   en train.
2. 4.1.2 (segundo párrafo) y Tabla 7 (fila Integridad y arquetipos): actualiza peso publicado
   en Hugging Face Hub (data.jsonl, 1 940 739 bytes; 1895,25 KiB), splits Parquet (train 350 /
   test 50), 0/400 errores de rol system y paridad 1-a-1 ShareGPT/ChatML.
3. 4.5.1 (primer párrafo): añade cláusula de blindaje que delimita el defecto exclusivamente al
   cargador evaluador hf_loader.py sin afectar los 350 diálogos consumidos en Unsloth.
4. Strict Boundary: mantiene intacto el marcador del Anexo E (Fase 5).
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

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

# 1. Tabla 14, fila #3 (doc.tables[13].rows[3])
OLD_T14_ROW3_MD = (
    "| 3 | Contaminación ShareGPT y pérdida de historial (tanda_5 a tanda_6) | "
    "Los 16 casos multiturno guardaban prompts de sistema como gpt y omitían el historial previo en inferencia y juicio. | "
    "Normalización role='system', get_inference_messages(), format_for_judge() y evaluación contra gpt_turns[-1]. | "
    "+7,00 pp globales (38% a 45%); multiturno 62,50%. |"
)

NEW_T14_C1 = "Defecto de deserialización multiturno en el cargador del benchmark (tanda_5 a tanda_6)"
NEW_T14_C2 = (
    "El cargador inicial de la suite evaluadora (hf_loader.py) deserializaba incorrectamente el turno system "
    "del split test como gpt al construir benchmark_test_50.jsonl y omitía el historial previo durante la inferencia "
    "y el juicio. La auditoría automatizada sobre el repositorio fuente en Hugging Face (data.jsonl y splits Parquet) "
    "certificó 0/400 errores de rol y paridad 1-a-1 ShareGPT/ChatML, descartando cualquier contaminación en el "
    "entrenamiento LoRA de Gemma-4."
)
NEW_T14_C3 = (
    'Corrección idempotente en hf_loader.py preservando role="system", inyección de historial con '
    "get_inference_messages(), formateo completo con format_for_judge() y evaluación estricta contra gpt_turns[-1]."
)
NEW_T14_C4 = "+7,00 pp globales (38% a 45%); multiturno 62,50%; integridad de entrenamiento verificada (0/350 errores en train)."

NEW_T14_ROW3_MD = f"| 3 | {NEW_T14_C1} | {NEW_T14_C2} | {NEW_T14_C3} | {NEW_T14_C4} |"

# 2a. 4.1.2 (segundo párrafo)
OLD_412_DOCX = "alcanzando 1895,64 KB en el archivo dataset_consolidado.jsonl con cero errores sintácticos y cero identificadores duplicados."
NEW_412_DOCX = (
    "consolidado localmente en dataset_consolidado.jsonl y publicado en Hugging Face Hub como data.jsonl "
    "(1 940 739 bytes; 1895,25 KiB) junto con sus particiones Parquet (train de 350 filas y test de 50 filas). "
    "Una auditoría estructural automatizada certificó 400/400 registros válidos con inicio estricto en rol system "
    "(0/400 errores), paridad exacta 1-a-1 entre conversations (ShareGPT) y messages (ChatML), cero turnos vacíos, "
    "cero identificadores duplicados y cero solapamiento entre entrenamiento y prueba."
)

OLD_412_MD = "alcanzando 1895,64 KB en el archivo `dataset_consolidado.jsonl` con cero errores sintácticos y cero identificadores duplicados."
NEW_412_MD = (
    "consolidado localmente en `dataset_consolidado.jsonl` y publicado en Hugging Face Hub como `data.jsonl` "
    "(1 940 739 bytes; 1895,25 KiB) junto con sus particiones Parquet (`train` de 350 filas y `test` de 50 filas). "
    "Una auditoría estructural automatizada certificó 400/400 registros válidos con inicio estricto en rol `system` "
    "(0/400 errores), paridad exacta 1-a-1 entre `conversations` (ShareGPT) y `messages` (ChatML), cero turnos vacíos, "
    "cero identificadores duplicados y cero solapamiento entre entrenamiento y prueba."
)

# 2b. Tabla 7, fila Integridad y arquetipos (doc.tables[6].rows[6])
OLD_T7_C2 = "280 monoturno (70,0%) y 120 multiturno (30,0%); peso consolidado: 1895,64 KB"
NEW_T7_C2 = "280 monoturno (70,0%) y 120 multiturno (30,0%); peso publicado: 1895,25 KiB (data.jsonl, 1 940 739 bytes)"

OLD_T7_C3 = "400 / 400 válidos (100,0%); 0 errores sintácticos; 0 IDs duplicados"
NEW_T7_C3 = "400 / 400 válidos (100,0%); 0 errores sintácticos; 0 IDs duplicados; 0/400 errores de rol system; paridad 1-a-1 ShareGPT/ChatML"

# 3. 4.5.1 (primer párrafo)
OLD_451_MD = (
    "Asimismo, se normalizó el protocolo multiturno (`BenchmarkCase`) preservando `role=\"system\"`, "
    "reconstruyendo el historial previo con `get_inference_messages()`, formateando el contexto mediante "
    "`format_for_judge()` y evaluando estrictamente la respuesta generada frente al último turno operativo "
    "`gpt_turns[-1]` como *Ground Truth*."
)
NEW_451_MD = (
    "Asimismo, a partir de la Sexta Tanda se corrigió el defecto de deserialización del cargador evaluador "
    "(`hf_loader.py`), preservando `role=\"system\"`, reconstruyendo el historial previo con "
    "`get_inference_messages()`, formateando el contexto mediante `format_for_judge()` y evaluando estrictamente "
    "la salida frente a `gpt_turns[-1]` como *Ground Truth*; la auditoría del archivo fuente `data.jsonl` y sus "
    "particiones Parquet confirmó que dicho fallo perteneció exclusivamente al extractor de evaluación y no "
    "afectó a los 350 diálogos íntegros consumidos durante el ajuste fino LoRA en Unsloth."
)

OLD_451_DOCX_PRE = (
    'Asimismo, se normalizó el protocolo multiturno (BenchmarkCase) preservando role="system", '
    "reconstruyendo el historial previo con get_inference_messages(), formateando el contexto mediante "
    "format_for_judge() y evaluando estrictamente la respuesta generada frente al último turno operativo "
    "gpt_turns[-1] como "
)
NEW_451_DOCX_PRE = (
    "Asimismo, a partir de la Sexta Tanda se corrigió el defecto de deserialización del cargador evaluador "
    '(hf_loader.py), preservando role="system", reconstruyendo el historial previo con '
    "get_inference_messages(), formateando el contexto mediante format_for_judge() y evaluando estrictamente "
    "la salida frente a gpt_turns[-1] como "
)
NEW_451_DOCX_POST_CLAUSE = (
    "; la auditoría del archivo fuente data.jsonl y sus particiones Parquet confirmó que dicho fallo "
    "perteneció exclusivamente al extractor de evaluación y no afectó a los 350 diálogos íntegros consumidos "
    "durante el ajuste fino LoRA en Unsloth."
)

ANEXO_E_MARKER = "[Redacción correspondiente a Anexo E. Dataset Consolidado de 400 Diálogos en Hugging Face Hub]"


def _replace_in_single_run_or_span(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` en runs romanos sin alterar formato ni runs vecinos."""
    full_text = p.text
    idx = full_text.find(old_plain)
    if idx == -1:
        return False

    runs = list(p.runs)
    for r in runs:
        if old_plain in r.text:
            assert not r.italic and not r.bold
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


def _set_cell_text_preserving_style(cell, new_text: str) -> None:
    """Actualiza el texto de una celda preservando fuente y tamaño del primer run."""
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = new_text
    for extra_p in cell.paragraphs[1:]:
        for r in extra_p.runs:
            r.text = ""


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Valida todos los anclas exactamente una vez en DOCX y TESIS.md."""
    t14_r3 = doc.tables[13].rows[3]
    assert t14_r3.cells[0].text.strip() == "3"
    assert "Contaminación ShareGPT" in t14_r3.cells[1].text
    assert md_text.count(OLD_T14_ROW3_MD) == 1, f"MD T14 row3 count={md_text.count(OLD_T14_ROW3_MD)}"

    assert sum(1 for p in doc.paragraphs if OLD_412_DOCX in p.text) == 1, "DOCX 4.1.2"
    assert md_text.count(OLD_412_MD) == 1, "MD 4.1.2"

    t7_r6 = doc.tables[6].rows[6]
    assert OLD_T7_C2 in t7_r6.cells[2].text and OLD_T7_C3 in t7_r6.cells[3].text, "DOCX Tabla 7 row 6"
    assert md_text.count(OLD_T7_C2) == 1 and md_text.count(OLD_T7_C3) == 1, "MD Tabla 7 row 6"

    assert sum(1 for p in doc.paragraphs if (OLD_451_DOCX_PRE + "Ground Truth.") in p.text) == 1, "DOCX 4.5.1"
    assert md_text.count(OLD_451_MD) == 1, "MD 4.5.1"
    print("[DRY-RUN OK] Tabla 14 #3, 4.1.2, Tabla 7 y 4.5.1 localizados exactamente 1x en DOCX y TESIS.md")


def apply_docx(dry_run: bool = False) -> Path | None:
    """Aplica las actualizaciones en .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return None

    create_backup(ws_docx)

    # 1. Tabla 14 fila #3 (doc.tables[13].rows[3])
    row3 = doc.tables[13].rows[3]
    assert row3.cells[0].text.strip() == "3" and "Contaminación ShareGPT" in row3.cells[1].text
    _set_cell_text_preserving_style(row3.cells[1], NEW_T14_C1)
    _set_cell_text_preserving_style(row3.cells[2], NEW_T14_C2)
    _set_cell_text_preserving_style(row3.cells[3], NEW_T14_C3)
    _set_cell_text_preserving_style(row3.cells[4], NEW_T14_C4)
    print("[OK DOCX] Tabla 14 fila #3 actualizada (hf_loader.py / 0/400 errores)")

    # 2a. 4.1.2
    hits_412 = sum(1 for p in doc.paragraphs if _replace_in_single_run_or_span(p, OLD_412_DOCX, NEW_412_DOCX))
    assert hits_412 == 1, f"DOCX 4.1.2 hits={hits_412}"
    print("[OK DOCX] 4.1.2 actualizado (data.jsonl + Parquet + 0/400 errores)")

    # 2b. Tabla 7 fila Integridad y arquetipos
    t7_r6 = doc.tables[6].rows[6]
    assert t7_r6.cells[2].text.strip() == OLD_T7_C2 and t7_r6.cells[3].text.strip() == OLD_T7_C3
    _set_cell_text_preserving_style(t7_r6.cells[2], NEW_T7_C2)
    _set_cell_text_preserving_style(t7_r6.cells[3], NEW_T7_C3)
    print("[OK DOCX] Tabla 7 fila Integridad y arquetipos actualizada")

    # 3. 4.5.1 (primer párrafo, preservando las 4 cursivas incluyendo Ground Truth)
    p451_list = [p for p in doc.paragraphs if (OLD_451_DOCX_PRE + "Ground Truth.") in p.text]
    assert len(p451_list) == 1, f"DOCX 4.5.1 count={len(p451_list)}"
    p451 = p451_list[0]
    ok_pre = _replace_in_single_run_or_span(p451, OLD_451_DOCX_PRE, NEW_451_DOCX_PRE)
    assert ok_pre, "No se pudo reemplazar prefijo en 4.5.1"

    last_run = p451.runs[-1]
    if last_run.text == "." and not last_run.italic and not last_run.bold:
        last_run.text = NEW_451_DOCX_POST_CLAUSE
    elif not last_run.italic and last_run.text.endswith("."):
        last_run.text = last_run.text[:-1] + NEW_451_DOCX_POST_CLAUSE
    else:
        if last_run.text.endswith("."):
            last_run.text = last_run.text[:-1]
        new_r = p451.add_run(NEW_451_DOCX_POST_CLAUSE)
        new_r.font.name = "Times New Roman"
        new_r.font.size = Pt(12)
        new_r.italic = False
        new_r.bold = False
    print("[OK DOCX] 4.5.1 cláusula de blindaje añadida (cursivas preservadas)")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza exactamente las actualizaciones en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_s, new_s in (
        ("Tabla 14 fila #3", OLD_T14_ROW3_MD, NEW_T14_ROW3_MD),
        ("4.1.2 integridad Hugging Face", OLD_412_MD, NEW_412_MD),
        ("Tabla 7 col 2", OLD_T7_C2, NEW_T7_C2),
        ("Tabla 7 col 3", OLD_T7_C3, NEW_T7_C3),
        ("4.5.1 cláusula de blindaje", OLD_451_MD, NEW_451_MD),
    ):
        assert text.count(old_s) == 1, f"{label} MD count={text.count(old_s)}"
        text = text.replace(old_s, new_s, 1)
        print(f"[OK MD]   {label}")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica ausencia de rótulos antiguos, textos nuevos, cursivas, Strict Boundary e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for bad in ("Contaminación ShareGPT", "1895,64", "ussipan"):
        assert bad not in full_docx, f"Residual '{bad}' en DOCX"
        assert bad not in md, f"Residual '{bad}' en MD"
    assert "USS" not in NEW_T14_C2 + NEW_412_DOCX + NEW_451_DOCX_POST_CLAUSE

    for expected in (NEW_T14_C1, NEW_T14_C2, NEW_T14_C3, NEW_T14_C4, NEW_T7_C2, NEW_T7_C3):
        assert expected in full_docx, f"Falta en DOCX: {expected[:60]}"
        assert expected in md, f"Falta en MD: {expected[:60]}"

    assert NEW_412_DOCX in full_docx and NEW_412_MD in md, "Falta 4.1.2"
    assert (NEW_451_DOCX_PRE + "Ground Truth" + NEW_451_DOCX_POST_CLAUSE) in full_docx, "Falta 4.5.1 DOCX"
    assert NEW_451_MD in md, "Falta 4.5.1 MD"
    assert ANEXO_E_MARKER in full_docx and ANEXO_E_MARKER in md, "Marcador Anexo E alterado"

    p451 = [p for p in d.paragraphs if NEW_451_DOCX_POST_CLAUSE in p.text]
    assert len(p451) == 1
    italic_runs = {r.text for r in p451[0].runs if r.italic}
    for term in (
        "self-enhancement bias",
        "compassion-fade bias",
        "cross-provider Reference-Guided LLM-as-a-Judge",
        "Ground Truth",
    ):
        assert term in italic_runs, f"Falta cursiva '{term}' en 4.5.1: {italic_runs}"
    assert not any(r.bold for r in p451[0].runs), "4.5.1 no debe tener negritas inline"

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
