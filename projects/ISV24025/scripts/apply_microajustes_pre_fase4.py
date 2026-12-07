"""
Script idempotente de cuatro micro-ajustes editoriales previos a las Fases 4 y 5 (4.5.5, 4.5.6, Cap. 5–7).

Aplica de forma sincronizada en el documento Word (.docx) y TESIS.md:
1. En 2.2.2.7: precisa "arquitecturas candidatas / de producción" y explica el rol del prompt engineering puro
   como grupo de control ceteris paribus en los Capítulos 3 y 4 dentro de la ablación de tres vías.
2. En 4.5.4 (P473): corrige la caracterización de κ = 0,2308 a "concordancia exacta aceptable/baja"
   junto con κ_quad = 0,4248 moderado según Landis & Koch (1977), con subíndice real en DOCX y MD.
3. En Tabla 20 fila #8: precisa que el servicio local Ollama/M4 fue posteriormente restablecido para
   ejecutar en igualdad de condiciones la prueba ciega final held-out (N = 25).
4. En 4.3.2 (P369): sustituye "mientras sostiene..." por "operando dentro del pipeline híbrido integral que sostiene...".
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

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

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ---------------------------------------------------------------------------
# Reemplazos en párrafos existentes (DOCX y TESIS.md)
# ---------------------------------------------------------------------------
SPAN_UPDATES: list[tuple[str, str, str, str, str, bool]] = [
    # (etiqueta, old_md, new_md, old_docx, new_docx_markup, allow_formatted)
    (
        "M1a: 2.2.2.7 arquitecturas candidatas",
        "contrastar exclusivamente el ajuste fino mediante LoRA",
        "contrastar como arquitecturas candidatas el ajuste fino mediante LoRA",
        "contrastar exclusivamente el ajuste fino mediante LoRA",
        "contrastar como arquitecturas candidatas el ajuste fino mediante LoRA",
        False,
    ),
    (
        "M1b: 2.2.2.7 arquitecturas candidatas de producción",
        "se descartaron cuatro alternativas contemporáneas:",
        "se descartaron como arquitecturas candidatas de producción cuatro alternativas contemporáneas:",
        "se descartaron cuatro alternativas contemporáneas:",
        "se descartaron como arquitecturas candidatas de producción cuatro alternativas contemporáneas:",
        False,
    ),
    (
        "M1c: 2.2.2.7 prompt engineering como control ceteris paribus",
        "inoperante porque el modelo base desconoce normativas privadas internas vigentes (2024–2026) e incurre en elevadas tasas de alucinación (Dahl et al., 2024);",
        "inoperante como solución productiva porque el modelo base desconoce normativas privadas internas vigentes (2024–2026) e incurre en elevadas tasas de alucinación (Dahl et al., 2024), incorporándose únicamente en los Capítulos 3 y 4 como grupo de control *ceteris paribus* dentro de la ablación de tres vías;",
        "inoperante porque el modelo base desconoce normativas privadas internas vigentes (2024–2026) e incurre en elevadas tasas de alucinación (Dahl et al., 2024);",
        "inoperante como solución productiva porque el modelo base desconoce normativas privadas internas vigentes (2024–2026) e incurre en elevadas tasas de alucinación (Dahl et al., 2024), incorporándose únicamente en los Capítulos 3 y 4 como grupo de control *ceteris paribus* dentro de la ablación de tres vías;",
        True,
    ),
    (
        "M2: 4.5.4 concordancia exacta aceptable/baja + κ_quad moderado",
        "una concordancia exacta moderada (`60,00%`; `κ = 0,2308`)",
        "una concordancia exacta aceptable/baja (`60,00%`; `κ = 0,2308`; κ<sub>quad</sub> = `0,4248` moderado según Landis & Koch, 1977)",
        "una concordancia exacta moderada (60,00%; κ = 0,2308)",
        "una concordancia exacta aceptable/baja (60,00%; κ = 0,2308; κ_quad = 0,4248 moderado según Landis & Koch, 1977)",
        False,
    ),
    (
        "M4: 4.3.2 operando dentro del pipeline híbrido integral",
        "mientras sostiene un 100,00% de `DocRecall@8` y un `MRR@8` de 0,8708 en validación iterativa a 0,9033 en la prueba ciega *held-out* (ver Tabla 17 en la sección 4.5.3).",
        "operando dentro del pipeline híbrido integral que sostiene un 100,00% de `DocRecall@8` y un `MRR@8` de 0,8708 en validación iterativa a 0,9033 en la prueba ciega *held-out* (ver Tabla 17 en la sección 4.5.3).",
        "mientras sostiene un 100,00% de DocRecall@8 y un MRR@8 de 0,8708 en validación iterativa a 0,9033 en la prueba ciega held-out (ver Tabla 17 en la sección 4.5.3).",
        "operando dentro del pipeline híbrido integral que sostiene un 100,00% de DocRecall@8 y un MRR@8 de 0,8708 en validación iterativa a 0,9033 en la prueba ciega *held-out* (ver Tabla 17 en la sección 4.5.3).",
        True,
    ),
]

T20_R8_OLD = (
    "Reutilización íntegra y auditable de las 50/50 salidas reales normalizadas de FT de tanda_6 y sus 50 juicios "
    "en gpt-6.2-astra."
)
T20_R8_NEW = (
    "Reutilización íntegra y auditable de las 50/50 salidas reales normalizadas de FT de tanda_6 y sus 50 juicios "
    "en gpt-6.2-astra. El servicio local Ollama/M4 fue posteriormente restablecido para ejecutar en igualdad de "
    "condiciones la prueba ciega final held-out (N = 25)."
)


# ---------------------------------------------------------------------------
# Helpers DOCX
# ---------------------------------------------------------------------------
def _rewrite_cell_preserving_style(cell, new_text: str) -> None:
    """Reemplaza el texto de una celda preservando pPr y rPr del primer run."""
    p = cell.paragraphs[0]
    for extra in list(cell.paragraphs[1:]):
        extra._p.getparent().remove(extra._p)
    pPr = p._p.find(qn("w:pPr"))
    rPr = p.runs[0]._r.find(qn("w:rPr")) if p.runs else None
    for child in list(p._p):
        if child is not pPr:
            p._p.remove(child)
    r = p.add_run(new_text)
    if rPr is not None:
        r._r.insert(0, copy.deepcopy(rPr))


def _apply_subscript_on_token(p, token: str, base_ch: str, sub_txt: str) -> None:
    """Convierte `token` (ej. 'κ_quad') a base + subíndice real OpenXML en un párrafo."""
    runs = p.runs
    joined = "".join(r.text for r in runs)
    pos = joined.find(token)
    assert pos != -1, f"No encontrado {token!r} en párrafo"
    end_pos = pos + len(token)

    acc = 0
    start_idx = end_idx = -1
    start_off = end_off = 0
    for idx, r in enumerate(runs):
        n = len(r.text)
        if start_idx == -1 and acc + n > pos:
            start_idx = idx
            start_off = pos - acc
        if start_idx != -1 and acc + n >= end_pos:
            end_idx = idx
            end_off = end_pos - acc
            break
        acc += n
    assert start_idx != -1 and end_idx != -1

    prefix = runs[start_idx].text[:start_off]
    suffix = runs[end_idx].text[end_off:]
    tpl_rpr = runs[start_idx]._r.find(qn("w:rPr"))

    def make_run(txt: str, is_sub: bool = False) -> OxmlElement:
        r_el = OxmlElement("w:r")
        if tpl_rpr is not None:
            rpr_el = copy.deepcopy(tpl_rpr)
            for va in list(rpr_el.findall(qn("w:vertAlign"))):
                rpr_el.remove(va)
        else:
            rpr_el = OxmlElement("w:rPr")
        if is_sub:
            va_el = OxmlElement("w:vertAlign")
            va_el.set(qn("w:val"), "subscript")
            rpr_el.append(va_el)
        r_el.append(rpr_el)
        t_el = OxmlElement("w:t")
        if txt.startswith(" ") or txt.endswith(" ") or "  " in txt:
            t_el.set(qn("xml:space"), "preserve")
        t_el.text = txt
        r_el.append(t_el)
        return r_el

    segs: list[tuple[str, bool]] = []
    if prefix:
        segs.append((prefix, False))
    segs.append((base_ch, False))
    segs.append((sub_txt, True))
    if suffix:
        segs.append((suffix, False))

    runs[start_idx].text = segs[0][0]
    for k in range(start_idx + 1, end_idx + 1):
        p._p.remove(runs[k]._r)
    cursor = runs[start_idx]._r
    for stxt, is_s in segs[1:]:
        nr = make_run(stxt, is_s)
        cursor.addnext(nr)
        cursor = nr


# ---------------------------------------------------------------------------
# Preflight, Dry-run, Apply y Verify
# ---------------------------------------------------------------------------
def preflight() -> None:
    """Valida reglas APA 7, español y ausencia de '$' antes de modificar archivos."""
    texts = [T20_R8_NEW]
    for _, _, nmd, _, ndocx, _ in SPAN_UPDATES:
        texts.extend([nmd, ndocx])
    for i, blk in enumerate(texts):
        assert "$" not in blk, f"'$' prohibido en bloque {i}: {blk[:80]}"
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma de Oxford en bloque {i}: {oxford} -> {plain[:100]}"
        assert "—" not in plain, f"Em-dash en bloque {i}: {plain[:80]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {i}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "INV_US1556418", "vps-0a7f", "15.204"):
            assert bad not in plain, f"Término prohibido {bad!r} en bloque {i}"
    print("[PREFLIGHT OK] 0 comas Oxford, 0 em-dashes, 0 '$', 0 citas numéricas, 0 filtraciones.")


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    for lbl, old_md, _, old_docx, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"DRY-RUN MD {lbl}: {old_md[:70]!r}"
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1, f"DRY-RUN DOCX {lbl}: hallados={len(hits)}"

    actual_t20 = doc.tables[19].rows[8].cells[3].text.strip()
    assert actual_t20 == T20_R8_OLD, f"DRY-RUN DOCX Tabla 20 R8C3: {actual_t20!r}"
    assert md_text.count(T20_R8_OLD) == 1, "DRY-RUN MD Tabla 20 R8C3"
    print("[DRY-RUN OK] Todos los anclajes verificados 1x en DOCX y TESIS.md.")


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return

    create_backup(ws_docx)

    # 1. Reemplazos en párrafos DOCX
    for lbl, _, _, old_docx, new_docx_markup, allow_fmt in SPAN_UPDATES:
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1
        assert cap3_base._replace_span_in_para(hits[0], old_docx, new_docx_markup, allow_formatted=allow_fmt)
        if lbl.startswith("M2:"):
            _apply_subscript_on_token(hits[0], "κ_quad", "κ", "quad")
        print(f"[OK DOCX] {lbl}")

    # 2. Tabla 20 fila #8 columna Solución implementada y verificada
    cell_t20 = doc.tables[19].rows[8].cells[3]
    assert cell_t20.text.strip() == T20_R8_OLD
    _rewrite_cell_preserving_style(cell_t20, T20_R8_NEW)
    print("[OK DOCX] M3: Tabla 20 fila #8 restablecimiento Ollama/M4")

    # 3. Reemplazos sincronizados en TESIS.md
    for lbl, old_md, new_md, _, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"MD {lbl}"
        md_text = md_text.replace(old_md, new_md, 1)
    assert md_text.count(T20_R8_OLD) == 1
    md_text = md_text.replace(T20_R8_OLD, T20_R8_NEW, 1)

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
    assert len(doc.tables) == 20, f"Tablas={len(doc.tables)} != 20"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"

    dollar_hits = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollar_hits == 0, f"Dollars={dollar_hits} != 0"

    # Cero negritas en prosa Cap. 3–4
    i_cap3 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "3. DISEÑO METODOLÓGICO")
    i_cap5 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "5. DISCUSIÓN DE RESULTADOS")
    bold_prosa = []
    for i in range(i_cap3 + 1, i_cap5):
        p = doc.paragraphs[i]
        t = p.text.strip()
        if p.style.name == "Normal" and t and not (
            re.match(r"^(Tabla|Figura)\s+\d+$", t)
            or t.startswith(("Fuente:", "Nota."))
            or (i > 0 and re.match(r"^(Tabla|Figura)\s+\d+$", doc.paragraphs[i - 1].text.strip()))
        ):
            for r in p.runs:
                if r.bold and r.text.strip():
                    bold_prosa.append((i, r.text[:40]))
    assert not bold_prosa, f"Negritas prosa Cap. 3-4: {bold_prosa}"

    # Verificar subíndices intactos en P464, P473 y Tabla 18
    for ridx, sub_val in ((5, "lin"), (6, "quad")):
        cp = doc.tables[17].rows[ridx].cells[0].paragraphs[0]
        subs = [r.text for r in cp.runs if r.font.subscript]
        assert subs == [sub_val], f"Tabla 18 fila {ridx} subíndice={subs}"
    p464 = next(p for p in doc.paragraphs if "κquad = 0,4248" in p.text and "κlin = 0,3210" in p.text)
    assert [r.text for r in p464.runs if r.font.subscript] == ["quad", "lin"]
    p473 = next(p for p in doc.paragraphs if "aceptable/baja (60,00%; κ = 0,2308; κquad = 0,4248" in p.text)
    p473_subs = [r.text for r in p473.runs if r.font.subscript]
    assert p473_subs == ["quad"], f"P473 subíndices={p473_subs} != ['quad']"

    # Verificar los 4 ajustes y Strict Boundary
    full_docx = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    assert "κ_quad" not in full_docx and "κ_quad" not in md_text
    assert "contrastar exclusivamente el ajuste fino mediante LoRA" not in full_docx
    assert "contrastar exclusivamente el ajuste fino mediante LoRA" not in md_text
    for expected in (
        "como arquitecturas candidatas el ajuste fino mediante LoRA",
        "como arquitecturas candidatas de producción cuatro alternativas contemporáneas",
        "como grupo de control ceteris paribus dentro de la ablación de tres vías",
        "El servicio local Ollama/M4 fue posteriormente restablecido para ejecutar en igualdad de condiciones la prueba ciega final held-out (N = 25).",
        "operando dentro del pipeline híbrido integral que sostiene un 100,00% de DocRecall@8",
    ):
        assert expected in full_docx, f"Falta en DOCX: {expected!r}"
        assert expected.replace("DocRecall@8", "`DocRecall@8`").replace("ceteris paribus", "*ceteris paribus*") in md_text or expected in md_text

    for marker in (
        "[Redacción correspondiente a 4.5.5. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]",
        "[Redacción correspondiente a 4.5.6. Contrastación de las hipótesis de investigación]",
        "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]",
        "[Redacción correspondiente a 7. RECOMENDACIONES]",
    ):
        assert any(p.text.strip() == marker for p in doc.paragraphs), f"Strict Boundary DOCX: {marker}"
        assert md_text.count(marker) == 1, f"Strict Boundary MD: {marker}"

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} Dollars={dollar_hits} "
        f"BoldProsaCap34={len(bold_prosa)} P473Sub={p473_subs}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Cuatro micro-ajustes previos a las Fases 4 y 5.")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclajes sin escribir archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo verificación posterior.")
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
