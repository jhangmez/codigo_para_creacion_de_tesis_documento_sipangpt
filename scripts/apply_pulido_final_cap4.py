"""
Script idempotente de pulido factual y tipográfico final sobre el Capítulo 4 (DOCX + TESIS.md).

Aplica de forma sincronizada 6 ajustes puntuales tras la auditoría del manuscrito:
1. Corrección factual en 4.5.2 (P433) sobre los casos privados #1, #4 y #7.
2. Eliminación de últimos rastros de «banco ciego» / «conjunto Test» en 4.1.3 (P325) y 4.5.4 (P482).
3. Refinamiento APA 7 de la nota de fuente de la Tabla 16 (sin nombres de archivo crudos en mayúsculas).
4. Ajuste de encabezados en Tabla 4 (N.º y Dev (50)) y eliminación de salto/partición en Tabla 20 fila #3.
5. Tipografía matemática con signo multiplicador (7×, 8,5×) en Tablas 14–15 y subíndice real
   (<w:vertAlign w:val="subscript"/> en DOCX; <sub> en MD) para κ_lin y κ_quad en Tabla 18 y 4.5.4.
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
# Definición de reemplazos en párrafos (Cambios 1, 2 y 3)
# ---------------------------------------------------------------------------
SPAN_UPDATES: list[tuple[str, str, str, str, str]] = [
    # (etiqueta, old_md, new_md, old_docx, new_docx_markup)
    (
        "Cambio 1: 4.5.2 hechos privados #1, #4, #7",
        "(`#1` acceso por código/DNI, `#4` tasa de S/ 100 de matrícula extemporánea y `#7` enlace directo en menú institucional)",
        "(`#1` botones y pasos oficiales de pago por Yape/Plin, `#4` tarifa fija de S/ 100 por segunda matrícula presencial y `#7` requisitos específicos del Reglamento de Grados y Títulos)",
        "(#1 acceso por código/DNI, #4 tasa de S/ 100 de matrícula extemporánea y #7 enlace directo en menú institucional)",
        "(#1 botones y pasos oficiales de pago por Yape/Plin, #4 tarifa fija de S/ 100 por segunda matrícula presencial y #7 requisitos específicos del Reglamento de Grados y Títulos)",
    ),
    (
        "Cambio 2a: 4.1.3 Dev/Validation vs Held-Out",
        "y un banco ciego de evaluación conformado por 50 casos independientes (`Test`, 12,5%, persistido en `benchmark_test_50.jsonl`), destinado a las iteraciones comparativas y de calibración entre las Ramas A y B antes de someter el sistema congelado al conjunto independiente *held-out* de 25 casos vírgenes.",
        "y un subconjunto estratificado de 50 casos (split `Test` de Hugging Face, 12,5%, persistido en `benchmark_test_50.jsonl`), estrictamente ciego para la Rama A y destinado como conjunto de validación y calibración iterativa (*Dev/Validation*) para la Rama B antes de someter el sistema congelado al conjunto ciego final *held-out* de 25 casos vírgenes.",
        "y un banco ciego de evaluación conformado por 50 casos independientes (Test, 12,5%, persistido en benchmark_test_50.jsonl), destinado a las iteraciones comparativas y de calibración entre las Ramas A y B antes de someter el sistema congelado al conjunto independiente held-out de 25 casos vírgenes.",
        "y un subconjunto estratificado de 50 casos (split Test de Hugging Face, 12,5%, persistido en benchmark_test_50.jsonl), estrictamente ciego para la Rama A y destinado como conjunto de validación y calibración iterativa (*Dev/Validation*) para la Rama B antes de someter el sistema congelado al conjunto ciego final *held-out* de 25 casos vírgenes.",
    ),
    (
        "Cambio 2b: 4.5.4 conjunto Dev/Validation (50 casos)",
        "las respuestas esperadas del conjunto `Test`.",
        "las respuestas esperadas del conjunto *Dev/Validation* (50 casos).",
        "las respuestas esperadas del conjunto Test.",
        "las respuestas esperadas del conjunto *Dev/Validation* (50 casos).",
    ),
]

TAB16_OLD_SRC_MD = (
    "*Fuente:* Contraste pareado entre `INFORME_ABLACION_CETERIS_PARIBUS.md` (`N = 50`) e `INFORME_HELDOUT_CIEGO.md` "
    "(`N = 25`) sobre Sipán-STAIR congelado en `tanda_10` (Studer et al., 2021)."
)
TAB16_NEW_SRC_MD = (
    "*Fuente:* Contraste pareado entre la ablación en validación iterativa (`tanda_10` / `ablacion_zeroshot`, `N = 50`) "
    "y la prueba ciega final fuera de muestra (`heldout_ciego`, `N = 25`) sobre Sipán-STAIR congelado (Studer et al., 2021)."
)
TAB16_OLD_SRC_DOCX = (
    "Fuente: Contraste pareado entre INFORME_ABLACION_CETERIS_PARIBUS.md (N = 50) e INFORME_HELDOUT_CIEGO.md "
    "(N = 25) sobre Sipán-STAIR congelado en tanda_10 (Studer et al., 2021)."
)
TAB16_NEW_SRC_DOCX_MARKUP = (
    "*Fuente:* Contraste pareado entre la ablación en validación iterativa (tanda_10 / ablacion_zeroshot, N = 50) "
    "y la prueba ciega final fuera de muestra (heldout_ciego, N = 25) sobre Sipán-STAIR congelado (Studer et al., 2021)."
)

# ---------------------------------------------------------------------------
# Reemplazos en celdas de Tablas (Cambios 4 y 5)
# ---------------------------------------------------------------------------
CELL_REPLACEMENTS: list[tuple[str, int, int, int, str, str]] = [
    ("Tabla 4 R0C2 Docs -> N.º", 3, 0, 2, "Docs", "N.º"),
    ("Tabla 4 R0C4 Validación Dev (50) -> Dev (50)", 3, 0, 4, "Validación Dev (50)", "Dev (50)"),
    (
        "Tabla 14 R1C4 7x -> 7×",
        13,
        1,
        4,
        "+66,00 pp (7x vs. Control; +75,00 pp vs. FT)",
        "+66,00 pp (7× vs. Control; +75,00 pp vs. FT)",
    ),
    (
        "Tabla 15 R1C4 8,5x -> 8,5×",
        14,
        1,
        4,
        "+60,00 pp (8,5x vs. Control; +66,00 pp vs. FT)",
        "+60,00 pp (8,5× vs. Control; +66,00 pp vs. FT)",
    ),
]


# ---------------------------------------------------------------------------
# Preflight
# ---------------------------------------------------------------------------
def preflight() -> None:
    """Valida reglas APA 7 y gramática en español antes de modificar el documento."""
    texts = [
        TAB16_NEW_SRC_MD,
        TAB16_NEW_SRC_DOCX_MARKUP,
        "el archivo del banco de 50 casos",
        "N.º",
        "Dev (50)",
        "+66,00 pp (7× vs. Control; +75,00 pp vs. FT)",
        "+60,00 pp (8,5× vs. Control; +66,00 pp vs. FT)",
        "Kappa ponderado lineal (κlin)",
        "Kappa ponderado cuadrático (κquad)",
    ]
    for _, _, nmd, _, ndocx in SPAN_UPDATES:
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


# ---------------------------------------------------------------------------
# Helpers DOCX
# ---------------------------------------------------------------------------
def _rewrite_cell_preserving_style(cell, new_text: str) -> None:
    """Reemplaza el texto de una celda preservando exactamente pPr y rPr del primer run."""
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


def _set_cell_kappa_subscript(cell, prefix: str, sub_text: str, suffix: str) -> None:
    """Formatea κ con subíndice real (<w:vertAlign w:val='subscript'/>) en celda de tabla."""
    p = cell.paragraphs[0]
    for extra in list(cell.paragraphs[1:]):
        extra._p.getparent().remove(extra._p)
    pPr = p._p.find(qn("w:pPr"))
    rPr = p.runs[0]._r.find(qn("w:rPr")) if p.runs else None
    for child in list(p._p):
        if child is not pPr:
            p._p.remove(child)

    def add_seg(text: str, is_sub: bool = False) -> None:
        r = p.add_run(text)
        if rPr is not None:
            r._r.insert(0, copy.deepcopy(rPr))
        if is_sub:
            r.font.subscript = True

    add_seg(prefix, False)
    add_seg(sub_text, True)
    add_seg(suffix, False)


def _format_para_kappas_with_subscript(p) -> None:
    """Convierte κ_quad y κ_lin en P464 a subíndices reales preservando rPr y cursivas."""
    old = p.text
    assert "κ_quad = 0,4248" in old and "κ_lin = 0,3210" in old

    # Reemplazar primero cada ocurrencia sobre runs usando reemplazo atómico en XML
    targets = [("κ_quad", "κ", "quad"), ("κ_lin", "κ", "lin")]
    for needle, base_ch, sub_txt in targets:
        runs = p.runs
        joined = "".join(r.text for r in runs)
        pos = joined.find(needle)
        assert pos != -1, f"No encontrado {needle} en P464"
        end_pos = pos + len(needle)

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
# Dry-run, Aplicación y Verificación
# ---------------------------------------------------------------------------
def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    for lbl, old_md, _, old_docx, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"DRY-RUN MD {lbl}"
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1, f"DRY-RUN DOCX {lbl}: {len(hits)}"

    assert md_text.count(TAB16_OLD_SRC_MD) == 1, "DRY-RUN MD Tabla 16 source"
    t16_hits = [p for p in doc.paragraphs if p.text.strip() == TAB16_OLD_SRC_DOCX]
    assert len(t16_hits) == 1, f"DRY-RUN DOCX Tabla 16 source: {len(t16_hits)}"

    for desc, tidx, ridx, cidx, old_t, _ in CELL_REPLACEMENTS:
        actual = doc.tables[tidx].rows[ridx].cells[cidx].text.strip()
        assert actual == old_t, f"DRY-RUN DOCX {desc}: {actual!r} != {old_t!r}"

    assert md_text.count("| Docs | Dataset ShareGPT (Mono / Multi) | Validación Dev (50) | Held-Out (25) |") == 1
    assert md_text.count("+66,00 pp (7x vs. Control; +75,00 pp vs. FT)") == 1
    assert md_text.count("+60,00 pp (8,5x vs. Control; +66,00 pp vs. FT)") == 1

    t20_cell = doc.tables[19].rows[3].cells[2].text
    assert "al construir" in t20_cell and "benchmark_test_50.jsonl y omitía" in t20_cell, "DRY-RUN DOCX Tabla 20 R3C2"
    assert md_text.count("al construir benchmark_test_50.jsonl y omitía") == 1, "DRY-RUN MD Tabla 20 R3C2"

    assert doc.tables[17].rows[5].cells[0].text.strip() == "Kappa ponderado lineal (κ_lin)"
    assert doc.tables[17].rows[6].cells[0].text.strip() == "Kappa ponderado cuadrático (κ_quad)"
    p464_hits = [p for p in doc.paragraphs if "κ_quad = 0,4248" in p.text and "κ_lin = 0,3210" in p.text]
    assert len(p464_hits) == 1, f"DRY-RUN DOCX P464 kappa: {len(p464_hits)}"
    assert md_text.count("`κ_quad = 0,4248`") == 1 and md_text.count("`κ_lin = 0,3210`") == 1
    assert md_text.count("| Kappa ponderado lineal (κ_lin) |") == 1
    assert md_text.count("| Kappa ponderado cuadrático (κ_quad) |") == 1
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

    # --- DOCX ---
    # 1 y 2. Cambios en párrafos de prosa
    for lbl, _, _, old_docx, new_docx_markup in SPAN_UPDATES:
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1
        assert cap3_base._replace_span_in_para(hits[0], old_docx, new_docx_markup, allow_formatted=True)
        print(f"[OK DOCX] {lbl}")

    # 3. Nota de fuente de Tabla 16 (10 pt, 'Fuente:' en cursiva)
    p_t16_src = next(p for p in doc.paragraphs if p.text.strip() == TAB16_OLD_SRC_DOCX)
    cap4_base.strip_all_children_except_ppr(p_t16_src)
    cap4_base.add_formatted_runs(p_t16_src, TAB16_NEW_SRC_DOCX_MARKUP, font_size_pt=10.0)
    print("[OK DOCX] Cambio 3: Fuente Tabla 16 depurada")

    # 4 y 5a/5b. Celdas en Tabla 4, Tabla 14 y Tabla 15
    for desc, tidx, ridx, cidx, old_t, new_t in CELL_REPLACEMENTS:
        cell = doc.tables[tidx].rows[ridx].cells[cidx]
        assert cell.text.strip() == old_t
        _rewrite_cell_preserving_style(cell, new_t)
        print(f"[OK DOCX] {desc}")

    # 4b. Tabla 20 fila #3: reemplazar 'al construir\nbenchmark_test_50.jsonl y omitía' sin <w:br/>
    c_t20 = doc.tables[19].rows[3].cells[2]
    assert "al construir" in c_t20.text and "benchmark_test_50.jsonl y omitía" in c_t20.text
    clean_t20 = re.sub(r"al construir\s+benchmark_test_50\.jsonl y omitía", "al construir el archivo del banco de 50 casos y omitía", c_t20.text)
    _rewrite_cell_preserving_style(c_t20, clean_t20)
    print("[OK DOCX] Cambio 4b: Tabla 20 fila #3 sin palabra partida")

    # 5c. Subíndices reales en Tabla 18 y prosa 4.5.4 (P464)
    _set_cell_kappa_subscript(doc.tables[17].rows[5].cells[0], "Kappa ponderado lineal (κ", "lin", ")")
    _set_cell_kappa_subscript(doc.tables[17].rows[6].cells[0], "Kappa ponderado cuadrático (κ", "quad", ")")
    p464 = next(p for p in doc.paragraphs if "κ_quad = 0,4248" in p.text and "κ_lin = 0,3210" in p.text)
    _format_para_kappas_with_subscript(p464)
    print("[OK DOCX] Cambio 5c: Subíndices reales κ_lin y κ_quad aplicados en Tabla 18 y 4.5.4")

    # --- TESIS.md ---
    for lbl, old_md, new_md, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"MD {lbl}"
        md_text = md_text.replace(old_md, new_md, 1)

    md_text = md_text.replace(TAB16_OLD_SRC_MD, TAB16_NEW_SRC_MD, 1)
    md_text = md_text.replace(
        "| Docs | Dataset ShareGPT (Mono / Multi) | Validación Dev (50) | Held-Out (25) |",
        "| N.º | Dataset ShareGPT (Mono / Multi) | Dev (50) | Held-Out (25) |",
        1,
    )
    md_text = md_text.replace("al construir benchmark_test_50.jsonl y omitía", "al construir el archivo del banco de 50 casos y omitía", 1)
    md_text = md_text.replace("+66,00 pp (7x vs. Control; +75,00 pp vs. FT)", "+66,00 pp (7× vs. Control; +75,00 pp vs. FT)", 1)
    md_text = md_text.replace("+60,00 pp (8,5x vs. Control; +66,00 pp vs. FT)", "+60,00 pp (8,5× vs. Control; +66,00 pp vs. FT)", 1)
    md_text = md_text.replace("`κ_quad = 0,4248`", "κ<sub>quad</sub> = 0,4248", 1)
    md_text = md_text.replace("`κ_lin = 0,3210`", "κ<sub>lin</sub> = 0,3210", 1)
    md_text = md_text.replace("| Kappa ponderado lineal (κ_lin) |", "| Kappa ponderado lineal (κ<sub>lin</sub>) |", 1)
    md_text = md_text.replace("| Kappa ponderado cuadrático (κ_quad) |", "| Kappa ponderado cuadrático (κ<sub>quad</sub>) |", 1)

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

    # 0 ocurrencias residuales
    full_docx = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    forbidden_after = [
        "acceso por código/DNI",
        "banco ciego de evaluación",
        "conjunto Test",
        "INFORME_ABLACION_CETERIS_PARIBUS",
        "INFORME_HELDOUT_CIEGO",
        "Validación Dev (50)",
        "benchmark_test_50.jsonl y omitía",
        "7x ",
        "8,5x ",
        "κ_quad",
        "κ_lin",
    ]
    for f_str in forbidden_after:
        assert f_str not in full_docx, f"Residual en DOCX: {f_str!r}"
        assert f_str not in md_text, f"Residual en MD: {f_str!r}"
    assert "conjunto `Test`" not in md_text

    # Verificar Tabla 4 headers, Tabla 20 sin <w:br/>, multiplicador × y subíndices reales
    assert doc.tables[3].rows[0].cells[2].text.strip() == "N.º"
    assert doc.tables[3].rows[0].cells[4].text.strip() == "Dev (50)"
    assert doc.tables[13].rows[1].cells[4].text.strip() == "+66,00 pp (7× vs. Control; +75,00 pp vs. FT)"
    assert doc.tables[14].rows[1].cells[4].text.strip() == "+60,00 pp (8,5× vs. Control; +66,00 pp vs. FT)"
    t20_p = doc.tables[19].rows[3].cells[2].paragraphs[0]
    assert len(t20_p._p.findall(f".//{{{W_NS}}}br")) == 0, "Queda <w:br/> en Tabla 20 R3C2"
    assert "el archivo del banco de 50 casos y omitía" in t20_p.text

    # Subíndices reales en Tabla 18 y P464
    for ridx, sub_val in ((5, "lin"), (6, "quad")):
        cp = doc.tables[17].rows[ridx].cells[0].paragraphs[0]
        subs = [r.text for r in cp.runs if r.font.subscript]
        assert subs == [sub_val], f"Tabla 18 fila {ridx} subíndice={subs} != [{sub_val}]"
    p464 = next(p for p in doc.paragraphs if "κquad = 0,4248" in p.text and "κlin = 0,3210" in p.text)
    p464_subs = [r.text for r in p464.runs if r.font.subscript]
    assert p464_subs == ["quad", "lin"], f"P464 subíndices={p464_subs} != ['quad', 'lin']"

    assert md_text.count("κ<sub>quad</sub> = 0,4248") == 1
    assert md_text.count("κ<sub>lin</sub> = 0,3210") == 1
    assert md_text.count("| Kappa ponderado lineal (κ<sub>lin</sub>) |") == 1
    assert md_text.count("| Kappa ponderado cuadrático (κ<sub>quad</sub>) |") == 1

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} Dollars={dollar_hits} "
        f"BoldProsaCap34={len(bold_prosa)} Subscripts=(T18:[lin,quad], P464:{p464_subs})"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Pulido factual y tipográfico final del Capítulo 4.")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclajes sin escribir archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo la verificación post-aplicación.")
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
