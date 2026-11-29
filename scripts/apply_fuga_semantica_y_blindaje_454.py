"""
Script idempotente para integrar la auditoría de fuga semántica (Held-Out N = 25),
la prueba de sensibilidad sin inflación en 4.5.3, el reencuadre metodológico blindado en 4.5.4
y los ajustes finos finales de 1.3.2 (H1), Tabla 1, Tabla 2 y 4.5.3 (#13).

Mantiene estrictamente intactos 4.5.5, 4.5.6, Cap. 5, Cap. 6, Cap. 7 y 8. REFERENCIAS.
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

import docx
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
# 1. Reemplazos en párrafos existentes (Ubicaciones 1, 4 y 5)
# ---------------------------------------------------------------------------
SPAN_UPDATES: list[tuple[str, str, str, str, str, bool]] = [
    # (etiqueta, old_md, new_md, old_docx, new_docx_markup, allow_formatted)
    (
        "U1a: 1.3.2 H1 piso diagnóstico y dispersión asistencial",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI de primer contacto (Tier-0/Tier-1) a menos de un minuto por requerimiento, frente al piso de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales asistenciales tradicionales de la universidad.",
        "reduce el tiempo promedio de primera respuesta y resolución de consultas frecuentes de primer contacto (Tier-0/Tier-1) en soporte de TI a menos de un minuto por requerimiento, frente al piso diagnóstico de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales tradicionales de la universidad.",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI de primer contacto (Tier-0/Tier-1) a menos de un minuto por requerimiento, frente al piso de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales asistenciales tradicionales de la universidad.",
        "reduce el tiempo promedio de primera respuesta y resolución de consultas frecuentes de primer contacto (Tier-0/Tier-1) en soporte de TI a menos de un minuto por requerimiento, frente al piso diagnóstico de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales tradicionales de la universidad.",
        False,
    ),
    (
        "U4: 4.5.3 ejemplo #13 en Article-Level Full Recall@8",
        "(`5/14`, faltando artículos secundarios en consultas multi-cláusula como `#13`)",
        "(`5/14`, fallando en cobertura múltiple casos como `#13`, donde ingresó el Art. 13° pero quedaron fuera los Arts. 15° y 17°)",
        "(5/14, faltando artículos secundarios en consultas multi-cláusula como #13)",
        "(5/14, fallando en cobertura múltiple casos como #13, donde ingresó el Art. 13° pero quedaron fuera los Arts. 15° y 17°)",
        False,
    ),
    (
        "U5a: 4.5.4 apertura reencuadrada (auditoría interna anti-inflación)",
        "En cumplimiento de las directrices metodológicas de meta-evaluación frente a criterio humano propuestas por Gu et al. (2026, pp. 13, 18) y Zheng et al. (2023), se ejecutó como evidencia principal una auditoría humana ciega sobre las 25 respuestas reales emitidas por Sipán-STAIR RAG en el conjunto *held-out* frente al *Ground Truth verbatim* de los trece manuales oficiales, ocultando los veredictos y razonamientos de `gpt-6.2-astra`.",
        "Con el propósito de verificar la ausencia de sesgo de inflación (auto-indulgencia) en las calificaciones automáticas, en referencia a los principios de auditoría de evaluadores discutidos por Gu et al. (2026, pp. 13, 18) y Zheng et al. (2023), se ejecutó una auditoría interna de control contra sesgo de inflación (auto-indulgencia) del árbitro `gpt-6.2-astra` mediante calificación ciega sobre las 25 respuestas reales emitidas por Sipán-STAIR RAG en el conjunto *held-out* frente al *Ground Truth verbatim* de los trece manuales oficiales, ocultando los veredictos y razonamientos del modelo evaluador.",
        "En cumplimiento de las directrices metodológicas de meta-evaluación frente a criterio humano propuestas por Gu et al. (2026, pp. 13, 18) y Zheng et al. (2023), se ejecutó como evidencia principal una auditoría humana ciega sobre las 25 respuestas reales emitidas por Sipán-STAIR RAG en el conjunto held-out frente al Ground Truth verbatim de los trece manuales oficiales, ocultando los veredictos y razonamientos de gpt-6.2-astra.",
        "Con el propósito de verificar la ausencia de sesgo de inflación (auto-indulgencia) en las calificaciones automáticas, en referencia a los principios de auditoría de evaluadores discutidos por Gu et al. (2026, pp. 13, 18) y Zheng et al. (2023), se ejecutó una auditoría interna de control contra sesgo de inflación (auto-indulgencia) del árbitro gpt-6.2-astra mediante calificación ciega sobre las 25 respuestas reales emitidas por Sipán-STAIR RAG en el conjunto *held-out* frente al *Ground Truth verbatim* de los trece manuales oficiales, ocultando los veredictos y razonamientos del modelo evaluador.",
        True,
    ),
    (
        "U5b: 4.5.4 cierre honesto (sesgo de auto-evaluación y trabajo futuro)",
        "como una cota inferior conservadora libre de auto-indulgencia.",
        "como una cota inferior conservadora libre de auto-indulgencia. Asimismo, el hecho de que el consenso del equipo coautor haya exhibido mayor benevolencia (`90,00%`, `0 I`, omitiendo la cifra no respaldada en `#12`) y una concordancia exacta moderada (`60,00%`; `κ = 0,2308`) evidencia el sesgo natural de auto-evaluación de los desarrolladores y refuerza la decisión metodológica de adoptar el dictamen más estricto de `gpt-6.2-astra` (`68,00%`) como cota oficial conservadora, dejando la replicación ciega con anotadores externos independientes como limitación y trabajo futuro.",
        "como una cota inferior conservadora libre de auto-indulgencia.",
        "como una cota inferior conservadora libre de auto-indulgencia. Asimismo, el hecho de que el consenso del equipo coautor haya exhibido mayor benevolencia (90,00%, 0 I, omitiendo la cifra no respaldada en #12) y una concordancia exacta moderada (60,00%; κ = 0,2308) evidencia el sesgo natural de auto-evaluación de los desarrolladores y refuerza la decisión metodológica de adoptar el dictamen más estricto de gpt-6.2-astra (68,00%) como cota oficial conservadora, dejando la replicación ciega con anotadores externos independientes como limitación y trabajo futuro.",
        False,
    ),
]


# ---------------------------------------------------------------------------
# 2. Párrafos nuevos a insertar en 3.5.2.c y 4.5.3 (Ubicaciones 2 y 3)
# ---------------------------------------------------------------------------
NEW_P_352C_MD = (
    "Complementariamente a la cota léxica de Jaccard (`≤ 0,238`), se ejecutó una auditoría de fuga semántica mediante "
    "embeddings densos (`gemini-embedding-2`, 3072 dimensiones) sobre los `25` reactivos del conjunto Held-Out frente "
    "a los `400` diálogos históricos maestros (`350` de entrenamiento y `50` de desarrollo). La similitud de coseno "
    "máxima frente al conjunto de desarrollo (*Dev*, `N = 50`) presentó una mediana de `0,7621` y un máximo absoluto de "
    "`0,8259` (`0` casos `≥ 0,85`), mientras que frente al universo completo de `400` diálogos la mediana fue `0,8236` "
    "y el máximo `0,8975` (`0` casos `≥ 0,90`, concentrándose los cuatro registros `≥ 0,85` únicamente en el split de "
    "entrenamiento paramétrico *Train*). Asimismo, el `80,00%` (`20/25`) de los casos Held-Out corresponde a capítulos "
    "o secciones padre normativas completamente disjuntos de *Dev* (incluyendo un `20,00%` proveniente de documentos "
    "inéditos en *Dev*), alcanzando un `100,00%` de disyunción en sub-procedimientos específicos evaluados."
)
NEW_P_352C_DOCX_MARKUP = NEW_P_352C_MD.replace("`", "")

NEW_P_453_SENS_MD = (
    "Complementariamente, la prueba de sensibilidad de fuga semántica confirmó que el desempeño fuera de muestra de "
    "Sipán-STAIR RAG (`68,00%` global en *held-out*) no depende de solapamientos temáticos con los datos históricos: al "
    "restringir el cálculo a los `20/25` casos con capítulos o secciones padre estrictamente disjuntos de *Dev* (`80,00%` "
    "de la muestra), la exactitud ascendió de `68,00%` a `75,00%` (alcanzando `76,32%` en los `19/25` casos al excluir "
    "además la plataforma compartida `#20` y `80,00%` en documentos completamente ausentes en *Dev*, `N = 5`), mientras "
    "que los cuatro reactivos con mayor cercanía semántica frente a *Train* (`#7`, `#9`, `#22` y `#25`, coseno `≥ 0,85`) "
    "obtuvieron todos calificación parcial (`P`, `50,00%`, `0 C`), descartando toda inflación optimista por fuga "
    "semántica."
)
NEW_P_453_SENS_DOCX_MARKUP = NEW_P_453_SENS_MD.replace("`", "")

ANCHOR_352C_SECOND_PARA = "Ambas baterías de evaluación incorporan la consulta representativa del usuario,"
ANCHOR_TAB16_SRC_DOCX = (
    "Fuente: Contraste pareado entre la ablación en validación iterativa (tanda_10 / ablacion_zeroshot, N = 50) "
    "y la prueba ciega final fuera de muestra (heldout_ciego, N = 25) sobre Sipán-STAIR congelado (Studer et al., 2021)."
)
ANCHOR_TAB16_SRC_MD = (
    "*Fuente:* Contraste pareado entre la ablación en validación iterativa (`tanda_10` / `ablacion_zeroshot`, `N = 50`) "
    "y la prueba ciega final fuera de muestra (`heldout_ciego`, `N = 25`) sobre Sipán-STAIR congelado (Studer et al., 2021)."
)


# ---------------------------------------------------------------------------
# 3. Parches en celdas de Tablas 1 y 2
# ---------------------------------------------------------------------------
CELL_SUB_UPDATES: list[tuple[str, int, int, int, str, str]] = [
    # (etiqueta, table_idx_0, row_idx, col_idx, old_substr, new_substr)
    (
        "U1b (Tabla 1 R3C2): dispersión asistencial global",
        0,
        3,
        2,
        "dentro de una dispersión global de hasta 72 h en escalamientos",
        "dentro de una dispersión asistencial global de hasta 72 h en escalamientos",
    ),
    (
        "U2b-F2 (Tabla 2 R2C2): coseno máx. y disyunción 80,00%",
        1,
        2,
        2,
        "Held-Out virgen (25, similitud máxima de Jaccard = 0,238)",
        "Held-Out virgen (25; similitud máxima de Jaccard ≤ 0,238, coseno máx. vs. Dev = 0,8259 y 80,00% de secciones padre disjuntas)",
    ),
    (
        "U2b-F4 (Tabla 2 R4C2): coseno máx. y disyunción 80,00%",
        1,
        4,
        2,
        "(Jaccard ≤ 0,238 en Held-Out)",
        "(Jaccard ≤ 0,238, coseno máx. vs. Dev = 0,8259 y 80,00% de secciones padre disjuntas en Held-Out)",
    ),
]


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


def preflight() -> None:
    """Valida reglas APA 7, español y ausencia de '$' antes de modificar archivos."""
    texts = [
        NEW_P_352C_MD,
        NEW_P_352C_DOCX_MARKUP,
        NEW_P_453_SENS_MD,
        NEW_P_453_SENS_DOCX_MARKUP,
    ]
    for _, _, nmd, _, ndocx, _ in SPAN_UPDATES:
        texts.extend([nmd, ndocx])
    for _, _, _, _, _, new_sub in CELL_SUB_UPDATES:
        texts.append(new_sub)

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

    for desc, tidx, ridx, cidx, old_sub, _ in CELL_SUB_UPDATES:
        actual = doc.tables[tidx].rows[ridx].cells[cidx].text
        assert actual.count(old_sub) == 1, f"DRY-RUN DOCX {desc}: {actual!r}"
        assert md_text.count(old_sub) == 1, f"DRY-RUN MD {desc}"

    assert sum(1 for p in doc.paragraphs if ANCHOR_352C_SECOND_PARA in p.text) == 1, "DRY-RUN DOCX 3.5.2.c"
    assert md_text.count(ANCHOR_352C_SECOND_PARA) == 1, "DRY-RUN MD 3.5.2.c"

    assert sum(1 for p in doc.paragraphs if p.text.strip() == ANCHOR_TAB16_SRC_DOCX) == 1, "DRY-RUN DOCX Tabla 16 src"
    assert md_text.count(ANCHOR_TAB16_SRC_MD) == 1, "DRY-RUN MD Tabla 16 src"

    fig11_hits = [i for i, p in enumerate(doc.paragraphs) if i > 100 and p.style.name == "Normal" and p.text.strip() == "Figura 11"]
    assert len(fig11_hits) == 1, f"DRY-RUN DOCX Figura 11: {fig11_hits}"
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

    # 1. Reemplazos en párrafos existentes del DOCX
    for lbl, _, _, old_docx, new_docx_markup, allow_fmt in SPAN_UPDATES:
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1
        ok = cap3_base._replace_span_in_para(hits[0], old_docx, new_docx_markup, allow_formatted=allow_fmt)
        assert ok, f"Error al reemplazar span en DOCX: {lbl}"
        print(f"[OK DOCX] {lbl}")

    # 2. Insertar párrafo de fuga semántica en 3.5.2.c antes del segundo párrafo
    p_352c_second = next(p for p in doc.paragraphs if ANCHOR_352C_SECOND_PARA in p.text)
    p_new_352c = p_352c_second.insert_paragraph_before("")
    cap4_base.style_body_para(p_new_352c)
    cap4_base.add_formatted_runs(p_new_352c, NEW_P_352C_DOCX_MARKUP, font_size_pt=12.0)
    print("[OK DOCX] U2a: Párrafo de fuga semántica y disyunción insertado en 3.5.2.c")

    # 3. Insertar párrafo de sensibilidad en 4.5.3 antes de Figura 11 (tras Fuente de Tabla 16)
    p_fig11 = next(p for i, p in enumerate(doc.paragraphs) if i > 100 and p.style.name == "Normal" and p.text.strip() == "Figura 11")
    p_new_453 = p_fig11.insert_paragraph_before("")
    cap4_base.style_body_para(p_new_453)
    cap4_base.add_formatted_runs(p_new_453, NEW_P_453_SENS_DOCX_MARKUP, font_size_pt=12.0)
    print("[OK DOCX] U3: Párrafo de sensibilidad sin inflación insertado en 4.5.3 tras Tabla 16")

    # 4. Parches en celdas de Tabla 1 y Tabla 2 del DOCX
    for desc, tidx, ridx, cidx, old_sub, new_sub in CELL_SUB_UPDATES:
        cell = doc.tables[tidx].rows[ridx].cells[cidx]
        assert cell.text.count(old_sub) == 1
        _rewrite_cell_preserving_style(cell, cell.text.replace(old_sub, new_sub, 1))
        print(f"[OK DOCX] {desc}")

    # 5. Reemplazos e inserciones sincronizadas en TESIS.md
    for lbl, old_md, new_md, _, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"MD {lbl}"
        md_text = md_text.replace(old_md, new_md, 1)

    for desc, _, _, _, old_sub, new_sub in CELL_SUB_UPDATES:
        assert md_text.count(old_sub) == 1, f"MD {desc}"
        md_text = md_text.replace(old_sub, new_sub, 1)

    assert md_text.count(ANCHOR_352C_SECOND_PARA) == 1
    md_text = md_text.replace(
        ANCHOR_352C_SECOND_PARA,
        f"{NEW_P_352C_MD}\n\n{ANCHOR_352C_SECOND_PARA}",
        1,
    )

    assert md_text.count(ANCHOR_TAB16_SRC_MD) == 1
    md_text = md_text.replace(
        ANCHOR_TAB16_SRC_MD,
        f"{ANCHOR_TAB16_SRC_MD}\n\n{NEW_P_453_SENS_MD}",
        1,
    )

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

    # Preservar subíndices en P464 y Tabla 18
    for ridx, sub_val in ((5, "lin"), (6, "quad")):
        cp = doc.tables[17].rows[ridx].cells[0].paragraphs[0]
        subs = [r.text for r in cp.runs if r.font.subscript]
        assert subs == [sub_val], f"Tabla 18 fila {ridx} subíndice={subs} != [{sub_val}]"
    p464 = next(p for p in doc.paragraphs if "κquad = 0,4248" in p.text and "κlin = 0,3210" in p.text)
    p464_subs = [r.text for r in p464.runs if r.font.subscript]
    assert p464_subs == ["quad", "lin"], f"P464 subíndices={p464_subs} != ['quad', 'lin']"

    # Verificar contenido nuevo exacto y Strict Boundary intacto
    full_docx = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    for expected in (
        "piso diagnóstico de 5 a 10 minutos",
        "dispersión asistencial global de hasta 72 h en escalamientos",
        "0,8259",
        "0,8975",
        "80,00% de secciones padre disjuntas",
        "75,00%",
        "76,32%",
        "donde ingresó el Art. 13° pero quedaron fuera los Arts. 15° y 17°",
        "auditoría interna de control contra sesgo de inflación (auto-indulgencia)",
        "anotadores externos independientes como limitación y trabajo futuro",
    ):
        assert expected in full_docx, f"Falta en DOCX: {expected!r}"
        assert expected in md_text, f"Falta en MD: {expected!r}"

    # Strict Boundary en marcadores pendientes de Fase 4 y Fase 5
    for marker in (
        "[Redacción correspondiente a 4.5.5. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]",
        "[Redacción correspondiente a 4.5.6. Contrastación de las hipótesis de investigación]",
        "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]",
        "[Redacción correspondiente a 7. RECOMENDACIONES]",
    ):
        assert any(p.text.strip() == marker for p in doc.paragraphs), f"Se alteró Strict Boundary DOCX: {marker}"
        assert md_text.count(marker) == 1, f"Se alteró Strict Boundary MD: {marker}"

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} Dollars={dollar_hits} "
        f"BoldProsaCap34={len(bold_prosa)} Subscripts=(T18:[lin,quad], P464:{p464_subs})"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Integración de auditoría de fuga semántica y blindaje 4.5.4.")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclajes sin modificar archivos.")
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
