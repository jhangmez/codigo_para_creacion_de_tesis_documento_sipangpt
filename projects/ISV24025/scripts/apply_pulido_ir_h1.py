"""
Script idempotente de pulido final sobre métricas IR (Tabla 17 y 4.5.3) y alcance temporal H1 (1.3.2 y Tabla 1).

Aplica de forma sincronizada en el documento Word (.docx) y TESIS.md:
1. Renombra Chunk Precision@3/5/8 -> Document-Level Chunk Precision@3/5/8 (Doc-Chunk P@3/5/8) en Tabla 17
   y aclara en 4.5.3 que mide pureza a nivel de documento fuente (document_id), no por artículo exacto.
2. Precisa en 4.5.3 la distinción entre Article-Level Hit@8 = 92,86% (13/14, fallo total únicamente en #15)
   y Article-Level Full Recall@8 = 35,71% (5/14, faltando artículos secundarios en casos multi-cláusula como #13).
3. Alinea H1 (1.3.2) y Tabla 1 con la Nota aclaratoria sobre consultas de primer contacto (Tier-0/Tier-1) frente
   al piso de 5 a 10 minutos dentro de una dispersión global de hasta 72 horas, sin modificar Resumen ni Abstract.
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
# Reemplazos en párrafos de prosa (Ajustes 1, 2 y 3)
# ---------------------------------------------------------------------------
SPAN_UPDATES: list[tuple[str, str, str, str, str]] = [
    # (etiqueta, old_md, new_md, old_docx, new_docx)
    (
        "Ajuste 1b: 4.5.3 Doc-Chunk P@8 (document_id)",
        "En cuanto a la precisión de fragmentos (`Chunk-P@8`), cabe precisar arquitectónicamente",
        "En cuanto a la precisión de fragmentos a nivel de documento fuente (`Document-Level Chunk Precision@8`, `Doc-Chunk P@8`), esta métrica evalúa la pureza documental por coincidencia de identificador del archivo (`document_id`) y no por artículo exacto; arquitectónicamente, cabe precisar",
        "En cuanto a la precisión de fragmentos (Chunk-P@8), cabe precisar arquitectónicamente",
        "En cuanto a la precisión de fragmentos a nivel de documento fuente (Document-Level Chunk Precision@8, Doc-Chunk P@8), esta métrica evalúa la pureza documental por coincidencia de identificador del archivo (document_id) y no por artículo exacto; arquitectónicamente, cabe precisar",
    ),
    (
        "Ajuste 2: 4.5.3 Article-Level Hit@8 vs. Full Recall@8",
        "verificó un `Article-Level Hit@8 = 92,86%` (`13/14`, único fallo de artículo en `#15`), revelando",
        "verificó un `Article-Level Hit@8` (presencia de al menos un artículo esperado en el Top-8) de `92,86%` (`13/14`, fallo total únicamente en `#15`), mientras que la cobertura simultánea de todos los artículos requeridos (`Article-Level Full Recall@8`) alcanzó `35,71%` (`5/14`, faltando artículos secundarios en consultas multi-cláusula como `#13`), revelando",
        "verificó un Article-Level Hit@8 = 92,86% (13/14, único fallo de artículo en #15), revelando",
        "verificó un Article-Level Hit@8 (presencia de al menos un artículo esperado en el Top-8) de 92,86% (13/14, fallo total únicamente en #15), mientras que la cobertura simultánea de todos los artículos requeridos (Article-Level Full Recall@8) alcanzó 35,71% (5/14, faltando artículos secundarios en consultas multi-cláusula como #13), revelando",
    ),
    (
        "Ajuste 3a: 1.3.2 H1 alcance Tier-0/Tier-1 y piso 5 a 10 min",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI a menos de un minuto por requerimiento, frente a los tiempos de espera de hasta 72 horas registrados en los canales asistenciales tradicionales de la universidad.",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI de primer contacto (Tier-0/Tier-1) a menos de un minuto por requerimiento, frente al piso de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales asistenciales tradicionales de la universidad.",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI a menos de un minuto por requerimiento, frente a los tiempos de espera de hasta 72 horas registrados en los canales asistenciales tradicionales de la universidad.",
        "reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI de primer contacto (Tier-0/Tier-1) a menos de un minuto por requerimiento, frente al piso de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas) registrados en los canales asistenciales tradicionales de la universidad.",
    ),
]

# ---------------------------------------------------------------------------
# Reemplazos en celdas de Tablas 1 y 17
# ---------------------------------------------------------------------------
CELL_UPDATES: list[tuple[str, int, int, int, str, str]] = [
    # (etiqueta, table_idx_0, row_idx, col_idx, old_text, new_text)
    (
        "Ajuste 1a (Tabla 17 R7C0): Doc-Chunk P@3",
        16,
        7,
        0,
        "Chunk Precision@3 (P@3)",
        "Document-Level Chunk Precision@3 (Doc-Chunk P@3)",
    ),
    (
        "Ajuste 1a (Tabla 17 R8C0): Doc-Chunk P@5",
        16,
        8,
        0,
        "Chunk Precision@5 (P@5)",
        "Document-Level Chunk Precision@5 (Doc-Chunk P@5)",
    ),
    (
        "Ajuste 1a (Tabla 17 R9C0): Doc-Chunk P@8",
        16,
        9,
        0,
        "Chunk Precision@8 (P@8)",
        "Document-Level Chunk Precision@8 (Doc-Chunk P@8)",
    ),
    (
        "Ajuste 3b (Tabla 1 R3C2): piso 5 a 10 min en escalamientos hasta 72 h",
        0,
        3,
        2,
        "Tiempo promedio de respuesta en consultas de primer contacto (FRT / latencia media) frente a canales tradicionales (5 min a 72 h); Disponibilidad continua del canal de autoservicio (24/7)",
        "Tiempo promedio de respuesta en consultas de primer contacto (FRT / latencia media) frente al piso de consultas simples en canales tradicionales (5 a 10 min, dentro de una dispersión global de hasta 72 h en escalamientos); Disponibilidad continua del canal de autoservicio (24/7)",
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
    """Valida reglas gramaticales, APA 7 y ausencia de '$' en el contenido nuevo."""
    texts = [new for _, _, nmd, _, ndocx in SPAN_UPDATES for new in (nmd, ndocx)]
    texts.extend(new_t for _, _, _, _, _, new_t in CELL_UPDATES)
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
    for lbl, old_md, _, old_docx, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"DRY-RUN MD {lbl}: {old_md[:70]!r}"
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1, f"DRY-RUN DOCX {lbl}: hallados={len(hits)}"

    for desc, tidx, ridx, cidx, old_t, _ in CELL_UPDATES:
        actual = doc.tables[tidx].rows[ridx].cells[cidx].text.strip()
        assert actual == old_t, f"DRY-RUN DOCX {desc}: {actual!r} != {old_t!r}"
        assert md_text.count(old_t) == 1, f"DRY-RUN MD {desc}"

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
    for lbl, _, _, old_docx, new_docx in SPAN_UPDATES:
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1
        assert cap3_base._replace_span_in_para(hits[0], old_docx, new_docx, allow_formatted=False)
        print(f"[OK DOCX] {lbl}")

    # 2. Reemplazos en celdas DOCX (Tabla 1 y Tabla 17)
    for desc, tidx, ridx, cidx, old_t, new_t in CELL_UPDATES:
        cell = doc.tables[tidx].rows[ridx].cells[cidx]
        assert cell.text.strip() == old_t
        _rewrite_cell_preserving_style(cell, new_t)
        print(f"[OK DOCX] {desc}")

    # 3. Reemplazos sincronizados en TESIS.md
    for lbl, old_md, new_md, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"MD {lbl}"
        md_text = md_text.replace(old_md, new_md, 1)
    for desc, _, _, _, old_t, new_t in CELL_UPDATES:
        assert md_text.count(old_t) == 1, f"MD {desc}"
        md_text = md_text.replace(old_t, new_t, 1)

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

    # Verificar ausencia de cadenas previas y presencia de nuevas en DOCX y MD
    full_docx = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    for old_s in (
        "Chunk-P@8",
        "único fallo de artículo en #15",
        "(5 min a 72 h)",
    ):
        assert old_s not in full_docx, f"Residual en DOCX: {old_s!r}"
        assert old_s not in md_text, f"Residual en MD: {old_s!r}"
    for k in ("3", "5", "8"):
        assert full_docx.count(f"Chunk Precision@{k}") == full_docx.count(f"Document-Level Chunk Precision@{k}"), f"DOCX residual Chunk Precision@{k}"
        assert md_text.count(f"Chunk Precision@{k}") == md_text.count(f"Document-Level Chunk Precision@{k}"), f"MD residual Chunk Precision@{k}"

    # Verificar Tabla 17, 4.5.3, H1 y Tabla 1
    assert doc.tables[16].rows[7].cells[0].text.strip() == "Document-Level Chunk Precision@3 (Doc-Chunk P@3)"
    assert doc.tables[16].rows[8].cells[0].text.strip() == "Document-Level Chunk Precision@5 (Doc-Chunk P@5)"
    assert doc.tables[16].rows[9].cells[0].text.strip() == "Document-Level Chunk Precision@8 (Doc-Chunk P@8)"
    assert "Article-Level Full Recall@8" in full_docx and "35,71%" in full_docx and "5/14" in full_docx
    assert "Article-Level Full Recall@8" in md_text and "35,71%" in md_text and "5/14" in md_text
    assert "consultas frecuentes de soporte de TI de primer contacto (Tier-0/Tier-1) a menos de un minuto por requerimiento, frente al piso de 5 a 10 minutos (y esperas acumuladas en jornada dentro de una dispersión asistencial global de hasta 72 horas)" in full_docx
    assert "(5 a 10 min, dentro de una dispersión global de hasta 72 h en escalamientos)" in doc.tables[0].rows[3].cells[2].text

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} "
        f"Dollars={dollar_hits} BoldProsaCap34={len(bold_prosa)}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Pulido de métricas IR (Doc-Chunk P@K / Full Recall@8) y H1/Tabla 1.")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclajes sin modificar archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta únicamente verificación posterior.")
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
