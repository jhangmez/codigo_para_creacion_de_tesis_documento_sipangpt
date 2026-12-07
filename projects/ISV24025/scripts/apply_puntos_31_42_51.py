"""Aplica correcciones de rigor técnico para Puntos 3.1 (GT), 4.2 (pgvector) y 5.1 (FRT Tier-0/1).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Punto 3.1 (2.2.2.2, 2.2.2.8 y 3.5.2.c): elimina denominaciones de "elaborada por expertos" y
   "respuesta canónica certificada" sobre el conjunto sintético Dev (N = 50), distinguiéndolo
   explícitamente como referencia sintética anclada al corpus transcrito frente al Held-Out
   (N = 25) de referencia verbatim auditada directamente contra los 13 documentos oficiales.
2. Punto 4.2 (2.2.2.7, 2.2.4.5, 2.3.2, Tabla 1, Tabla 2, 3.3, 4.3.4, 4.4.2, Figura 1 y Figura 4):
   deja de presentar pgvector/HNSW como motor de consulta activo; explica que en los 13 manuales
   (~300 a 500 fragmentos de 3072 dimensiones) los arreglos Float32Array ocupan menos de 10 MB de
   RAM sobre los 4 GB del VPS garantizando 100% de exactitud de coseno sin pérdida ANN, y que
   pgvector quedó únicamente provisionada en db-prod como preparación de infraestructura para una
   eventual migración JSONB -> vector(3072) con índices HNSW.
3. Punto 5.1 (1.3.2 nota aclaratoria, 2.3.2 y 3.1): delimita el alcance pasivo de solo lectura de
   SipánGPT a consultas informativas y procedimentales de primer contacto (Tier-0 y Tier-1),
   acotando el FRT desde el piso diagnóstico de 5 a 10 minutos hasta 12,46 s (12,63 s en Held-Out)
   y separándolo de los escalamientos Tier-2/Tier-3 (24 a 72 horas) dependientes de Desarrollo,
   Tesorería o Registros Académicos.
4. Strict Boundary: mantiene intactos 4.5.5, Cap. 5, Cap. 6 y Cap. 7.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.path.insert(0, str(Path(__file__).resolve().parent))
import apply_cap3_tanda10 as cap3_base  # noqa: E402
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
import apply_cap4_tanda10 as cap4_t10  # noqa: E402
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# (etiqueta, old_md, new_md, old_docx_plain, new_docx_markup, allow_formatted)
SPAN_CHANGES: list[tuple[str, str, str, str, str, bool]] = [
    # --- PUNTO 3.1: GT sintético vs verbatim ---
    (
        "3.1 - 2.2.2.2 ground truth",
        "el veredicto respecto a la respuesta canónica certificada (*ground truth*)",
        "el veredicto respecto a la respuesta de referencia verificada (*ground truth*)",
        "el veredicto respecto a la respuesta canónica certificada (ground truth)",
        "el veredicto respecto a la respuesta de referencia verificada (*ground truth*)",
        True,
    ),
    (
        "3.1 - 2.2.2.8 eliminar elaborada por expertos",
        "proveyendo al modelo evaluador una respuesta canónica certificada (*ground truth*) elaborada por expertos,",
        "proveyendo al modelo evaluador una respuesta de referencia de dominio cerrado (*ground truth*),",
        "proveyendo al modelo evaluador una respuesta canónica certificada (ground truth) elaborada por expertos,",
        "proveyendo al modelo evaluador una respuesta de referencia de dominio cerrado (*ground truth*),",
        True,
    ),
    (
        "3.1 - 3.5.2.c distinción Dev sintética vs Held-Out verbatim",
        (
            "Ambas baterías de evaluación (N = 50 *Dev/Validation* y N = 25 *Held-Out* virgen) incorporan la "
            "consulta representativa del usuario, la respuesta canónica certificada, el documento oficial de origen "
            "y la sección reglamentaria trazable y fueron ejecutadas en igualdad de condiciones"
        ),
        (
            "Ambas baterías de evaluación incorporan la consulta representativa del usuario, el documento oficial "
            "de origen y la sección reglamentaria trazable, diferenciándose explícitamente en la naturaleza de su "
            "verdad terreno: el conjunto de validación iterativa (N = 50 *Dev/Validation*) emplea una referencia "
            "sintética anclada al corpus transcrito, en tanto el conjunto de prueba ciego final *Held-Out* (N = 25) "
            "utiliza una referencia *verbatim* auditada directamente contra los trece documentos oficiales vigentes "
            "para suprimir todo riesgo de circularidad generativa; ambas baterías fueron ejecutadas en igualdad "
            "de condiciones"
        ),
        (
            "Ambas baterías de evaluación (N = 50 Dev/Validation y N = 25 Held-Out virgen) incorporan la consulta "
            "representativa del usuario, la respuesta canónica certificada, el documento oficial de origen y la "
            "sección reglamentaria trazable y fueron ejecutadas en igualdad de condiciones"
        ),
        (
            "Ambas baterías de evaluación incorporan la consulta representativa del usuario, el documento oficial "
            "de origen y la sección reglamentaria trazable, diferenciándose explícitamente en la naturaleza de su "
            "verdad terreno: el conjunto de validación iterativa (N = 50 *Dev/Validation*) emplea una referencia "
            "sintética anclada al corpus transcrito, en tanto el conjunto de prueba ciego final *Held-Out* (N = 25) "
            "utiliza una referencia *verbatim* auditada directamente contra los trece documentos oficiales vigentes "
            "para suprimir todo riesgo de circularidad generativa; ambas baterías fueron ejecutadas en igualdad "
            "de condiciones"
        ),
        True,
    ),
    # --- PUNTO 4.2: pgvector provisionado + RAM exacto < 10 MB ---
    (
        "4.2 - 2.2.2.7 Sipán-STAIR JSONB + RAM + pgvector prov.",
        "hacia un pipeline RAG modular acoplado a indexación vectorial semántica en PostgreSQL mediante la extensión pgvector.",
        (
            "hacia un pipeline RAG modular acoplado a almacenamiento vectorial en PostgreSQL (JSONB) con "
            "hidratación exacta en memoria RAM (Float32Array KNN) y extensión pgvector provisionada como "
            "preparación de infraestructura."
        ),
        "hacia un pipeline RAG modular acoplado a indexación vectorial semántica en PostgreSQL mediante la extensión pgvector.",
        (
            "hacia un pipeline RAG modular acoplado a almacenamiento vectorial en PostgreSQL (JSONB) con "
            "hidratación exacta en memoria RAM (Float32Array KNN) y extensión pgvector provisionada como "
            "preparación de infraestructura."
        ),
        False,
    ),
    (
        "4.2 - 2.2.4.5 HNSW como escalabilidad prevista",
        "logrando un compromiso óptimo entre *Recall* de recuperación y tiempo de respuesta en la arquitectura Sipán-STAIR.",
        "constituyendo la ruta de escalabilidad prevista para la arquitectura Sipán-STAIR cuando el repositorio supere decenas de miles de fragmentos.",
        "logrando un compromiso óptimo entre Recall de recuperación y tiempo de respuesta en la arquitectura Sipán-STAIR.",
        "constituyendo la ruta de escalabilidad prevista para la arquitectura Sipán-STAIR cuando el repositorio supere decenas de miles de fragmentos.",
        True,
    ),
    (
        "4.2 - 2.3.2 PostgreSQL JSONB + pgvector provisionado",
        "sobre PostgreSQL con `pgvector` habilitado",
        "hidratados desde `JSONB` en PostgreSQL con `pgvector` provisionado como preparación de infraestructura",
        "sobre PostgreSQL con pgvector habilitado",
        "hidratados desde JSONB en PostgreSQL con pgvector provisionado como preparación de infraestructura",
        False,
    ),
    (
        "4.2 - 3.3 Rama B JSONB + pgvector provisionado",
        (
            "persiste los artículos segmentados con *breadcrumbs* e incrustaciones vectoriales densas dentro del "
            "contenedor productivo `db-prod` de PostgreSQL 16 alojado en el servidor privado virtual OVHcloud, "
            "manteniendo habilitada la extensión `pgvector` para escalabilidad futura con índices aproximados HNSW"
        ),
        (
            "persiste los artículos segmentados con *breadcrumbs* e incrustaciones vectoriales densas en formato "
            "`JSONB` dentro del contenedor productivo `db-prod` de PostgreSQL 16 alojado en el servidor privado "
            "virtual OVHcloud, dejando la extensión `pgvector` provisionada como preparación de infraestructura "
            "(sin operar como índice activo en consulta) para una eventual migración a índices aproximados HNSW "
            "cuando el acervo escale a decenas de miles de fragmentos"
        ),
        (
            "persiste los artículos segmentados con breadcrumbs e incrustaciones vectoriales densas dentro del "
            "contenedor productivo db-prod de PostgreSQL 16 alojado en el servidor privado virtual OVHcloud, "
            "manteniendo habilitada la extensión pgvector para escalabilidad futura con índices aproximados HNSW"
        ),
        (
            "persiste los artículos segmentados con *breadcrumbs* e incrustaciones vectoriales densas en formato "
            "JSONB dentro del contenedor productivo db-prod de PostgreSQL 16 alojado en el servidor privado "
            "virtual OVHcloud, dejando la extensión pgvector provisionada como preparación de infraestructura "
            "(sin operar como índice activo en consulta) para una eventual migración a índices aproximados HNSW "
            "cuando el acervo escale a decenas de miles de fragmentos"
        ),
        True,
    ),
    (
        "4.2 - 4.3.4 P1 cálculo < 10 MB RAM y pgvector provisionado",
        (
            "La capa de almacenamiento utiliza PostgreSQL 16 dentro del contenedor dedicado `db-prod`, donde el flujo "
            "automatizado de despliegue habilita la extensión `pgvector` (`CREATE EXTENSION IF NOT EXISTS vector`) "
            "preparada para indexación aproximada de alta escala mediante grafos HNSW (Kane, 2024; Malkov & Yashunin, "
            "2020; PostgreSQL Global Development Group, 2024). En la etapa de ingesta, todos los fragmentos "
            "estructurales son vectorizados en sublotes controlados de `25` unidades (pausa de `600 ms` y hasta 5 "
            "reintentos adaptativos ante cuotas HTTP 429) con el modelo `gemini-embedding-2` (Google, 2026) a través "
            "de la librería Vercel AI SDK, persistiendo los vectores junto a sus metadatos en la columna "
            "`DocumentChunk.metadata.embedding` (JSONB) respaldada por índices relacionales B-Tree sobre "
            "`document_id` y `page_number` en Prisma ORM (Prisma Data, 2024)."
        ),
        (
            "La capa de almacenamiento utiliza PostgreSQL 16 dentro del contenedor dedicado `db-prod`, donde el flujo "
            "automatizado de despliegue deja únicamente provisionada la extensión `pgvector` (`CREATE EXTENSION IF NOT "
            "EXISTS vector`) como preparación de infraestructura, sin operar como motor de consulta activo en esta "
            "versión (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024). En la etapa de "
            "ingesta, todos los fragmentos estructurales del acervo (~300 a 500 unidades de 3072 dimensiones entre los "
            "trece manuales) son vectorizados en sublotes controlados de 25 unidades (pausa de 600 ms y hasta 5 "
            "reintentos adaptativos ante cuotas HTTP 429) con el modelo `gemini-embedding-2` (Google, 2026) a través "
            "de la librería Vercel AI SDK, persistiendo los vectores en `DocumentChunk.metadata.embedding` (`JSONB`) "
            "con índices relacionales B-Tree sobre `document_id` y `page_number` en Prisma ORM (Prisma Data, 2024). "
            "Con este volumen documental, los arreglos tipados `Float32Array` hidratados en memoria ocupan menos de "
            "10 MB de RAM sobre los 4 GB disponibles del servidor VPS, garantizando 100% de exactitud de similitud "
            "coseno sin pérdida por aproximación ANN y difiriendo la migración formal `JSONB` hacia columnas "
            "`vector(3072)` con índices `HNSW` para escalas futuras de decenas de miles de fragmentos."
        ),
        (
            "La capa de almacenamiento utiliza PostgreSQL 16 dentro del contenedor dedicado db-prod, donde el flujo "
            "automatizado de despliegue habilita la extensión pgvector (CREATE EXTENSION IF NOT EXISTS vector) "
            "preparada para indexación aproximada de alta escala mediante grafos HNSW (Kane, 2024; Malkov & Yashunin, "
            "2020; PostgreSQL Global Development Group, 2024). En la etapa de ingesta, todos los fragmentos "
            "estructurales son vectorizados en sublotes controlados de 25 unidades (pausa de 600 ms y hasta 5 "
            "reintentos adaptativos ante cuotas HTTP 429) con el modelo gemini-embedding-2 (Google, 2026) a través "
            "de la librería Vercel AI SDK, persistiendo los vectores junto a sus metadatos en la columna "
            "DocumentChunk.metadata.embedding (JSONB) respaldada por índices relacionales B-Tree sobre "
            "document_id y page_number en Prisma ORM (Prisma Data, 2024)."
        ),
        (
            "La capa de almacenamiento utiliza PostgreSQL 16 dentro del contenedor dedicado db-prod, donde el flujo "
            "automatizado de despliegue deja únicamente provisionada la extensión pgvector (CREATE EXTENSION IF NOT "
            "EXISTS vector) como preparación de infraestructura, sin operar como motor de consulta activo en esta "
            "versión (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024). En la etapa de "
            "ingesta, todos los fragmentos estructurales del acervo (~300 a 500 unidades de 3072 dimensiones entre los "
            "trece manuales) son vectorizados en sublotes controlados de 25 unidades (pausa de 600 ms y hasta 5 "
            "reintentos adaptativos ante cuotas HTTP 429) con el modelo gemini-embedding-2 (Google, 2026) a través "
            "de la librería Vercel AI SDK, persistiendo los vectores en DocumentChunk.metadata.embedding (JSONB) "
            "con índices relacionales B-Tree sobre document_id y page_number en Prisma ORM (Prisma Data, 2024). "
            "Con este volumen documental, los arreglos tipados Float32Array hidratados en memoria ocupan menos de "
            "10 MB de RAM sobre los 4 GB disponibles del servidor VPS, garantizando 100% de exactitud de similitud "
            "coseno sin pérdida por aproximación ANN y difiriendo la migración formal JSONB hacia columnas "
            "vector(3072) con índices HNSW para escalas futuras de decenas de miles de fragmentos."
        ),
        False,
    ),
    (
        "4.2 - 4.4.2 Capa 2 JSONB y pgvector provisionado",
        "hidratado desde el contenedor `db-prod` de PostgreSQL 16 con extensión `pgvector`",
        "hidratado desde columnas `JSONB` del contenedor `db-prod` de PostgreSQL 16 (con extensión `pgvector` provisionada en infraestructura)",
        "hidratado desde el contenedor db-prod de PostgreSQL 16 con extensión pgvector",
        "hidratado desde columnas JSONB del contenedor db-prod de PostgreSQL 16 (con extensión pgvector provisionada en infraestructura)",
        False,
    ),
    # --- PUNTO 5.1: Delimitación FRT Tier-0/1 vs MTTR 24-72 h ---
    (
        "5.1 - 2.3.2 delimitación Tier-0/1 vs 24-72 h",
        "(FRT y latencia media en segundos frente al rango diagnóstico histórico de 5 minutos a 72 horas registrado en el Anexo H)",
        (
            "(FRT y latencia media en segundos en consultas informativas y procedimentales Tier-0 y Tier-1 frente al "
            "piso diagnóstico de 5 a 10 minutos para consultas simples, liberando capacidad ante los escalamientos "
            "Tier-2 y Tier-3 de 24 a 72 horas registrados en el Anexo H)"
        ),
        "(FRT y latencia media en segundos frente al rango diagnóstico histórico de 5 minutos a 72 horas registrado en el Anexo H)",
        (
            "(FRT y latencia media en segundos en consultas informativas y procedimentales Tier-0 y Tier-1 frente al "
            "piso diagnóstico de 5 a 10 minutos para consultas simples, liberando capacidad ante los escalamientos "
            "Tier-2 y Tier-3 de 24 a 72 horas registrados en el Anexo H)"
        ),
        False,
    ),
    (
        "5.1 - 3.1 delimitación alcance solo lectura FRT",
        "y contrastación temporal frente al rango histórico de atención de 5 minutos a 72 horas documentado en el diagnóstico situacional (ver Anexo H; AXELOS, 2019; Brooke, 1996).",
        (
            "y contrastación temporal delimitada al alcance de solo lectura de SipánGPT (consultas informativas y "
            "procedimentales de primer contacto Tier-0 y Tier-1), evaluando la reducción del tiempo de primera "
            "respuesta (FRT) desde el piso diagnóstico de 5 a 10 minutos hasta 12,46 s en validación iterativa "
            "(12,63 s en *held-out*), liberando indirectamente al personal técnico para los escalamientos de 24 a 72 "
            "horas que quedan fuera del alcance del asistente (ver Anexo H; AXELOS, 2019; Brooke, 1996)."
        ),
        "y contrastación temporal frente al rango histórico de atención de 5 minutos a 72 horas documentado en el diagnóstico situacional (ver Anexo H; AXELOS, 2019; Brooke, 1996).",
        (
            "y contrastación temporal delimitada al alcance de solo lectura de SipánGPT (consultas informativas y "
            "procedimentales de primer contacto Tier-0 y Tier-1), evaluando la reducción del tiempo de primera "
            "respuesta (FRT) desde el piso diagnóstico de 5 a 10 minutos hasta 12,46 s en validación iterativa "
            "(12,63 s en *held-out*), liberando indirectamente al personal técnico para los escalamientos de 24 a 72 "
            "horas que quedan fuera del alcance del asistente (ver Anexo H; AXELOS, 2019; Brooke, 1996)."
        ),
        False,
    ),
]

TABLE_CELL_CHANGES: list[tuple[int, int, int, str, str]] = [
    (
        0,
        2,
        2,
        "RAG modular híbrido (Float32Array KNN + BM25 + RRF y expansión de vecinos sobre PostgreSQL con pgvector habilitado)",
        "RAG modular híbrido exacto en RAM (Float32Array KNN + BM25 + RRF y expansión de vecinos hidratados desde JSONB en PostgreSQL, con pgvector provisionado como preparación de infraestructura)",
    ),
    (
        1,
        3,
        1,
        "hidratado desde db-prod (PostgreSQL 16 con pgvector habilitado para HNSW)",
        "hidratado desde JSONB en db-prod (PostgreSQL 16 con pgvector provisionado en infraestructura)",
    ),
]

NOTE_H1_SCOPE_MD = (
    "*Nota aclaratoria sobre el alcance operativo de H1:* En correspondencia con su diseño pasivo de solo lectura "
    "sobre trece manuales públicos oficiales (sin acceso transaccional al ERP institucional, validación de deudas "
    "reales ni escalamiento automático de tickets), SipánGPT resuelve consultas informativas y procedimentales de "
    "primer contacto (Tier-0 y Tier-1), reduciendo el tiempo de primera respuesta (FRT) desde el piso diagnóstico "
    "de 5 a 10 minutos (y las esperas acumuladas durante la jornada) hasta 12,46 s en validación iterativa "
    "(12,63 s en prueba ciega *held-out*). De este modo, el sistema libera indirectamente capacidad del personal "
    "técnico para los escalamientos de segundo y tercer nivel (Tier-2 y Tier-3, de 24 a 72 horas, dependientes "
    "de Desarrollo, Tesorería o Registros Académicos según el Anexo H), los cuales quedan explícitamente fuera del "
    "alcance de solo lectura del asistente."
)
NOTE_H1_SCOPE_DOCX = NOTE_H1_SCOPE_MD


def preflight() -> None:
    """Valida reglas gramaticales, APA 7, anonimización y seguridad antes de tocar archivos."""
    blocks: list[str] = [NOTE_H1_SCOPE_MD, NOTE_H1_SCOPE_DOCX]
    blocks.extend(s[2] for s in SPAN_CHANGES)
    blocks.extend(s[4] for s in SPAN_CHANGES)
    blocks.extend(t[4] for t in TABLE_CELL_CHANGES)
    for idx, blk in enumerate(blocks):
        assert "$" not in blk, f"'$' prohibido en bloque {idx}: {blk[:80]}"
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford} -> {plain[:120]}"
        assert "—" not in plain, f"Em-dash en bloque {idx}: {plain[:80]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "elaborada por expertos", "respuesta canónica certificada"):
            assert bad not in plain, f"Término prohibido {bad!r} en bloque {idx}: {plain[:80]}"
    print("[PREFLIGHT OK] 0 comas Oxford, 0 em-dashes, 0 '$', 0 citas numéricas, 0 términos prohibidos.")


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Verifica todos los anclas 1x en DOCX y TESIS.md."""
    for label, old_md, _, old_docx, _, _ in SPAN_CHANGES:
        d_hits = sum(1 for p in doc.paragraphs if old_docx in p.text)
        m_hits = md_text.count(old_md)
        assert d_hits == 1, f"[DRY-RUN] {label} DOCX hits={d_hits}"
        assert m_hits == 1, f"[DRY-RUN] {label} MD hits={m_hits}"

    for tbl_idx, r_idx, c_idx, old_txt, _ in TABLE_CELL_CHANGES:
        assert old_txt in doc.tables[tbl_idx].rows[r_idx].cells[c_idx].text, f"[DRY-RUN] Tabla {tbl_idx+1}"
        assert md_text.count(old_txt) == 1, f"[DRY-RUN] MD Tabla {tbl_idx+1}"

    assert sum(1 for p in doc.paragraphs if p.text.strip() == "1.4. Objetivos" and p.style.name.startswith("Heading")) == 1
    assert md_text.count("## 1.4. Objetivos") == 1
    assert cap3_base.FIG1_PATH.exists() and (cap4_t10.FIG_DIR / "figura_4_arquitectura_4_capas.png").exists()
    print("[DRY-RUN OK] Todos los anclas (Puntos 3.1, 4.2, 5.1) y Figuras 1 y 4 verificados.")


def apply_docx(dry_run: bool = False) -> Path | None:
    """Aplica Puntos 3.1, 4.2 y 5.1 y re-incrusta Figuras 1 y 4 en .docx."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return None

    create_backup(ws_docx)

    for label, _, _, old_docx, new_docx, allow_fmt in SPAN_CHANGES:
        hits = sum(
            1
            for p in doc.paragraphs
            if cap3_base._replace_span_in_para(p, old_docx, new_docx, allow_formatted=allow_fmt)
        )
        assert hits == 1, f"{label} DOCX hits={hits}"
        print(f"[OK DOCX] {label}")

    for tbl_idx, r_idx, c_idx, old_txt, new_txt in TABLE_CELL_CHANGES:
        cell = doc.tables[tbl_idx].rows[r_idx].cells[c_idx]
        ok = any(cap3_base._replace_span_in_para(p, old_txt, new_txt, allow_formatted=True) for p in cell.paragraphs)
        assert ok, f"Tabla {tbl_idx+1} R{r_idx}C{c_idx}"
        print(f"[OK DOCX] Tabla {tbl_idx+1} R{r_idx}C{c_idx}")

    # Insertar nota aclaratoria H1 antes de 1.4. Objetivos
    h_14 = next(
        p for p in doc.paragraphs if p.text.strip() == "1.4. Objetivos" and p.style.name.startswith("Heading")
    )
    p_note = h_14.insert_paragraph_before("")
    cap4_base.style_body_para(p_note)
    cap4_base.add_formatted_runs(p_note, NOTE_H1_SCOPE_DOCX, font_size_pt=12.0)
    print("[OK DOCX] Nota aclaratoria sobre alcance operativo de H1 insertada en 1.3.2")

    # Re-incrustar Figura 1 y Figura 4 actualizadas
    cap3_base._reembed_figura1(doc)
    cap4_t10._reembed_figura4(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza Puntos 3.1, 4.2 y 5.1 en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_md, new_md, _, _, _ in SPAN_CHANGES:
        assert text.count(old_md) == 1, f"{label} MD count={text.count(old_md)}"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    for tbl_idx, r_idx, c_idx, old_txt, new_txt in TABLE_CELL_CHANGES:
        assert text.count(old_txt) == 1, f"MD Tabla {tbl_idx+1}"
        text = text.replace(old_txt, new_txt, 1)
        print(f"[OK MD]   Tabla {tbl_idx+1} R{r_idx}C{c_idx}")

    anchor_14 = "## 1.4. Objetivos"
    assert text.count(anchor_14) == 1
    text = text.replace(anchor_14, f"{NOTE_H1_SCOPE_MD}\n\n{anchor_14}", 1)
    print("[OK MD]   Nota aclaratoria sobre alcance operativo de H1 insertada en 1.3.2")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica ausencia de afirmaciones corregidas, presencia de precisiones, Strict Boundary e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for bad in ("elaborada por expertos", "respuesta canónica certificada"):
        assert bad not in full_docx, f"Residual '{bad}' en DOCX"
        assert bad not in md, f"Residual '{bad}' en MD"

    for must in (
        "referencia sintética anclada al corpus transcrito",
        "referencia verbatim auditada directamente",
        "menos de 10 MB de RAM",
        "provisionada",
        "vector(3072)",
        "Nota aclaratoria sobre el alcance operativo de H1",
        "Tier-0 y Tier-1",
        "12,63 s",
    ):
        assert must in full_docx, f"Falta en DOCX: {must}"
        assert must.replace("referencia verbatim", "referencia *verbatim*") in md or must in md, f"Falta en MD: {must}"

    for cap_marker in (
        "[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]",
        "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]",
        "[Redacción correspondiente a 6. CONCLUSIONES]",
        "[Redacción correspondiente a 7. RECOMENDACIONES]",
    ):
        assert cap_marker in full_docx and cap_marker in md, f"Marcador alterado: {cap_marker}"

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment in (WD_ALIGN_PARAGRAPH.LEFT, None))
    assert left_count == 116, f"LEFT/None={left_count}/116"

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
    assert drawings == 10 and tables == 18 and fig_refs == 10 and tab_refs == 18 and dollars == 0, (
        f"Invariantes: Drawings={drawings}, Tablas={tables}, Fig={fig_refs}, Tab={tab_refs}, Dollars={dollars}"
    )

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT/None={left_count}/116), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34={bold_c34}."
    )


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--verify-only", action="store_true")
    args = parser.parse_args()

    preflight()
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
