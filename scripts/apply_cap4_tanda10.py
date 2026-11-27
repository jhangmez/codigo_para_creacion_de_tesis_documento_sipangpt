"""Actualización integral del Capítulo 4 (Resultados), Figuras 4/8/9/10, Tablas 11–14 e Índices hacia tanda_10.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Intro Cap. 4: cambia "auditoría tipada" por "meta-evaluación de fiabilidad inter-juez y auditoría ética documental".
2. 4.3 (4.3.1, 4.3.2, 4.3.4): incorpora detectTranscriptionLaziness, bloques [Captura de pantalla - Interfaz],
   query rewriter multiturno, RAG_APPROVAL_RESOLUTION_PENALTY (0,22), RAG_COST_TABLE_BOOST (0,11),
   índice híbrido exacto en RAM (Float32Array KNN + BM25 + RRF), diversidad documental (RAG_MAX_CHUNKS_PER_DOC = 3),
   expansión de vecinos (chunkIndex ± 1), topK = 8 y directriz anti-contaminación en prompts.ts.
3. 4.4.1 y Tabla 11: actualiza latencia media (12,46 s) y refuerza el argumento del servidor Node.js persistente
   para mantener en RAM el índice vectorial Float32Array KNN + BM25 evitando reconstrucción en arranques en frío.
4. 4.4.2 y Figura 4: actualiza Capa 2 (ToC + Float32Array KNN + BM25 + RRF) y Capa 3 (gemini-4-hydrogen thinking: low
   y gemini-3.1-flash-lite), y reincrusta Figura 4 (300 DPI).
5. 4.4.4: alinea la mención del modelo razonador empleado en la Décima Tanda oficial (gemini-4-hydrogen).
6. 4.5.1: documenta juez ciego cross-provider gpt-6.2-astra vía Azure OpenAI Responses API (sin parámetro temperature
   expuesto; reproducibilidad mediante evaluación ciega en una pasada, Pydantic v2 y caché persistida, frente a
   temperatura 0,0 en jueces Gemini históricos) y normalización multiturno (get_inference_messages y format_for_judge).
7. 4.5.2: reescribe con Tabla 12 (Tandas 1–4 exploratorias + hallazgo 45/50 fallback HTTP 503 y Tandas 5–10 con
   gpt-6.2-astra: 38,00% -> 77,00%), Tabla 13 (resultados oficiales tanda_10: 77,00% vs 2,00%, módulos y monoturno
   70,59% vs multiturno 90,62% con 0 fallos I, justificando reutilización de FT tanda_6 ante HTTP 530), Figura 8 y Figura 9.
8. 4.5.3: reemplaza Jev/Tabla 14/Figuras 10–11 por "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas
   y auditoría ética documental", con concordancia inter-juez (94,00%, κ = 0,3878 y paradoja de prevalencia),
   Tabla 14 (8 dificultades resueltas tanda_4..tanda_10), Figura 10 (evolución Tandas 5 a 10) y auditoría ética OCR
   píxel a píxel contra PDFs originales (#23 corregido y 7 divergencias GT vs PDF -> 4/5 fallos I explicados).
9. Actualiza TOC (4.5.3), Índice de Figuras (Figuras 8–10, eliminando Figura 11) e Índice de Tablas (Tablas 12–14).
"""

from __future__ import annotations

import copy
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "figures"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- 1. Reemplazos quirúrgicos en Intro Cap. 4, 4.3, 4.4 y 4.5.1 ---
# (etiqueta, old_md, new_md, old_docx, new_docx_markup, allow_formatted)
SURGICAL_SPANS: list[tuple[str, str, str, str, str, bool]] = [
    (
        "Intro Cap. 4 meta-evaluación",
        "latencia y auditoría tipada sobre los 50 casos de prueba",
        "latencia, meta-evaluación de fiabilidad inter-juez y auditoría ética documental sobre los 50 casos de prueba",
        "latencia y auditoría tipada sobre los 50 casos de prueba",
        "latencia, meta-evaluación de fiabilidad inter-juez y auditoría ética documental sobre los 50 casos de prueba",
        False,
    ),
    (
        "4.3.1 guardrail y Captura de pantalla",
        "mediante marcadores `--- Página X ---` (Google, 2026).",
        (
            "mediante marcadores `--- Página X ---` (Google, 2026). Asimismo, el procesador integra el mecanismo de "
            "control (*guardrail*) `detectTranscriptionLaziness` para detectar resúmenes espurios o extractos "
            "incompletos en tablas y tarifarios, disparando una re-ingesta automática anti-pereza que exige la "
            "transcripción íntegra fila por fila y estandariza cada figura o captura de interfaz del PDF mediante "
            "bloques literales `[Captura de pantalla - Interfaz]` que describen con precisión espacial botones, "
            "pestañas, campos, columnas y estados visibles."
        ),
        "mediante marcadores --- Página X --- (Google, 2026).",
        (
            "mediante marcadores --- Página X --- (Google, 2026). Asimismo, el procesador integra el mecanismo de "
            "control (*guardrail*) detectTranscriptionLaziness para detectar resúmenes espurios o extractos "
            "incompletos en tablas y tarifarios, disparando una re-ingesta automática anti-pereza que exige la "
            "transcripción íntegra fila por fila y estandariza cada figura o captura de interfaz del PDF mediante "
            "bloques literales [Captura de pantalla - Interfaz] que describen con precisión espacial botones, "
            "pestañas, campos, columnas y estados visibles."
        ),
        False,
    ),
    (
        "4.3.2 query rewriter multiturno y pesos",
        "el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Kumar et al., 2026; Majri, 2026; Zhao et al., 2024).",
        (
            "el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Kumar et al., 2026; Majri, 2026; "
            "Zhao et al., 2024). En escenarios conversacionales con historial previo (`recentHistory`), la etapa de "
            "reescritura (`rewriteAndExpandQuery`) inyecta el contexto de los turnos anteriores dentro de "
            "`expandedQuery` bajo un presupuesto acotado de 4500 ms para resolver referencias implícitas antes del "
            "enrutamiento, mientras el ranking posterior aplica penalización explícita a resoluciones aprobatorias de "
            "directorio (`RAG_APPROVAL_RESOLUTION_PENALTY = 0,22`) e impulso a fragmentos que contienen tablas de "
            "costos y tarifarios (`RAG_COST_TABLE_BOOST = 0,11`)."
        ),
        "el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Kumar et al., 2026; Majri, 2026; Zhao et al., 2024).",
        (
            "el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Kumar et al., 2026; Majri, 2026; "
            "Zhao et al., 2024). En escenarios conversacionales con historial previo (recentHistory), la etapa de "
            "reescritura (rewriteAndExpandQuery) inyecta el contexto de los turnos anteriores dentro de "
            "expandedQuery bajo un presupuesto acotado de 4500 ms para resolver referencias implícitas antes del "
            "enrutamiento, mientras el ranking posterior aplica penalización explícita a resoluciones aprobatorias de "
            "directorio (RAG_APPROVAL_RESOLUTION_PENALTY = 0,22) e impulso a fragmentos que contienen tablas de "
            "costos y tarifarios (RAG_COST_TABLE_BOOST = 0,11)."
        ),
        False,
    ),
    (
        "4.4.1 latencia y RAM en servidor persistente",
        (
            "cuya latencia media alcanzó 45,00 s (con máximos de hasta 176,02 s). En segundo lugar, el contenedor "
            "persistente suprime los arranques en frío (*cold starts*) manteniendo vivo el servidor `node server.js` "
            "y el enlace de Prisma ORM (Prisma Data, 2024)."
        ),
        (
            "cuya latencia media alcanzó 12,46 s (mediana de 12,74 s y máximos de hasta 17,85 s), superando el corte "
            "estándar de 10 s impuesto por planes *serverless* básicos. En segundo lugar, un servidor Node.js persistente "
            "(`node server.js`) resulta indispensable para mantener residente en memoria RAM el índice vectorial exacto "
            "`Float32Array` KNN + BM25 hidratado desde `db-prod` junto con el enlace de Prisma ORM, evitando reconstruir "
            "todo el índice en cada arranque en frío (*cold start*) (Prisma Data, 2024)."
        ),
        (
            "cuya latencia media alcanzó 45,00 s (con máximos de hasta 176,02 s). En segundo lugar, el contenedor "
            "persistente suprime los arranques en frío (cold starts) manteniendo vivo el servidor node server.js "
            "y el enlace de Prisma ORM (Prisma Data, 2024)."
        ),
        (
            "cuya latencia media alcanzó 12,46 s (mediana de 12,74 s y máximos de hasta 17,85 s), superando el corte "
            "estándar de 10 s impuesto por planes *serverless* básicos. En segundo lugar, un servidor Node.js persistente "
            "(node server.js) resulta indispensable para mantener residente en memoria RAM el índice vectorial exacto "
            "Float32Array KNN + BM25 hidratado desde db-prod junto con el enlace de Prisma ORM, evitando reconstruir "
            "todo el índice en cada arranque en frío (*cold start*) (Prisma Data, 2024)."
        ),
        True,
    ),
    (
        "4.4.2 Capa 2 índice RAM",
        "con el contenedor `db-prod` de PostgreSQL 16 y extensión `pgvector` (Docker Inc., 2026a; Kane, 2024; Merkel, 2014).",
        (
            "donde el motor Sipán-STAIR mantiene el índice híbrido exacto residente en memoria RAM "
            "(`ToC + Float32Array KNN + BM25 + RRF`) hidratado desde el contenedor `db-prod` de PostgreSQL 16 con "
            "extensión `pgvector` (Docker Inc., 2026a; Kane, 2024; Merkel, 2014)."
        ),
        "con el contenedor db-prod de PostgreSQL 16 y extensión pgvector (Docker Inc., 2026a; Kane, 2024; Merkel, 2014).",
        (
            "donde el motor Sipán-STAIR mantiene el índice híbrido exacto residente en memoria RAM "
            "(ToC + Float32Array KNN + BM25 + RRF) hidratado desde el contenedor db-prod de PostgreSQL 16 con "
            "extensión pgvector (Docker Inc., 2026a; Kane, 2024; Merkel, 2014)."
        ),
        False,
    ),
    (
        "4.4.2 Capa 3 gemini-4-hydrogen",
        "la nube de Google Gemini API para la generación aumentada RAG, embeddings `gemini-embedding-2` y transcripción OCR (Google, 2026);",
        (
            "la nube de Google Gemini API para la generación aumentada RAG mediante `gemini-4-hydrogen` "
            "(`thinking_level='low'`) y `gemini-3.1-flash-lite`, embeddings `gemini-embedding-2` y transcripción OCR (Google, 2026);"
        ),
        "la nube de Google Gemini API para la generación aumentada RAG, embeddings gemini-embedding-2 y transcripción OCR (Google, 2026);",
        (
            "la nube de Google Gemini API para la generación aumentada RAG mediante gemini-4-hydrogen "
            "(thinking_level='low') y gemini-3.1-flash-lite, embeddings gemini-embedding-2 y transcripción OCR (Google, 2026);"
        ),
        False,
    ),
    (
        "4.4.4 Selección dinámica gemini-4-hydrogen",
        "y el modelo razonador `gemini-3.8-flash` (mostrado en la Figura 5 y empleado en la Cuarta Tanda oficial) cuando se prioriza máxima auditoría normativa (Google, 2026).",
        (
            "y el modelo razonador `gemini-4-hydrogen` (`thinking_level='low'`, empleado en la Décima Tanda oficial; "
            "ilustrándose en la Figura 5 la interfaz productiva y su selector dinámico de modelos) cuando se prioriza "
            "máxima auditoría normativa (Google, 2026)."
        ),
        "y el modelo razonador gemini-3.8-flash (mostrado en la Figura 5 y empleado en la Cuarta Tanda oficial) cuando se prioriza máxima auditoría normativa (Google, 2026).",
        (
            "y el modelo razonador gemini-4-hydrogen (thinking_level='low', empleado en la Décima Tanda oficial; "
            "ilustrándose en la Figura 5 la interfaz productiva y su selector dinámico de modelos) cuando se prioriza "
            "máxima auditoría normativa (Google, 2026)."
        ),
        False,
    ),
]

# Reemplazos de párrafo completo en 4.3.4 (P365) y 4.5.1 (P402)
OLD_434_P2_MD = (
    "Durante la Etapa 2 (*Leaf Retrieval*) de `searchKnowledgeBase`, el motor combina hasta 40 fragmentos "
    "prioritarios pertenecientes a las 6 ramas ToC podadas con fragmentos complementarios por palabras clave "
    "(hasta 60 candidatos totales, contando con una red de seguridad de 40 fragmentos recientes ante ausencia "
    "de coincidencias iniciales). Posteriormente calcula la similitud de coseno exacta frente al vector de la "
    "consulta, añade un impulso estructural (*boost*) de +0,05 a fragmentos alineados con las ramas ToC "
    "identificadas, filtra por el umbral configurable `minSimilarityScore` (`0,50` por defecto, con piso de "
    "contingencia `0,35` y respaldo léxico ante fallos de API) y retorna los `topK = 4` fragmentos de mayor "
    "relevancia al generador (Gao et al., 2023; Zhao et al., 2024)."
)

NEW_434_P2_MD = (
    "Durante la Etapa 2 (*Leaf Retrieval*) de `searchKnowledgeBase`, el servicio hidrata al arranque en memoria RAM "
    "un índice híbrido exacto compuesto por vectores L2 pre-normalizados en arreglos tipados (`Float32Array` KNN) "
    "junto con un índice invertido probabilístico *BM25* (preservando identificadores literales con guion o guion "
    "bajo), fusionando ambas listas ordenadas mediante Fusión Recíproca de Rangos (*Reciprocal Rank Fusion*, RRF; "
    "Cormack et al., 2009; Robertson & Zaragoza, 2009). Sobre el espacio acotado por la poda del árbol ToC, el "
    "motor aplica la penalización a resoluciones aprobatorias (`RAG_APPROVAL_RESOLUTION_PENALTY = 0,22`) e impulso a "
    "tablas tarifarias (`RAG_COST_TABLE_BOOST = 0,11`), ejecuta expansión contextual de fragmentos vecinos "
    "(`chunkIndex ± 1`) para reconstruir artículos contiguos y garantiza diversidad documental por fuente "
    "(`RAG_MAX_CHUNKS_PER_DOC = 3`) hasta entregar `topK = 8` citas normativas verificables al modelo generador "
    "(Brown et al., 2025; Gao et al., 2023; Zhao et al., 2024). Complementariamente, la plantilla del sistema en "
    "`prompts.ts` impone una directriz explícita anti-contaminación entre manuales y de punto de partida exacto de "
    "interfaz gráfica, evitando trasladar plazos de un reglamento a otro o activar falsos positivos del filtro `RECITATION`."
)

OLD_451_P1_MD = (
    "La suite automatizada (`codigo_para_evaluar_sipangpt_benchmark`) consumió ambos enfoques en igualdad de "
    "condiciones frente al banco de pruebas de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos). "
    "Para medir la exactitud fáctica sin caer en la fragilidad de métricas de superposición superficial de palabras "
    "(BLEU/ROUGE), se implementó el protocolo Reference-Guided LLM-as-a-Judge (Gu et al., 2026; Zheng et al., 2023) "
    "a temperatura determinista `0,0` con salida JSON estructurada mediante Pydantic v2 (`BenchmarkScorer`; "
    "Pydantic Services Inc., 2025), forzando una cadena de pensamiento previa (*analisis_comparativo*, "
    "*omisiones_o_errores* y *alucinacion_detectada*) contra la respuesta de referencia (*Ground Truth*)."
)

NEW_451_P1_MD = (
    "La suite automatizada (`codigo_para_evaluar_sipangpt_benchmark`) consumió ambos enfoques en igualdad de "
    "condiciones frente al banco de pruebas ciego de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos). "
    "Para medir la exactitud fáctica evitando el sesgo de auto-preferencia (*self-enhancement bias*) y de "
    "identificación nominal (*compassion-fade bias*), la fase oficial empleó el protocolo ciego entre proveedores "
    "distintos (*cross-provider Reference-Guided LLM-as-a-Judge*; Gu et al., 2026; Zheng et al., 2023) mediante "
    "`gpt-6.2-astra` vía Azure OpenAI Responses API (`OpenAIBenchmarkScorer`; Microsoft, 2026; OpenAI, 2026). Al "
    "tratarse de un modelo razonador de Responses API que no expone parámetro `temperature`, la reproducibilidad "
    "se garantizó mediante evaluación ciega anónima en una sola pasada, validación de esquema JSON estricto con "
    "Pydantic v2 (`JudgeEvaluationOutput`; Pydantic Services Inc., 2025) y caché determinista persistida por caso, "
    "mientras que las tandas exploratorias históricas con jueces Gemini operaron a temperatura `0,0`. Asimismo, se "
    "normalizó el protocolo multiturno (`BenchmarkCase`) preservando `role=\"system\"`, reconstruyendo el historial "
    "previo con `get_inference_messages()`, formateando el contexto mediante `format_for_judge()` y evaluando "
    "estrictamente la respuesta generada frente al último turno operativo `gpt_turns[-1]` como *Ground Truth*."
)

# --- 2. Tabla 11 (doc.tables[10]): (old_md, new_md, old_docx, new_docx) ---
TAB11_REPL: list[tuple[str, str, str, str]] = [
    (
        "ante los 45,00 s medios (hasta 176,02 s máx.) del razonamiento RAG.",
        "ante los 12,46 s medios (hasta 17,85 s máx.) de Sipán-STAIR, evitando cortes de 10 s en planes *serverless* básicos.",
        "ante los 45,00 s medios (hasta 176,02 s máx.) del razonamiento RAG.",
        "ante los 12,46 s medios (hasta 17,85 s máx.) de Sipán-STAIR, evitando cortes de 10 s en planes serverless básicos.",
    ),
    (
        "Proceso Node.js residente (`server.js`) con grupo de conexiones PostgreSQL caliente y respuesta inmediata de primer byte (Vercel, 2024).",
        "Proceso Node.js residente (`server.js`) indispensable para mantener en RAM el índice vectorial exacto `Float32Array` KNN + BM25 y el enlace de PostgreSQL sin reconstruirlo en cada arranque en frío (Vercel, 2024).",
        "Proceso Node.js residente (server.js) con grupo de conexiones PostgreSQL caliente y respuesta inmediata de primer byte (Vercel, 2024).",
        "Proceso Node.js residente (server.js) indispensable para mantener en RAM el índice vectorial exacto Float32Array KNN + BM25 y el enlace de PostgreSQL sin reconstruirlo en cada arranque en frío (Vercel, 2024).",
    ),
]

# --- 3. Especificaciones de Tablas 12, 13 y 14 y Figuras 8, 9 y 10 ---
TABLES_TANDA10: dict[str, dict] = {
    "Tabla 12": {
        "num": "Tabla 12",
        "title": "Progresión experimental comparativa en dos fases: exploratoria histórica (Tandas 1 a 4) y oficial bajo juez ciego independiente gpt-6.2-astra (Tandas 5 a 10)",
        "bm": "_RefTab12",
        "headers": [
            "Tanda (Fase)",
            "Condición experimental y modelos evaluados",
            "Gemma-4 FT",
            "Sipán-STAIR RAG",
            "Latencia FT / RAG",
            "Hallazgo metodológico clave",
        ],
        "widths_cm": [1.9, 4.1, 1.9, 2.0, 2.0, 3.1],
        "bold_last": True,
        "compact": True,
        "rows": [
            [
                "Tanda 1 (Expl.)",
                "Conectividad limitada; maxOutputTokens = 600, topK = 3; Gemma-4 local vs. gemini-3.5-flash; Juez gemini-3.5-flash",
                "14,00% (3 C / 8 P / 39 I)",
                "55,00% (22 C / 11 P / 17 I)",
                "11,89 s / 91,76 s",
                "Alta penalización de red; primera evidencia de ventaja fáctica de RAG (+41,00 pp).",
            ],
            [
                "Tanda 2 (Expl.)",
                "Red optimizada; precarga en memoria; maxOutputTokens = 600, topK = 3; Juez gemini-3.5-flash",
                "6,00% (1 C / 4 P / 45 I)",
                "45,00% (19 C / 7 P / 24 I)",
                "12,15 s / 7,47 s",
                "Con red estable, RAG resultó 38,5% más veloz que la inferencia paramétrica local.",
            ],
            [
                "Tanda 3 (Expl.)",
                "Migración a gemini-3.8-flash con maxOutputTokens = 600 y documentos DEINDEXED aún activos",
                "13,00% (5 C / 3 P / 42 I)",
                "20,00% (7 C / 6 P / 37 I)",
                "11,47 s / 8,43 s",
                "Tope de 600 tokens truncó 38/50 salidas RAG (59,0 palabras) y filtró 3 docs. externos.",
            ],
            [
                "Tanda 4 (Audit.)",
                "13 manuales INDEXED, maxOutputTokens = 2048, topK = 4, gemini-3.8-flash vs. FT remoto; Juez gemini-3.8-flash",
                "5,00% (1 C / 3 P / 46 I)",
                "99,00% aparente (invalidado)",
                "13,64 s / fallback",
                "Auditoría: 45/50 salidas activaron fallback local silencioso por HTTP 503; motivó eliminar fallback y usar juez cross-provider.",
            ],
            [
                "Tanda 5 (Ofic.)",
                "Baseline oficial con gemini-4-hydrogen (thinking_level='low', 0 fallbacks, 4 citas) y juez ciego gpt-6.2-astra",
                "2,00% (1 C / 0 P / 49 I)",
                "38,00% (5 C / 28 P / 17 I)",
                "13,64 s / 12,09 s",
                "Elimina sesgo de familia y fallbacks (50/50 reales; 16,0% aluc. RAG vs. 92,0% FT).",
            ],
            [
                "Tanda 6 (Ofic.)",
                "Normalización multiturno (role='system', historial messages, gpt_turns[-1]) + topK = 8 citas; juez gpt-6.2-astra",
                "2,00% (0 C / 2 P / 48 I)",
                "45,00% (11 C / 23 P / 16 I)",
                "11,28 s / 11,88 s",
                "+7,00 pp globales (multiturno alcanza 62,50%); fija baseline auditable FT 50/50 reales.",
            ],
            [
                "Tanda 7 (Ofic.)",
                "Re-OCR anti-pereza de tarifarios + índice exacto RAM Float32Array KNN + BM25 + RRF + vecinos (chunkIndex ± 1)",
                "2,00% (0 C / 2 P / 48 I)",
                "57,00% (17 C / 23 P / 10 I)",
                "11,28 s / 10,42 s",
                "+12,00 pp (Pagos sube de 41,7% a 75,0%) y menor latencia media (10,42 s).",
            ],
            [
                "Tanda 8 (Ofic.)",
                "Bloques [Captura de pantalla - Interfaz] + query rewriter multiturno + regla anti-recitación",
                "2,00% (0 C / 2 P / 48 I)",
                "67,00% (27 C / 13 P / 10 I)",
                "11,28 s / 11,18 s",
                "+10,00 pp con 27 salidas exactas C y Normativa y Trámites alcanzando 100,00%.",
            ],
            [
                "Tanda 9 (Ofic.)",
                "Penalización resoluciones (0,22), boost costos (0,11), diversidad (max 3/doc) y curación de 4 errores OCR",
                "2,00% (0 C / 2 P / 48 I)",
                "72,00% (27 C / 18 P / 5 I)",
                "11,28 s / 13,43 s",
                "+5,00 pp; respuestas útiles suben a 90,0% (45/50) y alucinaciones caen a 8,0% (4/50).",
            ],
            [
                "Tanda 10 (Vigente)",
                "Directriz anti-contaminación entre manuales en prompts.ts + auditoría ética OCR contra PDFs nativos (#23)",
                "2,00% (0 C / 2 P / 48 I)",
                "77,00% (32 C / 13 P / 5 I)",
                "11,28 s / 12,46 s",
                "Resultado oficial vigente: +75,00 pp (38,5x FT), 90,0% útiles y 90,62% multiturno (0 fallos I).",
            ],
        ],
        "source": (
            "*Fuente:* Matriz consolidada de ejecuciones `tanda_1` a `tanda_10` en el repositorio del benchmark, auditada "
            "bajo protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* (Gu et al., 2026; Microsoft, 2026; "
            "Studer et al., 2021; Zheng et al., 2023)."
        ),
    },
    "Tabla 13": {
        "num": "Tabla 13",
        "title": "Resultados oficiales vigentes (Décima Tanda): métricas globales, desglose por módulo temático y tipo de turno bajo juez ciego gpt-6.2-astra (N = 50)",
        "bm": "_RefTab13",
        "headers": [
            "Dimensión, módulo o tipo de turno",
            "Gemma-4 Fine-Tuned (LoRA)",
            "Sipán-STAIR RAG",
            "Brecha / Impacto fáctico",
        ],
        "widths_cm": [4.9, 3.0, 3.5, 3.6],
        "bold_last": False,
        "compact": True,
        "rows": [
            [
                "Exactitud fáctica global (N = 50)",
                "2,00% (0 C, 2 P, 48 I)",
                "77,00% (32 C, 13 P, 5 I)",
                "+75,00 puntos porcentuales (38,5 veces superior)",
            ],
            [
                "Respuestas útiles (C + P)",
                "4,0% (2 / 50 respuestas)",
                "90,0% (45 / 50 respuestas)",
                "+86,0 puntos porcentuales de orientación válida",
            ],
            [
                "Alucinaciones explícitas detectadas",
                "96,0% (48 / 50 casos)",
                "8,0% (4 / 50 casos)",
                "-88,0 puntos porcentuales en fabricación fáctica",
            ],
            [
                "Cobertura de citas normativas verificables",
                "0,0% (0 / 50 respuestas)",
                "100,0% (50 / 50; 8 citas por caso)",
                "Trazabilidad documental completa por consulta",
            ],
            [
                "Latencia total (media / mediana / DE)",
                "11,28 s / 11,39 s / 1,88 s",
                "12,46 s / 12,74 s / 2,29 s",
                "+1,18 s por búsqueda híbrida (3,98 s medios) y 8 citas",
            ],
            [
                "Módulo: Normativa y Trámites (n = 6)",
                "0,00% (11,32 s)",
                "100,00% (10,76 s; 6 C / 0 P / 0 I)",
                "+100,00 puntos porcentuales (sin fallos ni omisiones)",
            ],
            [
                "Módulo: Pagos y Cobranzas (n = 12)",
                "4,17% (10,93 s)",
                "79,17% (12,53 s; 8 C / 3 P / 1 I)",
                "+75,00 puntos porcentuales de exactitud fáctica",
            ],
            [
                "Módulo: Campus Virtual y Aprendizaje (n = 14)",
                "0,00% (11,17 s)",
                "75,00% (12,14 s; 9 C / 3 P / 2 I)",
                "+75,00 puntos porcentuales de exactitud fáctica",
            ],
            [
                "Módulo: Matrícula y Registros (n = 10)",
                "5,00% (11,55 s)",
                "75,00% (13,05 s; 6 C / 3 P / 1 I)",
                "+70,00 puntos porcentuales de exactitud fáctica",
            ],
            [
                "Módulo: Biblioteca Virtual (n = 8)",
                "0,00% (11,63 s)",
                "62,50% (13,43 s; 3 C / 4 P / 1 I)",
                "+62,50 puntos porcentuales de exactitud fáctica",
            ],
            [
                "Turno: Monoturno (n = 34)",
                "1,47% (0 C / 1 P / 33 I)",
                "70,59% (19 C / 10 P / 5 I)",
                "+69,12 puntos porcentuales en pregunta directa",
            ],
            [
                "Turno: Multiturno (n = 16)",
                "3,12% (0 C / 1 P / 15 I)",
                "90,62% (13 C / 3 P / 0 I)",
                "+87,50 puntos porcentuales (cero fallos incorrectos)",
            ],
        ],
        "source": (
            "*Fuente:* Registros JSON auditados de la Décima Tanda (`tanda_10/judge_evaluations_cache.json`, "
            "`run_sipan_stair_rag.json` y `run_gemma4_finetuned.json`), evaluados mediante `gpt-6.2-astra` "
            "(Gu et al., 2026; Microsoft, 2026; Zheng et al., 2023)."
        ),
    },
    "Tabla 14": {
        "num": "Tabla 14",
        "title": "Registro consolidado de las ocho dificultades técnicas y metodológicas resueltas entre la Cuarta y la Décima Tanda",
        "bm": "_RefTab14",
        "headers": [
            "#",
            "Dificultad encontrada (Tanda)",
            "Causa raíz identificada",
            "Solución implementada y verificada",
            "Impacto medido",
        ],
        "widths_cm": [0.7, 3.0, 3.6, 4.7, 3.0],
        "bold_last": False,
        "compact": True,
        "rows": [
            [
                "1",
                "Fallback silencioso y errores HTTP 503/timeouts (tanda_4)",
                "45/50 consultas RAG activaron fallback local silencioso ante errores HTTP 503 y cortes SSE de gemini-3.8-flash.",
                "Eliminación del fallback en sipan_rag.py, parser explícito de errores SSE, retroceso exponencial 429/503 y migración a gemini-4-hydrogen (tanda_5).",
                "50/50 salidas reales verificadas con 0 fallbacks.",
            ],
            [
                "2",
                "Sesgo de auto-preferencia entre modelos (tanda_4 a tanda_5)",
                "Evaluar salidas Gemini con jueces Gemini distorsionaba la calificación (Gu et al., 2026; Zheng et al., 2023).",
                "Arbitraje ciego cross-provider con gpt-6.2-astra vía Azure OpenAI Responses API en openai_scorer.py.",
                "Evaluación imparcial sin afinidad de familia.",
            ],
            [
                "3",
                "Contaminación ShareGPT y pérdida de historial (tanda_5 a tanda_6)",
                "Los 16 casos multiturno guardaban prompts de sistema como gpt y omitían el historial previo en inferencia y juicio.",
                "Normalización role='system', get_inference_messages(), format_for_judge() y evaluación contra gpt_turns[-1].",
                "+7,00 pp globales (38% a 45%); multiturno 62,50%.",
            ],
            [
                "4",
                "OCR perezoso en tarifarios y pre-filtrado ciego (tanda_6 a tanda_7)",
                "El OCR resumía tablas extensas y PostgreSQL recortaba candidatos antes de calcular similitud coseno.",
                "Guardrail detectTranscriptionLaziness, re-OCR de Cobranza, índice RAM Float32Array KNN + BM25 + RRF y vecinos chunkIndex ± 1.",
                "+12,00 pp (45% a 57%; Pagos de 41,7% a 75,0%).",
            ],
            [
                "5",
                "Truncamientos a 2048 tokens y filtro RECITATION (tanda_7 a tanda_8)",
                "Pensamiento más respuesta excedían 2048 tokens y las citas literales disparaban bloqueo content-filter.",
                "Ampliación de presupuesto de salida, bloques [Captura de pantalla - Interfaz], rewriter multiturno y regla anti-recitación.",
                "+10,00 pp (57% a 67%; Normativa alcanza 100,00%).",
            ],
            [
                "6",
                "Artefactos OCR demo, resoluciones y sesgo espacial (tanda_8 a tanda_9)",
                "Captura demo de pasarela contaminaba pagos (#1), resoluciones de directorio saturaban Top 8 y variaba el orden de botones.",
                "RAG_APPROVAL_RESOLUTION_PENALTY = 0,22, RAG_COST_TABLE_BOOST = 0,11, RAG_MAX_CHUNKS_PER_DOC = 3 y curación de 4 errores OCR.",
                "+5,00 pp (67% a 72%); útiles 90,0% y aluc. 8,0%.",
            ],
            [
                "7",
                "Contaminación cruzada entre manuales y omisión de clics (tanda_9 a tanda_10)",
                "El modelo trasladaba plazos entre reglamentos (#37), omitía el clic inicial (#21) y arrastraba recorte visual en rúbrica (#23).",
                "Directriz explícita anti-contaminación y punto de partida en prompts.ts, más corrección fiel de #23 contra el PDF nativo.",
                "+5,00 pp (72% a 77%); multiturno 90,62% con 0 I.",
            ],
            [
                "8",
                "Indisponibilidad del servidor remoto Fine-Tuned (tanda_7 a tanda_10)",
                "El endpoint remoto ai-desa.sipangpt.com devolvió error Cloudflare HTTP 530 impidiendo nuevas corridas paramétricas.",
                "Reutilización íntegra y auditable de las 50/50 salidas reales normalizadas de FT de tanda_6 y sus 50 juicios en gpt-6.2-astra.",
                "Comparabilidad justa y reproducibilidad intacta.",
            ],
        ],
        "source": (
            "*Fuente:* Bitácora técnica de depuración e ingeniería (`tanda_4` a `tanda_10`), respaldada en la cadena de "
            "control de versiones de `sipangpt` y `codigo_para_evaluar_sipangpt_benchmark`."
        ),
    },
}

FIGURES_TANDA10: dict[str, dict] = {
    "Figura 8": {
        "num": "Figura 8",
        "title": "Comparativa de exactitud fáctica porcentual por módulo temático entre Gemma-4 Fine-Tuned y Sipán-STAIR RAG (Décima Tanda)",
        "bm": "_RefFig8",
        "rel_path": Path("figures/figura_8_exactitud_comparada_t10.png"),
        "width_cm": 15.0,
        "note": (
            "*Nota.* Resultados oficiales vigentes de la Décima Tanda (`tanda_10`) evaluados a ciegas por el árbitro "
            "independiente `gpt-6.2-astra` vía Azure OpenAI Responses API sobre los cinco módulos de TI (Gu et al., 2026; "
            "Microsoft, 2026; Zheng et al., 2023)."
        ),
    },
    "Figura 9": {
        "num": "Figura 9",
        "title": "Comparativa de latencia media de inferencia por módulo temático en la Décima Tanda (segundos)",
        "bm": "_RefFig9",
        "rel_path": Path("figures/figura_9_latencia_boxplots_t10.png"),
        "width_cm": 15.0,
        "note": (
            "*Nota.* Medición de tiempos de respuesta extremo a extremo en segundos durante la ejecución de la Décima Tanda "
            "(`N = 50` consultas independientes; media global de `12,46 s` en Sipán-STAIR RAG frente a `11,28 s` en Gemma-4 Fine-Tuned)."
        ),
    },
    "Figura 10": {
        "num": "Figura 10",
        "title": "Evolución incremental de la exactitud fáctica de Sipán-STAIR RAG bajo el juez independiente ciego gpt-6.2-astra (Tandas 5 a 10)",
        "bm": "_RefFig10",
        "rel_path": Path("figures/figura_10_evolucion_tandas_5_10.png"),
        "width_cm": 15.0,
        "note": (
            "*Nota.* Progresión neta de `+39,00` puntos porcentuales (`38,00%` en `tanda_5` hasta `77,00%` en `tanda_10`) "
            "frente a la línea base constante de `2,00%` obtenida por Gemma-4 Fine-Tuned bajo el mismo evaluador ciego "
            "*cross-provider* (Gu et al., 2026; Zheng et al., 2023)."
        ),
    },
}

# --- 4. Secuencias de bloques para 4.5.2 y 4.5.3 ---
SEC_452_ITEMS: list = [
    (
        "El experimento comparativo evolucionó en dos etapas diferenciadas bajo las compuertas iterativas de calidad "
        "de CRISP-ML(Q) (Studer et al., 2021). En una primera fase exploratoria histórica (`tanda_1` a `tanda_4`), se "
        "calibraron conectividad, presupuesto de salida y curación inicial del índice con jueces Gemini (`gemini-3.5-flash` "
        "y `gemini-3.8-flash`): la Tanda 1 registró `55,00%` frente a `14,00%` bajo alta latencia de red (`91,76 s`), "
        "la Tanda 2 revirtió el perfil temporal a `7,47 s` frente a `12,15 s` (`45,00%` contra `6,00%`) y la Tanda 3 "
        "evidenció que mantener `maxOutputTokens = 600` truncaba `38/50` salidas de RAG (`20,00%`). En la Tanda 4, la "
        "auditoría posterior de registros JSON reveló un hallazgo crítico: `45/50` respuestas del cliente evaluador "
        "activaron un mecanismo de respaldo (*fallback*) local silencioso ante errores HTTP 503 y cortes temporales de "
        "`gemini-3.8-flash`, invalidando el aparente 99,00% preliminar y motivando eliminar todo *fallback* en "
        "`sipan_rag.py`, migrar hacia `gemini-4-hydrogen` y adoptar un árbitro externo de proveedor distinto para "
        "erradicar el sesgo de auto-preferencia (Gu et al., 2026)."
    ),
    (
        "Superada la auditoría, la fase experimental oficial bajo el juez independiente ciego *cross-provider* "
        "`gpt-6.2-astra` demostró una progresión estrictamente monotónica a lo largo de seis iteraciones controladas "
        "(`tanda_5` a `tanda_10`; ver Tabla 12). Partiendo de una línea base certificada sin *fallbacks* de `38,00%` "
        "(`tanda_5`), la exactitud fáctica global ascendió a `45,00%` tras normalizar el protocolo multiturno y ampliar "
        "el contexto a `topK = 8` (`tanda_6`), saltó a `57,00%` con el re-OCR anti-pereza de tarifarios y el índice "
        "exacto en RAM `Float32Array` KNN + BM25 + RRF con vecinos `chunkIndex ± 1` (`tanda_7`), alcanzó `67,00%` al "
        "incorporar transcripción exhaustiva de interfaces `[Captura de pantalla - Interfaz]` y regla anti-recitación "
        "(`tanda_8`), progresó a `72,00%` mediante penalización de resoluciones (`0,22`), impulso a costos (`0,11`) y "
        "diversidad documental (`tanda_9`), hasta consolidar el resultado oficial vigente de `77,00%` en la Décima "
        "Tanda (`tanda_10`, ganancia acumulada de `+39,00` puntos porcentuales) tras añadir la directriz "
        "anti-contaminación entre manuales y la auditoría ética OCR contra los PDFs nativos."
    ),
    {"type": "table", "id": "Tabla 12"},
    (
        "En la Décima Tanda oficial (Tabla 13 y Figura 8), Sipán-STAIR RAG ejecutado con `gemini-4-hydrogen` "
        "(`thinking_level='low'`, `50/50` respuestas reales sin truncamientos ni *fallbacks* y exactamente `8` citas "
        "normativas verificables por caso) alcanzó `77,00%` de exactitud fáctica global (`32` respuestas Correctas, "
        "`13` Parciales y `5` Incorrectas), logrando `90,0%` de orientación útil verificable (`45/50` casos `C + P`) "
        "y reduciendo las alucinaciones explícitas a apenas `8,0%` (`4/50` casos). En contraste categórico, Gemma-4 "
        "Fine-Tuned obtuvo solo `2,00%` de exactitud (`0` Correctas, `2` Parciales y `48` Incorrectas, con `96,0%` de "
        "alucinaciones explícitas y `0/50` citas documentales), estableciendo una brecha neta de `+75,00` puntos "
        "porcentuales (`38,5` veces superior) y una reducción de `-88,0` puntos porcentuales en alucinaciones (Gu et al., "
        "2026; Lewis et al., 2020; Zheng et al., 2023). Cabe precisar metodológicamente que, ante la indisponibilidad "
        "sobrevenida del túnel remoto `ai-desa.sipangpt.com` (error Cloudflare `HTTP 530` desde `tanda_7`), las "
        "evaluaciones comparativas oficiales mantuvieron íntegramente auditables las `50/50` salidas reales "
        "normalizadas de Gemma-4 Fine-Tuned capturadas en `tanda_6` y evaluadas por el mismo juez `gpt-6.2-astra`, "
        "preservando la comparabilidad justa y la reproducibilidad experimental."
    ),
    {"type": "table", "id": "Tabla 13"},
    {"type": "figure", "id": "Figura 8"},
    (
        "El análisis desagregado confirma la consistencia estructural de Sipán-STAIR a través de todos los dominios y "
        "modalidades de diálogo (Tabla 13 y Figura 8). Por módulo temático, alcanzó `100,00%` en Normativa y Trámites "
        "(`6/6` casos `C`), `79,17%` en Pagos y Cobranzas, `75,00%` tanto en Campus Virtual y Aprendizaje como en "
        "Matrícula y Registros y `62,50%` en Biblioteca Virtual (frente a `0,00%–5,00%` en ajuste fino paramétrico). "
        "Destaca especialmente el desempeño en diálogos multiturno (`n = 16`), donde la combinación del *query rewriter* "
        "contextual y la expansión de vecinos `chunkIndex ± 1` elevó la exactitud a `90,62%` (`13 C`, `3 P` y `0` fallos "
        "`I`) frente a `70,59%` en consultas monoturno (`n = 34`), superando ampliamente al `3,12%` y `1,47%` "
        "respectivos de Gemma-4 Fine-Tuned. En el plano temporal (Figura 9), Sipán-STAIR promedió `12,46 s` por "
        "consulta (mediana `12,74 s`, DE `2,29 s`, con `3,98 s` medios de recuperación híbrida y reescritura) frente a "
        "`11,28 s` en Gemma-4 Fine-Tuned (mediana `11,39 s`, DE `1,88 s`), demostrando que el sobrecosto neto de "
        "`+1,18 s` habilita un salto de `+75,00` puntos porcentuales en fidelidad normativa con trazabilidad documental."
    ),
    {"type": "figure", "id": "Figura 9"},
]

SEC_453_TITLE = "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"

SEC_453_ITEMS: list = [
    (
        "En concordancia con las directrices de meta-evaluación inter-evaluador propuestas por Gu et al. (2026, p. 13), "
        "se verificó la estabilidad del juicio automatizado contrastando las calificaciones emitidas de forma "
        "independiente sobre exactamente las mismas 50 respuestas normalizadas de Gemma-4 Fine-Tuned por el árbitro "
        "`gemini-3.8-flash` (`tanda_4`) y el juez ciego *cross-provider* `gpt-6.2-astra` (`tanda_5`). El análisis "
        "arrojó un `94,00%` de porcentaje de acuerdo real (`47` de `50` veredictos idénticos) acompañado de un "
        "coeficiente kappa de Cohen `κ = 0,3878` (`compute_inter_judge_agreement`). Esta aparente discrepancia responde "
        "a la denominada paradoja de prevalencia de Cohen: cuando más del `92%` de los casos observados se concentran "
        "en una única categoría dominante (`I` por incompetencia fáctica del modelo sin recuperación), la probabilidad "
        "de acuerdo esperada por azar (`Pe`) resulta muy elevada y atenúa matemáticamente el valor de `κ` pese a "
        "existir un `94,00%` de concordancia empírica real entre evaluadores de familias distintas (Gu et al., 2026)."
    ),
    (
        "Complementariamente, durante el ciclo evolutivo entre `tanda_4` y `tanda_10` el equipo investigador aisló y "
        "resolvió sistemáticamente ocho dificultades técnicas, evaluativas y de calidad del corpus (resumidas en la "
        "Tabla 14), cuya superación explica de forma trazable el salto neto de `+39,00` puntos porcentuales observado "
        "desde el punto de partida certificado (`38,00%` en `tanda_5`) hasta el resultado oficial vigente (`77,00%` en "
        "`tanda_10`; ver Figura 10)."
    ),
    {"type": "table", "id": "Tabla 14"},
    {"type": "figure", "id": "Figura 10"},
    (
        "Finalmente, con el fin de explicar los casos residuales no perfectos sin incurrir en sobreajuste ni adulteración "
        "del banco de pruebas, se ejecutó una auditoría ética píxel a píxel sobre las 11 instancias no-`C` de `tanda_9` "
        "contrastándolas directamente contra las páginas e imágenes embebidas de los manuales PDF nativos en `db-prod`, "
        "bajo el principio estricto de Cero Fabricación (prohibición absoluta de incorporar en el corpus cualquier dato "
        "ausente del documento oficial). La inspección identificó y corrigió un único error objetivo de OCR en el caso "
        "`#23` (*Manual de usuario del aula virtual docente*, página 29, fragmento `cmwstasoh0112gowio4nk1gx1`): la "
        "imagen JPEG nativa de la rúbrica muestra literalmente `1,5 puntos` en el Nivel 1 de «Orden y organización del "
        "trabajo» y recorta visualmente en su borde inferior los puntajes de los Niveles 2 y 3, por lo que la "
        "transcripción inicial había inferido valores espurios (`1` y `0,5`); se saneó el fragmento dejando constancia "
        "explícita del recorte visual del PDF original y se regeneró su vector de `3072` dimensiones."
    ),
    (
        "Paralelamente, la auditoría documentó siete divergencias verificadas entre el *Ground Truth* sintético "
        "generado previamente y los manuales PDF vigentes (`#23` puntaje total `6` asumido frente a `1,5` y recorte "
        "real; `#9` pestaña activa «INFORMACIÓN ECONÓMICA» en página 12 frente a «CRONOGRAMA» inactiva; `#34` opción "
        "«Buscar editorial» en página 14 frente a «Buscar en libros»; `#1` marcador visual `XXXXX` sin especificar "
        "longitud numérica; `#16` numeración de bloque de formulario en página 5; `#44` tasa `S/ 50,00` solo en "
        "Emprendimiento y no en Computación; y `#22` flujo inicial «LISTAR CURSOS» hacia «Rectificar Matrícula»), "
        "manteniéndolas intactas sin modificar éticamente las respuestas esperadas del conjunto `Test`. En consecuencia, "
        "se demostró empíricamente que 4 de los 5 únicos fallos `I` subsistentes en `tanda_10` (`#9`, `#22`, `#23` y `#34`) "
        "se originan precisamente porque Sipán-STAIR obedeció con fidelidad estricta al reglamento PDF vigente, en tanto "
        "únicamente el caso `#3` (`alucinacion_detectada = False`) respondió a una omisión procedimental real de los "
        "pasos finales en Zoom."
    ),
]


# --- 5. Utilidades XML / python-docx ---

def _replace_span_in_para(
    p, old_plain: str, new_markup: str, allow_formatted: bool = False
) -> bool:
    """Reemplaza `old_plain` por `new_markup` preservando exactamente runs y estilos vecinos."""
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
    if not allow_formatted:
        for k in range(start_run, end_run + 1):
            assert not runs[k].italic and not runs[k].bold, (
                f"Coincidencia cruzó run formateado en '{p.text[:50]}': {runs[k].text!r}"
            )

    start_it = bool(runs[start_run].italic)
    end_it = bool(runs[end_run].italic)
    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]

    segments: list[tuple[str, bool]] = []
    for tok in re.split(r"(\*[^*]+\*)", new_markup):
        if not tok:
            continue
        if tok.startswith("*") and tok.endswith("*"):
            segments.append((tok[1:-1], True))
        else:
            segments.append((tok, False))

    if not allow_formatted and all(not is_it for _, is_it in segments):
        runs[start_run].text = prefix + "".join(s for s, _ in segments) + suffix
        for k in range(start_run + 1, end_run + 1):
            runs[k].text = ""
        return True

    plain_template_run = next(
        (runs[k] for k in range(start_run, end_run + 1) if not runs[k].italic and not runs[k].bold),
        runs[start_run],
    )
    template_rpr = plain_template_run._r.find(qn("w:rPr"))

    def make_r(text: str, italic: bool) -> OxmlElement:
        r = OxmlElement("w:r")
        if template_rpr is not None:
            rpr = copy.deepcopy(template_rpr)
            for ex in list(rpr.findall(qn("w:i"))):
                rpr.remove(ex)
            if italic:
                rpr.append(OxmlElement("w:i"))
        else:
            rpr = OxmlElement("w:rPr")
            if italic:
                rpr.append(OxmlElement("w:i"))
        r.append(rpr)
        t = OxmlElement("w:t")
        if text.startswith(" ") or text.endswith(" ") or "  " in text:
            t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        return r

    combined: list[tuple[str, bool]] = []
    if prefix:
        combined.append((prefix, start_it))
    combined.extend(segments)
    if suffix:
        combined.append((suffix, end_it))

    runs[start_run].text = combined[0][0]
    runs[start_run].italic = combined[0][1]
    for k in range(start_run + 1, end_run + 1):
        p._p.remove(runs[k]._r)

    cursor = runs[start_run]._r
    for seg_text, is_it in combined[1:]:
        new_r = make_r(seg_text, is_it)
        cursor.addnext(new_r)
        cursor = new_r
    return True


def _rewrite_body_para(p, markup_md: str) -> None:
    """Reescribe un párrafo de cuerpo en DOCX manteniendo Normal y cursivas APA sin negritas."""
    cap4_base.strip_all_children_except_ppr(p)
    cap4_base.style_body_para(p)
    cap4_base.add_formatted_runs(p, markup_md, font_size_pt=12.0)


def _reembed_figura4(doc: docx.Document) -> None:
    """Reemplaza la imagen de Figura 4 conservando título, nota, marcador _RefFig4 y ancho 15,0 cm."""
    fig4_path = FIG_DIR / "figura_4_arquitectura_4_capas.png"
    assert fig4_path.exists(), f"Falta Figura 4: {fig4_path}"
    idx = next(
        (i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Figura 4"),
        None,
    )
    assert idx is not None, "No se encontró 'Figura 4' en .docx"
    p_img = doc.paragraphs[idx + 2]
    assert p_img._p.findall(f".//{{{W_NS}}}drawing"), "El párrafo Figura 4 (+2) no contiene w:drawing"
    p_pr = p_img._p.find(qn("w:pPr"))
    for child in list(p_img._p):
        if child is not p_pr:
            p_img._p.remove(child)
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fig4_path), width=Cm(15.0))
    print("[IMG DOCX] Figura 4 <- figura_4_arquitectura_4_capas.png (15,0 cm)")


def _insert_tanda10_table(doc: docx.Document, anchor_next_p, table_id: str, bm_id: int) -> None:
    """Inserta tabla APA 7 (Tabla 12/13/14) antes de `anchor_next_p` usando helpers canónicos."""
    sp = TABLES_TANDA10[table_id]
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6)
    p_num.paragraph_format.space_after = Pt(1)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{sp['num']}**", font_size_pt=12.0)
    cap4_base.wrap_para_with_bookmark(p_num, sp["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_title, f"*{sp['title']}*", font_size_pt=12.0)

    tbl = cap4_base.build_apa_table_docx(
        doc,
        sp["headers"],
        sp["rows"],
        sp["widths_cm"],
        bold_last_row=sp["bold_last"],
        compact_table=sp["compact"],
    )
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(3)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    cap4_base.add_formatted_runs(p_src, sp["source"], font_size_pt=10.0)


def _insert_tanda10_figure(doc: docx.Document, anchor_next_p, fig_id: str, bm_id: int) -> None:
    """Inserta figura APA 7 (Figura 8/9/10) a 300 DPI antes de `anchor_next_p`."""
    sp = FIGURES_TANDA10[fig_id]
    fig_path = BASE_DIR / sp["rel_path"]
    assert fig_path.exists(), f"Falta imagen: {fig_path}"

    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{sp['num']}**", font_size_pt=12.0)
    cap4_base.wrap_para_with_bookmark(p_num, sp["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_title, f"*{sp['title']}*", font_size_pt=12.0)

    p_img = anchor_next_p.insert_paragraph_before("")
    p_img.style = doc.styles["Normal"]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fig_path), width=Cm(sp["width_cm"]))

    p_note = anchor_next_p.insert_paragraph_before("")
    p_note.style = doc.styles["Normal"]
    p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(8)
    p_note.paragraph_format.line_spacing = 1.15
    cap4_base.add_formatted_runs(p_note, sp["note"], font_size_pt=10.0)


def _delete_elements_between_headings(doc: docx.Document, start_heading: str, end_heading: str):
    """Elimina párrafos y tablas entre dos encabezados y devuelve el párrafo `end_heading`."""
    body = doc.element.body
    children = list(body)
    p_start = next(p for p in doc.paragraphs if p.text.strip() == start_heading)
    p_end = next(p for p in doc.paragraphs if p.text.strip() == end_heading)
    i1 = children.index(p_start._p)
    i2 = children.index(p_end._p)
    assert i1 < i2, f"Orden inválido entre {start_heading} y {end_heading}"
    for el in children[i1 + 1 : i2]:
        body.remove(el)
    return p_end


def _rename_heading_preserving_bookmark(p_head, new_title: str) -> None:
    """Reemplaza el texto de un encabezado preservando sus w:bookmarkStart y w:bookmarkEnd."""
    first_r = p_head.runs[0]
    first_r.text = new_title
    for r in p_head.runs[1:]:
        p_head._p.remove(r._r)


def _update_toc_and_indexes_docx(doc: docx.Document) -> None:
    """Actualiza entrada TOC 4.5.3 en SDT, títulos de Índice de Figuras/Tablas y elimina Figura 11."""
    # 1. SDT TOC 4.5.3
    old_453 = "4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)"
    sdt_hits = 0
    for t_el in doc.element.body.findall(f".//{{{W_NS}}}sdt//{{{W_NS}}}t"):
        if t_el.text and old_453 in t_el.text:
            t_el.text = t_el.text.replace(old_453, SEC_453_TITLE)
            sdt_hits += 1
    assert sdt_hits == 1, f"SDT TOC 4.5.3: esperados 1, hallados={sdt_hits}"

    # 2. Índice de figuras (actualizar Fig 8, 9, 10 y eliminar Fig 11)
    fig_titles = {
        "Figura 8:": f"Figura 8: {FIGURES_TANDA10['Figura 8']['title']}",
        "Figura 9:": f"Figura 9: {FIGURES_TANDA10['Figura 9']['title']}",
        "Figura 10:": f"Figura 10: {FIGURES_TANDA10['Figura 10']['title']}",
    }
    p_fig11 = None
    for p in doc.paragraphs[:60]:
        t = p.text.strip()
        for pref, new_lbl in fig_titles.items():
            if t.startswith(pref):
                p.runs[0].text = new_lbl
        if t.startswith("Figura 11:"):
            p_fig11 = p
    assert p_fig11 is not None, "No se halló entrada Figura 11 en Índice de figuras"
    p_fig11._p.getparent().remove(p_fig11._p)

    # 3. Índice de tablas (actualizar Tablas 12, 13, 14)
    tab_titles = {
        "Tabla 12:": f"Tabla 12: {TABLES_TANDA10['Tabla 12']['title']}",
        "Tabla 13:": f"Tabla 13: {TABLES_TANDA10['Tabla 13']['title']}",
        "Tabla 14:": f"Tabla 14: {TABLES_TANDA10['Tabla 14']['title']}",
    }
    updated_tabs = 0
    for p in doc.paragraphs[:80]:
        t = p.text.strip()
        for pref, new_lbl in tab_titles.items():
            if t.startswith(pref):
                p.runs[0].text = new_lbl
                updated_tabs += 1
    assert updated_tabs == 3, f"Índice de tablas 12–14: esperados 3, hallados={updated_tabs}"
    print("[OK DOCX] TOC 4.5.3 + Índice de figuras (8–10, sin 11) + Índice de tablas (12–14)")


def preflight() -> None:
    """Valida imágenes, ausencia de marcas/anglicismos tipográficos/comas Oxford en los textos nuevos."""
    for fig_id, sp in FIGURES_TANDA10.items():
        fp = BASE_DIR / sp["rel_path"]
        assert fp.exists(), f"Falta imagen {fig_id}: {fp}"
    assert (FIG_DIR / "figura_4_arquitectura_4_capas.png").exists()

    blocks: list[str] = [NEW_434_P2_MD, NEW_451_P1_MD, SEC_453_TITLE]
    blocks.extend(s[2] for s in SURGICAL_SPANS)
    blocks.extend(s[4] for s in SURGICAL_SPANS)
    blocks.extend(r[1] for r in TAB11_REPL)
    for sp in TABLES_TANDA10.values():
        blocks.extend([sp["num"], sp["title"], sp["source"]] + sp["headers"] + [c for r in sp["rows"] for c in r])
    for sp in FIGURES_TANDA10.values():
        blocks.extend([sp["num"], sp["title"], sp["note"]])
    for it in SEC_452_ITEMS + SEC_453_ITEMS:
        if isinstance(it, str):
            blocks.append(it)

    for idx, blk in enumerate(blocks):
        assert "$" not in blk, f"'$' prohibido en bloque {idx}: {blk[:80]}"
        plain = blk.replace("*", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford} -> {plain[:120]}"
        assert "—" not in plain, f"Em-dash en bloque {idx}: {plain[:80]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}"
        for bad in ("USS", "uss.edu.pe", "15.204", "vps-0a7f", "TypeSafe", "Jev", "System One", "Vercel AI Gateway"):
            assert bad not in plain, f"Término prohibido {bad!r} en bloque {idx}: {plain[:100]}"
    print("[PREFLIGHT] Textos Cap. 4 tanda_10, Tablas 12–14, Figuras 4/8/9/10 y reglas APA/RAE validados.")


def apply_docx() -> tuple[Path, list[str]]:
    """Aplica la migración completa de Capítulo 4 hacia tanda_10 en .docx."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    orig_refs = [p.text.strip() for p in cap4_base.ref_paras(doc)]
    assert len(orig_refs) == 117, f"Se esperaban 117 referencias, hay {len(orig_refs)}"

    # 1. Reemplazos quirúrgicos en Intro, 4.3, 4.4
    for label, _, _, old_docx, new_docx, allow_fmt in SURGICAL_SPANS:
        hits = sum(
            1
            for p in doc.paragraphs
            if _replace_span_in_para(p, old_docx, new_docx, allow_formatted=allow_fmt)
        )
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    # 2. Reescritura de P365 (4.3.4 párrafo 2) y P402 (4.5.1 párrafo 1)
    hits_434 = [p for p in doc.paragraphs if p.text.startswith("Durante la Etapa 2 (Leaf Retrieval) de searchKnowledgeBase")]
    assert len(hits_434) == 1, f"4.3.4 P2: {len(hits_434)}"
    _rewrite_body_para(hits_434[0], NEW_434_P2_MD)
    print("[OK DOCX] 4.3.4 (Float32Array KNN + BM25 + RRF + vecinos + diversidad + prompts.ts)")

    hits_451 = [p for p in doc.paragraphs if p.text.startswith("La suite automatizada (codigo_para_evaluar_sipangpt_benchmark)")]
    assert len(hits_451) == 1, f"4.5.1 P1: {len(hits_451)}"
    _rewrite_body_para(hits_451[0], NEW_451_P1_MD)
    print("[OK DOCX] 4.5.1 (gpt-6.2-astra Responses API + normalización multiturno)")

    # 3. Tabla 11 (doc.tables[10])
    for _, _, old_s, new_s in TAB11_REPL:
        hits = sum(
            1
            for row in doc.tables[10].rows
            for cell in row.cells
            for p in cell.paragraphs
            if _replace_span_in_para(p, old_s, new_s)
        )
        assert hits == 1, f"Tabla 11 '{old_s[:40]}': {hits}"
    print("[OK DOCX] Tabla 11")

    # 4. Figura 4 regenerada
    _reembed_figura4(doc)

    # 5. Reescribir 4.5.2 (entre 4.5.2 y 4.5.3) y 4.5.3 (entre 4.5.3 y 4.5.4)
    old_453_head = "4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)"
    p_453 = _delete_elements_between_headings(
        doc,
        "4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG",
        old_453_head,
    )
    _rename_heading_preserving_bookmark(p_453, SEC_453_TITLE)
    p_454 = _delete_elements_between_headings(
        doc,
        SEC_453_TITLE,
        "4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)",
    )

    bm_id = cap4_base.next_bookmark_id(doc)
    for item in SEC_452_ITEMS:
        if isinstance(item, str):
            np_ = p_453.insert_paragraph_before("")
            _rewrite_body_para(np_, item)
        elif item["type"] == "table":
            _insert_tanda10_table(doc, p_453, item["id"], bm_id)
            bm_id += 1
        elif item["type"] == "figure":
            _insert_tanda10_figure(doc, p_453, item["id"], bm_id)
            bm_id += 1
    print("[OK DOCX] 4.5.2 (Tabla 12, Tabla 13, Figura 8, Figura 9)")

    for item in SEC_453_ITEMS:
        if isinstance(item, str):
            np_ = p_454.insert_paragraph_before("")
            _rewrite_body_para(np_, item)
        elif item["type"] == "table":
            _insert_tanda10_table(doc, p_454, item["id"], bm_id)
            bm_id += 1
        elif item["type"] == "figure":
            _insert_tanda10_figure(doc, p_454, item["id"], bm_id)
            bm_id += 1
    print("[OK DOCX] 4.5.3 (Meta-evaluación κ=0,3878, Tabla 14, Figura 10 y auditoría ética OCR)")

    # 6. TOC e Índices
    _update_toc_and_indexes_docx(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def _render_md_items(items: list) -> str:
    """Convierte la lista de párrafos, tablas y figuras a Markdown APA 7 limpio."""
    chunks: list[str] = []
    for it in items:
        if isinstance(it, str):
            chunks.append(it)
        elif it["type"] == "table":
            sp = TABLES_TANDA10[it["id"]]
            chunks.append(f"**{sp['num']}**  \n*{sp['title']}*")
            chunks.append(cap4_base.md_table(sp["headers"], sp["rows"]))
            chunks.append(sp["source"])
        elif it["type"] == "figure":
            sp = FIGURES_TANDA10[it["id"]]
            chunks.append(f"**{sp['num']}**  \n*{sp['title']}*")
            chunks.append(f"![{sp['title']}]({sp['rel_path'].as_posix()})")
            chunks.append(sp["note"])
    return "\n\n".join(chunks)


def apply_md() -> Path:
    """Sincroniza TESIS.md con paridad exacta respecto al documento Word."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # 1. TOC + Índices
    old_toc_453 = "| 4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev) | 134 |"
    assert text.count(old_toc_453) == 1
    text = text.replace(old_toc_453, f"| {SEC_453_TITLE} | 134 |", 1)

    old_fig_block = (
        "| Figura 8: Comparativa de exactitud fáctica porcentual por módulo temático entre Gemma-4 Fine-Tuned y Sipán-STAIR RAG (Cuarta Tanda) | 99 |\n"
        "| Figura 9: Comparativa de latencia media de inferencia por módulo temático en la Cuarta Tanda (segundos) | 100 |\n"
        "| Figura 10: Exactitud calibrada comparada por módulo temático obtenida mediante decisiones tipadas con TypeSafe AI Jev (System One) | 102 |\n"
        "| Figura 11: Calidad técnica y apego normativo medio por módulo temático (escala 0 a 3) según el evaluador TypeSafe AI Jev | 103 |"
    )
    new_fig_block = (
        f"| Figura 8: {FIGURES_TANDA10['Figura 8']['title']} | 99 |\n"
        f"| Figura 9: {FIGURES_TANDA10['Figura 9']['title']} | 100 |\n"
        f"| Figura 10: {FIGURES_TANDA10['Figura 10']['title']} | 102 |"
    )
    assert text.count(old_fig_block) == 1
    text = text.replace(old_fig_block, new_fig_block, 1)

    old_tab_block = (
        "| Tabla 12: Progresión experimental comparativa de las cuatro tandas de evaluación automatizada (N = 50 casos Ground Truth) | 96 |\n"
        "| Tabla 13: Resultados oficiales vigentes (Cuarta Tanda): métricas globales y desglose por módulo temático (N = 50) | 98 |\n"
        "| Tabla 14: Validación experimental auxiliar con decisiones tipadas calibradas TypeSafe AI Jev (System One) | 101 |"
    )
    new_tab_block = (
        f"| Tabla 12: {TABLES_TANDA10['Tabla 12']['title']} | 96 |\n"
        f"| Tabla 13: {TABLES_TANDA10['Tabla 13']['title']} | 98 |\n"
        f"| Tabla 14: {TABLES_TANDA10['Tabla 14']['title']} | 101 |"
    )
    assert text.count(old_tab_block) == 1
    text = text.replace(old_tab_block, new_tab_block, 1)
    print("[OK MD]   TOC + Índices de Figuras y Tablas")

    # 2. Reemplazos quirúrgicos y párrafos completos 4.3.4 / 4.5.1 + Tabla 11
    for label, old_md, new_md, _, _, _ in SURGICAL_SPANS:
        assert text.count(old_md) == 1, f"{label} en MD"
        text = text.replace(old_md, new_md, 1)
    for label, old_s, new_s in [
        ("4.3.4 P2", OLD_434_P2_MD, NEW_434_P2_MD),
        ("4.5.1 P1", OLD_451_P1_MD, NEW_451_P1_MD),
    ]:
        assert text.count(old_s) == 1, f"{label} en MD"
        text = text.replace(old_s, new_s, 1)
    for old_s, new_s, _, _ in TAB11_REPL:
        assert text.count(old_s) == 1, f"Tabla 11 en MD: {old_s[:40]}"
        text = text.replace(old_s, new_s, 1)
    print("[OK MD]   Intro, 4.3, 4.4, Tabla 11 y 4.5.1")

    # 3. Reemplazo íntegro de ### 4.5.2 .. antes de ### 4.5.4
    pattern = re.compile(
        r"(### 4\.5\.2\. Resultados comparativos: Gemma-4 Fine-Tuned vs\. Sipán-STAIR RAG\s*\n\n).*?(\n\n### 4\.5\.4\. Validación de usabilidad y satisfacción con usuarios finales \(Escala SUS\))",
        flags=re.DOTALL,
    )
    m = pattern.search(text)
    assert m is not None, "No se encontró bloque ### 4.5.2 .. ### 4.5.4 en TESIS.md"
    replacement = (
        _render_md_items(SEC_452_ITEMS)
        + f"\n\n### {SEC_453_TITLE}\n\n"
        + _render_md_items(SEC_453_ITEMS)
    )
    text = text[: m.start(1)] + m.group(1) + replacement + text[m.start(2) :]
    print("[OK MD]   4.5.2 y 4.5.3")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str]) -> None:
    """Verifica ausencia de términos prohibidos, presencia de tanda_10, cero negritas Cap. 3-4 e índices."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    # 1. Cero menciones residuales fuera de 8. REFERENCIAS (en DOCX y MD completos)
    docx_no_refs_parts: list[str] = []
    in_refs = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            in_refs = True
            continue
        if in_refs and t.startswith("9. ANEXOS"):
            in_refs = False
        if not in_refs:
            docx_no_refs_parts.append(p.text)
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                docx_no_refs_parts.append(cell.text)
    docx_no_refs = "\n".join(docx_no_refs_parts)

    md_before_refs, md_after_anexos = md.split("# 8. REFERENCIAS")[0], md.split("# 9. ANEXOS")[1]
    md_no_refs = md_before_refs + "\n" + md_after_anexos

    for bad in ("TypeSafe AI", "System One", "Jev", "Vercel AI Gateway", "USS", "45,00 s", "176,02 s"):
        assert bad not in docx_no_refs, f"Residual en DOCX fuera de Refs: {bad!r}"
        assert bad not in md_no_refs, f"Residual en MD fuera de Refs: {bad!r}"
    # Permitir 99,00% únicamente como '99,00% aparente' / 'aparente 99,00%' (hallazgo de auditoría)
    assert len(re.findall(r"(?<!aparente )99,00%(?! aparente)", docx_no_refs)) == 0, "Quedó 99,00% vigente en DOCX"
    assert len(re.findall(r"(?<!aparente )99,00%(?! aparente)", md_no_refs)) == 0, "Quedó 99,00% vigente en MD"

    # 2. Presencia de marcadores clave en Cap. 4
    cap4_docx_parts: list[str] = []
    in_c4 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "4. RESULTADOS":
            in_c4 = True
        elif in_c4 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if in_c4:
            cap4_docx_parts.append(p.text)
    for ti in range(5, len(d.tables)):
        for row in d.tables[ti].rows:
            for cell in row.cells:
                cap4_docx_parts.append(cell.text)
    cap4_docx = "\n".join(cap4_docx_parts)
    cap4_md = md.split("# 4. RESULTADOS")[1].split("# 5. DISCUSIÓN DE RESULTADOS")[0]

    required_c4 = [
        "detectTranscriptionLaziness",
        "[Captura de pantalla - Interfaz]",
        "RAG_APPROVAL_RESOLUTION_PENALTY",
        "RAG_COST_TABLE_BOOST",
        "RAG_MAX_CHUNKS_PER_DOC",
        "Float32Array",
        "BM25",
        "RRF",
        "chunkIndex ± 1",
        "topK = 8",
        "prompts.ts",
        "12,46 s",
        "gemini-4-hydrogen",
        "gpt-6.2-astra",
        "get_inference_messages()",
        "format_for_judge()",
        "77,00%",
        "90,62%",
        "94,00%",
        "0,3878",
        "paradoja de prevalencia",
        "HTTP 530",
        "#23",
    ]
    for tok in required_c4:
        assert tok in cap4_docx, f"Falta en Cap. 4 DOCX: {tok}"
        assert tok in cap4_md, f"Falta en Cap. 4 MD: {tok}"

    # 3. Cero negritas inline en prosa corrida de Cap. 3 y Cap. 4
    in_c34 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading"):
            continue
        if re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        for r in p.runs:
            assert not r.bold, f"Negrita inline en prosa Cap. 3-4: {t[:60]!r} -> {r.text!r}"

    # 4. Conteos estructurales, referencias y PAGEREF (10 figuras, 14 tablas, 117 refs)
    final_refs = [p.text.strip() for p in cap4_base.ref_paras(d)]
    assert final_refs == orig_refs and len(final_refs) == 117, f"Refs={len(final_refs)}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    assert drawings == 10, f"Drawings={drawings} (esperado 10)"
    assert tables == 14, f"Tablas={tables} (esperado 14)"

    all_bms = {b.get(qn("w:name")) for b in d.element.body.findall(f".//{{{W_NS}}}bookmarkStart")}
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    for n in range(1, 11):
        bm = f"_RefFig{n}"
        assert bm in all_bms and f"PAGEREF {bm}" in all_instr, f"Falta marcador/PAGEREF {bm}"
    assert "_RefFig11" not in all_bms and "PAGEREF _RefFig11" not in all_instr, "Quedó _RefFig11"
    for m in range(1, 15):
        bm = f"_RefTab{m}"
        assert bm in all_bms and f"PAGEREF {bm}" in all_instr, f"Falta marcador/PAGEREF {bm}"

    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    assert fig_refs == 10 and tab_refs == 14, f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs})"

    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert dollars == 0, f"Se hallaron {dollars} párrafos con '$' en DOCX"

    print(
        f"[VERIFICACION OK] Refs={len(final_refs)}, Drawings={drawings}, Tablas={tables}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34=0."
    )


def main() -> None:
    preflight()
    ws_docx, orig_refs = apply_docx()
    ws_md = apply_md()
    verify(ws_docx, ws_md, orig_refs)


if __name__ == "__main__":
    main()
