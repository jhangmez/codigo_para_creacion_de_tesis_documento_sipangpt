"""Actualización del Capítulo 3 (Diseño Metodológico), Figura 1 y Referencias hacia tanda_10.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Retira toda mención a TypeSafe AI Jev, System One, Li et al. (2026) y Vercel AI Gateway en
   3.1, Tabla 2 (Fase 4), 3.3, Figura 1, Tabla 3 (En validación QA), 3.5.2.c, 3.6.1, 3.6.2 y 3.6.4.
2. Actualiza la Rama B en Tabla 2, 3.3, Figura 1 y 3.6.4 con la arquitectura final de tanda_10:
   índice híbrido exacto residente en RAM (Float32Array KNN + BM25 + RRF) hidratado desde db-prod
   (PostgreSQL 16 con pgvector habilitado para HNSW), poda ToC, expansión de vecinos chunkIndex ± 1,
   filtro penalizador de resoluciones, diversidad documental (topK = 8) y generación con
   gemini-4-hydrogen (thinking_level='low').
3. Documenta en Tabla 2, 3.3, Tabla 3, 3.6.2 y 3.6.4 el juez independiente ciego cross-provider
   gpt-6.2-astra vía Azure OpenAI Responses API en una sola pasada con salida estructurada
   Pydantic v2 y normalización del protocolo multiturno (role="system" preservado, historial previo
   messages y evaluación contra gpt_turns[-1]), además de concordancia inter-evaluador
   (porcentaje de acuerdo y kappa de Cohen).
4. Reincrusta figures/figura_1_flujo_sistema.png (300 DPI) preservando _RefFig1 y ancho 15,0 cm.
5. Inserta en orden alfabético estricto 2 referencias APA 7 oficiales (Microsoft, 2026; OpenAI, 2026)
   en 8. REFERENCIAS (115 -> 117) sin alterar las 115 previas.
"""

from __future__ import annotations

import copy
import re
import sys
import unicodedata
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

BASE_DIR = Path(__file__).resolve().parent.parent
FIG1_PATH = BASE_DIR / "figures" / "figura_1_flujo_sistema.png"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- Reemplazos en texto corrido (etiqueta, old_md, new_md, old_docx, new_docx_markup, allow_formatted) ---
SPAN_CHANGES: list[tuple[str, str, str, str, str, bool]] = [
    (
        "3.1 Cita Gu et al.",
        "rúbrica categórica ordinal `C` (`1,0`), `P` (`0,5`) e `I` (`0,0`) (Fawcett, 2006; Zheng et al., 2023)",
        "rúbrica categórica ordinal `C` (`1,0`), `P` (`0,5`) e `I` (`0,0`) (Fawcett, 2006; Gu et al., 2026; Zheng et al., 2023)",
        "rúbrica categórica ordinal C (1,0), P (0,5) e I (0,0) (Fawcett, 2006; Zheng et al., 2023)",
        "rúbrica categórica ordinal C (1,0), P (0,5) e I (0,0) (Fawcett, 2006; Gu et al., 2026; Zheng et al., 2023)",
        False,
    ),
    (
        "3.1 Retiro TypeSafe AI Jev -> Kappa",
        "las probabilidades calibradas auxiliares por decisiones tipadas de *TypeSafe AI Jev* (Li et al., 2026; TypeSafe AI, 2026)",
        "la concordancia inter-evaluador mediante porcentaje de acuerdo y coeficiente kappa de Cohen (κ) (Gu et al., 2026)",
        "las probabilidades calibradas auxiliares por decisiones tipadas de TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026)",
        "la concordancia inter-evaluador mediante porcentaje de acuerdo y coeficiente kappa de Cohen (κ) (Gu et al., 2026)",
        True,
    ),
    (
        "3.1 Juez cross-provider CoT",
        "emitido por el árbitro *Reference-Guided LLM-as-a-Judge* (Asgari et al., 2025; Wei et al., 2022; Zheng et al., 2023).",
        "emitido por el árbitro ciego *cross-provider Reference-Guided LLM-as-a-Judge* (Asgari et al., 2025; Gu et al., 2026; Wei et al., 2022; Zheng et al., 2023).",
        "emitido por el árbitro Reference-Guided LLM-as-a-Judge (Asgari et al., 2025; Wei et al., 2022; Zheng et al., 2023).",
        "emitido por el árbitro ciego *cross-provider Reference-Guided LLM-as-a-Judge* (Asgari et al., 2025; Gu et al., 2026; Wei et al., 2022; Zheng et al., 2023).",
        True,
    ),
    (
        "3.3 Rama B tanda_10",
        (
            "En contraste, la Rama B (Arquitectura Sipán-STAIR RAG en Producción VPS) extrae la estructura jerárquica "
            "canónica de contenidos (`Document.tocTree`) y persiste los artículos segmentados con *breadcrumbs* e "
            "incrustaciones vectoriales densas en campos JSONB dentro del contenedor productivo `db-prod` de PostgreSQL 16 "
            "alojado en el servidor privado virtual OVHcloud, manteniendo habilitada la extensión `pgvector` para "
            "escalabilidad futura con índices aproximados HNSW (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; "
            "PostgreSQL Global Development Group, 2024), dado que sobre el acervo acotado de 13 manuales (267 secciones) "
            "la poda del árbol de contenidos en memoria (*routeQueryToToCBranches*) reduce el espacio candidato a un "
            "máximo de 60 fragmentos y permite ejecutar similitud de coseno exacta con cero pérdida de aproximación ANN "
            "(mediana de 0,21 s) antes del reordenamiento estructural (*reranking*) previo a la síntesis fundamentada con "
            "Google Gemini API (Gao et al., 2023; Google, 2026; Kumar et al., 2026; Zhao et al., 2024), transmitiendo"
        ),
        (
            "En contraste, la Rama B (Arquitectura Sipán-STAIR RAG en Producción VPS) extrae la estructura jerárquica "
            "canónica de contenidos (`Document.tocTree`) y persiste los artículos segmentados con *breadcrumbs* e "
            "incrustaciones vectoriales densas dentro del contenedor productivo `db-prod` de PostgreSQL 16 alojado en "
            "el servidor privado virtual OVHcloud, manteniendo habilitada la extensión `pgvector` para escalabilidad "
            "futura con índices aproximados HNSW (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL "
            "Global Development Group, 2024). Al arranque del servicio en el VPS, los vectores persistidos se hidratan "
            "en un índice híbrido exacto residente en memoria RAM que combina búsqueda exacta de vecinos más cercanos "
            "sobre arreglos tipados (`Float32Array` KNN) con recuperación léxica probabilística *BM25* (Robertson & "
            "Zaragoza, 2009) integradas mediante Fusión Recíproca de Rangos (*Reciprocal Rank Fusion*, RRF; Cormack "
            "et al., 2009). Sobre cada consulta, el motor ejecuta poda del árbol de contenidos en memoria "
            "(*routeQueryToToCBranches*), recuperación híbrida exacta, expansión contextual de fragmentos vecinos "
            "(`chunkIndex ± 1`), filtro penalizador de resoluciones aprobatorias de directorio y control de diversidad "
            "documental por fuente hasta consolidar los ocho mejores fragmentos (`topK = 8`) previos a la síntesis "
            "fundamentada con `gemini-4-hydrogen` (`thinking_level='low'`; Brown et al., 2025; Gao et al., 2023; "
            "Google, 2026; Kumar et al., 2026; Zhao et al., 2024), transmitiendo"
        ),
        (
            "En contraste, la Rama B (Arquitectura Sipán-STAIR RAG en Producción VPS) extrae la estructura jerárquica "
            "canónica de contenidos (Document.tocTree) e indexa los artículos segmentados con breadcrumbs e "
            "incrustaciones vectoriales densas en campos JSONB dentro del contenedor productivo db-prod de PostgreSQL 16 "
            "alojado en el servidor privado virtual OVHcloud, manteniendo habilitada la extensión pgvector para "
            "escalabilidad futura con índices aproximados HNSW (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; "
            "PostgreSQL Global Development Group, 2024), dado que sobre el acervo acotado de 13 manuales (267 secciones) "
            "la poda del árbol de contenidos en memoria (routeQueryToToCBranches) reduce el espacio candidato a un "
            "máximo de 60 fragmentos y permite ejecutar similitud de coseno exacta con cero pérdida de aproximación ANN "
            "(mediana de 0,21 s) antes del reordenamiento estructural (reranking) previo a la síntesis fundamentada con "
            "Google Gemini API (Gao et al., 2023; Google, 2026; Kumar et al., 2026; Zhao et al., 2024), transmitiendo"
        ),
        (
            "En contraste, la Rama B (Arquitectura Sipán-STAIR RAG en Producción VPS) extrae la estructura jerárquica "
            "canónica de contenidos (Document.tocTree) y persiste los artículos segmentados con *breadcrumbs* e "
            "incrustaciones vectoriales densas dentro del contenedor productivo db-prod de PostgreSQL 16 alojado en "
            "el servidor privado virtual OVHcloud, manteniendo habilitada la extensión pgvector para escalabilidad "
            "futura con índices aproximados HNSW (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL "
            "Global Development Group, 2024). Al arranque del servicio en el VPS, los vectores persistidos se hidratan "
            "en un índice híbrido exacto residente en memoria RAM que combina búsqueda exacta de vecinos más cercanos "
            "sobre arreglos tipados (Float32Array KNN) con recuperación léxica probabilística *BM25* (Robertson & "
            "Zaragoza, 2009) integradas mediante Fusión Recíproca de Rangos (*Reciprocal Rank Fusion*, RRF; Cormack "
            "et al., 2009). Sobre cada consulta, el motor ejecuta poda del árbol de contenidos en memoria "
            "(*routeQueryToToCBranches*), recuperación híbrida exacta, expansión contextual de fragmentos vecinos "
            "(chunkIndex ± 1), filtro penalizador de resoluciones aprobatorias de directorio y control de diversidad "
            "documental por fuente hasta consolidar los ocho mejores fragmentos (topK = 8) previos a la síntesis "
            "fundamentada con gemini-4-hydrogen (thinking_level='low'; Brown et al., 2025; Gao et al., 2023; "
            "Google, 2026; Kumar et al., 2026; Zhao et al., 2024), transmitiendo"
        ),
        True,
    ),
    (
        "3.3 Evaluación comparativa dual",
        (
            "Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al banco ciego de "
            "50 casos *Ground Truth*, audita la exactitud fáctica (`C`, `P`, `I`) y las alucinaciones mediante "
            "*Reference-Guided LLM-as-a-Judge* (Studer et al., 2021; Zheng et al., 2023), registra los tiempos "
            "cronometrados de inferencia en segundos y aplica verificación complementaria por decisiones tipadas con "
            "*TypeSafe AI Jev* (Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al banco ciego de "
            "50 casos *Ground Truth* aplicando normalización del protocolo multiturno (`role=\"system\"` preservado, "
            "inyección del historial previo `messages` y evaluación estricta contra `gpt_turns[-1]`), registra los "
            "tiempos cronometrados de inferencia en segundos y audita la exactitud fáctica (`C`, `P`, `I`) y las "
            "alucinaciones en una sola pasada mediante el juez independiente ciego *cross-provider* `gpt-6.2-astra` "
            "consumido vía Azure OpenAI Responses API con salida estructurada Pydantic v2 (Gu et al., 2026; "
            "Microsoft, 2026; OpenAI, 2026; Pydantic Services Inc., 2025; Studer et al., 2021; Zheng et al., 2023)."
        ),
        (
            "Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al banco ciego de "
            "50 casos Ground Truth, audita la exactitud fáctica (C, P, I) y las alucinaciones mediante "
            "Reference-Guided LLM-as-a-Judge (Studer et al., 2021; Zheng et al., 2023), registra los tiempos "
            "cronometrados de inferencia en segundos y aplica verificación complementaria por decisiones tipadas con "
            "TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al banco ciego de "
            "50 casos *Ground Truth* aplicando normalización del protocolo multiturno (role=\"system\" preservado, "
            "inyección del historial previo messages y evaluación estricta contra gpt_turns[-1]), registra los "
            "tiempos cronometrados de inferencia en segundos y audita la exactitud fáctica (C, P, I) y las "
            "alucinaciones en una sola pasada mediante el juez independiente ciego *cross-provider* gpt-6.2-astra "
            "consumido vía Azure OpenAI Responses API con salida estructurada Pydantic v2 (Gu et al., 2026; "
            "Microsoft, 2026; OpenAI, 2026; Pydantic Services Inc., 2025; Studer et al., 2021; Zheng et al., 2023)."
        ),
        True,
    ),
    (
        "Figura 1 Nota",
        "Cloudflare, Inc. (2026), Kumar et al. (2026), Li et al. (2026), Studer et al. (2021), Unsloth AI (2024) y Zheng et al. (2023).",
        (
            "Cloudflare, Inc. (2026), Cormack et al. (2009), Gu et al. (2026), Kumar et al. (2026), "
            "Microsoft (2026), Robertson y Zaragoza (2009), Studer et al. (2021), Unsloth AI (2024) y Zheng et al. (2023)."
        ),
        "Cloudflare, Inc. (2026), Kumar et al. (2026), Li et al. (2026), Studer et al. (2021), Unsloth AI (2024) y Zheng et al. (2023).",
        (
            "Cloudflare, Inc. (2026), Cormack et al. (2009), Gu et al. (2026), Kumar et al. (2026), "
            "Microsoft (2026), Robertson y Zaragoza (2009), Studer et al. (2021), Unsloth AI (2024) y Zheng et al. (2023)."
        ),
        False,
    ),
    (
        "3.5.2.c Protocolo ciego cross-provider",
        "tanto bajo *Reference-Guided LLM-as-a-Judge* como mediante validación auxiliar tipada (Li et al., 2026; Zheng et al., 2023).",
        "bajo el protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* con preservación del historial multiturno (Gu et al., 2026; Zheng et al., 2023).",
        "tanto bajo Reference-Guided LLM-as-a-Judge como mediante validación auxiliar tipada (Li et al., 2026; Zheng et al., 2023).",
        "bajo el protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* con preservación del historial multiturno (Gu et al., 2026; Zheng et al., 2023).",
        True,
    ),
    (
        "3.6.1 Concordancia inter-evaluador",
        "concordancia por decisiones tipadas y latencia por consulta entre la Rama A y la Rama B (Asgari et al., 2025; Li et al., 2026; Studer et al., 2021; Zheng et al., 2023).",
        "concordancia inter-evaluador y latencia por consulta entre la Rama A y la Rama B (Asgari et al., 2025; Gu et al., 2026; Studer et al., 2021; Zheng et al., 2023).",
        "concordancia por decisiones tipadas y latencia por consulta entre la Rama A y la Rama B (Asgari et al., 2025; Li et al., 2026; Studer et al., 2021; Zheng et al., 2023).",
        "concordancia inter-evaluador y latencia por consulta entre la Rama A y la Rama B (Asgari et al., 2025; Gu et al., 2026; Studer et al., 2021; Zheng et al., 2023).",
        False,
    ),
    (
        "3.6.2 Instrumentos juez cross-provider",
        (
            "que implementa la rúbrica *Reference-Guided LLM-as-a-Judge* de tres niveles (`C = 1,0`, `P = 0,5`, "
            "`I = 0,0`; Fawcett, 2006; Zheng et al., 2023), el registro cronometrado de latencias (`s` y `ms`) y "
            "el evaluador auxiliar *TypeSafe AI Jev* (*System One*) para contrastación mediante decisiones tipadas "
            "calibradas (*Choice*, *Noul* y *Score*; Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "que implementa la normalización del protocolo multiturno (preservando `role=\"system\"`, inyectando el "
            "historial previo `messages` y evaluando la salida frente a `gpt_turns[-1]`), el registro cronometrado de "
            "latencias (`s` y `ms`) y el arbitraje ciego *cross-provider Reference-Guided LLM-as-a-Judge* de tres "
            "niveles (`C = 1,0`, `P = 0,5`, `I = 0,0`) ejecutado en una sola pasada por el juez independiente "
            "`gpt-6.2-astra` vía Azure OpenAI Responses API con salida estructurada Pydantic v2 para mitigar sesgos "
            "de auto-mejora y compasión (Fawcett, 2006; Gu et al., 2026; Microsoft, 2026; OpenAI, 2026; "
            "Pydantic Services Inc., 2025; Zheng et al., 2023)."
        ),
        (
            "que implementa la rúbrica Reference-Guided LLM-as-a-Judge de tres niveles (C = 1,0, P = 0,5, I = 0,0; "
            "Fawcett, 2006; Zheng et al., 2023), el registro cronometrado de latencias (s y ms) y el evaluador "
            "auxiliar TypeSafe AI Jev (System One) para contrastación mediante decisiones tipadas calibradas "
            "(Choice, Noul y Score; Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "que implementa la normalización del protocolo multiturno (preservando role=\"system\", inyectando el "
            "historial previo messages y evaluando la salida frente a gpt_turns[-1]), el registro cronometrado de "
            "latencias (s y ms) y el arbitraje ciego *cross-provider Reference-Guided LLM-as-a-Judge* de tres "
            "niveles (C = 1,0, P = 0,5, I = 0,0) ejecutado en una sola pasada por el juez independiente "
            "gpt-6.2-astra vía Azure OpenAI Responses API con salida estructurada Pydantic v2 para mitigar sesgos "
            "de auto-mejora y compasión (Fawcett, 2006; Gu et al., 2026; Microsoft, 2026; OpenAI, 2026; "
            "Pydantic Services Inc., 2025; Zheng et al., 2023)."
        ),
        True,
    ),
    (
        "3.6.4 Materiales persistencia e índice híbrido",
        (
            ", resolviendo sobre el acervo acotado la búsqueda exacta por similitud de coseno en vectores JSONB tras "
            "la poda jerárquica ToC (≤ 60 candidatos, 0% de pérdida ANN y mediana de 0,21 s) gobernados mediante "
            "esquemas tipados y migraciones reproducibles en Prisma ORM (Prisma Data, 2024)"
        ),
        (
            ", hidratando al arranque un índice híbrido exacto residente en memoria RAM (`Float32Array` KNN + BM25 + "
            "RRF; Cormack et al., 2009; Robertson & Zaragoza, 2009) complementado con poda jerárquica ToC, expansión "
            "de vecinos (`chunkIndex ± 1`), filtro penalizador de resoluciones de directorio y diversidad documental "
            "(`topK = 8`) gobernados mediante esquemas tipados y migraciones reproducibles en Prisma ORM (Brown et al., "
            "2025; Gao et al., 2023; Prisma Data, 2024)"
        ),
        (
            ", resolviendo sobre el acervo acotado la búsqueda exacta por similitud de coseno en vectores JSONB tras "
            "la poda jerárquica ToC (≤ 60 candidatos, 0% de pérdida ANN y mediana de 0,21 s) gobernados mediante "
            "esquemas tipados y migraciones reproducibles en Prisma ORM (Prisma Data, 2024)"
        ),
        (
            ", hidratando al arranque un índice híbrido exacto residente en memoria RAM (Float32Array KNN + BM25 + "
            "RRF; Cormack et al., 2009; Robertson & Zaragoza, 2009) complementado con poda jerárquica ToC, expansión "
            "de vecinos (chunkIndex ± 1), filtro penalizador de resoluciones de directorio y diversidad documental "
            "(topK = 8) gobernados mediante esquemas tipados y migraciones reproducibles en Prisma ORM (Brown et al., "
            "2025; Gao et al., 2023; Prisma Data, 2024)"
        ),
        False,
    ),
]

# Reemplazo completo del párrafo 3 de 3.6.4 Materiales (P292)
OLD_364_P3_MD = (
    "Finalmente, la capa de entrenamiento, inferencia y evaluación de inteligencia artificial empleó Unsloth para "
    "ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada (Dettmers et al., 2023; Hu et al., 2021; "
    "Unsloth AI, 2024), `llama.cpp` y Ollama para servir localmente modelos en formato `GGUF` (Gemma Team, 2024; "
    "Gerganov, 2024; Ollama, 2024), la Google Gemini API (`google-genai`) para la transcripción documental "
    "multimodal, síntesis `ShareGPT`, generación de embeddings vectoriales, respuesta RAG fundamentada y arbitraje "
    "evaluativo *LLM-as-a-Judge* (Google, 2026; Zheng et al., 2023), la biblioteca Pydantic v2 para validación "
    "estricta de esquemas JSON en Python (Pydantic Services Inc., 2025), así como el evaluador TypeSafe AI Jev "
    "(*System One*) consumido a través de Vercel AI Gateway para auditoría experimental auxiliar por decisiones "
    "tipadas (Li et al., 2026; TypeSafe AI, 2026; Vercel, 2026)."
)

NEW_364_P3_MD = (
    "Finalmente, la capa de entrenamiento, inferencia y evaluación de inteligencia artificial empleó Unsloth y "
    "Apple MLX para ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada (Dettmers et al., 2023; "
    "Hannun et al., 2023; Hu et al., 2021; Unsloth AI, 2024), `llama.cpp` y Ollama para servir localmente "
    "modelos en formato `GGUF` (Gemma Team, 2024; Gerganov, 2024; Ollama, 2024), la Google Gemini API "
    "(`google-genai`) para la transcripción documental multimodal, síntesis `ShareGPT`, generación de embeddings "
    "vectoriales y respuesta RAG fundamentada mediante `gemini-4-hydrogen` (`thinking_level='low'`; Google, 2026), "
    "la interfaz Azure OpenAI / OpenAI Responses API para ejecutar el arbitraje independiente ciego "
    "*cross-provider* con `gpt-6.2-astra` en una sola pasada (Gu et al., 2026; Microsoft, 2026; OpenAI, 2026; "
    "Zheng et al., 2023) y la biblioteca Pydantic v2 para la validación estricta de esquemas JSON de salida "
    "estructurada y la normalización del protocolo multiturno en Python (Pydantic Services Inc., 2025)."
)

NEW_364_P3_DOCX_MARKUP = NEW_364_P3_MD.replace("`", "")

# --- Reemplazos en Tabla 2 (doc.tables[1]) y Tabla 3 (doc.tables[2]) ---
TABLE_REPLACEMENTS: list[tuple[int, str, str, str]] = [
    (
        1,
        "Tabla 2 R3C1 (Rama B)",
        (
            "Rama B: poda ToC en memoria, similitud de coseno exacta sobre vectores JSONB en db-prod (con pgvector "
            "habilitado para escalabilidad HNSW) y generación RAG con Gemini API."
        ),
        (
            "Rama B: índice híbrido exacto residente en RAM (Float32Array KNN + BM25 + RRF) hidratado desde db-prod "
            "(PostgreSQL 16 con pgvector habilitado para HNSW), poda ToC, expansión de vecinos chunkIndex ± 1, "
            "filtro de resoluciones, diversidad documental (topK = 8) y generación RAG con gemini-4-hydrogen "
            "(thinking_level='low')."
        ),
    ),
    (
        1,
        "Tabla 2 R3C2 (Quality Gate)",
        "verificación de citación normativa obligatoria y reranking en Rama B (Kumar et al., 2026).",
        (
            "verificación de citación normativa obligatoria, fusión RRF y diversidad documental en Rama B "
            "(Cormack et al., 2009; Kumar et al., 2026; Robertson & Zaragoza, 2009)."
        ),
    ),
    (
        1,
        "Tabla 2 R4C1 (Fase 4)",
        (
            "Ejecución ciega comparada sobre 50 casos Ground Truth mediante Reference-Guided LLM-as-a-Judge "
            "(C / P / I), apoyo tipado TypeSafe AI Jev, medición de latencia y prueba humana con escala SUS y encuesta."
        ),
        (
            "Ejecución ciega comparada sobre 50 casos Ground Truth con normalización del protocolo multiturno "
            "(role=\"system\" preservado, historial previo messages y evaluación contra gpt_turns[-1]) mediante juez "
            "independiente cross-provider gpt-6.2-astra vía Azure OpenAI Responses API en una sola pasada con salida "
            "estructurada Pydantic v2 (C / P / I), medición de latencia y prueba humana con escala SUS y encuesta."
        ),
    ),
    (
        1,
        "Tabla 2 R4C2 (Quality Gate Fase 4)",
        (
            "Reproducibilidad con temperatura 0,0 y rúbricas guiadas por referencia para suprimir sesgos posicionales "
            "(Zheng et al., 2023); umbral psicométrico SUS ≥ 68 puntos (Brooke, 1996; Li et al., 2026)."
        ),
        (
            "Evaluación ciega cross-provider para mitigar self-enhancement y compassion-fade bias (Gu et al., 2026; "
            "Zheng et al., 2023), validación estricta JSON con Pydantic v2 y concordancia inter-evaluador (porcentaje "
            "de acuerdo y kappa de Cohen); umbral psicométrico SUS ≥ 68 puntos (Brooke, 1996)."
        ),
    ),
    (
        1,
        "Tabla 2 R6C1 (Fase 6)",
        "en el índice pgvector sin reentrenamiento paramétrico",
        "en PostgreSQL con pgvector e invalidación del índice en RAM sin reentrenamiento paramétrico",
    ),
    (
        2,
        "Tabla 3 R4C1 (Kanban QA)",
        "Ejecutar auditoría de exactitud LLM-as-a-Judge, control tipado Jev, verificación de latencias, pruebas funcionales SSE/RBAC y aplicación SUS.",
        "Ejecutar auditoría ciega cross-provider LLM-as-a-Judge (gpt-6.2-astra), verificación de latencias, pruebas funcionales SSE/RBAC y aplicación SUS.",
    ),
]

# --- 2 nuevas referencias APA 7 (115 -> 117) ---
NEW_REFS: list[tuple[list[tuple[str, bool]], str]] = [
    (
        [
            ("Microsoft. (2026). ", False),
            ("Use the Azure OpenAI Responses API", True),
            (". Microsoft Learn. https://learn.microsoft.com/en-us/azure/foundry/openai/how-to/responses", False),
        ],
        "Microsoft. (2026). *Use the Azure OpenAI Responses API*. Microsoft Learn. https://learn.microsoft.com/en-us/azure/foundry/openai/how-to/responses",
    ),
    (
        [
            ("OpenAI. (2026). ", False),
            ("Responses API reference", True),
            (". OpenAI Platform. https://platform.openai.com/docs/api-reference/responses", False),
        ],
        "OpenAI. (2026). *Responses API reference*. OpenAI Platform. https://platform.openai.com/docs/api-reference/responses",
    ),
]


# --- Utilidades XML / python-docx ---

def _sort_key(text: str) -> str:
    """Normaliza Unicode sin diacríticos en minúsculas para ordenamiento alfabético APA 7."""
    norm = unicodedata.normalize("NFD", text.strip())
    stripped = "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")
    return stripped.lower()


def _parse_markup_segments(markup: str) -> list[tuple[str, bool]]:
    """Convierte *cursiva* y `código` en tuplas (texto_limpio, es_cursiva)."""
    out: list[tuple[str, bool]] = []
    tokens = re.split(r"(\*[^*]+\*|`[^`]+`)", markup)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("*") and tok.endswith("*"):
            out.append((tok[1:-1], True))
        elif tok.startswith("`") and tok.endswith("`"):
            out.append((tok[1:-1], False))
        else:
            out.append((tok, False))
    return out


def _make_run_element(text: str, template_rpr, italic: bool) -> OxmlElement:
    """Crea un elemento XML <w:r> preservando w:rPr plantilla y ajustando cursiva."""
    r = OxmlElement("w:r")
    if template_rpr is not None:
        rpr = copy.deepcopy(template_rpr)
        for existing_i in list(rpr.findall(qn("w:i"))):
            rpr.remove(existing_i)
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


def _write_runs_with_italics(p, markup: str, doc: docx.Document) -> None:
    """Reemplaza el contenido completo de un párrafo preservando formato Normal académico."""
    p_pr = p._p.find(qn("w:pPr"))
    for child in list(p._p):
        if child is not p_pr:
            p._p.remove(child)
    p.style = doc.styles["Normal"]
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = 1.5
    pf.space_after = Pt(6)
    for seg_text, is_it in _parse_markup_segments(markup):
        r = p.add_run(seg_text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_it:
            r.italic = True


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
    segments = _parse_markup_segments(new_markup)

    if not allow_formatted and all(not is_it for _, is_it in segments):
        plain_new = "".join(seg for seg, _ in segments)
        runs[start_run].text = prefix + plain_new + suffix
        for k in range(start_run + 1, end_run + 1):
            runs[k].text = ""
        return True

    plain_template_run = next(
        (runs[k] for k in range(start_run, end_run + 1) if not runs[k].italic and not runs[k].bold),
        runs[start_run],
    )
    template_rpr = plain_template_run._r.find(qn("w:rPr"))
    anchor = runs[start_run]._r

    combined: list[tuple[str, bool]] = []
    if prefix:
        combined.append((prefix, start_it))
    combined.extend(segments)
    if suffix:
        combined.append((suffix, end_it))

    first_text, first_it = combined[0]
    runs[start_run].text = first_text
    runs[start_run].italic = first_it
    for k in range(start_run + 1, end_run + 1):
        p._p.remove(runs[k]._r)

    cursor = anchor
    for seg_text, is_it in combined[1:]:
        new_r = _make_run_element(seg_text, template_rpr, is_it)
        cursor.addnext(new_r)
        cursor = new_r
    return True


def _reembed_figura1(doc: docx.Document) -> None:
    """Reemplaza la imagen de Figura 1 conservando título, nota, marcador _RefFig1 y ancho 15,0 cm."""
    assert FIG1_PATH.exists(), f"Falta imagen PNG: {FIG1_PATH}"
    idx = next(
        (i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Figura 1"),
        None,
    )
    assert idx is not None, "No se encontró etiqueta 'Figura 1' en .docx"

    p_img = doc.paragraphs[idx + 2]
    assert p_img._p.findall(f".//{{{W_NS}}}drawing"), "El párrafo Figura 1 (+2) no contiene w:drawing"
    p_pr = p_img._p.find(qn("w:pPr"))
    for child in list(p_img._p):
        if child is not p_pr:
            p_img._p.remove(child)

    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(FIG1_PATH), width=Cm(15.0))
    print("[IMG DOCX] Figura 1 <- figura_1_flujo_sistema.png (15,0 cm)")


def _ref_paragraphs_docx(doc: docx.Document) -> list:
    """Devuelve los párrafos no vacíos dentro de 8. REFERENCIAS."""
    out, inside = [], False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            inside = True
            continue
        if inside:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                out.append(p)
    return out


def _insert_new_refs_docx(doc: docx.Document) -> list[str]:
    """Inserta alfabéticamente las 2 nuevas referencias APA 7 sin alterar las 115 existentes."""
    existing = _ref_paragraphs_docx(doc)
    assert len(existing) == 115, f"Se esperaban 115 referencias iniciales, hay {len(existing)}"
    orig_texts = [p.text.strip() for p in existing]

    for segments, _ in NEW_REFS:
        current = _ref_paragraphs_docx(doc)
        new_full = "".join(txt for txt, _ in segments).strip()
        new_key = _sort_key(new_full)

        anchor_para = next((p for p in current if _sort_key(p.text) > new_key), None)
        assert anchor_para is not None, f"No se encontró posición alfabética antes de: {new_full[:40]}"

        new_p = OxmlElement("w:p")
        anchor_para._p.addprevious(new_p)
        p_obj = docx.text.paragraph.Paragraph(new_p, anchor_para._parent)
        p_obj.style = doc.styles["Normal"]
        pf = p_obj.paragraph_format
        pf.left_indent = Cm(1.27)
        pf.first_line_indent = Cm(-1.27)
        pf.line_spacing = 1.5
        pf.space_after = Pt(6)
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for txt, is_it in segments:
            r = p_obj.add_run(txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
            if is_it:
                r.italic = True
        print(f"[REF DOCX] + {new_full[:72]}...")

    final = _ref_paragraphs_docx(doc)
    assert len(final) == 117, f"Se esperaban 117 referencias tras inserción, hay {len(final)}"
    final_set = {p.text.strip() for p in final}
    assert set(orig_texts).issubset(final_set), "Se modificó alguna de las 115 referencias originales en .docx"
    return orig_texts


def _insert_new_refs_md(text: str, orig_refs_docx: list[str]) -> str:
    """Inserta alfabéticamente las 2 nuevas referencias en TESIS.md preservando las 115 previas."""
    m = re.search(
        r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)",
        text,
        flags=re.DOTALL,
    )
    assert m is not None, "No se encontró bloque # 8. REFERENCIAS en TESIS.md"
    entries = [e.strip() for e in m.group(2).strip().split("\n\n") if e.strip()]
    assert len(entries) == 115, f"Se esperaban 115 refs MD, hay {len(entries)}"
    orig_md_entries = list(entries)

    for _, md_ref in NEW_REFS:
        plain_new = md_ref.replace("*", "")
        new_key = _sort_key(plain_new)
        idx = next((i for i, e in enumerate(entries) if _sort_key(e.replace("*", "")) > new_key), len(entries))
        entries.insert(idx, md_ref)
        print(f"[REF MD]   + {plain_new[:72]}...")

    assert len(entries) == 117
    assert set(orig_md_entries).issubset(set(entries)), "Se alteró una referencia previa en TESIS.md"
    plain_md = [e.replace("*", "") for e in entries]
    for orig in orig_refs_docx:
        assert orig in plain_md, f"Referencia DOCX faltante en MD: {orig[:60]}"

    new_block = "\n\n".join(entries)
    return text[: m.start(2)] + new_block + text[m.end(2) :]


def apply_docx() -> tuple[Path, list[str]]:
    """Aplica todas las modificaciones de Cap. 3, Figura 1 y Referencias en .docx con respaldo."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    # 1. Reemplazos por tramo en párrafos del Cap. 3
    for label, _, _, old_docx, new_docx_markup, allow_fmt in SPAN_CHANGES:
        hits = sum(
            1
            for p in doc.paragraphs
            if _replace_span_in_para(p, old_docx, new_docx_markup, allow_formatted=allow_fmt)
        )
        assert hits == 1, f"{label}: se esperaba 1 coincidencia en .docx, halladas={hits}"
        print(f"[OK DOCX] {label}")

    # 2. Párrafo 3 de 3.6.4 Materiales
    hits_p292 = [
        p
        for p in doc.paragraphs
        if p.text.startswith("Finalmente, la capa de entrenamiento, inferencia y evaluación de inteligencia artificial empleó Unsloth")
    ]
    assert len(hits_p292) == 1, f"3.6.4 P3: esperados 1, hallados={len(hits_p292)}"
    _write_runs_with_italics(hits_p292[0], NEW_364_P3_DOCX_MARKUP, doc)
    print("[OK DOCX] 3.6.4 Materiales (párrafo IA / Responses API / Pydantic v2)")

    # 3. Tablas 2 (índice 1) y 3 (índice 2)
    for tbl_idx, label, old_s, new_s in TABLE_REPLACEMENTS:
        hits = 0
        for row in doc.tables[tbl_idx].rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if _replace_span_in_para(p, old_s, new_s):
                        hits += 1
        assert hits == 1, f"{label}: esperados 1 en doc.tables[{tbl_idx}], hallados={hits}"
        print(f"[OK DOCX] {label}")

    # 4. Reincrustar Figura 1 regenerada
    _reembed_figura1(doc)

    # 5. Insertar 2 referencias APA 7 (115 -> 117)
    orig_refs = _insert_new_refs_docx(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def apply_md(orig_refs_docx: list[str]) -> Path:
    """Sincroniza TESIS.md con paridad exacta respecto al documento Word."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_md, new_md, _, _, _ in SPAN_CHANGES:
        count = text.count(old_md)
        assert count == 1, f"{label} en TESIS.md: esperadas 1, halladas={count}"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    assert text.count(OLD_364_P3_MD) == 1, "3.6.4 P3 en TESIS.md"
    text = text.replace(OLD_364_P3_MD, NEW_364_P3_MD, 1)
    print("[OK MD]   3.6.4 Materiales (párrafo IA)")

    for _, label, old_s, new_s in TABLE_REPLACEMENTS:
        count = text.count(old_s)
        assert count == 1, f"{label} en TESIS.md: esperadas 1, halladas={count}"
        text = text.replace(old_s, new_s, 1)
        print(f"[OK MD]   {label}")

    text = _insert_new_refs_md(text, orig_refs_docx)
    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str]) -> None:
    """Verifica invariantes de Cap. 3, Figura 1, referencias (117), dibujos, tablas y campos PAGEREF."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    forbidden_cap3 = [
        "Jev",
        "TypeSafe AI",
        "System One",
        "Li et al.",
        "Vercel AI Gateway",
        "vectores JSONB",
        "≤ 60 candidatos",
    ]

    # Extraer bloque Cap. 3 en DOCX (párrafos + Tablas 2..5 = índices 1..4)
    cap3_docx_parts: list[str] = []
    in_c3 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c3 = True
            continue
        if in_c3 and t == "4. RESULTADOS":
            break
        if in_c3:
            cap3_docx_parts.append(p.text)
    for ti in range(1, 5):
        for row in d.tables[ti].rows:
            for cell in row.cells:
                cap3_docx_parts.append(cell.text)
    cap3_docx_blob = "\n".join(cap3_docx_parts)

    cap3_md_blob = md.split("# 3. DISEÑO METODOLÓGICO")[1].split("# 4. RESULTADOS")[0]

    for tok in forbidden_cap3:
        assert tok not in cap3_docx_blob, f"Término residual en Cap. 3 DOCX: {tok}"
        assert tok not in cap3_md_blob, f"Término residual en Cap. 3 MD: {tok}"

    required_cap3 = [
        "Float32Array",
        "BM25",
        "RRF",
        "chunkIndex ± 1",
        "topK = 8",
        "gemini-4-hydrogen",
        "thinking_level='low'",
        "gpt-6.2-astra",
        "Azure OpenAI",
        "Responses API",
        'role="system"',
        "gpt_turns[-1]",
        "Pydantic v2",
    ]
    for tok in required_cap3:
        assert tok in cap3_docx_blob, f"Falta en Cap. 3 DOCX: {tok}"
        assert tok in cap3_md_blob, f"Falta en Cap. 3 MD: {tok}"

    refs = _ref_paragraphs_docx(d)
    assert len(refs) == 117, f"Refs DOCX={len(refs)}"
    keys = [_sort_key(p.text) for p in refs]
    assert keys == sorted(keys), "Desorden alfabético en 8. REFERENCIAS"
    assert set(orig_refs).issubset({p.text.strip() for p in refs}), "Se modificaron referencias previas"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    assert drawings == 11, f"Drawings={drawings} (esperado 11)"
    assert tables == 14, f"Tablas={tables} (esperado 14)"

    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    assert fig_refs == 11 and tab_refs == 14, f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs})"

    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert dollars == 0, f"Se hallaron {dollars} párrafos con '$' en DOCX"

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (OrdenAlf=OK), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}."
    )


def main() -> None:
    ws_docx, orig_refs = apply_docx()
    ws_md = apply_md(orig_refs)
    verify(ws_docx, ws_md, orig_refs)


if __name__ == "__main__":
    main()
