"""Integra ablación ceteris paribus (3 vías) y prueba ciega final held-out (N = 25) en Bloques A, B y C.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
- Bloque A: RESUMEN y ABSTRACT (≤ 300 palabras cada uno, 1 página exacta) con resultados en el
  conjunto de validación iterativa (N = 50: 77,00% vs. 11,00% Zero-Shot vs. 2,00% LoRA) y en la
  prueba ciega final held-out (N = 25: 68,00% vs. 8,00% Zero-Shot vs. 2,00% LoRA).
- Bloque B: 2.3.2 y Tabla 1 (evaluación en dos etapas conforme a CRISP-ML(Q) bajo ablación de
  tres vías).
- Bloque C: 3.1 (end-to-end system comparison + ablación + held-out), Tabla 2 (Fases 2 y 4),
  3.3 y Figura 1 (300 DPI de 3 vías y 2 etapas), Tabla 4 (Validación Dev (50)), 3.5.2.c
  (esquema canónico de 3 particiones con 400 registros históricos únicos y Jaccard ≤ 0,238),
  3.6.1 y 3.6.2.
- Strict Boundary: Capítulos 4–7 y 8. REFERENCIAS (115 entradas) permanecen intactos.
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
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- BLOQUE A: RESUMEN Y ABSTRACT (<= 300 palabras cada uno, 1 página exacta) ---
NEW_RESUMEN = (
    "A partir del diagnóstico de operaciones de TI que reporta 1400 a 1500 solicitudes semestrales con "
    "demoras de hasta 72 horas en una universidad privada de Lambayeque (la institución bajo estudio), esta "
    "investigación tuvo como objetivo desarrollar un chatbot basado en Transformers para optimizar el soporte "
    "tecnológico institucional. Se aplicó un enfoque mixto cuasi-experimental con post-prueba sobre una "
    "muestra documental intencional de trece manuales y reglamentos oficiales vigentes en cinco módulos "
    "temáticos, sintetizando 400 diálogos ShareGPT (70% monoturno y 30% multiturno). Bajo un diseño de "
    "ablación de tres vías gobernado por CRISP-ML(Q), se contrastó Gemma-4-E2B-it ajustado con LoRA (GGUF), "
    "el control *Zero-Shot* sobre gemini-4-hydrogen y el motor híbrido jerárquico Sipán-STAIR RAG (índice "
    "exacto en RAM Float32Array KNN + BM25 + RRF y expansión de vecinos sobre PostgreSQL), arbitrados a ciegas "
    "por gpt-6.2-astra (*cross-provider Reference-Guided LLM-as-a-Judge*). En el conjunto de calibración y "
    "validación iterativa (N = 50), Sipán-STAIR alcanzó 77,00% de exactitud global (90,0% útiles, 8,0% "
    "alucinaciones y 12,46 s) frente a 11,00% del control *Zero-Shot* (+66,00 puntos porcentuales de aporte "
    "causal neto) y 2,00% en Gemma-4 LoRA (96,0% alucinaciones). En la prueba ciega final *held-out* (N = 25 "
    "consultas inéditas en corrida única), Sipán-STAIR congelado obtuvo 68,00% (84,0% útiles, 81,25% "
    "multiturno y 16,0% alucinaciones) frente a 8,00% *Zero-Shot* (+60,00 puntos porcentuales *ceteris "
    "paribus*, 90,9% de la brecha) y 2,00% LoRA (34× superior), validando su generalización fuera de "
    "muestra. La validación con [Z] usuarios reportó [X] puntos SUS y [Y]% de satisfacción. Se concluye que "
    "la recuperación jerárquica híbrida optimiza de manera verificable la precisión del soporte universitario."
)

NEW_ABSTRACT = (
    "Based on an IT operations diagnosis reporting 1,400 to 1,500 requests per academic semester with delays "
    "of up to 72 hours at a private university in Lambayeque (the university under study), this research aimed "
    "to develop a Transformer-based chatbot to optimize institutional technical support. An applied "
    "mixed-methods quasi-experimental post-test study was conducted on a purposive documentary sample of "
    "thirteen active official manuals and regulations across five thematic modules, synthesizing 400 ShareGPT "
    "dialogues (70% single-turn and 30% multi-turn). Under a three-way ablation design governed by CRISP-ML(Q), "
    "LoRA fine-tuned GGUF Gemma-4-E2B-it, a *Zero-Shot* control on gemini-4-hydrogen, and the Sipán-STAIR "
    "hierarchical hybrid RAG engine (in-memory Float32Array KNN + BM25 + RRF index with neighbor expansion on "
    "PostgreSQL) were evaluated blindly by gpt-6.2-astra (*cross-provider Reference-Guided LLM-as-a-Judge*). "
    "On the iterative calibration and validation set (N = 50), Sipán-STAIR achieved 77.00% overall accuracy "
    "(90.0% useful, 8.0% hallucinations, 12.46 s) versus 11.00% for the *Zero-Shot* control (+66.00 percentage "
    "points net causal gain) and 2.00% for Gemma-4 LoRA (96.0% hallucinations). On the final blind *held-out* "
    "test set (N = 25 unseen queries in a single run), frozen Sipán-STAIR obtained 68.00% (84.0% useful, "
    "81.25% multi-turn, 16.0% hallucinations) versus 8.00% *Zero-Shot* (+60.00 percentage points *ceteris "
    "paribus*, 90.9% of the gap) and 2.00% LoRA (34× higher), confirming out-of-sample generalization. "
    "Usability testing with [Z] end users reported [X] SUS points and [Y]% satisfaction. It is concluded that "
    "structure-aware hybrid retrieval verifiably strengthens regulatory accuracy in university IT support."
)

# --- BLOQUE B & C: REEMPLAZOS EN TEXTO CORRIDO ---
# (etiqueta, old_md, new_md, old_docx_plain, new_docx_markup, allow_formatted)
SPAN_CHANGES: list[tuple[str, str, str, str, str, bool]] = [
    (
        "2.3.2 Operacionalización en 2 etapas y 3 vías",
        (
            "evaluada sobre un banco ciego de 50 consultas representativas, compuesto por 34 consultas monoturno "
            "(68,0%) y 16 multiturno (32,0%) derivadas de la cuota global 70%/30% y distribuidas en cinco módulos "
            "operativos de TI mediante el protocolo de evaluación ciega entre proveedores distintos"
        ),
        (
            "evaluada en dos etapas conforme a CRISP-ML(Q): un conjunto de validación y calibración iterativa "
            "(N = 50; 34 consultas monoturno y 16 multiturno, 68,0% y 32,0%, derivadas de la cuota global 70%/30% en "
            "cinco módulos de TI) y un conjunto de prueba ciego final *held-out* (N = 25 casos inéditos en ejecución "
            "única; 17 monoturno y 8 multiturno), bajo diseño de ablación de tres vías (Gemma-4 LoRA frente al "
            "control *Zero-Shot* sobre `gemini-4-hydrogen` frente a Sipán-STAIR RAG) arbitrado mediante el protocolo "
            "de evaluación ciega entre proveedores distintos"
        ),
        (
            "evaluada sobre un banco ciego de 50 consultas representativas, compuesto por 34 consultas monoturno "
            "(68,0%) y 16 multiturno (32,0%) derivadas de la cuota global 70%/30% y distribuidas en cinco módulos "
            "operativos de TI mediante el protocolo de evaluación ciega entre proveedores distintos"
        ),
        (
            "evaluada en dos etapas conforme a CRISP-ML(Q): un conjunto de validación y calibración iterativa "
            "(N = 50; 34 consultas monoturno y 16 multiturno, 68,0% y 32,0%, derivadas de la cuota global 70%/30% en "
            "cinco módulos de TI) y un conjunto de prueba ciego final *held-out* (N = 25 casos inéditos en ejecución "
            "única; 17 monoturno y 8 multiturno), bajo diseño de ablación de tres vías (Gemma-4 LoRA frente al "
            "control *Zero-Shot* sobre gemini-4-hydrogen frente a Sipán-STAIR RAG) arbitrado mediante el protocolo "
            "de evaluación ciega entre proveedores distintos"
        ),
        False,
    ),
    (
        "3.1 Cuantitativo en 2 etapas (50 Dev + 25 Held-Out)",
        "mediante el banco de pruebas ciego de 50 consultas *Ground Truth*",
        "mediante una evaluación en dos etapas integrada por un conjunto de validación iterativa (N = 50) y un conjunto de prueba ciego final *held-out* (N = 25 casos inéditos) *Ground Truth*",
        "mediante el banco de pruebas ciego de 50 consultas Ground Truth",
        "mediante una evaluación en dos etapas integrada por un conjunto de validación iterativa (N = 50) y un conjunto de prueba ciego final *held-out* (N = 25 casos inéditos) *Ground Truth*",
        True,
    ),
    (
        "3.1 Diseño cuasi-experimental end-to-end + ablación 3 vías",
        (
            "Operativamente, este diseño articuló una contrastación experimental pareada sobre el mismo banco de "
            "pruebas ciego de 50 casos entre dos condiciones tecnológicas independientes (Rama A mediante ajuste fino "
            "LoRA frente a Rama B mediante arquitectura híbrida Sipán-STAIR RAG) bajo parámetros controlados de "
            "inferencia y auditoría (Studer et al., 2021),"
        ),
        (
            "Operativamente, este diseño articuló una comparación integral de arquitecturas (*end-to-end system "
            "comparison*) entre la Rama A (ajuste fino LoRA local) y la Rama B (arquitectura híbrida Sipán-STAIR RAG), "
            "reforzada con una ablación *ceteris paribus* de tres vías (incorporando el control *Zero-Shot* sobre el "
            "mismo modelo generador `gemini-4-hydrogen`) sobre el conjunto de validación iterativa (N = 50) y validada "
            "fuera de muestra mediante una prueba ciega final *held-out* de corrida única (N = 25 casos inéditos) "
            "bajo parámetros controlados de inferencia y auditoría (Studer et al., 2021),"
        ),
        (
            "Operativamente, este diseño articuló una contrastación experimental pareada sobre el mismo banco de "
            "pruebas ciego de 50 casos entre dos condiciones tecnológicas independientes (Rama A mediante ajuste fino "
            "LoRA frente a Rama B mediante arquitectura híbrida Sipán-STAIR RAG) bajo parámetros controlados de "
            "inferencia y auditoría (Studer et al., 2021),"
        ),
        (
            "Operativamente, este diseño articuló una comparación integral de arquitecturas (*end-to-end system "
            "comparison*) entre la Rama A (ajuste fino LoRA local) y la Rama B (arquitectura híbrida Sipán-STAIR RAG), "
            "reforzada con una ablación *ceteris paribus* de tres vías (incorporando el control *Zero-Shot* sobre el "
            "mismo modelo generador gemini-4-hydrogen) sobre el conjunto de validación iterativa (N = 50) y validada "
            "fuera de muestra mediante una prueba ciega final *held-out* de corrida única (N = 25 casos inéditos) "
            "bajo parámetros controlados de inferencia y auditoría (Studer et al., 2021),"
        ),
        False,
    ),
    (
        "3.3 Rama A partición Train/Dev",
        "350 de entrenamiento y 50 de prueba aislada",
        "350 de entrenamiento y 50 de validación iterativa",
        "350 de entrenamiento y 50 de prueba aislada",
        "350 de entrenamiento y 50 de validación iterativa",
        False,
    ),
    (
        "3.3 Convergencia 3 vías y 2 baterías",
        (
            "Finalmente, ambas ramas convergen sobre un protocolo uniforme de evaluación comparativa dual (ver "
            "Figura 1). Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al "
            "banco ciego de 50 casos *Ground Truth* aplicando normalización del protocolo multiturno"
        ),
        (
            "Finalmente, el flujo converge sobre un protocolo uniforme de evaluación comparativa de tres vías en "
            "dos etapas y validación humana (ver Figura 1). Por un lado, un ejecutor automatizado contrasta "
            "simultáneamente la Rama A (Gemma-4 LoRA), el Control *Zero-Shot* sobre el mismo modelo generador "
            "`gemini-4-hydrogen` sin recuperación y la Rama B (Sipán-STAIR RAG) sobre las dos baterías "
            "*Ground Truth* (N = 50 de validación iterativa y N = 25 *held-out* ciego virgen en corrida única con "
            "Sipán-STAIR congelado) aplicando normalización del protocolo multiturno"
        ),
        (
            "Finalmente, ambas ramas convergen sobre un protocolo uniforme de evaluación comparativa dual (ver "
            "Figura 1). Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al "
            "banco ciego de 50 casos Ground Truth aplicando normalización del protocolo multiturno"
        ),
        (
            "Finalmente, el flujo converge sobre un protocolo uniforme de evaluación comparativa de tres vías en "
            "dos etapas y validación humana (ver Figura 1). Por un lado, un ejecutor automatizado contrasta "
            "simultáneamente la Rama A (Gemma-4 LoRA), el Control *Zero-Shot* sobre el mismo modelo generador "
            "gemini-4-hydrogen sin recuperación y la Rama B (Sipán-STAIR RAG) sobre las dos baterías "
            "*Ground Truth* (N = 50 de validación iterativa y N = 25 *held-out* ciego virgen en corrida única con "
            "Sipán-STAIR congelado) aplicando normalización del protocolo multiturno"
        ),
        True,
    ),
    (
        "3.6.1 Técnicas benchmarking 3 vías y 2 baterías",
        (
            "sobre los 50 casos *Ground Truth*, contrastando la exactitud fáctica, tasa de alucinación, "
            "concordancia inter-evaluador y latencia por consulta entre la Rama A y la Rama B"
        ),
        (
            "sobre las dos baterías *Ground Truth* (N = 50 de validación iterativa y N = 25 *held-out* virgen), "
            "contrastando la exactitud fáctica, tasa de alucinación, concordancia inter-evaluador y latencia por "
            "consulta bajo el diseño de ablación de tres vías (Rama A, Control *Zero-Shot* y Rama B)"
        ),
        (
            "sobre los 50 casos Ground Truth, contrastando la exactitud fáctica, tasa de alucinación, "
            "concordancia inter-evaluador y latencia por consulta entre la Rama A y la Rama B"
        ),
        (
            "sobre las dos baterías *Ground Truth* (N = 50 de validación iterativa y N = 25 *held-out* virgen), "
            "contrastando la exactitud fáctica, tasa de alucinación, concordancia inter-evaluador y latencia por "
            "consulta bajo el diseño de ablación de tres vías (Rama A, Control *Zero-Shot* y Rama B)"
        ),
        True,
    ),
    (
        "3.6.2 Instrumentos suite 3 vías y 2 baterías",
        "y (iii) la suite automatizada de evaluación comparativa (ver Anexo F), que implementa la normalización del protocolo multiturno",
        (
            "y (iii) la suite automatizada de evaluación comparativa de tres vías (Rama A, Control *Zero-Shot* "
            "sobre `gemini-4-hydrogen` y Rama B; ver Anexo F), ejecutada sobre las dos baterías de prueba "
            "(N = 50 de validación iterativa y N = 25 *held-out* ciego virgen en corrida única), que implementa "
            "la normalización del protocolo multiturno"
        ),
        "y (iii) la suite automatizada de evaluación comparativa (ver Anexo F), que implementa la normalización del protocolo multiturno",
        (
            "y (iii) la suite automatizada de evaluación comparativa de tres vías (Rama A, Control *Zero-Shot* "
            "sobre gemini-4-hydrogen y Rama B; ver Anexo F), ejecutada sobre las dos baterías de prueba "
            "(N = 50 de validación iterativa y N = 25 *held-out* ciego virgen en corrida única), que implementa "
            "la normalización del protocolo multiturno"
        ),
        False,
    ),
]

# --- REEMPLAZOS EN TABLAS ---
TABLE_CELL_CHANGES: list[tuple[int, int, int, str, str]] = [
    # Tabla 1 (doc.tables[0])
    (
        0,
        1,
        2,
        "Capacidad de manejo de 34 consultas monoturno (68,0%) y 16 multiturno (32,0%), derivadas de la cuota global 70%/30% en cinco módulos de TI",
        "Capacidad de manejo monoturno y multiturno en dos etapas: validación iterativa (N = 50: 34 monoturno y 16 multiturno) y prueba ciega final held-out (N = 25: 17 monoturno y 8 multiturno) en cinco módulos de TI",
    ),
    (
        0,
        1,
        4,
        "Suite de evaluación ciega cross-provider Reference-Guided LLM-as-a-Judge (Gu et al., 2026; Zheng et al., 2023) sobre banco de pruebas de 50 casos; Registros cronometrados (logs) de inferencia",
        "Evaluación en dos etapas conforme a CRISP-ML(Q): conjunto de validación y calibración iterativa (N = 50) y conjunto de prueba ciego final held-out (N = 25 casos inéditos en ejecución única), bajo diseño de ablación de tres vías (Gemma-4 LoRA vs. Control Zero-Shot sobre gemini-4-hydrogen vs. Sipán-STAIR RAG) mediante suite ciega cross-provider Reference-Guided LLM-as-a-Judge (Gu et al., 2026; Zheng et al., 2023); Registros cronometrados (logs) de inferencia",
    ),
    (
        0,
        3,
        4,
        "Registros cronometrados del benchmark de 50 casos; Guía de entrevista diagnóstica al personal de operaciones de TI (Anexo H)",
        "Registros cronometrados del benchmark en dos etapas (N = 50 validación iterativa y N = 25 held-out ciego); Guía de entrevista diagnóstica al personal de operaciones de TI (Anexo H)",
    ),
    # Tabla 2 (doc.tables[1])
    (
        1,
        2,
        2,
        "Validación de esquemas JSONL, supresión sistemática de PII y aislamiento estricto del conjunto Train (350) frente a Test (50) para prevenir fuga de datos (Barati et al., 2025; Xu et al., 2026).",
        "Validación de esquemas JSONL, supresión sistemática de PII y aislamiento estricto de las tres particiones Train (350), Dev/Validation (50) y Held-Out virgen (25, similitud máxima de Jaccard = 0,238) para prevenir fuga de datos (Barati et al., 2025; Xu et al., 2026).",
    ),
    (
        1,
        2,
        3,
        "Corpus Markdown, dataset ShareGPT (400 casos) y banco Ground Truth (50 casos).",
        "Corpus Markdown, dataset ShareGPT (400 casos: 350 Train / 50 Dev) y banco ciego Held-Out (25 casos vírgenes).",
    ),
    (
        1,
        4,
        1,
        'Ejecución ciega comparada sobre 50 casos Ground Truth con normalización del protocolo multiturno (role="system" preservado, historial previo messages y evaluación contra gpt_turns[-1]) mediante juez independiente cross-provider gpt-6.2-astra vía Azure OpenAI Responses API en una sola pasada con salida estructurada Pydantic v2 (C / P / I), medición de latencia y prueba humana con escala SUS y encuesta.',
        'Ejecución comparada de tres vías (Rama A Gemma-4 LoRA, Control Zero-Shot sobre gemini-4-hydrogen y Rama B Sipán-STAIR RAG) sobre dos baterías con normalización multiturno (role="system", historial messages y evaluación contra gpt_turns[-1]): conjunto de validación iterativa (N = 50 Dev) y prueba ciega final held-out de corrida única (N = 25 casos vírgenes con Sipán-STAIR congelado), arbitradas por el juez independiente cross-provider gpt-6.2-astra vía Azure OpenAI Responses API con salida estructurada Pydantic v2 (C / P / I), medición de latencia y prueba humana con escala SUS y encuesta.',
    ),
    (
        1,
        4,
        2,
        "Evaluación ciega cross-provider para mitigar self-enhancement y compassion-fade bias (Gu et al., 2026; Zheng et al., 2023), validación estricta JSON con Pydantic v2 y concordancia inter-evaluador (porcentaje de acuerdo y kappa de Cohen); umbral psicométrico SUS ≥ 68 puntos (Brooke, 1996).",
        "Ablación ceteris paribus para aislar el aporte causal de RAG, evaluación ciega cross-provider para mitigar self-enhancement y compassion-fade bias (Gu et al., 2026; Zheng et al., 2023), verificación de fuga nula (Jaccard ≤ 0,238 en Held-Out), validación JSON Pydantic v2 y concordancia inter-evaluador (porcentaje de acuerdo y kappa de Cohen); umbral psicométrico SUS ≥ 68 puntos (Brooke, 1996).",
    ),
    (
        1,
        4,
        3,
        "Matrices comparativas de exactitud, alucinación, latencia y usabilidad (Anexos F y G).",
        "Matrices comparativas de ablación (N = 50 Dev), prueba ciega held-out (N = 25), latencia y usabilidad (Anexos F y G).",
    ),
    # Tabla 4 (doc.tables[3]) encabezado
    (
        3,
        0,
        4,
        "Test ciego (50)",
        "Validación Dev (50)",
    ),
]

# --- BLOQUE 3.5.2.c ---
OLD_352C_HEADING = "c. Muestra del banco de pruebas (50 casos Ground Truth independientes)"
NEW_352C_HEADING = "c. Muestra de validación iterativa (50 casos) y conjunto de prueba ciego final held-out (25 casos inéditos)"

NEW_352C_P1_MD = (
    "Para prevenir la fuga de datos (*data leakage*) y mitigar el riesgo de sobreajuste al banco de evaluación por "
    "calibración iterativa conforme al marco CRISP-ML(Q) (Crespí et al., 2025; Studer et al., 2021), la evaluación "
    "experimental se formalizó mediante el esquema canónico de tres particiones estrictamente segregadas: en primer "
    "lugar, el subconjunto *Train* (350 diálogos extraídos de `data.jsonl`), consumido de manera exclusiva durante el "
    "ajuste fino supervisado LoRA de la Rama A; en segundo lugar, el conjunto *Dev/Validation Set* (50 casos de "
    "`data.jsonl` estrictamente ciegos para la Rama A y utilizados para la calibración iterativa desde `tanda_5` "
    "hasta `tanda_10` en la Rama B), distribuido proporcionalmente en los cinco módulos temáticos (14 de Campus "
    "Virtual y Aprendizaje, 12 de Pagos y Cobranzas, 10 de Matrícula y Registros, 8 de Biblioteca Virtual y 6 de "
    "Normativa y Trámites; ver Tabla 4) con 34 consultas monoturno y 16 diálogos multiturno alineados con la cuota "
    "70%/30%; y en tercer lugar, el conjunto *Held-Out Blind Test Set* (25 preguntas completamente vírgenes "
    "estratificadas en 5 por módulo temático, con 17 interacciones monoturno y 8 multiturno normalizadas), "
    "verificado con una similitud léxica máxima de Jaccard de 0,238 frente a los 400 registros históricos únicos "
    "del corpus previo (350 de entrenamiento y 50 de validación), dotado de respuestas *Ground Truth verbatim* "
    "redactadas directamente desde los trece documentos PDF oficiales vigentes y evaluado en una sola corrida ciega "
    "con Sipán-STAIR congelado."
)

NEW_352C_P2_MD = (
    "Ambas baterías de evaluación (N = 50 *Dev/Validation* y N = 25 *Held-Out* virgen) incorporan la consulta "
    "representativa del usuario, la respuesta canónica certificada, el documento oficial de origen y la sección "
    "reglamentaria trazable y fueron ejecutadas en igualdad de condiciones bajo el diseño de ablación *ceteris "
    "paribus* de tres vías (Rama A Gemma-4 LoRA, Control *Zero-Shot* sobre `gemini-4-hydrogen` sin recuperación y "
    "Rama B Sipán-STAIR RAG) auditado mediante el protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* "
    "con preservación del historial multiturno (Gu et al., 2026; Zheng et al., 2023)."
)

NEW_352C_P1_DOCX = NEW_352C_P1_MD.replace("`", "")
NEW_352C_P2_DOCX = NEW_352C_P2_MD.replace("`", "")


def _replace_in_cell_preserving_style(cell, old_text: str, new_text: str) -> None:
    """Reemplaza `old_text` por `new_text` dentro de una celda preservando fuente y estilo."""
    replaced = False
    for p in cell.paragraphs:
        if p.text.strip() == old_text and p.runs:
            p.runs[0].text = new_text
            for r in p.runs[1:]:
                r.text = ""
            replaced = True
            break
        if old_text in p.text:
            ok = cap3_base._replace_span_in_para(p, old_text, new_text, allow_formatted=True)
            if ok:
                replaced = True
                break
    assert replaced, f"No se pudo reemplazar en celda: {old_text[:60]}"


def _set_para_text_preserving_style(p, new_text: str) -> None:
    """Reemplaza el texto de un encabezado preservando su estilo y formato de primer run."""
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = new_text


def _find_table_4(doc: docx.Document) -> tuple[int, docx.table.Table]:
    """Confirma que doc.tables[3] es la Tabla 4."""
    tbl = doc.tables[3]
    assert "Test ciego (50)" in tbl.rows[0].cells[4].text or "Validación Dev (50)" in tbl.rows[0].cells[4].text
    return 3, tbl


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Valida que todos los anclas existan exactamente una vez en DOCX y TESIS.md."""
    assert sum(1 for p in doc.paragraphs if p.text.startswith("A partir del diagnóstico preliminar de operaciones")) == 1, "DOCX RESUMEN"
    assert sum(1 for p in doc.paragraphs if p.text.startswith("Based on a preliminary information technology")) == 1, "DOCX ABSTRACT"
    assert md_text.count("\nA partir del diagnóstico preliminar de operaciones") == 1, "MD RESUMEN"
    assert md_text.count("\nBased on a preliminary information technology") == 1, "MD ABSTRACT"

    for label, old_md, _, old_docx, _, _ in SPAN_CHANGES:
        d_hits = sum(1 for p in doc.paragraphs if old_docx in p.text)
        m_hits = md_text.count(old_md)
        assert d_hits == 1, f"[DRY-RUN] {label} DOCX: {d_hits}"
        assert m_hits == 1, f"[DRY-RUN] {label} MD: {m_hits}"

    _find_table_4(doc)
    for tbl_idx, r_idx, c_idx, old_txt, _ in TABLE_CELL_CHANGES:
        cell_txt = doc.tables[tbl_idx].rows[r_idx].cells[c_idx].text.strip()
        assert old_txt in cell_txt, f"[DRY-RUN] Tabla {tbl_idx+1} R{r_idx}C{c_idx} missing: {old_txt[:50]}"
        assert md_text.count(old_txt) == 1, f"[DRY-RUN] MD Tabla {tbl_idx+1} R{r_idx}C{c_idx}: {md_text.count(old_txt)}"

    h_hits = [i for i, p in enumerate(doc.paragraphs) if p.text.strip() == OLD_352C_HEADING and p.style.name.startswith("Heading")]
    assert len(h_hits) == 1, f"[DRY-RUN] Heading 3.5.2.c DOCX: {len(h_hits)}"
    block_352c_old = re.compile(
        rf"#### {re.escape(OLD_352C_HEADING)}\n\nPara ejecutar el protocolo experimental[^\n]+\n\nSu composición cubrió proporcionalmente[^\n]+"
    )
    assert len(block_352c_old.findall(md_text)) == 1, "[DRY-RUN] Bloque 3.5.2.c MD"
    assert cap3_base.FIG1_PATH.exists(), f"No existe {cap3_base.FIG1_PATH}"
    print("[DRY-RUN OK] Bloques A, B y C (DOCX, Tablas 1/2/4, 3.5.2.c y Figura 1) verificados 1x")


def apply_docx(dry_run: bool = False) -> Path | None:
    """Aplica Bloques A, B y C y re-incrusta Figura 1 en .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return None

    create_backup(ws_docx)

    # Bloque A: RESUMEN y ABSTRACT
    p_res = next(p for p in doc.paragraphs[:25] if p.text.startswith("A partir del diagnóstico preliminar de operaciones"))
    cap3_base._write_runs_with_italics(p_res, NEW_RESUMEN, doc)
    print(f"[OK DOCX] RESUMEN actualizado ({len(p_res.text.split())} palabras)")

    p_abs = next(p for p in doc.paragraphs[:25] if p.text.startswith("Based on a preliminary information technology"))
    cap3_base._write_runs_with_italics(p_abs, NEW_ABSTRACT, doc)
    print(f"[OK DOCX] ABSTRACT actualizado ({len(p_abs.text.split())} palabras)")

    # Bloques B & C: texto corrido
    for label, _, _, old_docx, new_docx_markup, allow_fmt in SPAN_CHANGES:
        hits = sum(
            1
            for p in doc.paragraphs
            if cap3_base._replace_span_in_para(p, old_docx, new_docx_markup, allow_formatted=allow_fmt)
        )
        assert hits == 1, f"{label} DOCX hits={hits}"
        print(f"[OK DOCX] {label}")

    # Tablas 1, 2 y 4
    for tbl_idx, r_idx, c_idx, old_txt, new_txt in TABLE_CELL_CHANGES:
        cell = doc.tables[tbl_idx].rows[r_idx].cells[c_idx]
        assert old_txt in cell.text, f"Tabla {tbl_idx+1} R{r_idx}C{c_idx} mismatch"
        _replace_in_cell_preserving_style(cell, old_txt, new_txt)
        print(f"[OK DOCX] Tabla {tbl_idx+1} R{r_idx}C{c_idx}")

    # 3.5.2.c encabezado + 2 párrafos
    idx_352c = next(
        i for i, p in enumerate(doc.paragraphs) if p.text.strip() == OLD_352C_HEADING and p.style.name.startswith("Heading")
    )
    _set_para_text_preserving_style(doc.paragraphs[idx_352c], NEW_352C_HEADING)
    cap3_base._write_runs_with_italics(doc.paragraphs[idx_352c + 1], NEW_352C_P1_DOCX, doc)
    cap3_base._write_runs_with_italics(doc.paragraphs[idx_352c + 2], NEW_352C_P2_DOCX, doc)
    print("[OK DOCX] 3.5.2.c actualizado (esquema canónico de 3 particiones)")

    # Re-incrustar Figura 1 (300 DPI)
    cap3_base._reembed_figura1(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza exactamente Bloques A, B y C en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # Bloque A
    res_pat = re.compile(r"(?m)^A partir del diagnóstico preliminar de operaciones[^\n]+$")
    abs_pat = re.compile(r"(?m)^Based on a preliminary information technology[^\n]+$")
    assert len(res_pat.findall(text)) == 1, "MD RESUMEN regex"
    assert len(abs_pat.findall(text)) == 1, "MD ABSTRACT regex"
    text = res_pat.sub(NEW_RESUMEN, text, count=1)
    text = abs_pat.sub(NEW_ABSTRACT, text, count=1)
    print("[OK MD]   RESUMEN y ABSTRACT actualizados")

    # Texto corrido
    for label, old_md, new_md, _, _, _ in SPAN_CHANGES:
        assert text.count(old_md) == 1, f"{label} MD count={text.count(old_md)}"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    # Tablas 1, 2 y 4
    for tbl_idx, r_idx, c_idx, old_txt, new_txt in TABLE_CELL_CHANGES:
        assert text.count(old_txt) == 1, f"MD Tabla {tbl_idx+1} R{r_idx}C{c_idx} count={text.count(old_txt)}"
        text = text.replace(old_txt, new_txt, 1)
        print(f"[OK MD]   Tabla {tbl_idx+1} R{r_idx}C{c_idx}")

    # 3.5.2.c
    block_352c_old = re.compile(
        rf"#### {re.escape(OLD_352C_HEADING)}\n\nPara ejecutar el protocolo experimental[^\n]+\n\nSu composición cubrió proporcionalmente[^\n]+"
    )
    assert len(block_352c_old.findall(text)) == 1, "MD bloque 3.5.2.c"
    block_352c_new = f"#### {NEW_352C_HEADING}\n\n{NEW_352C_P1_MD}\n\n{NEW_352C_P2_MD}"
    text = block_352c_old.sub(block_352c_new, text, count=1)
    if f"| {OLD_352C_HEADING} |" in text:
        text = text.replace(f"| {OLD_352C_HEADING} |", f"| {NEW_352C_HEADING} |", 1)
    print("[OK MD]   3.5.2.c actualizado (esquema canónico de 3 particiones)")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica conteos de palabras en RESUMEN/ABSTRACT, micro-corrección 400 vs 450, anonimización e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    p_res = next(p for p in d.paragraphs[:25] if p.text.startswith("A partir del diagnóstico de operaciones de TI"))
    p_abs = next(p for p in d.paragraphs[:25] if p.text.startswith("Based on an IT operations diagnosis"))
    w_res = len(p_res.text.split())
    w_abs = len(p_abs.text.split())
    assert w_res <= 300 and w_abs <= 275, f"Resumen/Abstract exceden 1 página: {w_res}/{w_abs}"
    for token in ("77,00%", "11,00%", "+66,00", "68,00%", "8,00%", "+60,00", "90,9%", "34×"):
        assert token in p_res.text and token in md, f"Falta métrica '{token}' en RESUMEN"
    for token in ("77.00%", "11.00%", "+66.00", "68.00%", "8.00%", "+60.00", "90.9%", "34×"):
        assert token in p_abs.text and token in md, f"Falta métrica '{token}' en ABSTRACT"

    for must in (
        "400 registros históricos únicos del corpus previo (350 de entrenamiento y 50 de validación)",
        "0,238",
        "end-to-end system comparison",
        "ceteris paribus",
        "held-out",
        "N = 25",
        NEW_352C_HEADING,
        "Validación Dev (50)",
    ):
        assert must in full_docx, f"Falta en DOCX: {must}"
        assert must in md, f"Falta en MD: {must}"

    for forbidden in ("450 registros históricos", OLD_352C_HEADING, "Test ciego (50)", "ussipan"):
        assert forbidden not in full_docx, f"Prohibido residual en DOCX: {forbidden}"
        assert forbidden not in md, f"Prohibido residual en MD: {forbidden}"
    assert not re.search(r"\bUSS\b", NEW_RESUMEN + NEW_ABSTRACT + NEW_352C_P1_MD + NEW_352C_P2_MD)

    refs = cap3_base._ref_paragraphs_docx(d)
    assert len(refs) == 115, f"Refs={len(refs)} != 115"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment in (WD_ALIGN_PARAGRAPH.LEFT, None))
    assert left_count == 115, f"LEFT/None={left_count}/115"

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
        f"[VERIFICACION OK] RESUMEN={w_res}w, ABSTRACT={w_abs}w, Refs={len(refs)} (LEFT/None={left_count}/115), "
        f"Drawings={drawings}, Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), "
        f"Dollars={dollars}, BoldProsaCap34={bold_c34}."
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
