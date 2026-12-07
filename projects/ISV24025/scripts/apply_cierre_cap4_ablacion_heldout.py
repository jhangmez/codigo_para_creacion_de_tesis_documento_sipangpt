"""
Script idempotente de cierre integral del Capítulo 4 (Ablación 3 vías, Held-Out N = 25 y pulido Grupos A/B/C).

Aplica de manera sincronizada sobre el manuscrito Word (.docx) y TESIS.md:
- Grupo A: Retiro de latencias empíricas adelantadas en 1.3.2 (Nota H1) y 3.1; referencia cruzada en 4.3.2 -> Tabla 17 (sección 4.5.3).
- Grupo B: Armonización de evaluación en dos etapas (Dev N = 50 + Held-Out N = 25) en 2.2.2.2.a, 2.3, 3.5.2, Tabla 4 (6 columnas),
  3.6.5, Intro Cap. 4, 4.1.3, Tabla 10 (R4C2), 4.5, 4.5.1 y título/marcador/TOC de Anexo F.
- Grupo C: Alineación arquitectónica JSONB/RAM + pgvector provisionado en 2.2.4.5, Tabla 2 (Fase 6), Tabla 3 (R3C1) y Tabla 5 (R2C2);
  salto de línea explícito en DOCX para benchmark_test_50.jsonl dentro de Tabla 20 fila #3.
- Bloque 2 (Sección 4.5):
  * 4.5.2 (Dev Set, N = 50): Expansión de Tabla 14 a 3 vías (FT vs. Control Zero-Shot vs. RAG), descomposición ceteris paribus
    (+75,00 pp = +9,00 pp + +66,00 pp), análisis cualitativo (42/50 victorias), Figuras 8 y 9 de 3 vías (300 DPI).
  * 4.5.3 (Nueva subsección, Held-Out Set, N = 25): Protocolo ciego sin fuga (Jaccard max = 0,238), Tabla 15 (3 vías Held-Out),
    Figuras 10 y 11 (300 DPI), Tabla 16 (contraste de generalización Dev vs. Held-Out), análisis honesto (#6 Zoom, 4 fallos I)
    y reubicación del bloque IR (2 párrafos + Tabla 17).
  * Desplazamiento limpio: 4.5.4 (Meta-evaluación, Tablas 18–20, Figura 12), 4.5.5 (SUS) y 4.5.6 (Hipótesis), junto con
    actualización integral de TOC SDT, Índice de figuras (1–12) e Índice de tablas (1–20) con campos PAGEREF.
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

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
import apply_cap4_tanda10 as cap4_t10  # noqa: E402

BASE_DIR = SCRIPTS_DIR.parent
FIG_DIR = BASE_DIR / "figures"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ---------------------------------------------------------------------------
# 1. Reemplazos puntuales de Grupos A, B y C en párrafos existentes
# ---------------------------------------------------------------------------
# Tuplas: (etiqueta, old_md, new_md, old_docx, new_docx_markup)
SPAN_UPDATES: list[tuple[str, str, str, str, str]] = [
    # --- GRUPO A ---
    (
        "A1: 1.3.2 Nota H1",
        "hasta 12,46 s en validación iterativa (12,63 s en prueba ciega *held-out*)",
        "a menos de un minuto por requerimiento (umbral operativo contrastado en el Capítulo 4)",
        "hasta 12,46 s en validación iterativa (12,63 s en prueba ciega held-out)",
        "a menos de un minuto por requerimiento (umbral operativo contrastado en el Capítulo 4)",
    ),
    (
        "A2: 3.1 último párrafo",
        "hasta 12,46 s en validación iterativa (12,63 s en *held-out*)",
        "a menos de un minuto por requerimiento (umbral operativo contrastado en el Capítulo 4)",
        "hasta 12,46 s en validación iterativa (12,63 s en held-out)",
        "a menos de un minuto por requerimiento (umbral operativo contrastado en el Capítulo 4)",
    ),
    (
        "A3: 4.3.2 cierre con ref Tabla 17",
        "en validación iterativa a 0,9033 en la prueba ciega *held-out*.",
        "en validación iterativa a 0,9033 en la prueba ciega *held-out* (ver Tabla 17 en la sección 4.5.3).",
        "en validación iterativa a 0,9033 en la prueba ciega held-out.",
        "en validación iterativa a 0,9033 en la prueba ciega *held-out* (ver Tabla 17 en la sección 4.5.3).",
    ),
    # --- GRUPO B ---
    (
        "B1: 2.2.2.2.a",
        "sobre un banco de pruebas estructurado de $N = 50$ casos representativos",
        "sobre los bancos de prueba estructurados del estudio ($N = 50$ casos de validación iterativa y $N = 25$ casos *held-out*)",
        "sobre un banco de pruebas estructurado de N = 50 casos representativos",
        "sobre los bancos de prueba estructurados del estudio (N = 50 casos de validación iterativa y N = 25 casos *held-out*)",
    ),
    (
        "B2: 2.3 intro",
        "Latencia Media en segundos sobre un banco de pruebas de 50 casos, complementada",
        "Latencia Media en segundos sobre dos baterías experimentales (conjunto de validación iterativa de 50 casos y prueba ciega final *held-out* de 25 casos inéditos), complementada",
        "Latencia Media en segundos sobre un banco de pruebas de 50 casos, complementada",
        "Latencia Media en segundos sobre dos baterías experimentales (conjunto de validación iterativa de 50 casos y prueba ciega final *held-out* de 25 casos inéditos), complementada",
    ),
    (
        "B3: 3.5.2 intro muestras",
        "el corpus de entrenamiento sintético, el banco ciego de evaluación y la validación con usuarios finales.",
        "el corpus de entrenamiento sintético, la evaluación experimental en dos etapas (conjunto de validación iterativa N = 50 y conjunto de prueba ciega final *held-out* N = 25) y la validación con usuarios finales.",
        "el corpus de entrenamiento sintético, el banco ciego de evaluación y la validación con usuarios finales.",
        "el corpus de entrenamiento sintético, la evaluación experimental en dos etapas (conjunto de validación iterativa N = 50 y conjunto de prueba ciega final *held-out* N = 25) y la validación con usuarios finales.",
    ),
    (
        "B4: 3.6.5 aspectos éticos",
        "Tanto en el dataset sintético de 400 diálogos `ShareGPT` como en el banco de pruebas de 50 casos se garantizó",
        "Tanto en el dataset sintético de 400 diálogos `ShareGPT` como en las baterías experimentales (N = 50 de validación iterativa y N = 25 *held-out*) se garantizó",
        "Tanto en el dataset sintético de 400 diálogos ShareGPT como en el banco de pruebas de 50 casos se garantizó",
        "Tanto en el dataset sintético de 400 diálogos ShareGPT como en las baterías experimentales (N = 50 de validación iterativa y N = 25 *held-out*) se garantizó",
    ),
    (
        "B5a: Intro Cap 4 P1",
        "y la partición estratificada en subconjuntos de entrenamiento y prueba ciega.",
        "y la partición estratificada en subconjuntos de entrenamiento, validación iterativa y prueba ciega final *held-out*.",
        "y la partición estratificada en subconjuntos de entrenamiento y prueba ciega.",
        "y la partición estratificada en subconjuntos de entrenamiento, validación iterativa y prueba ciega final *held-out*.",
    ),
    (
        "B5b: Intro Cap 4 P2",
        "Finalmente, los apartados `4.5.1` a `4.5.3` reportan la validación técnica automatizada de desempeño fáctico, latencia, meta-evaluación de fiabilidad inter-juez y auditoría ética documental sobre los 50 casos de prueba, dejando reservados los apartados `4.5.4` y `4.5.5` para la posterior evaluación humana de usabilidad e inferencia estadística de hipótesis.",
        "Finalmente, los apartados `4.5.1` a `4.5.4` reportan la validación técnica automatizada (ablación de tres vías en validación iterativa N = 50, prueba ciega final *held-out* N = 25, métricas de recuperación IR, latencia, meta-evaluación humana y auditoría ética documental), dejando reservados los apartados `4.5.5` y `4.5.6` para la evaluación de usabilidad con usuarios finales y la contrastación inferencial de hipótesis.",
        "Finalmente, los apartados 4.5.1 a 4.5.3 reportan la validación técnica automatizada de desempeño fáctico, latencia, meta-evaluación de fiabilidad inter-juez y auditoría ética documental sobre los 50 casos de prueba, dejando reservados los apartados 4.5.4 y 4.5.5 para la posterior evaluación humana de usabilidad e inferencia estadística de hipótesis.",
        "Finalmente, los apartados 4.5.1 a 4.5.4 reportan la validación técnica automatizada (ablación de tres vías en validación iterativa N = 50, prueba ciega final *held-out* N = 25, métricas de recuperación IR, latencia, meta-evaluación humana y auditoría ética documental), dejando reservados los apartados 4.5.5 y 4.5.6 para la evaluación de usabilidad con usuarios finales y la contrastación inferencial de hipótesis.",
    ),
    (
        "B6: 4.1.3 cierre",
        "destinado exclusivamente a las pruebas comparativas entre las Ramas A y B.",
        "destinado a las iteraciones comparativas y de calibración entre las Ramas A y B antes de someter el sistema congelado al conjunto independiente *held-out* de 25 casos vírgenes.",
        "destinado exclusivamente a las pruebas comparativas entre las Ramas A y B.",
        "destinado a las iteraciones comparativas y de calibración entre las Ramas A y B antes de someter el sistema congelado al conjunto independiente *held-out* de 25 casos vírgenes.",
    ),
    (
        "B7: 4.5 intro",
        "se ejecutó la fase de validación técnica automatizada sobre los 50 casos ciegos independientes (`benchmark_test_50.jsonl`; Studer et al., 2021). Este bloque cuantitativo evalúa el desempeño algorítmico intrínseco de ambas aproximaciones mediante arbitraje reproducible (Zheng et al., 2023) antes de abordar la percepción de usabilidad humana (`4.5.4`) y la contrastación inferencial de hipótesis (`4.5.5`).",
        "se ejecutó la fase de validación técnica automatizada en dos etapas complementarias (Studer et al., 2021): calibración comparativa con ablación de tres vías sobre el conjunto de validación iterativa (*Dev Set*, `N = 50` en `benchmark_test_50.jsonl`) y validación ciega final fuera de muestra sobre el conjunto virgen *held-out* (`N = 25`). Este bloque cuantitativo evalúa el desempeño algorítmico intrínseco mediante arbitraje reproducible (Zheng et al., 2023) antes de abordar la meta-evaluación humana y auditoría ética (`4.5.4`), la usabilidad percibida (`4.5.5`) y la contrastación inferencial de hipótesis (`4.5.6`).",
        "se ejecutó la fase de validación técnica automatizada sobre los 50 casos ciegos independientes (benchmark_test_50.jsonl; Studer et al., 2021). Este bloque cuantitativo evalúa el desempeño algorítmico intrínseco de ambas aproximaciones mediante arbitraje reproducible (Zheng et al., 2023) antes de abordar la percepción de usabilidad humana (4.5.4) y la contrastación inferencial de hipótesis (4.5.5).",
        "se ejecutó la fase de validación técnica automatizada en dos etapas complementarias (Studer et al., 2021): calibración comparativa con ablación de tres vías sobre el conjunto de validación iterativa (*Dev Set*, N = 50 en benchmark_test_50.jsonl) y validación ciega final fuera de muestra sobre el conjunto virgen *held-out* (N = 25). Este bloque cuantitativo evalúa el desempeño algorítmico intrínseco mediante arbitraje reproducible (Zheng et al., 2023) antes de abordar la meta-evaluación humana y auditoría ética (4.5.4), la usabilidad percibida (4.5.5) y la contrastación inferencial de hipótesis (4.5.6).",
    ),
    (
        "B8a: 4.5.1 protocolo 3 vías",
        "consumió ambos enfoques en igualdad de condiciones frente al banco de pruebas ciego de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos).",
        "ejecutó la evaluación comparativa de tres vías (Rama A Gemma-4 Fine-Tuned, Control *Zero-Shot* sobre `gemini-4-hydrogen` sin recuperación y Rama B Sipán-STAIR RAG) en igualdad de condiciones frente a las dos baterías experimentales: el conjunto de validación iterativa de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos) y el conjunto de prueba ciega final *held-out* de 25 consultas inéditas (17 monoturno y 8 multiturno en los cinco módulos).",
        "consumió ambos enfoques en igualdad de condiciones frente al banco de pruebas ciego de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos).",
        "ejecutó la evaluación comparativa de tres vías (Rama A Gemma-4 Fine-Tuned, Control *Zero-Shot* sobre gemini-4-hydrogen sin recuperación y Rama B Sipán-STAIR RAG) en igualdad de condiciones frente a las dos baterías experimentales: el conjunto de validación iterativa de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos) y el conjunto de prueba ciega final *held-out* de 25 consultas inéditas (17 monoturno y 8 multiturno en los cinco módulos).",
    ),
    (
        "B8b: 4.5.1 puntos máximos",
        "y el máximo posible (50,0 puntos),",
        "y el máximo posible (`N × 1,0` puntos; `50,0` puntos en validación iterativa y `25,0` puntos en *held-out*),",
        "y el máximo posible (50,0 puntos),",
        "y el máximo posible (N × 1,0 puntos; 50,0 puntos en validación iterativa y 25,0 puntos en *held-out*),",
    ),
    # --- GRUPO C ---
    (
        "C1a: 2.2.4.5 db-prod JSONB",
        "ejecuta un contenedor dedicado de PostgreSQL con `pgvector` (`db-prod`)",
        "ejecuta un contenedor dedicado de PostgreSQL 16 (`db-prod`) con persistencia vectorial en columnas JSONB y la extensión `pgvector` provisionada en infraestructura",
        "ejecuta un contenedor dedicado de PostgreSQL con pgvector (db-prod)",
        "ejecuta un contenedor dedicado de PostgreSQL 16 (db-prod) con persistencia vectorial en columnas JSONB y la extensión pgvector provisionada en infraestructura",
    ),
    (
        "C1b: 2.2.4.5 estrategia pgvector provisionada",
        "Esta estrategia conserva simultáneamente la extensión `pgvector` habilitada en la base de datos",
        "Esta estrategia prescinde de consultas ANN activas en esta versión pero conserva la extensión `pgvector` provisionada en la base de datos",
        "Esta estrategia conserva simultáneamente la extensión pgvector habilitada en la base de datos",
        "Esta estrategia prescinde de consultas ANN activas en esta versión pero conserva la extensión pgvector provisionada en la base de datos",
    ),
]


# ---------------------------------------------------------------------------
# 2. Tabla 4 (6 columnas) y actualizaciones de celdas en Tablas 2, 3, 5, 10
# ---------------------------------------------------------------------------
TABLA4_SPEC = {
    "headers": [
        "Módulo temático",
        "Documentos oficiales seleccionados (vigencia)",
        "Docs",
        "Dataset ShareGPT (Mono / Multi)",
        "Validación Dev (50)",
        "Held-Out (25)",
    ],
    "rows": [
        [
            "Campus Virtual y Aprendizaje",
            "Manual de usuario del aula virtual docente (2026); Manual de usuario del sistema de aprendizaje virtual para estudiantes (2024); Manual de usuario del sistema de gestión docente del campus virtual (2025); Manual de usuario del sistema de videoconferencia Zoom docente (2020); Manual de usuario del sistema de videoconferencia Zoom estudiantes (2020)",
            "5",
            "130 (91 / 39)",
            "14",
            "5",
        ],
        [
            "Matrícula y Registros",
            "Manual de usuario de matrícula en línea (2026); Manual de usuario del sistema de registros académicos para estudiantes y egresados (2025); Reglamento de matrícula (2025)",
            "3",
            "110 (77 / 33)",
            "10",
            "5",
        ],
        [
            "Pagos y Cobranzas",
            "Manual de usuario de pagos virtuales (2026); Reglamento de cobranza (2026)",
            "2",
            "70 (49 / 21)",
            "12",
            "5",
        ],
        [
            "Normativa y Trámites",
            "Reglamento del estudiante (2025); Reglamento de grados y títulos (2025)",
            "2",
            "55 (39 / 16)",
            "6",
            "5",
        ],
        [
            "Biblioteca Virtual",
            "Manual de usuario del sistema de gestión de biblioteca y catálogo en línea (2025)",
            "1",
            "35 (24 / 11)",
            "8",
            "5",
        ],
        [
            "Total",
            "Acervo operativo consolidado (267 secciones temáticas normalizadas)",
            "13",
            "400 (280 / 120)",
            "50",
            "25",
        ],
    ],
    "widths_cm": [2.7, 5.2, 1.0, 2.5, 1.8, 1.8],
}

TABLE_CELL_PATCHES: list[tuple[str, int, int, int, str, str]] = [
    # (desc, table_idx_0, row_idx, col_idx, old_text, new_text)
    (
        "C2: Tabla 2 Fase 6",
        1,
        6,
        1,
        "Actualización incremental de manuales en PostgreSQL con pgvector e invalidación del índice en RAM sin reentrenamiento paramétrico, verificación de salud pg_isready, respaldos automatizados en VPS y control de flujo de incidencias.",
        "Actualización incremental de manuales y vectores JSONB en PostgreSQL (con pgvector provisionado para escalabilidad futura) e invalidación del índice exacto en RAM sin reentrenamiento paramétrico, verificación de salud pg_isready, respaldos automatizados en VPS y control de flujo de incidencias.",
    ),
    (
        "C3: Tabla 3 R3C1",
        2,
        3,
        1,
        "Codificar componentes Next.js/Prisma, pipelines STAIR/pgvector, contenedores Docker y ejecutar corridas de ajuste fino LoRA en nodo M4.",
        "Codificar componentes Next.js/Prisma, pipelines Sipán-STAIR (RAM + JSONB/PostgreSQL), contenedores Docker y ejecutar corridas de ajuste fino LoRA en nodo M4.",
    ),
    (
        "C4: Tabla 5 R2C2",
        4,
        2,
        2,
        "Alojamiento y orquestación mediante Docker Compose de la aplicación web Next.js (sipangpt.com) y del contenedor dedicado db-prod con PostgreSQL 16 y extensión pgvector para Sipán-STAIR RAG (Rama B).",
        "Alojamiento y orquestación mediante Docker Compose de la aplicación web Next.js (sipangpt.com) y del contenedor dedicado db-prod (PostgreSQL 16 con vectores JSONB hidratados en RAM y extensión pgvector provisionada) para Sipán-STAIR RAG (Rama B).",
    ),
    (
        "B9: Tabla 10 R4C2",
        9,
        4,
        2,
        "Latencia de enlace remota verificada (Tandas 4 a 6; 11,28 s medios en línea base normalizada)",
        "Latencia de enlace remota verificada (11,28 s medios en Dev N = 50 y 12,06 s medios en Held-Out ciego N = 25)",
    ),
]


# ---------------------------------------------------------------------------
# 3. Contenido de 4.5.2 (Dev, 3 vías) y nueva 4.5.3 (Held-Out, N = 25)
# ---------------------------------------------------------------------------
HEAD_452_OLD = "4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG"
HEAD_452_NEW = "4.5.2. Resultados comparativos y ablación de tres vías en validación iterativa (Dev Set, N = 50)"

HEAD_453_OLD = "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"
HEAD_453_NEW = "4.5.3. Validación ciega final fuera de muestra (Held-Out Set, N = 25)"

HEAD_454_OLD = "4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)"
HEAD_454_NEW = "4.5.4. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"

HEAD_455_OLD = "4.5.5. Contrastación de las hipótesis de investigación"
HEAD_455_NEW = "4.5.5. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)"
HEAD_456_NEW = "4.5.6. Contrastación de las hipótesis de investigación"

HEAD_ANEXOF_OLD = "Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (50 Casos)"
HEAD_ANEXOF_NEW = "Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (Validación N = 50, Ablación 3 Vías y Held-Out N = 25)"

TOC_453_NEW_ANCHOR = "_Toc246798499"

# Párrafo 1 de 4.5.2 (progresión histórica tanda_1..10, mantenido exacto en cifras verificadas)
P452_EVOL_MD = (
    "El experimento comparativo evolucionó en dos etapas diferenciadas bajo las compuertas iterativas de calidad "
    "de CRISP-ML(Q) (Studer et al., 2021). En una primera fase exploratoria histórica (`tanda_1` a `tanda_4`), se "
    "calibraron conectividad, presupuesto de salida y curación inicial del índice con jueces Gemini (`gemini-3.5-flash` "
    "y `gemini-3.8-flash`): la Tanda 1 registró `55,00%` frente a `14,00%` bajo alta latencia de red (`91,76 s`), la "
    "Tanda 2 revirtió el perfil temporal a `7,47 s` frente a `12,15 s` (`45,00%` contra `6,00%`) y la Tanda 3 evidenció "
    "que mantener `maxOutputTokens = 600` truncaba `38/50` salidas de RAG (`20,00%`). En la Tanda 4, la auditoría "
    "posterior de registros JSON reveló un hallazgo crítico: `45/50` respuestas del cliente evaluador activaron un "
    "mecanismo de respaldo (*fallback*) local silencioso ante errores HTTP 503 y cortes temporales de `gemini-3.8-flash`, "
    "invalidando el aparente 99,00% preliminar y motivando eliminar todo *fallback* en `sipan_rag.py`, migrar hacia "
    "`gemini-4-hydrogen` y adoptar un árbitro externo de proveedor distinto para erradicar el sesgo de auto-preferencia "
    "(Gu et al., 2026)."
)

P452_EVOL2_MD = (
    "Superada la auditoría, la fase experimental oficial sobre el conjunto de validación iterativa (*Dev Set*, `N = 50`) "
    "bajo el juez independiente ciego *cross-provider* `gpt-6.2-astra` demostró una progresión estrictamente monotónica "
    "a lo largo de seis iteraciones controladas (`tanda_5` a `tanda_10`; ver Tabla 13). Partiendo de una línea base "
    "certificada sin *fallbacks* de `38,00%` (`tanda_5`), la exactitud fáctica global ascendió a `45,00%` tras "
    "normalizar el protocolo multiturno y ampliar el contexto a `topK = 8` (`tanda_6`), saltó a `57,00%` con el re-OCR "
    "anti-pereza de tarifarios y el índice exacto en RAM `Float32Array` KNN + BM25 + RRF con vecinos `chunkIndex ± 1` "
    "(`tanda_7`), alcanzó `67,00%` al incorporar transcripción exhaustiva de interfaces `[Captura de pantalla - Interfaz]` "
    "y regla anti-recitación (`tanda_8`), progresó a `72,00%` mediante penalización de resoluciones (`0,22`), impulso a "
    "costos (`0,11`) y diversidad documental (`tanda_9`), hasta consolidar el resultado oficial vigente de `77,00%` en "
    "la Décima Tanda (`tanda_10`, ganancia acumulada de `+39,00` puntos porcentuales) tras añadir la directriz "
    "anti-contaminación entre manuales y la auditoría ética OCR contra los PDFs nativos."
)

# Párrafo de 4.5.2 (3 vías Dev + descomposición ceteris paribus)
P452_3WAY_MD = (
    "Con el propósito de resolver la amenaza de validez interna asociada al cambio simultáneo de paradigma (ajuste fino "
    "paramétrico frente a RAG) y de capacidad base del generador, la Tabla 14 y la Figura 8 consolidan la ablación "
    "experimental de tres vías ejecutada en igualdad de condiciones sobre el conjunto de validación iterativa (`N = 50`). "
    "Sipán-STAIR RAG sobre `gemini-4-hydrogen` (`thinking_level='low'`, `50/50` salidas reales sin truncamientos ni "
    "*fallbacks* y `8` citas verificables por caso) alcanzó `77,00%` de exactitud fáctica global (`32` Correctas, `13` "
    "Parciales y `5` Incorrectas), logrando `90,0%` de respuestas operativamente útiles (`45/50` casos `C + P`) y "
    "restringiendo las alucinaciones explícitas a `8,0%` (`4/50`). En el extremo opuesto, Gemma-4 Fine-Tuned (`LoRA`) "
    "registró `2,00%` (`0` Correctas, `2` Parciales y `48` Incorrectas; `96,0%` de alucinaciones y `0/50` citas; "
    "conservando íntegramente auditables sus `50/50` respuestas reales normalizadas desde `tanda_6` ante el error Cloudflare "
    "`HTTP 530` sobrevenido en `ai-desa.sipangpt.com` desde `tanda_7`). Por su parte, el experimento de control *Zero-Shot* "
    "sobre exactamente el mismo modelo generador `gemini-4-hydrogen` (`thinking_level='low'`, mismo rol institucional y "
    "sin recuperación documental) obtuvo apenas `11,00%` de exactitud (`1` Correcta, `9` Parciales y `40` Incorrectas; "
    "`20,0%` de utilidad `10/50` y `60,0%` de alucinaciones explícitas en `30/50` casos)."
)

P452_DECOMP_MD = (
    "La descomposición secuencial *ceteris paribus* demuestra que la brecha arquitectónica total de `+75,00` puntos "
    "porcentuales (`77,00%` frente a `2,00%`) se desglosa en un efecto aislado de capacidad paramétrica base de `+9,00` "
    "puntos porcentuales (`11,00%` en `gemini-4-hydrogen` *Zero-Shot* frente a `2,00%` en Gemma-4 LoRA) más un aporte "
    "causal neto de `+66,00` puntos porcentuales atribuible exclusivamente al motor de recuperación jerárquica Sipán-STAIR "
    "(`77,00%` frente a `11,00%`). Este incremento causal directo equivale a una exactitud `7` veces superior respecto al "
    "mismo generador sin recuperación y explica el `88,0%` de la ganancia total observada, reduciendo además las "
    "alucinaciones explícitas en `26` casos (`-52,0` puntos porcentuales, equivalente a `-86,7%` relativo) y las respuestas "
    "incorrectas en `70,0` puntos porcentuales (Farahani & Johansson, 2024; Gu et al., 2026; Lewis et al., 2020; Zheng "
    "et al., 2023)."
)

P452_QUAL_MD = (
    "El análisis desagregado confirma la consistencia de Sipán-STAIR en todos los módulos y modalidades de turno (Tabla 14 "
    "y Figura 8): `100,00%` en Normativa y Trámites (`6/6` Correctas, `+83,33` pp netos sobre el control *Zero-Shot*), "
    "`79,17%` en Pagos y Cobranzas (`+70,83` pp netos), `75,00%` en Matrícula y Registros (`+65,00` pp netos), `75,00%` "
    "en Campus Virtual y Aprendizaje (`+60,71` pp netos) y `62,50%` en Biblioteca Virtual (`+56,25` pp netos). En "
    "diálogos multiturno (`n = 16`), la combinación del *query rewriter* contextual y la expansión de vecinos `chunkIndex ± 1` "
    "impulsó la exactitud hasta `90,62%` (`13 C`, `3 P` y `0` fallos `I`; `+81,25` pp sobre `9,38%` en *Zero-Shot*), frente "
    "a `70,59%` en consultas monoturno (`+58,82` pp sobre `11,76%`). En la comparación pareada directa caso por caso, "
    "Sipán-STAIR superó al control *Zero-Shot* en `42/50` consultas (`84,0%`), empató en `6/50` (`12,0%`) y quedó por "
    "debajo en solo `2/50` (`#22` y `#34`); el único acierto `C` del modelo base sin RAG (`#14`, *Campus Virtual*) versó sobre "
    "renombrar un archivo y activar *Forzar descarga* en Moodle (conocimiento estándar público), mientras los hechos "
    "normativos privados de la institución (`#1` acceso por código/DNI, `#4` tasa de S/ 100 de matrícula extemporánea y `#7` "
    "enlace directo en menú institucional) fallaron de manera sistemática sin recuperación. En el plano temporal (Figura 9), "
    "Sipán-STAIR promedió `12,46 s` por consulta (mediana `12,74 s`, DE `2,29 s`) frente a `6,29 s` en *Zero-Shot* (`+6,17 s` "
    "de latencia diferencial por búsqueda híbrida y citación estructurada) y `11,28 s` en Gemma-4 LoRA (mediana `11,39 s`, "
    "DE `1,88 s`)."
)

P452_SFT_MD = (
    "Desde una perspectiva metodológica, corresponde precisar el alcance interpretativo del 2,00% registrado por Gemma-4 "
    "Fine-Tuned: dado que el conjunto de prueba contiene hechos privados específicos que no figuraron en los 350 diálogos "
    "de entrenamiento, este resultado no implica que la adaptación mediante LoRA sea inútil en términos generales, sino que "
    "demuestra la incapacidad del ajuste fino supervisado compacto (350 diálogos sin preentrenamiento continuo) para "
    "generalizar hechos normativos no vistos (*unseen domain facts*) frente a la recuperación documental (Farahani & Johansson, "
    "2024; Lewis et al., 2020). Precisamente esta restricción estructural reproduce la realidad operativa de los servicios "
    "de TI universitarios, donde los estudiantes formulan consultas inéditas sobre cualquiera de las 267 secciones "
    "reglamentarias sujetas a reformas semestrales. Pretender memorizar cada tarifa, plazo o interfaz mediante ajuste fino "
    "supervisado exigiría generar miles de pares sintéticos exhaustivos con reentrenamiento periódico cada ciclo académico "
    "o ejecutar preentrenamiento continuo en clústeres GPU, escenarios inviables en infraestructura local de 16 GB y "
    "contrarios a los principios de sostenibilidad computacional (Schwartz et al., 2020). En contraste, la arquitectura "
    "Sipán-STAIR RAG generaliza en *zero-shot* sobre la totalidad del acervo normativo vigente con la sola indexación "
    "incremental de los manuales actualizados (Gao et al., 2023)."
)

# Párrafos nuevos de 4.5.3 (Held-Out Set N = 25 + IR metrics moved here)
P453_PROTO_MD = (
    "En observancia de las compuertas anti-sobreajuste del estándar CRISP-ML(Q) (Studer et al., 2021), la inspección y "
    "calibración iterativa descrita entre `tanda_5` y `tanda_10` convierte al banco de 50 casos en un conjunto de "
    "validación iterativa (*Dev/Validation Set*). Para verificar la capacidad real de generalización fuera de muestra y "
    "erradicar cualquier riesgo de ajuste indirecto al conjunto de prueba o circularidad generativa en el *Ground Truth*, "
    "se congeló la arquitectura Sipán-STAIR exactamente en su configuración vigente de la Décima Tanda (sin modificaciones "
    "de código, parámetros, *prompts* ni índice) y se ejecutó en corrida única ciega una batería inédita de `N = 25` "
    "consultas completamente vírgenes (*Held-Out Blind Test Set*, `benchmark_heldout_25.jsonl`). El diseño estratificado "
    "asignó exactamente `5` consultas por cada módulo temático (`17` monoturno y `8` multiturno normalizadas con "
    "`role=\"system\"`), certificó fuga nula frente a los `400` registros históricos únicos del corpus mediante similitud "
    "léxica máxima de Jaccard igual a `0,238` y redactó las respuestas esperadas *verbatim* directamente desde los trece "
    "documentos PDF oficiales vigentes, arbitrando simultáneamente las tres vías bajo el juez ciego *cross-provider* "
    "`gpt-6.2-astra` (Gu et al., 2026; Studer et al., 2021; Zheng et al., 2023)."
)

P453_RES_MD = (
    "Los resultados de la prueba ciega final fuera de muestra (Tabla 15 y Figura 10) confirman la transferencia robusta "
    "de la ventaja causal de Sipán-STAIR sobre preguntas y artículos inéditos. La Rama B (Sipán-STAIR RAG congelado) obtuvo "
    "`68,00%` de exactitud fáctica global (`13` Correctas, `8` Parciales y `4` Incorrectas), manteniendo `84,0%` de "
    "respuestas operativamente útiles (`21/25`), `81,25%` de acierto en interacciones multiturno (`n = 8`), `100,0%` de "
    "trazabilidad con `8` citas verificables por caso y apenas `16,0%` de alucinaciones explícitas (`4/25`). Frente al "
    "control *Zero-Shot* sobre el mismo `gemini-4-hydrogen` (`8,00%`; `1 C`, `2 P` y `22 I`; `12,0%` útiles; `0,00%` en "
    "multiturno y `44,0%` de alucinaciones), Sipán-STAIR alcanza un aporte causal neto *ceteris paribus* de `+60,00` puntos "
    "porcentuales (`8,5` veces mayor exactitud), explicando el `90,9%` de la brecha arquitectónica total de `+66,00` puntos "
    "porcentuales respecto a Gemma-4 LoRA (`2,00%`; `0 C`, `1 P` y `24 I`; `96,0%` de alucinaciones; `34` veces superior), "
    "mientras el efecto aislado de capacidad base del generador aporta únicamente `+6,00` puntos porcentuales (`8,00%` frente "
    "a `2,00%`)."
)

P453_GEN_MD = (
    "La matriz de contraste de generalización entre ambos bancos (Tabla 16) evidencia una estabilidad notable al pasar "
    "del entorno de calibración iterativa (`N = 50`) al dominio totalmente inédito *held-out* (`N = 25`): Gemma-4 LoRA "
    "permaneció invariante en `2,00%` (`0,00` pp), el control *Zero-Shot* descendió `-3,00` puntos porcentuales (`11,00%` a "
    "`8,00%`) y Sipán-STAIR RAG exhibió una contracción moderada de `-9,00` puntos porcentuales (`77,00%` a `68,00%`), "
    "propia de un sesgo optimista acotado esperado al enfrentar artículos normativos no inspeccionados con exigencia "
    "*verbatim*, conservando su aporte causal neto *ceteris paribus* en `+60,00` puntos porcentuales (`-6,00` pp frente a "
    "`+66,00` pp). En el perfil temporal (Figura 11), Sipán-STAIR promedió `12,63 s` (`+0,17 s` respecto a `Dev`), Gemma-4 "
    "LoRA `12,06 s` y el control *Zero-Shot* `5,96 s` (`+6,67 s` de diferencial por recuperación híbrida completa)."
)

P453_QUAL_MD = (
    "En la auditoría cualitativa pareada caso por caso sobre el conjunto *held-out*, Sipán-STAIR RAG superó al control "
    "*Zero-Shot* en `19/25` consultas (`76,0%`), empató en `6/25` (`24,0%`) y no registró ninguna derrota (`0/25 = 0,0%`). "
    "Resulta revelador que el único acierto `C` del control *Zero-Shot* (`#6`, *Campus Virtual*) correspondiera al uso de "
    "votaciones en Zoom (función comercial pública ampliamente cubierta en el preentrenamiento general del modelo), "
    "obteniendo en cambio `0,00%` absoluto en Matrícula y Registros, Pagos y Cobranzas y Normativa y Trámites, donde "
    "Sipán-STAIR alcanzó `80,00%`, `30,00%` y `80,00%` respectivamente (`80,00%` en Campus Virtual y `70,00%` en Biblioteca). "
    "Por rigor metodológico, los cuatro fallos `I` residuales observados en el sistema congelado se conservaron íntegramente "
    "sin reajustes posteriores: `#12` (Artículo 9° de creditaje), `#13` (Artículos 13°, 15° y 17° sobre tope de S/ 120 en "
    "efectivo y no suspensión) y `#15` (Artículos 19° y 20° sobre mora de ciclo previo) en Pagos y Cobranzas, junto con `#16` "
    "en Biblioteca Virtual (omisión de dos rótulos literales de columna `C` y `Signatura`). Su diagnóstico apunta al balance "
    "intra-documento entre tablas tarifarias y articulado reglamentario, hallazgo confirmado cuantitativamente mediante la "
    "auditoría determinista de recuperación documental."
)

P453_IR1_MD = (
    "En coherencia con las métricas de Recuperación de Información fundamentadas en la sección `2.2.2.2.c`, se auditaron de "
    "forma determinista las ocho citas ordenadas devueltas por Sipán-STAIR en `run_sipan_stair_rag.json` sobre ambas baterías "
    "experimentales: en el conjunto de validación iterativa (`N = 50`), aunque los registros serializados conservaban el "
    "marcador genérico institucional como etiqueta agrupada, los `50` casos emparejaron exactamente con `data.jsonl` "
    "recuperando el atributo real `source_doc` en el `100,00%` de los casos; en el conjunto *held-out* (`N = 25`), cada "
    "instancia ya incluía su documento de origen esperado, incorporando tres escenarios multi-documento. Como consolida la "
    "Tabla 17, el motor alcanzó `Document Recall@8 = 100,00%` en ambos bancos (`50/50` en validación iterativa y `25/25` en "
    "*held-out*, cubriendo `3/3` casos multi-documento), con `Document HitRate@1` de `80,00%` a `84,00%`, `Document MRR@8` "
    "de `0,8708` a `0,9033` y `Document nDCG@8` de `0,9026` a `0,9284`, demostrando que más de cuatro de cada cinco "
    "consultas sitúan la fuente exacta en la primera posición (Kumar et al., 2026; Manning et al., 2008)."
)

P453_IR2_MD = (
    "En cuanto a la precisión de fragmentos (`Chunk-P@8`), cabe precisar arquitectónicamente que el límite de diversidad "
    "documental (`RAG_MAX_CHUNKS_PER_DOC = 3`, techo teórico `0,3750` en consultas mono-documento) actúa exclusivamente en la "
    "selección inicial del Top-8, pero la etapa posterior de expansión de vecinos contiguos (`chunkIndex ± 1`) y los tres "
    "casos multi-documento permiten superar `0,3750` (alcanzando `0,4025` en validación iterativa y `0,5200` en *held-out*, "
    "con pico de `0,7250` en *Pagos y Cobranzas*). Adicionalmente, la auditoría granular sobre los catorce casos del "
    "*held-out* que especifican artículos normativos concretos verificó un `Article-Level Hit@8 = 92,86%` (`13/14`, único "
    "fallo de artículo en `#15`), revelando el origen exacto de los tres fallos residuales en *Pagos y Cobranzas* (`#12`, "
    "`#13` y `#15`): pese a obtener `DocRecall@8 = 100,00%` y `MRR@8 = 1,0000`, el Artículo 27° del reglamento de cobranza "
    "(Tarifario de Tasas), potenciado por el impulso a tablas tarifarias (`0,11`) y la expansión `chunkIndex ± 1`, ocupó "
    "`5/8` ranuras en `#12`, `3/8` en `#11`, `2/8` en `#15` y `1/8` en `#13`, desplazando fuera del Top-8 a los Artículos 15° "
    "y 17° en `#13` y a los Artículos 19° y 20° en `#15`, lo que demuestra un desbalance de granularidad intra-documento antes "
    "que un fallo del enrutamiento ToC o del índice híbrido."
)


# ---------------------------------------------------------------------------
# 4. Especificaciones de Tablas 13..17 y Figuras 8..11
# ---------------------------------------------------------------------------
TABLES_SPEC: dict[str, dict] = {
    "Tabla 13": {
        "num": "Tabla 13",
        "bm": "_RefTab13",
        "title": "Progresión experimental comparativa en dos fases: exploratoria histórica (Tandas 1 a 4) y oficial bajo juez ciego independiente gpt-6.2-astra (Tandas 5 a 10)",
        "headers": [
            "Tanda (Fase)",
            "Condición experimental y modelos evaluados",
            "Gemma-4 FT",
            "Sipán-STAIR RAG",
            "Latencia FT / RAG",
            "Hallazgo metodológico clave",
        ],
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
                "Resultado oficial vigente en Dev (N = 50): 90,0% útiles y 90,62% multiturno (0 fallos I).",
            ],
        ],
        "widths_cm": [1.8, 3.6, 2.0, 2.1, 1.9, 3.6],
        "bold_last": True,
        "compact": True,
        "source": (
            "*Fuente:* Matriz consolidada de ejecuciones `tanda_1` a `tanda_10` en el repositorio del benchmark, auditada "
            "bajo protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* (Gu et al., 2026; Microsoft, 2026; "
            "Studer et al., 2021; Zheng et al., 2023)."
        ),
    },
    "Tabla 14": {
        "num": "Tabla 14",
        "bm": "_RefTab14",
        "title": "Ablación experimental de tres vías en validación iterativa (Dev Set, N = 50): Gemma-4 Fine-Tuned, Control Zero-Shot sobre gemini-4-hydrogen y Sipán-STAIR RAG bajo juez ciego gpt-6.2-astra",
        "headers": [
            "Dimensión, módulo o tipo de turno",
            "Gemma-4 Fine-Tuned (LoRA)",
            "Control: gemini-4-hydrogen (Sin RAG)",
            "Sipán-STAIR RAG (gemini-4-hydrogen)",
            "Aporte neto RAG vs. Control (ceteris paribus)",
        ],
        "rows": [
            [
                "Exactitud fáctica global (N = 50)",
                "2,00% (0 C / 2 P / 48 I)",
                "11,00% (1 C / 9 P / 40 I)",
                "77,00% (32 C / 13 P / 5 I)",
                "+66,00 pp (7x vs. Control; +75,00 pp vs. FT)",
            ],
            [
                "Respuestas útiles (C + P)",
                "4,0% (2 / 50 respuestas)",
                "20,0% (10 / 50 respuestas)",
                "90,0% (45 / 50 respuestas)",
                "+70,0 pp (+86,0 pp vs. FT)",
            ],
            [
                "Alucinaciones explícitas detectadas",
                "96,0% (48 / 50 casos)",
                "60,0% (30 / 50 casos)",
                "8,0% (4 / 50 casos)",
                "-52,0 pp (-26 casos; -86,7% relativo)",
            ],
            [
                "Cobertura de citas verificables",
                "0,0% (0 / 50 respuestas)",
                "0,0% (0 / 50 respuestas)",
                "100,0% (50 / 50; 8 citas/caso)",
                "+100,0 pp con trazabilidad normativa",
            ],
            [
                "Latencia media por consulta",
                "11,28 s (mediana 11,39 s; DE 1,88 s)",
                "6,29 s (sin búsqueda ni citas)",
                "12,46 s (mediana 12,74 s; DE 2,29 s)",
                "+6,17 s por recuperación híbrida (+1,18 s vs. FT)",
            ],
            [
                "Módulo: Normativa y Trámites (n = 6)",
                "0,00%",
                "16,67%",
                "100,00% (6 C / 0 P / 0 I)",
                "+83,33 pp netos (sin fallos ni omisiones)",
            ],
            [
                "Módulo: Pagos y Cobranzas (n = 12)",
                "4,17%",
                "8,33%",
                "79,17% (8 C / 3 P / 1 I)",
                "+70,83 pp netos de fidelidad tarifaria",
            ],
            [
                "Módulo: Campus Virtual y Aprendizaje (n = 14)",
                "0,00%",
                "14,29%",
                "75,00% (9 C / 3 P / 2 I)",
                "+60,71 pp netos en guías de interfaz",
            ],
            [
                "Módulo: Matrícula y Registros (n = 10)",
                "5,00%",
                "10,00%",
                "75,00% (6 C / 3 P / 1 I)",
                "+65,00 pp netos en reglas y cronogramas",
            ],
            [
                "Módulo: Biblioteca Virtual (n = 8)",
                "0,00%",
                "6,25%",
                "62,50% (3 C / 4 P / 1 I)",
                "+56,25 pp netos sobre el control",
            ],
            [
                "Turno: Monoturno (n = 34)",
                "1,47%",
                "11,76%",
                "70,59% (19 C / 10 P / 5 I)",
                "+58,82 pp en consulta directa",
            ],
            [
                "Turno: Multiturno (n = 16)",
                "3,12%",
                "9,38%",
                "90,62% (13 C / 3 P / 0 I)",
                "+81,25 pp netos (0 fallos incorrectos)",
            ],
        ],
        "widths_cm": [3.4, 2.7, 2.9, 3.2, 2.8],
        "bold_last": False,
        "compact": True,
        "source": (
            "*Fuente:* Registros JSON auditados de `tanda_10` y `ablacion_zeroshot` bajo juez ciego `gpt-6.2-astra` "
            "(Gu et al., 2026; Microsoft, 2026; Zheng et al., 2023)."
        ),
    },
    "Tabla 15": {
        "num": "Tabla 15",
        "bm": "_RefTab15",
        "title": "Resultados de la validación ciega final fuera de muestra (Held-Out Set, N = 25): comparación de tres vías bajo Sipán-STAIR congelado y juez ciego gpt-6.2-astra",
        "headers": [
            "Dimensión, módulo o tipo de turno",
            "Gemma-4 Fine-Tuned (LoRA)",
            "Control: gemini-4-hydrogen (Sin RAG)",
            "Sipán-STAIR RAG (congelado)",
            "Aporte neto RAG vs. Control (ceteris paribus)",
        ],
        "rows": [
            [
                "Exactitud fáctica global (N = 25)",
                "2,00% (0 C / 1 P / 24 I)",
                "8,00% (1 C / 2 P / 22 I)",
                "68,00% (13 C / 8 P / 4 I)",
                "+60,00 pp (8,5x vs. Control; +66,00 pp vs. FT)",
            ],
            [
                "Respuestas útiles (C + P)",
                "4,0% (1 / 25 casos)",
                "12,0% (3 / 25 casos)",
                "84,0% (21 / 25 casos)",
                "+72,0 pp (+80,0 pp vs. FT)",
            ],
            [
                "Alucinaciones explícitas detectadas",
                "96,0% (24 / 25 casos)",
                "44,0% (11 / 25 casos)",
                "16,0% (4 / 25 casos)",
                "-28,0 pp (-7 casos; -63,6% relativo)",
            ],
            [
                "Cobertura de citas verificables",
                "0,0% (0 / 25 casos)",
                "0,0% (0 / 25 casos)",
                "100,0% (25 / 25; 8 citas/caso)",
                "+100,0 pp con trazabilidad oficial",
            ],
            [
                "Latencia media por consulta",
                "12,06 s",
                "5,96 s",
                "12,63 s",
                "+6,67 s por recuperación híbrida (+0,57 s vs. FT)",
            ],
            [
                "Módulo: Matrícula y Registros (n = 5)",
                "10,00%",
                "0,00%",
                "80,00%",
                "+80,00 pp (0,00% en Zero-Shot)",
            ],
            [
                "Módulo: Campus Virtual y Aprendizaje (n = 5)",
                "0,00%",
                "30,00%",
                "80,00%",
                "+50,00 pp sobre el control",
            ],
            [
                "Módulo: Normativa y Trámites (n = 5)",
                "0,00%",
                "0,00%",
                "80,00%",
                "+80,00 pp (0,00% en Zero-Shot y FT)",
            ],
            [
                "Módulo: Biblioteca Virtual (n = 5)",
                "0,00%",
                "10,00%",
                "70,00%",
                "+60,00 pp sobre el control",
            ],
            [
                "Módulo: Pagos y Cobranzas (n = 5)",
                "0,00%",
                "0,00%",
                "30,00%",
                "+30,00 pp (fallos #12, #13 y #15 sin reajuste)",
            ],
            [
                "Turno: Monoturno (n = 17)",
                "0,00%",
                "11,76%",
                "61,76%",
                "+50,00 pp en pregunta directa inédita",
            ],
            [
                "Turno: Multiturno (n = 8)",
                "6,25%",
                "0,00%",
                "81,25%",
                "+81,25 pp (0,00% en Zero-Shot sin RAG)",
            ],
        ],
        "widths_cm": [3.4, 2.7, 2.9, 3.2, 2.8],
        "bold_last": False,
        "compact": True,
        "source": (
            "*Fuente:* Corrida única ciega sobre `benchmark_heldout_25.jsonl` (`N = 25` preguntas vírgenes con Jaccard ≤ 0,238 "
            "y *Ground Truth verbatim*), arbitrada por `gpt-6.2-astra` (Gu et al., 2026; Microsoft, 2026; Studer et al., 2021)."
        ),
    },
    "Tabla 16": {
        "num": "Tabla 16",
        "bm": "_RefTab16",
        "title": "Contraste de generalización fuera de muestra entre el conjunto de validación iterativa (Dev, N = 50) y el conjunto ciego final Held-Out (N = 25)",
        "headers": [
            "Configuración evaluada",
            "Dev/Validation Set (N = 50)",
            "Held-Out Blind Test Set (N = 25)",
            "Variación (Δ) e interpretación metodológica",
        ],
        "rows": [
            [
                "Rama A: Gemma-4 Fine-Tuned (LoRA)",
                "2,00%",
                "2,00%",
                "0,00 pp (incapacidad persistente ante hechos no vistos)",
            ],
            [
                "Control: gemini-4-hydrogen (Sin RAG)",
                "11,00%",
                "8,00%",
                "-3,00 pp (0,00% en normativa, pagos y matrícula)",
            ],
            [
                "Rama B: Sipán-STAIR RAG (gemini-4-hydrogen)",
                "77,00%",
                "68,00%",
                "-9,00 pp (sesgo optimista acotado bajo Ground Truth verbatim)",
            ],
            [
                "Aporte causal neto RAG (ceteris paribus)",
                "+66,00 pp (88,0% de brecha)",
                "+60,00 pp (90,9% de brecha)",
                "-6,00 pp (alta estabilidad de generalización fuera de muestra)",
            ],
        ],
        "widths_cm": [4.2, 2.8, 3.0, 5.0],
        "bold_last": True,
        "compact": False,
        "source": (
            "*Fuente:* Contraste pareado entre `INFORME_ABLACION_CETERIS_PARIBUS.md` (`N = 50`) e `INFORME_HELDOUT_CIEGO.md` "
            "(`N = 25`) sobre Sipán-STAIR congelado en `tanda_10` (Studer et al., 2021)."
        ),
    },
    "Tabla 17": {
        "num": "Tabla 17",
        "bm": "_RefTab17",
        "title": "Métricas de recuperación documental (IR) de Sipán-STAIR RAG en validación iterativa (N = 50) y prueba ciega final held-out (N = 25)",
        "headers": [
            "Métrica de recuperación documental",
            "Validación iterativa (Dev, N = 50)",
            "Prueba ciega final (Held-Out, N = 25)",
            "Interpretación técnica",
        ],
        "rows": [
            [
                "Document HitRate@1 (Hit@1 / P@1)",
                "80,00% (40 / 50)",
                "84,00% (21 / 25)",
                "Más de 4 de cada 5 consultas aciertan la fuente en el puesto 1.",
            ],
            [
                "Document HitRate@3 (Hit@3)",
                "92,00% (46 / 50)",
                "96,00% (24 / 25)",
                "Cobertura casi total dentro de los tres primeros resultados.",
            ],
            [
                "Document HitRate@5 (Hit@5)",
                "98,00% (49 / 50)",
                "100,00% (25 / 25)",
                "Cero fallos de alcance documental en Top-5 del Held-Out.",
            ],
            [
                "Document Recall@8 (DocRecall@8)",
                "1,0000 (100,00%)",
                "1,0000 (100,00%)",
                "Recupera el 100% de las fuentes esperadas (incluye 3/3 multi-doc).",
            ],
            [
                "Document MRR@8",
                "0,8708",
                "0,9033",
                "Rango promedio del primer acierto cercano al puesto 1,1.",
            ],
            [
                "Document nDCG@8",
                "0,9026",
                "0,9284",
                "Ordenamiento jerárquico altamente concentrado en el tope del ranking.",
            ],
            [
                "Chunk Precision@3 (P@3)",
                "0,7133",
                "0,7867",
                "Entre 2,1 y 2,4 de los tres primeros fragmentos provienen del documento objetivo.",
            ],
            [
                "Chunk Precision@5 (P@5)",
                "0,5240",
                "0,6320",
                "Transición controlada hacia fragmentos complementarios.",
            ],
            [
                "Chunk Precision@8 (P@8)",
                "0,4025",
                "0,5200",
                "Supera el techo inicial 0,3750 por expansión chunkIndex ± 1 y casos multi-doc.",
            ],
        ],
        "widths_cm": [3.8, 3.0, 3.2, 5.0],
        "bold_last": False,
        "compact": True,
        "source": (
            "*Fuente:* Auditoría determinista sin re-inferencia sobre las 8 citas ordenadas registradas en "
            "`run_sipan_stair_rag.json` de `tanda_10` (`N = 50`) y `heldout_ciego` (`N = 25`), contrastadas contra "
            "`data.jsonl` y los 13 manuales oficiales (Kumar et al., 2026; Manning et al., 2008)."
        ),
    },
}

FIGURES_SPEC: dict[str, dict] = {
    "Figura 8": {
        "num": "Figura 8",
        "bm": "_RefFig8",
        "title": "Comparativa de exactitud fáctica porcentual de tres vías por módulo temático en validación iterativa (Dev Set, N = 50)",
        "rel_path": "figures/figura_8_ablacion_exactitud_3vias.png",
        "width_cm": 15.0,
        "note": (
            "*Nota.* Ablación *ceteris paribus* de tres vías en validación iterativa (`N = 50`): Gemma-4 Fine-Tuned (`2,00%`), "
            "Control *Zero-Shot* sobre `gemini-4-hydrogen` (`11,00%`) y Sipán-STAIR RAG (`77,00%`; aporte causal neto de `+66,00` "
            "puntos porcentuales), arbitrados a ciegas por `gpt-6.2-astra` (Gu et al., 2026; Zheng et al., 2023)."
        ),
    },
    "Figura 9": {
        "num": "Figura 9",
        "bm": "_RefFig9",
        "title": "Comparativa de latencia media de inferencia de tres vías por módulo temático en validación iterativa (Dev Set, segundos)",
        "rel_path": "figures/figura_9_ablacion_latencia_3vias.png",
        "width_cm": 15.0,
        "note": (
            "*Nota.* Distribución de latencia extremo a extremo en segundos durante la validación iterativa (`N = 50`): "
            "Control *Zero-Shot* (`6,29 s`), Gemma-4 Fine-Tuned (`11,28 s`) y Sipán-STAIR RAG (`12,46 s`)."
        ),
    },
    "Figura 10": {
        "num": "Figura 10",
        "bm": "_RefFig10",
        "title": "Comparativa de exactitud fáctica porcentual de tres vías por módulo temático en la prueba ciega final fuera de muestra (Held-Out Set, N = 25)",
        "rel_path": "figures/figura_10_heldout_exactitud_3vias.png",
        "width_cm": 15.0,
        "note": (
            "*Nota.* Corrida única ciega fuera de muestra (`N = 25` consultas inéditas con Jaccard ≤ 0,238 y *Ground Truth verbatim*): "
            "Gemma-4 Fine-Tuned (`2,00%`), Control *Zero-Shot* (`8,00%`) y Sipán-STAIR RAG congelado (`68,00%`; aporte causal neto "
            "de `+60,00` puntos porcentuales) evaluados por `gpt-6.2-astra` (Gu et al., 2026; Studer et al., 2021)."
        ),
    },
    "Figura 11": {
        "num": "Figura 11",
        "bm": "_RefFig11",
        "title": "Comparativa de latencia media de inferencia de tres vías por módulo temático en la prueba ciega final fuera de muestra (Held-Out Set, segundos)",
        "rel_path": "figures/figura_11_heldout_latencia_3vias.png",
        "width_cm": 15.0,
        "note": (
            "*Nota.* Latencia media extremo a extremo en segundos durante la prueba ciega final *held-out* (`N = 25`): "
            "Control *Zero-Shot* (`5,96 s`), Gemma-4 Fine-Tuned (`12,06 s`) y Sipán-STAIR RAG congelado (`12,63 s`)."
        ),
    },
}


# ---------------------------------------------------------------------------
# 5. Validación previa (Preflight)
# ---------------------------------------------------------------------------
def preflight() -> None:
    """Valida reglas gramaticales, APA 7, ausencia de '$' en DOCX, y existencia de figuras."""
    all_texts: list[str] = [
        HEAD_452_NEW,
        HEAD_453_NEW,
        HEAD_454_NEW,
        HEAD_455_NEW,
        HEAD_456_NEW,
        HEAD_ANEXOF_NEW,
        P452_EVOL_MD,
        P452_EVOL2_MD,
        P452_3WAY_MD,
        P452_DECOMP_MD,
        P452_QUAL_MD,
        P452_SFT_MD,
        P453_PROTO_MD,
        P453_RES_MD,
        P453_GEN_MD,
        P453_QUAL_MD,
        P453_IR1_MD,
        P453_IR2_MD,
    ]
    for _, nmd, _, ndocx, _ in [(x[0], x[2], x[1], x[4], x[3]) for x in SPAN_UPDATES]:
        all_texts.extend([nmd, ndocx])
    for desc, _, _, _, _, new_t in TABLE_CELL_PATCHES:
        all_texts.append(new_t)
    all_texts.extend(TABLA4_SPEC["headers"])
    for r in TABLA4_SPEC["rows"]:
        all_texts.extend(r)
    for spec in TABLES_SPEC.values():
        all_texts.extend([spec["num"], spec["title"], spec["source"]] + spec["headers"])
        for r in spec["rows"]:
            all_texts.extend(r)
    for spec in FIGURES_SPEC.values():
        all_texts.extend([spec["num"], spec["title"], spec["note"]])
        fig_path = BASE_DIR / spec["rel_path"]
        assert fig_path.exists(), f"Falta imagen 300 DPI: {fig_path}"
    assert (FIG_DIR / "figura_10_evolucion_tandas_5_10.png").exists(), "Falta imagen Figura 12"

    # Revisar ausencia total de '$' en bloques destinados al .docx (B1 en MD usa $N = 50$ legítimo de LaTeX)
    docx_only_blocks = list(all_texts)
    for lbl, _, nmd, _, _ in SPAN_UPDATES:
        if lbl == "B1: 2.2.2.2.a" and nmd in docx_only_blocks:
            docx_only_blocks.remove(nmd)

    for idx, blk in enumerate(docx_only_blocks):
        assert "$" not in blk, f"'$' prohibido en bloque DOCX {idx}: {blk[:100]}"

    for idx, blk in enumerate(all_texts):
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma de Oxford detectada en bloque {idx}: {oxford} -> {plain[:120]}"
        assert "—" not in plain, f"Em-dash detectado en bloque {idx}: {plain[:100]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}: {plain[:100]}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "INV_US1556418", "vps-0a7f", "15.204"):
            assert bad not in plain, f"Término prohibido {bad!r} en bloque {idx}: {plain[:100]}"

    print("[PREFLIGHT OK] 0 comas Oxford, 0 em-dashes, 0 '$', 0 citas numéricas, 0 filtraciones y figuras 300 DPI listas.")


# ---------------------------------------------------------------------------
# 6. Utilidades DOCX
# ---------------------------------------------------------------------------
def _replace_tabla4_docx(doc: docx.Document) -> None:
    """Reemplaza Tabla 4 en DOCX por su versión ampliada de 6 columnas (incluyendo Held-Out 25)."""
    old_tbl = doc.tables[3]
    assert old_tbl.rows[0].cells[0].text.strip() == "Módulo temático", "Tabla[3] no es Tabla 4"
    new_tbl = cap4_base.build_apa_table_docx(
        doc,
        TABLA4_SPEC["headers"],
        TABLA4_SPEC["rows"],
        TABLA4_SPEC["widths_cm"],
        bold_last_row=True,
        compact_table=True,
    )
    old_tbl._tbl.addprevious(new_tbl._tbl)
    old_tbl._tbl.getparent().remove(old_tbl._tbl)
    print("[OK DOCX] Tabla 4 ampliada a 6 columnas (+ Held-Out 25)")


def _patch_table_cell_text(cell, old_text: str, new_text: str, desc: str) -> None:
    """Reemplaza texto de celda preservando formato tipográfico APA Times New Roman 10pt."""
    assert cell.text.strip() == old_text, f"{desc}: texto no coincide.\nActual: {cell.text.strip()!r}\nEsperado: {old_text!r}"
    p = cell.paragraphs[0]
    for extra_p in list(cell.paragraphs[1:]):
        extra_p._p.getparent().remove(extra_p._p)
    pPr = p._p.find(qn("w:pPr"))
    rPr = p.runs[0]._r.find(qn("w:rPr")) if p.runs else None
    for child in list(p._p):
        if child is not pPr:
            p._p.remove(child)
    r = p.add_run(new_text)
    if rPr is not None:
        r._r.insert(0, copy.deepcopy(rPr))
    print(f"[OK DOCX] {desc}")


def _patch_tabla20_r3_linebreak(doc: docx.Document) -> None:
    """Inserta salto de línea explícito antes de benchmark_test_50.jsonl en Tabla 20 fila #3 (Causa raíz)."""
    tbl20 = doc.tables[19]
    assert tbl20.rows[3].cells[0].text.strip() == "3", "Tabla[19] fila 3 no es '#3'"
    cell = tbl20.rows[3].cells[2]
    target = "al construir benchmark_test_50.jsonl y omitía"
    assert target in cell.text, f"Tabla 20 R3C2 no contiene '{target}'"
    updated = cell.text.replace(target, "al construir\nbenchmark_test_50.jsonl y omitía", 1)
    p = cell.paragraphs[0]
    rPr = p.runs[0]._r.find(qn("w:rPr")) if p.runs else None
    pPr = p._p.find(qn("w:pPr"))
    for child in list(p._p):
        if child is not pPr:
            p._p.remove(child)
    lines = updated.split("\n")
    for li, ln in enumerate(lines):
        if li > 0:
            r_br = OxmlElement("w:r")
            if rPr is not None:
                r_br.append(copy.deepcopy(rPr))
            r_br.append(OxmlElement("w:br"))
            p._p.append(r_br)
        r = p.add_run(ln)
        if rPr is not None:
            r._r.insert(0, copy.deepcopy(rPr))
    print("[OK DOCX] Salto de línea aplicado en Tabla 20 fila #3 antes de benchmark_test_50.jsonl")


def _rename_label_and_bm(doc: docx.Document, old_label: str, old_bm: str, new_label: str, new_bm: str) -> None:
    """Renombra etiqueta 'Tabla X' / 'Figura Y' y su marcador w:bookmarkStart en el cuerpo."""
    hits = [i for i, p in enumerate(doc.paragraphs) if p.text.strip() == old_label and p.style.name == "Normal" and i > 100]
    assert len(hits) == 1, f"Etiqueta '{old_label}' esperada 1 vez en cuerpo, halladas={len(hits)}"
    p = doc.paragraphs[hits[0]]
    p.runs[0].text = new_label
    for r in p.runs[1:]:
        r.text = ""
    bm_hits = 0
    for bs in p._p.findall(f".//{{{W_NS}}}bookmarkStart"):
        if bs.get(qn("w:name")) == old_bm:
            bs.set(qn("w:name"), new_bm)
            bm_hits += 1
    assert bm_hits == 1, f"Bookmark '{old_bm}' esperado 1 vez en '{old_label}', hallados={bm_hits}"


def _insert_table_block(doc: docx.Document, anchor_next_p, spec: dict, bm_id: int) -> None:
    """Inserta una tabla APA 7 completa con su marcador antes de `anchor_next_p`."""
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6)
    p_num.paragraph_format.space_after = Pt(1)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    cap4_base.wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    tbl = cap4_base.build_apa_table_docx(
        doc,
        spec["headers"],
        spec["rows"],
        spec["widths_cm"],
        bold_last_row=spec["bold_last"],
        compact_table=spec["compact"],
    )
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(3)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    cap4_base.add_formatted_runs(p_src, spec["source"].replace("`", ""), font_size_pt=10.0)


def _insert_figure_block(doc: docx.Document, anchor_next_p, spec: dict, bm_id: int) -> None:
    """Inserta una figura APA 7 a 300 DPI con su marcador antes de `anchor_next_p`."""
    fig_path = BASE_DIR / spec["rel_path"]
    assert fig_path.exists(), f"Falta imagen: {fig_path}"

    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    cap4_base.wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    p_img = anchor_next_p.insert_paragraph_before("")
    p_img.style = doc.styles["Normal"]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fig_path), width=Cm(spec["width_cm"]))

    p_note = anchor_next_p.insert_paragraph_before("")
    p_note.style = doc.styles["Normal"]
    p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(8)
    p_note.paragraph_format.line_spacing = 1.15
    cap4_base.add_formatted_runs(p_note, spec["note"].replace("`", ""), font_size_pt=10.0)


def _insert_body_para(anchor_next_p, markup_md: str) -> None:
    """Inserta párrafo de cuerpo APA 7 en Cap. 4 sin negritas inline ni comillas invertidas."""
    p = anchor_next_p.insert_paragraph_before("")
    cap4_base.style_body_para(p)
    cap4_base.add_formatted_runs(p, markup_md.replace("`", ""), font_size_pt=12.0)


def _update_sdt_toc_docx(doc: docx.Document) -> None:
    """Actualiza títulos desplazados en la Tabla de Contenido nativa SDT e inserta 4.5.3."""
    sdts = doc.element.body.findall(qn("w:sdt"))
    assert len(sdts) == 1, f"Se esperaba exactamente 1 SDT TOC en DOCX, hallados={len(sdts)}"
    sdt = sdts[0]

    def set_sdt_title(prefix_match: str, new_title: str, new_page: str | None = None) -> tuple[OxmlElement, str]:
        for p in sdt.findall(f".//{{{W_NS}}}p"):
            txt = "".join(t.text or "" for t in p.findall(f".//{{{W_NS}}}t"))
            if txt.startswith(prefix_match):
                hl = p.find(qn("w:hyperlink"))
                assert hl is not None, f"SDT '{prefix_match}' sin w:hyperlink"
                anchor = hl.get(qn("w:anchor"), "")
                ts = hl.findall(f".//{{{W_NS}}}t")
                # El primer w:t con texto largo es el título; el último w:t numérico es la página cacheada
                title_t = next((t for t in ts if t.text and t.text.startswith(prefix_match)), None)
                assert title_t is not None, f"No se halló w:t de título en SDT '{prefix_match}'"
                title_t.text = new_title
                if new_page is not None:
                    page_t = ts[-1]
                    if page_t is not title_t and (page_t.text or "").strip().isdigit():
                        page_t.text = new_page
                return p, anchor
        raise AssertionError(f"No se encontró entrada '{prefix_match}' en SDT TOC")

    # Orden inverso para evitar colisiones
    set_sdt_title("4.5.5.", HEAD_456_NEW, "128")
    set_sdt_title("4.5.4.", HEAD_455_NEW, "126")
    p_454, old_anchor_454 = set_sdt_title("4.5.3.", HEAD_454_NEW, "121")
    set_sdt_title("4.5.2.", HEAD_452_NEW, "106")
    set_sdt_title("Anexo F.", HEAD_ANEXOF_NEW)

    # Clonar entrada de 4.5.4 para insertar 4.5.3 Held-Out justo antes
    p_453 = copy.deepcopy(p_454)
    hl_453 = p_453.find(qn("w:hyperlink"))
    assert hl_453 is not None
    hl_453.set(qn("w:anchor"), TOC_453_NEW_ANCHOR)
    for instr in hl_453.findall(f".//{{{W_NS}}}instrText"):
        if instr.text and old_anchor_454 in instr.text:
            instr.text = instr.text.replace(old_anchor_454, TOC_453_NEW_ANCHOR)
    ts_453 = hl_453.findall(f".//{{{W_NS}}}t")
    title_t_453 = next(t for t in ts_453 if t.text and t.text.startswith("4.5.4."))
    title_t_453.text = HEAD_453_NEW
    if ts_453[-1] is not title_t_453 and (ts_453[-1].text or "").strip().isdigit():
        ts_453[-1].text = "112"
    p_454.addprevious(p_453)
    print("[OK DOCX] SDT Tabla de contenido actualizada (4.5.2, nueva 4.5.3, 4.5.4..4.5.6 y Anexo F)")


def _rebuild_figure_and_table_indexes_docx(doc: docx.Document) -> None:
    """Reconstruye Índice de figuras (1–12) e Índice de tablas (1–20) con campos PAGEREF."""
    # --- 1) Índice de figuras (Figura 1..12) ---
    fig_idx_hits = [i for i, p in enumerate(doc.paragraphs[:75]) if p.text.strip().startswith("Figura 1:")]
    assert len(fig_idx_hits) == 1, f"Inicio Índice de figuras inesperado: {fig_idx_hits}"
    f_start = fig_idx_hits[0]
    f_end = next(i for i in range(f_start, 75) if doc.paragraphs[i].text.strip() == "Índice de tablas")
    old_fig_ps = [doc.paragraphs[k] for k in range(f_start, f_end) if doc.paragraphs[k].text.strip().startswith("Figura ")]
    anchor_fig_after = old_fig_ps[-1]._p.getnext()
    assert anchor_fig_after is not None

    fig_cached_pages = {
        "Figura 1": "70",
        "Figura 2": "88",
        "Figura 3": "89",
        "Figura 4": "97",
        "Figura 5": "99",
        "Figura 6": "100",
        "Figura 7": "101",
        "Figura 8": "109",
        "Figura 9": "110",
        "Figura 10": "114",
        "Figura 11": "116",
        "Figura 12": "123",
    }
    fig_titles: list[tuple[str, str, str, str]] = []
    for n in range(1, 13):
        lbl = f"Figura {n}"
        b_idx = next(i for i, p in enumerate(doc.paragraphs) if i > 100 and p.style.name == "Normal" and p.text.strip() == lbl)
        title = doc.paragraphs[b_idx + 1].text.strip()
        fig_titles.append((lbl, title, f"_RefFig{n}", fig_cached_pages[lbl]))

    for p in old_fig_ps:
        p._p.getparent().remove(p._p)
    for lbl, title, bm, pg in fig_titles:
        new_p = cap4_base.make_index_pageref_para(doc, f"{lbl}: {title}", bm, pg)
        anchor_fig_after.addprevious(new_p._p)
    print("[OK DOCX] Índice de figuras actualizado (Figura 1 a Figura 12 con PAGEREF)")

    # --- 2) Índice de tablas (Tabla 1..20) ---
    tab_idx_hits = [i for i, p in enumerate(doc.paragraphs[:85]) if p.text.strip().startswith("Tabla 1:")]
    assert len(tab_idx_hits) == 1, f"Inicio Índice de tablas inesperado: {tab_idx_hits}"
    t_start = tab_idx_hits[0]
    t_end = next(i for i in range(t_start, 100) if doc.paragraphs[i].text.strip() == "1. INTRODUCCIÓN")
    old_tab_ps = [doc.paragraphs[k] for k in range(t_start, t_end) if doc.paragraphs[k].text.strip().startswith("Tabla ")]
    anchor_tab_after = old_tab_ps[-1]._p.getnext()
    assert anchor_tab_after is not None

    tab_cached_pages = {
        "Tabla 1": "60",
        "Tabla 2": "66",
        "Tabla 3": "71",
        "Tabla 4": "74",
        "Tabla 5": "79",
        "Tabla 6": "83",
        "Tabla 7": "85",
        "Tabla 8": "86",
        "Tabla 9": "87",
        "Tabla 10": "92",
        "Tabla 11": "96",
        "Tabla 12": "99",
        "Tabla 13": "106",
        "Tabla 14": "108",
        "Tabla 15": "113",
        "Tabla 16": "115",
        "Tabla 17": "118",
        "Tabla 18": "121",
        "Tabla 19": "122",
        "Tabla 20": "123",
    }
    tab_titles: list[tuple[str, str, str, str]] = []
    for n in range(1, 21):
        lbl = f"Tabla {n}"
        b_idx = next(i for i, p in enumerate(doc.paragraphs) if i > 100 and p.style.name == "Normal" and p.text.strip() == lbl)
        title = doc.paragraphs[b_idx + 1].text.strip()
        tab_titles.append((lbl, title, f"_RefTab{n}", tab_cached_pages[lbl]))

    for p in old_tab_ps:
        p._p.getparent().remove(p._p)
    for lbl, title, bm, pg in tab_titles:
        new_p = cap4_base.make_index_pageref_para(doc, f"{lbl}: {title}", bm, pg)
        anchor_tab_after.addprevious(new_p._p)
    print("[OK DOCX] Índice de tablas actualizado (Tabla 1 a Tabla 20 con PAGEREF)")


# ---------------------------------------------------------------------------
# 7. Utilidades Markdown (TESIS.md)
# ---------------------------------------------------------------------------
def _render_md_table(spec: dict) -> str:
    return (
        f"**{spec['num']}**  \n"
        f"*{spec['title']}*\n\n"
        f"{cap4_base.md_table(spec['headers'], spec['rows'])}\n"
        f"{spec['source']}"
    )


def _render_md_figure(spec: dict) -> str:
    return (
        f"**{spec['num']}**  \n"
        f"*{spec['title']}*\n\n"
        f"![{spec['title']}]({spec['rel_path']})\n\n"
        f"{spec['note']}"
    )


def _build_md_452_453_block() -> str:
    """Construye el bloque Markdown completo de 4.5.2 y 4.5.3 para TESIS.md."""
    parts = [
        f"### {HEAD_452_NEW}",
        P452_EVOL_MD,
        P452_EVOL2_MD,
        _render_md_table(TABLES_SPEC["Tabla 13"]),
        P452_3WAY_MD,
        P452_DECOMP_MD,
        _render_md_table(TABLES_SPEC["Tabla 14"]),
        _render_md_figure(FIGURES_SPEC["Figura 8"]),
        P452_QUAL_MD,
        _render_md_figure(FIGURES_SPEC["Figura 9"]),
        P452_SFT_MD,
        f"### {HEAD_453_NEW}",
        P453_PROTO_MD,
        P453_RES_MD,
        _render_md_table(TABLES_SPEC["Tabla 15"]),
        _render_md_figure(FIGURES_SPEC["Figura 10"]),
        P453_GEN_MD,
        _render_md_table(TABLES_SPEC["Tabla 16"]),
        _render_md_figure(FIGURES_SPEC["Figura 11"]),
        P453_QUAL_MD,
        P453_IR1_MD,
        _render_md_table(TABLES_SPEC["Tabla 17"]),
        P453_IR2_MD,
    ]
    return "\n\n".join(parts)


def apply_markdown(md_text: str) -> str:
    """Aplica todas las modificaciones sincronizadas sobre TESIS.md."""
    # 1. Reemplazos puntuales de Grupos A, B y C
    for lbl, old_md, new_md, _, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"MD {lbl}: esperado 1x -> {old_md[:80]!r}"
        md_text = md_text.replace(old_md, new_md, 1)

    # 2. Tabla 4 en MD (6 columnas)
    t4_old_hdr = "| Módulo temático | Documentos oficiales seleccionados (vigencia) | Docs | Dataset ShareGPT (Mono / Multi) | Validación Dev (50) |"
    t4_end_mark = "\n\n*Fuente:* Elaboración propia a partir del acervo normativo público de la institución bajo estudio"
    i_t4 = md_text.index(t4_old_hdr)
    j_t4 = md_text.index(t4_end_mark, i_t4)
    new_t4_md = cap4_base.md_table(TABLA4_SPEC["headers"], TABLA4_SPEC["rows"]).rstrip("\n")
    md_text = md_text[:i_t4] + new_t4_md + md_text[j_t4:]

    # 3. Celdas de Tablas 2, 3, 5 y 10 en MD
    for desc, _, _, _, old_t, new_t in TABLE_CELL_PATCHES:
        assert md_text.count(old_t) == 1, f"MD {desc}: esperado 1x -> {old_t[:80]!r}"
        md_text = md_text.replace(old_t, new_t, 1)

    # 4. Desplazar 4.5.3..4.5.5 y Tablas 16..18 / Figura 10 en orden inverso (cuerpo y Anexo F) antes de insertar 4.5.2/4.5.3
    md_replacements_order = [
        (f"### {HEAD_455_OLD}", f"### {HEAD_456_NEW}"),
        (
            f"[Redacción correspondiente a {HEAD_455_OLD}]",
            f"[Redacción correspondiente a {HEAD_456_NEW}]",
        ),
        (f"### {HEAD_454_OLD}", f"### {HEAD_455_NEW}"),
        (
            f"[Redacción correspondiente a {HEAD_454_OLD}]",
            f"[Redacción correspondiente a {HEAD_455_NEW}]",
        ),
        (f"### {HEAD_453_OLD}", f"### {HEAD_454_NEW}"),
        (
            "Tal como muestran las Tablas 16 y 17, ambos juicios",
            "Tal como muestran las Tablas 18 y 19, ambos juicios",
        ),
        ("resumidas en la Tabla 18),", "resumidas en la Tabla 20),"),
        ("ver Figura 10).", "ver Figura 12)."),
        ("**Tabla 18**", "**Tabla 20**"),
        ("**Tabla 17**", "**Tabla 19**"),
        ("**Tabla 16**", "**Tabla 18**"),
        ("**Figura 10**", "**Figura 12**"),
        (f"## {HEAD_ANEXOF_OLD}", f"## {HEAD_ANEXOF_NEW}"),
        (
            f"[Redacción correspondiente a {HEAD_ANEXOF_OLD}]",
            f"[Redacción correspondiente a {HEAD_ANEXOF_NEW}]",
        ),
    ]
    for old_s, new_s in md_replacements_order:
        assert md_text.count(old_s) == 1, f"MD shift esperado 1x: {old_s!r} (count={md_text.count(old_s)})"
        md_text = md_text.replace(old_s, new_s, 1)

    # 5. Bloque 4.5.2 .. antes de 4.5.4 (ex 4.5.3) en MD
    m_452 = f"### {HEAD_452_OLD}"
    m_454_new = f"### {HEAD_454_NEW}"
    i_452 = md_text.index(m_452)
    i_454 = md_text.index(m_454_new)
    assert i_452 < i_454
    md_text = md_text[:i_452] + _build_md_452_453_block() + "\n\n" + md_text[i_454:]

    # 6. Actualizar Tabla de contenido en TESIS.md
    toc_old = (
        f"| {HEAD_452_OLD} | 131 |\n"
        f"| {HEAD_453_OLD} | 134 |\n"
        f"| {HEAD_454_OLD} | 136 |\n"
        f"| {HEAD_455_OLD} | 138 |"
    )
    toc_new = (
        f"| {HEAD_452_NEW} | 106 |\n"
        f"| {HEAD_453_NEW} | 112 |\n"
        f"| {HEAD_454_NEW} | 121 |\n"
        f"| {HEAD_455_NEW} | 126 |\n"
        f"| {HEAD_456_NEW} | 128 |"
    )
    assert md_text.count(toc_old) == 1, "MD TOC 4.5.x bloque no encontrado 1x"
    md_text = md_text.replace(toc_old, toc_new, 1)

    anexo_toc_old = f"| {HEAD_ANEXOF_OLD} | 158 |"
    anexo_toc_new = f"| {HEAD_ANEXOF_NEW} | 158 |"
    assert md_text.count(anexo_toc_old) == 1, "MD TOC Anexo F no encontrado 1x"
    md_text = md_text.replace(anexo_toc_old, anexo_toc_new, 1)

    # 7. Actualizar Índice de figuras (8..12) e Índice de tablas (13..20) en TESIS.md
    idx_fig_old = (
        "| Figura 8: Comparativa de exactitud fáctica porcentual por módulo temático entre Gemma-4 Fine-Tuned y Sipán-STAIR RAG (Décima Tanda) | 99 |\n"
        "| Figura 9: Comparativa de latencia media de inferencia por módulo temático en la Décima Tanda (segundos) | 100 |\n"
        "| Figura 10: Evolución incremental de la exactitud fáctica de Sipán-STAIR RAG bajo el juez independiente ciego gpt-6.2-astra (Tandas 5 a 10) | 102 |"
    )
    idx_fig_new = (
        f"| Figura 8: {FIGURES_SPEC['Figura 8']['title']} | 109 |\n"
        f"| Figura 9: {FIGURES_SPEC['Figura 9']['title']} | 110 |\n"
        f"| Figura 10: {FIGURES_SPEC['Figura 10']['title']} | 114 |\n"
        f"| Figura 11: {FIGURES_SPEC['Figura 11']['title']} | 116 |\n"
        "| Figura 12: Evolución incremental de la exactitud fáctica de Sipán-STAIR RAG bajo el juez independiente ciego gpt-6.2-astra (Tandas 5 a 10) | 123 |"
    )
    assert md_text.count(idx_fig_old) == 1, "MD Índice de figuras 8..10 no encontrado 1x"
    md_text = md_text.replace(idx_fig_old, idx_fig_new, 1)

    idx_tab_old = (
        "| Tabla 13: Progresión experimental comparativa en dos fases: exploratoria histórica (Tandas 1 a 4) y oficial bajo juez ciego independiente gpt-6.2-astra (Tandas 5 a 10) | 101 |\n"
        "| Tabla 14: Resultados oficiales vigentes (Décima Tanda): métricas globales, desglose por módulo temático y tipo de turno bajo juez ciego gpt-6.2-astra (N = 50) | 102 |\n"
        "| Tabla 15: Métricas de recuperación documental (IR) de Sipán-STAIR RAG en validación iterativa (N = 50) y prueba ciega final held-out (N = 25) | 104 |\n"
        "| Tabla 16: Métricas de meta-evaluación entre el consenso humano del equipo tesista y el juez ciego gpt-6.2-astra sobre Sipán-STAIR RAG (held-out, N = 25) | 106 |\n"
        "| Tabla 17: Matriz de confusión 3×3 entre el consenso humano del equipo tesista y el juez independiente ciego gpt-6.2-astra (held-out RAG, N = 25) | 107 |\n"
        "| Tabla 18: Registro consolidado de las ocho dificultades técnicas y metodológicas resueltas entre la Cuarta y la Décima Tanda | 108 |"
    )
    idx_tab_new = (
        f"| Tabla 13: {TABLES_SPEC['Tabla 13']['title']} | 106 |\n"
        f"| Tabla 14: {TABLES_SPEC['Tabla 14']['title']} | 108 |\n"
        f"| Tabla 15: {TABLES_SPEC['Tabla 15']['title']} | 113 |\n"
        f"| Tabla 16: {TABLES_SPEC['Tabla 16']['title']} | 115 |\n"
        f"| Tabla 17: {TABLES_SPEC['Tabla 17']['title']} | 118 |\n"
        "| Tabla 18: Métricas de meta-evaluación entre el consenso humano del equipo tesista y el juez ciego gpt-6.2-astra sobre Sipán-STAIR RAG (held-out, N = 25) | 121 |\n"
        "| Tabla 19: Matriz de confusión 3×3 entre el consenso humano del equipo tesista y el juez independiente ciego gpt-6.2-astra (held-out RAG, N = 25) | 122 |\n"
        "| Tabla 20: Registro consolidado de las ocho dificultades técnicas y metodológicas resueltas entre la Cuarta y la Décima Tanda | 123 |"
    )
    assert md_text.count(idx_tab_old) == 1, "MD Índice de tablas 13..18 no encontrado 1x"
    md_text = md_text.replace(idx_tab_old, idx_tab_new, 1)

    return md_text


# ---------------------------------------------------------------------------
# 8. Dry-run y Ejecución Principal sobre DOCX + TESIS.md
# ---------------------------------------------------------------------------
def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Verifica todos los anclajes 1x antes de realizar modificaciones en disco."""
    for lbl, old_md, _, old_docx, _ in SPAN_UPDATES:
        assert md_text.count(old_md) == 1, f"DRY-RUN MD {lbl}: {old_md[:70]!r}"
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1, f"DRY-RUN DOCX {lbl}: hallados={len(hits)} para {old_docx[:70]!r}"

    for desc, tidx, ridx, cidx, old_t, _ in TABLE_CELL_PATCHES:
        actual = doc.tables[tidx].rows[ridx].cells[cidx].text.strip()
        assert actual == old_t, f"DRY-RUN DOCX {desc}: {actual[:70]!r} != {old_t[:70]!r}"
        assert md_text.count(old_t) == 1, f"DRY-RUN MD {desc}"

    assert doc.tables[3].rows[0].cells[0].text.strip() == "Módulo temático", "DRY-RUN Tabla 4"
    assert len(doc.tables) == 18, f"DRY-RUN tablas={len(doc.tables)} != 18"
    assert len(cap4_base.ref_paras(doc)) == 116, f"DRY-RUN refs={len(cap4_base.ref_paras(doc))} != 116"

    for h in (HEAD_452_OLD, HEAD_453_OLD, HEAD_454_OLD, HEAD_455_OLD, HEAD_ANEXOF_OLD):
        hits = [p for p in doc.paragraphs if p.text.strip() == h and p.style.name.startswith("Heading")]
        assert len(hits) == 1, f"DRY-RUN Heading '{h}' hallados={len(hits)}"

    assert "al construir benchmark_test_50.jsonl y omitía" in doc.tables[17].rows[3].cells[2].text
    print("[DRY-RUN OK] Todos los anclajes A/B/C, Tabla 4, 18 tablas, 116 refs y secciones 4.5.x verificados.")


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe {ws_docx}"
    assert ws_md.exists(), f"No existe {ws_md}"

    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return

    create_backup(ws_docx)

    # 1. Reemplazos de texto Grupos A, B, C en párrafos existentes del DOCX
    for lbl, _, _, old_docx, new_docx_markup in SPAN_UPDATES:
        hits = [p for p in doc.paragraphs if old_docx in p.text]
        assert len(hits) == 1, f"DOCX {lbl}: esperados=1, hallados={len(hits)}"
        ok = cap3_base._replace_span_in_para(hits[0], old_docx, new_docx_markup, allow_formatted=True)
        assert ok, f"Fallo reemplazando span en {lbl}"
        print(f"[OK DOCX] {lbl}")

    # 2. Tabla 4 ampliada (6 cols) y parches en Tablas 2, 3, 5, 10
    _replace_tabla4_docx(doc)
    for desc, tidx, ridx, cidx, old_t, new_t in TABLE_CELL_PATCHES:
        _patch_table_cell_text(doc.tables[tidx].rows[ridx].cells[cidx], old_t, new_t, desc)

    # 3. Desplazamiento en orden inverso para evitar colisiones (4.5.4/4.5.5/4.5.3 y Tablas 16..18 / Figura 10)
    _rename_label_and_bm(doc, "Figura 10", "_RefFig10", "Figura 12", "_RefFig12")
    _rename_label_and_bm(doc, "Tabla 18", "_RefTab18", "Tabla 20", "_RefTab20")
    _rename_label_and_bm(doc, "Tabla 17", "_RefTab17", "Tabla 19", "_RefTab19")
    _rename_label_and_bm(doc, "Tabla 16", "_RefTab16", "Tabla 18", "_RefTab18")

    # Corregir referencias internas en cuerpo de 4.5.4 (ex 4.5.3)
    for old_s, new_s in [
        ("Tal como muestran las Tablas 16 y 17, ambos juicios", "Tal como muestran las Tablas 18 y 19, ambos juicios"),
        ("resumidas en la Tabla 18),", "resumidas en la Tabla 20),"),
        ("ver Figura 10).", "ver Figura 12)."),
    ]:
        hits = [p for p in doc.paragraphs if old_s in p.text]
        assert len(hits) == 1, f"DOCX 4.5.4 ref '{old_s}': hallados={len(hits)}"
        assert cap3_base._replace_span_in_para(hits[0], old_s, new_s, allow_formatted=False)

    # Renombrar encabezados en orden inverso y marcadores placeholder
    def rename_head_and_marker(old_h: str, new_h: str, update_marker: bool = False) -> docx.text.paragraph.Paragraph:
        p_h = next(p for p in doc.paragraphs if p.text.strip() == old_h and p.style.name.startswith("Heading"))
        cap4_t10._rename_heading_preserving_bookmark(p_h, new_h)
        if update_marker:
            old_m = f"[Redacción correspondiente a {old_h}]"
            new_m = f"[Redacción correspondiente a {new_h}]"
            p_m = next(p for p in doc.paragraphs if p.text.strip() == old_m)
            cap4_t10._rewrite_body_para(p_m, new_m)
        return p_h

    rename_head_and_marker(HEAD_455_OLD, HEAD_456_NEW, update_marker=True)
    rename_head_and_marker(HEAD_454_OLD, HEAD_455_NEW, update_marker=True)
    p_454 = rename_head_and_marker(HEAD_453_OLD, HEAD_454_NEW, update_marker=False)
    rename_head_and_marker(HEAD_ANEXOF_OLD, HEAD_ANEXOF_NEW, update_marker=True)
    rename_head_and_marker(HEAD_452_OLD, HEAD_452_NEW, update_marker=False)

    # 4. Eliminar antiguo contenido entre 4.5.2 y 4.5.4 (incluye vieja Tabla 13, Tabla 14, Figuras 8–9 y vieja Tabla 15 IR)
    anchor_454 = cap4_t10._delete_elements_between_headings(doc, HEAD_452_NEW, HEAD_454_NEW)

    # 5. Reconstruir 4.5.2 (Dev, 3 vías) y crear nueva 4.5.3 (Held-Out, N = 25 + IR Tabla 17) antes de 4.5.4
    bm_id = cap4_base.next_bookmark_id(doc)

    # --- 4.5.2 ---
    _insert_body_para(anchor_454, P452_EVOL_MD)
    _insert_body_para(anchor_454, P452_EVOL2_MD)
    _insert_table_block(doc, anchor_454, TABLES_SPEC["Tabla 13"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P452_3WAY_MD)
    _insert_body_para(anchor_454, P452_DECOMP_MD)
    _insert_table_block(doc, anchor_454, TABLES_SPEC["Tabla 14"], bm_id)
    bm_id += 1
    _insert_figure_block(doc, anchor_454, FIGURES_SPEC["Figura 8"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P452_QUAL_MD)
    _insert_figure_block(doc, anchor_454, FIGURES_SPEC["Figura 9"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P452_SFT_MD)

    # --- Nueva 4.5.3 (Heading 3 con bookmark TOC) ---
    p_453_head = anchor_454.insert_paragraph_before(HEAD_453_NEW)
    p_453_head.style = p_454.style
    if p_454.runs and p_453_head.runs:
        src_rpr = p_454.runs[0]._r.find(qn("w:rPr"))
        if src_rpr is not None:
            p_453_head.runs[0]._r.insert(0, copy.deepcopy(src_rpr))
    cap4_base.wrap_para_with_bookmark(p_453_head, TOC_453_NEW_ANCHOR, bm_id)
    bm_id += 1

    _insert_body_para(anchor_454, P453_PROTO_MD)
    _insert_body_para(anchor_454, P453_RES_MD)
    _insert_table_block(doc, anchor_454, TABLES_SPEC["Tabla 15"], bm_id)
    bm_id += 1
    _insert_figure_block(doc, anchor_454, FIGURES_SPEC["Figura 10"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P453_GEN_MD)
    _insert_table_block(doc, anchor_454, TABLES_SPEC["Tabla 16"], bm_id)
    bm_id += 1
    _insert_figure_block(doc, anchor_454, FIGURES_SPEC["Figura 11"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P453_QUAL_MD)
    _insert_body_para(anchor_454, P453_IR1_MD)
    _insert_table_block(doc, anchor_454, TABLES_SPEC["Tabla 17"], bm_id)
    bm_id += 1
    _insert_body_para(anchor_454, P453_IR2_MD)

    # 6. Salto de línea en DOCX para Tabla 20 fila #3 (benchmark_test_50.jsonl)
    _patch_tabla20_r3_linebreak(doc)

    # 7. Actualizar SDT TOC, Índice de figuras (1–12) e Índice de tablas (1–20)
    _update_sdt_toc_docx(doc)
    _rebuild_figure_and_table_indexes_docx(doc)

    # 8. Guardar DOCX dual y TESIS.md
    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    new_md = apply_markdown(md_text)
    ws_md.write_text(new_md, encoding="utf-8")
    print(f"[OK MD] Guardado sincronizado: {ws_md}")


# ---------------------------------------------------------------------------
# 9. Verificación integral post-ejecución
# ---------------------------------------------------------------------------
def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8")

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Referencias DOCX={len(refs)} != 116"
    assert len(doc.tables) == 20, f"Tablas DOCX={len(doc.tables)} != 20"

    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings DOCX={drawings} != 12"

    # Marcadores únicos _RefTab1..20 y _RefFig1..12
    bm_names: list[str] = []
    for p in doc.paragraphs:
        for bs in p._p.findall(f".//{{{W_NS}}}bookmarkStart"):
            nm = bs.get(qn("w:name"), "")
            if nm.startswith("_RefTab") or nm.startswith("_RefFig"):
                bm_names.append(nm)
    for n in range(1, 21):
        assert bm_names.count(f"_RefTab{n}") == 1, f"_RefTab{n} count != 1"
    for n in range(1, 13):
        assert bm_names.count(f"_RefFig{n}") == 1, f"_RefFig{n} count != 1"

    # Campos PAGEREF en Índice de figuras (12) e Índice de tablas (20)
    fig_pagerefs = 0
    for p in doc.paragraphs[:75]:
        for instr in p._p.findall(f".//{{{W_NS}}}instrText"):
            if instr.text and "_RefFig" in instr.text:
                fig_pagerefs += 1
    tab_pagerefs = 0
    for p in doc.paragraphs[:95]:
        for instr in p._p.findall(f".//{{{W_NS}}}instrText"):
            if instr.text and "_RefTab" in instr.text:
                tab_pagerefs += 1
    assert fig_pagerefs == 12, f"PAGEREF figuras={fig_pagerefs} != 12"
    assert tab_pagerefs == 20, f"PAGEREF tablas={tab_pagerefs} != 20"

    # Cero '$' en DOCX y cero negritas en prosa Cap. 3 y 4
    dollar_hits = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollar_hits == 0, f"Dollars en DOCX={dollar_hits} != 0"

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
    assert not bold_prosa, f"Negritas en prosa Cap. 3-4: {bold_prosa[:5]}"

    # Encabezados clave y Strict Boundary
    for h in (
        HEAD_452_NEW,
        HEAD_453_NEW,
        HEAD_454_NEW,
        HEAD_455_NEW,
        HEAD_456_NEW,
        "5. DISCUSIÓN DE RESULTADOS",
        "6. CONCLUSIONES",
        "7. RECOMENDACIONES",
        "8. REFERENCIAS",
        HEAD_ANEXOF_NEW,
    ):
        assert any(p.text.strip() == h and p.style.name.startswith("Heading") for p in doc.paragraphs), f"Falta Heading '{h}'"

    # Verificar Tabla 4 (6 cols) y Tabla 20 R3C2 salto de línea
    assert len(doc.tables[3].rows[0].cells) == 6, "Tabla 4 no tiene 6 columnas"
    assert "\nbenchmark_test_50.jsonl" in doc.tables[19].rows[3].cells[2].text or any(
        len(p._p.findall(f".//{{{W_NS}}}br")) > 0 for p in doc.tables[19].rows[3].cells[2].paragraphs
    ), "Falta salto de línea en Tabla 20 R3C2"

    # Verificación en TESIS.md
    for expected_md in (
        f"### {HEAD_452_NEW}",
        f"### {HEAD_453_NEW}",
        f"### {HEAD_454_NEW}",
        f"### {HEAD_455_NEW}",
        f"### {HEAD_456_NEW}",
        "**Tabla 14**",
        "**Tabla 15**",
        "**Tabla 16**",
        "**Tabla 17**",
        "**Tabla 18**",
        "**Tabla 19**",
        "**Tabla 20**",
        "**Figura 8**",
        "**Figura 9**",
        "**Figura 10**",
        "**Figura 11**",
        "**Figura 12**",
        "| Held-Out (25) |",
    ):
        assert md_text.count(expected_md) == 1, f"MD falta o duplicado: {expected_md!r}"

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} "
        f"PAGEREF=(Fig:{fig_pagerefs}, Tab:{tab_pagerefs}) Dollars={dollar_hits} BoldProsaCap34={len(bold_prosa)}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Cierre integral Capítulo 4 (Ablación 3 vías, Held-Out N = 25 y Grupos A/B/C).")
    parser.add_argument("--dry-run", action="store_true", help="Verifica anclas y preflight sin escribir archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo verificaciones sobre el documento actual.")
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
