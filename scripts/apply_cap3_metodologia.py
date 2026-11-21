"""
Redacta de manera integral el Capítulo 3 (Diseño Metodológico) en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
y TESIS.md con paridad estricta, embebe la Figura 1 (300 DPI) e inserta las Tablas 2 a 5 en formato APA 7,
actualiza Índice de figuras e Índice de tablas e incorpora en modo solo-inserción alfabética 5 referencias
Open Access/oficiales (102 -> 107).
"""

from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

import docx  # noqa: E402
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm, Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
FIG1_REL = Path("figures") / "figura_1_flujo_sistema.png"

# =========================================================================
# 1. NUEVAS REFERENCIAS APA 7 (SOLO INSERCIÓN ALFABÉTICA: 102 -> 107)
# =========================================================================

NEW_REFS = [
    (
        "Campbell, S., Greenwood, M., Prior, S., Shearer, T., Walkem, K., Young, S., Bywaters, D., & Walker, K. "
        "(2020). Purposive sampling: Complex or simple? Research case examples. *Journal of Research in Nursing*, "
        "25(8), 652–661. https://doi.org/10.1177/1744987120927206"
    ),
    (
        "Dawadi, S., Shrestha, S., & Giri, R. A. (2021). Mixed-methods research: A discussion on its types, "
        "challenges, and criticisms. *Journal of Practical Studies in Education*, 2(2), 25–36. "
        "https://doi.org/10.46809/jpse.v2i2.20"
    ),
    (
        "Følstad, A., Araujo, T., Law, E. L.-C., Brandtzaeg, P. B., Papadopoulos, S., Reis, L., Baez, M., "
        "Laban, G., McAllister, P., Ischen, C., Wald, R., Catania, F., Meyer von Wolff, R., Hobert, S., & Luger, E. "
        "(2021). Future directions for chatbot research: An interdisciplinary research agenda. *Computing*, 103(12), "
        "2915–2942. https://doi.org/10.1007/s00607-021-01016-7"
    ),
    (
        "Google. (2026). *Gemini API documentation*. Google AI for Developers. "
        "https://ai.google.dev/gemini-api/docs"
    ),
    (
        "Ministerio de Justicia y Derechos Humanos del Perú. (2024, 30 de noviembre). *Decreto Supremo "
        "N.° 016-2024-JUS, que aprueba el Reglamento de la Ley N.° 29733, Ley de Protección de Datos Personales*. "
        "Diario Oficial El Peruano."
    ),
]

# =========================================================================
# 2. DEFINICIÓN DE TABLAS (2–5) Y FIGURA 1 EN FORMATO APA 7
# =========================================================================

TABLA_2_NUM = "Tabla 2"
TABLA_2_TITLE = (
    "Mapeo operativo de las seis fases de CRISP-ML(Q) y prácticas sostenibles de CRISP-ML(QS) aplicadas al proyecto"
)
TABLA_2_HEADERS = ["Fase", "Actividades ejecutadas", "Control de calidad y riesgo (Quality Gate)", "Entregable verificable"]
TABLA_2_WIDTHS_CM = [2.6, 4.7, 4.3, 3.4]
TABLA_2_ROWS = [
    [
        "1. Comprensión del negocio y de los datos",
        "Aplicación de entrevista diagnóstica al equipo de TI (Anexo H) y auditoría del acervo normativo público hasta acotar 13 documentos oficiales vigentes en cinco módulos operativos.",
        "Trazabilidad de demanda (1400 a 1500 solicitudes por ciclo) y validación de criterios de inclusión/exclusión documental para evitar sesgo o documentos obsoletos (Campbell et al., 2020).",
        "Línea base diagnóstica (Anexo H) y matriz de cobertura de 13 documentos.",
    ],
    [
        "2. Preparación de los datos",
        "Transcripción multimodal PDF a Markdown (Google Gemini API), segmentación atómica (267 secciones), síntesis ShareGPT (400 diálogos, cuotas 70%/30%) y extracción de árbol ToC con embeddings densos.",
        "Validación de esquemas JSONL, supresión sistemática de PII y aislamiento estricto del conjunto Train (350) frente a Test (50) para prevenir fuga de datos (Barati et al., 2025; Xu et al., 2026).",
        "Corpus Markdown, dataset ShareGPT (400 casos) y banco Ground Truth (50 casos).",
    ],
    [
        "3. Modelado (Rama A y Rama B)",
        "Rama A: ajuste fino QLoRA 4 bits de Gemma-4 con Unsloth en Apple Silicon M4 y exportación GGUF Q4_K_M en Ollama. Rama B: poda ToC, pgvector HNSW (db-prod) y generación RAG con Gemini API.",
        "Auditoría de convergencia por pérdida de entropía cruzada y norma del gradiente en Rama A (Goodfellow et al., 2016); verificación de citación normativa obligatoria y reranking en Rama B (Kumar et al., 2026).",
        "Modelo local cuantizado en Ollama y servicio Sipán-STAIR RAG en Next.js.",
    ],
    [
        "4. Evaluación comparativa",
        "Ejecución ciega comparada sobre 50 casos Ground Truth mediante Reference-Guided LLM-as-a-Judge (C / P / I), apoyo tipado TypeSafe AI Jev, medición de latencia y prueba humana con escala SUS y encuesta.",
        "Reproducibilidad con temperatura 0,0 y rúbricas guiadas por referencia para suprimir sesgos posicionales (Zheng et al., 2023); umbral psicométrico SUS ≥ 68 puntos (Brooke, 1996; Li et al., 2026).",
        "Matrices comparativas de exactitud, alucinación, latencia y usabilidad (Anexos F y G).",
    ],
    [
        "5. Despliegue productivo",
        "Contenerización multietapa Docker (node:22-alpine), pipeline CI/CD en GitHub Actions/GHCR, despliegue en VPS OVHcloud (Ubuntu 22.04 LTS), dominio Cloudflare SSL/TLS y túnel cifrado Zero Trust hacia nodo Edge M4.",
        "Ejecución no privilegiada (nextjs), controles RBAC (INCITS, 2012), migraciones idempotentes Prisma/pgvector y aislamiento sin puertos públicos locales (Cloudflare, Inc., 2026; Docker Inc., 2026a).",
        "Plataforma web operativa SipánGPT y arquitectura híbrida Edge-Cloud desplegada.",
    ],
    [
        "6. Monitoreo y mantenimiento continuo",
        "Actualización incremental de manuales en el índice pgvector sin reentrenamiento paramétrico, verificación de salud pg_isready, respaldos automatizados en VPS y control de flujo de incidencias.",
        "Mitigación de obsolescencia normativa mediante reindexación selectiva y verificación continua de disponibilidad en producción (Crespí et al., 2025; Garg & Mittal, 2026; Studer et al., 2021).",
        "Protocolo operativo de vigencia documental y respaldos estándar verificados.",
    ],
]
TABLA_2_SOURCE = (
    "*Fuente:* Elaboración propia, adaptado de Crespí et al. (2025), Garg y Mittal (2026) y Studer et al. (2021)."
)

TABLA_3_NUM = "Tabla 3"
TABLA_3_TITLE = "Estructura operativa, políticas explícitas y límites WIP del tablero Kanban del proyecto"
TABLA_3_HEADERS = ["Columna", "Propósito operativo", "Límite WIP", "Política explícita de paso (Definition of Done)"]
TABLA_3_WIDTHS_CM = [2.8, 4.9, 1.8, 5.5]
TABLA_3_ROWS = [
    [
        "Backlog",
        "Concentrar y priorizar historias técnicas de ingesta documental, síntesis ShareGPT, módulos RAG/web, scripts de benchmark e hitos de validación.",
        "Sin límite",
        "Elemento descompuesto en unidad atómica con criterios claros de aceptación vinculados al objetivo y fase CRISP-ML(Q) correspondiente (Coleman & Vacanti, 2025).",
    ],
    [
        "En análisis / datos",
        "Ejecutar la recolección normativa, depuración de manuales PDF a Markdown, segmentación semántica y preparación de casos de prueba Ground Truth.",
        "WIP = 2",
        "Texto normalizado verificado, sin duplicidades ni información de identificación personal (PII) y cuotas temáticas validadas (Barati et al., 2025).",
    ],
    [
        "En desarrollo / entrenamiento",
        "Codificar componentes Next.js/Prisma, pipelines STAIR/pgvector, contenedores Docker y ejecutar corridas de ajuste fino LoRA en nodo M4.",
        "WIP = 2",
        "Código compilado sin errores de tipado, artefactos reproducibles versionados en Git y métricas de pérdida o pruebas unitarias aprobadas (Docker Inc., 2026a; GitHub, Inc., 2026).",
    ],
    [
        "En validación QA",
        "Ejecutar auditoría de exactitud LLM-as-a-Judge, control tipado Jev, verificación de latencias, pruebas funcionales SSE/RBAC y aplicación SUS.",
        "WIP = 2",
        "Cero incumplimientos críticos en el quality gate correspondiente y trazabilidad registrada en matrices o bitácoras de resultados (Alaidaros et al., 2021; Studer et al., 2021).",
    ],
    [
        "Desplegado / Hecho",
        "Alojar artefactos aprobados en el entorno productivo contenerizado (VPS OVHcloud) e incorporar evidencias certificadas al informe final de tesis.",
        "Acumulativo",
        "Contenedor saludable en producción o sección empírica documentada con respaldo completo en repositorio (Coleman & Vacanti, 2025; Docker Inc., 2026b).",
    ],
]
TABLA_3_SOURCE = "*Fuente:* Elaboración propia, basado en Alaidaros et al. (2021) y Coleman y Vacanti (2025)."

TABLA_4_NUM = "Tabla 4"
TABLA_4_TITLE = (
    "Catálogo de la muestra documental institucional (13 documentos) y distribución de cuotas por módulo temático"
)
TABLA_4_HEADERS = [
    "Módulo temático",
    "Documentos oficiales seleccionados (vigencia)",
    "Docs",
    "Dataset ShareGPT (Mono / Multi)",
    "Test ciego (50)",
]
TABLA_4_WIDTHS_CM = [2.7, 6.2, 1.4, 2.6, 2.1]
TABLA_4_ROWS = [
    [
        "Campus Virtual y Aprendizaje",
        "Manual de usuario del aula virtual docente (2026); Manual de usuario del sistema de aprendizaje virtual para estudiantes (2024); Manual de usuario del sistema de gestión docente del campus virtual (2025); Manual de usuario del sistema de videoconferencia Zoom docente (2020); Manual de usuario del sistema de videoconferencia Zoom estudiantes (2020)",
        "5",
        "130 (91 / 39)",
        "14",
    ],
    [
        "Matrícula y Registros",
        "Manual de usuario de matrícula en línea (2026); Manual de usuario del sistema de registros académicos para estudiantes y egresados (2025); Reglamento de matrícula (2025)",
        "3",
        "110 (77 / 33)",
        "10",
    ],
    [
        "Pagos y Cobranzas",
        "Manual de usuario de pagos virtuales (2026); Reglamento de cobranza (2026)",
        "2",
        "70 (49 / 21)",
        "12",
    ],
    [
        "Normativa y Trámites",
        "Reglamento del estudiante (2025); Reglamento de grados y títulos (2025)",
        "2",
        "55 (39 / 16)",
        "6",
    ],
    [
        "Biblioteca Virtual",
        "Manual de usuario del sistema de gestión de biblioteca y catálogo en línea (2025)",
        "1",
        "35 (24 / 11)",
        "8",
    ],
    [
        "Total",
        "Acervo operativo consolidado (267 secciones temáticas normalizadas)",
        "13",
        "400 (280 / 120)",
        "50",
    ],
]
TABLA_4_SOURCE = (
    "*Fuente:* Elaboración propia a partir del acervo normativo público de la institución bajo estudio, estructurado "
    "según Barati et al. (2025), Campbell et al. (2020) y Studer et al. (2021)."
)

TABLA_5_NUM = "Tabla 5"
TABLA_5_TITLE = "Especificaciones técnicas y función operativa de los dos nodos de hardware implementados"
TABLA_5_HEADERS = ["Nodo", "Especificaciones técnicas", "Rol experimental y productivo", "Sustento arquitectónico"]
TABLA_5_WIDTHS_CM = [3.1, 4.3, 4.4, 3.2]
TABLA_5_ROWS = [
    [
        "Nodo Edge / Entrenamiento Local",
        "Apple Mac Mini con procesador Apple Silicon M4 (arquitectura ARM64 con Memoria Unificada y aceleración Metal Performance Shaders)",
        "Ejecución local del ajuste fino supervisado LoRA/QLoRA con Unsloth, cuantización binaria GGUF Q4_K_M y servicio local Ollama (Rama A) expuesto mediante túnel cifrado Cloudflare Tunnels hacia la red productiva.",
        "Computación en el borde, privacidad de datos y eficiencia energética Green AI (Apple Inc., 2024; Schwartz et al., 2020; Wang et al., 2025; Zhou et al., 2019).",
    ],
    [
        "Nodo de Producción (VPS)",
        "Servidor Privado Virtual OVHcloud (Ubuntu 22.04 LTS, 2 vCores, 4 GB de RAM, 40 GB de almacenamiento SSD, región US-West y respaldo automatizado estándar)",
        "Alojamiento y orquestación mediante Docker Compose de la aplicación web Next.js (sipangpt.com) y del contenedor dedicado db-prod con PostgreSQL 16 y extensión pgvector para Sipán-STAIR RAG (Rama B).",
        "Portabilidad por contenedores, aislamiento operativo y disponibilidad continua 24/7 (Docker Inc., 2026a, 2026b; Garg & Mittal, 2026).",
    ],
]
TABLA_5_SOURCE = (
    "*Fuente:* Elaboración propia con base en especificaciones operativas verificadas y lineamientos de Apple Inc. "
    "(2024), Docker Inc. (2026a, 2026b) y Zhou et al. (2019)."
)

FIGURA_1_NUM = "Figura 1"
FIGURA_1_TITLE = (
    "Flujo de trabajo extremo a extremo del sistema SipánGPT: ingesta documental, Rama A (Fine-Tuning LoRA), "
    "Rama B (Sipán-STAIR RAG) y evaluación comparativa"
)
FIGURA_1_NOTE = (
    "*Nota.* Diagrama arquitectónico y experimental de elaboración propia, sustentado en las especificaciones de "
    "Cloudflare, Inc. (2026), Kumar et al. (2026), Li et al. (2026), Studer et al. (2021), Unsloth AI (2024) y "
    "Zheng et al. (2023)."
)

# Índices de figuras y tablas (entradas para preludio)
FIG_INDEX_ENTRIES = [
    ("Figura 1: Flujo de trabajo extremo a extremo del sistema SipánGPT", "58"),
]
TBL_INDEX_ENTRIES = [
    ("Tabla 2: Mapeo operativo de las seis fases de CRISP-ML(Q) y prácticas sostenibles de CRISP-ML(QS)", "56"),
    ("Tabla 3: Estructura operativa, políticas explícitas y límites WIP del tablero Kanban del proyecto", "60"),
    ("Tabla 4: Catálogo de la muestra documental institucional (13 documentos) y distribución de cuotas", "62"),
    ("Tabla 5: Especificaciones técnicas y función operativa de los dos nodos de hardware implementados", "65"),
]

# =========================================================================
# 3. CONTENIDO COMPLETO DE LAS 20 SUBSECCIONES DEL CAPÍTULO 3
# =========================================================================

CHAPTER_3_CONTENT: dict[str, list] = {
    "3. DISEÑO METODOLÓGICO": [
        (
            "El presente capítulo establece el marco metodológico empleado para diseñar, implementar y validar "
            "empíricamente el asistente conversacional SipánGPT orientado a optimizar las operaciones de soporte de "
            "tecnologías de la información en la institución universitaria bajo estudio. A fin de garantizar coherencia "
            "estructural entre la formulación del problema, la operacionalización de variables y el rigor replicable de "
            "los experimentos comparativos, la estrategia metodológica articula un diseño cuasi-experimental de enfoque "
            "mixto con post-prueba (Adamopoulou & Moussiades, 2020; Dawadi et al., 2021; Følstad et al., 2021), "
            "gobernado por el modelo iterativo de procesos con aseguramiento continuo de calidad y sostenibilidad "
            "CRISP-ML(Q) / CRISP-ML(QS) (Garg & Mittal, 2026; Studer et al., 2021), la gestión ágil de flujo mediante "
            "Kanban (Coleman & Vacanti, 2025), un muestreo estratificado intencional multinivel (Campbell et al., 2020) "
            "y el cumplimiento estricto de resguardos éticos y normativos vigentes en protección de datos personales "
            "e inteligencia artificial (Ministerio de Justicia y Derechos Humanos del Perú, 2024; Unión Europea, 2024)."
        ),
    ],
    "3.1. Tipo de investigación": [
        (
            "En continuidad metodológica con el proyecto de tesis aprobado y en consonancia con la naturaleza "
            "multidimensional de la evaluación de asistentes conversacionales en organizaciones reales (Adamopoulou & "
            "Moussiades, 2020; Følstad et al., 2021), la investigación adoptó un **enfoque mixto** "
            "(cuantitativo-cualitativo), integrando mediciones objetivas reproducibles con interpretación contextual "
            "profunda para responder integralmente a los cinco objetivos específicos planteados (Dawadi et al., 2021). "
            "El **componente cuantitativo** permitió evaluar objetivamente el desempeño algorítmico y la percepción del "
            "usuario final mediante el banco de pruebas ciego de 50 consultas *Ground Truth*, cuantificando la Exactitud "
            "Fáctica Global a partir de la rúbrica categórica ordinal `C` (`1,0`), `P` (`0,5`) e `I` (`0,0`) "
            "(Fawcett, 2006; Zheng et al., 2023), la tasa de alucinación fáctica (Asgari et al., 2025), la latencia media "
            "de respuesta en segundos y milisegundos, las probabilidades calibradas auxiliares por decisiones tipadas de "
            "*TypeSafe AI Jev* (Li et al., 2026; TypeSafe AI, 2026), el puntaje estandarizado de 0 a 100 en la Escala de "
            "Usabilidad del Sistema (SUS; Brooke, 1996) y los indicadores de satisfacción del usuario final "
            "(Gelibolu, 2026; Yu et al., 2024). Por su parte, el **componente cualitativo** se materializó en la "
            "entrevista diagnóstica estructurada aplicada al personal técnico del área de operaciones de TI (ver Anexo H; "
            "Babar et al., 2025) para caracterizar las causas raíz de la congestión operativa, complementándose en fase "
            "experimental con la auditoría explicativa de alucinaciones, omisiones reglamentarias y desviaciones de formato "
            "extraída del razonamiento estructurado (*Chain-of-Thought*) emitido por el árbitro *Reference-Guided "
            "LLM-as-a-Judge* (Asgari et al., 2025; Wei et al., 2022; Zheng et al., 2023)."
        ),
        (
            "De acuerdo con su finalidad operativa, el estudio corresponde a una **investigación aplicada**, por cuanto "
            "orienta el conocimiento científico del Procesamiento de Lenguaje Natural y la gestión de servicios de TI "
            "hacia el diseño, construcción, despliegue y validación empírica de un artefacto tecnológico concreto capaz "
            "de resolver una problemática institucional verificada en la atención estudiantil y docente (Banu, 2023; "
            "Serrano et al., 2021). Al articular principios de arquitectura limpia y estándares de calidad de software "
            "(International Organization for Standardization [ISO], 2023; Martin, 2017), los resultados trascienden la "
            "descripción teórica para entregar una plataforma web ejecutable en entorno productivo."
        ),
        (
            "Respecto a su profundidad analítica, la investigación reviste un **alcance explicativo-correlacional**, dado "
            "que trasciende el inventario descriptivo de la demanda de soporte para explicar causalmente cómo la "
            "implementación de una arquitectura conversacional basada en Transformers con recuperación jerárquica "
            "(variable independiente $X$) incide sobre la reducción de los tiempos de primera respuesta, el incremento de "
            "la exactitud fáctica normativa, la mitigación de alucinaciones y la usabilidad percibida por el usuario final "
            "(variable dependiente $Y$), en convergencia con los modelos explicativos de adopción y calidad de servicio "
            "conversacional en educación superior (Gelibolu, 2026; Promsiri et al., 2025; Serrano et al., 2021)."
        ),
        (
            "En cuanto a la estrategia de contrastación empírica, se ejecutó un **diseño cuasi-experimental con "
            "post-prueba**, reconocido en la literatura sobre chatbots como idóneo cuando la intervención tecnológica se "
            "evalúa en ecosistemas institucionales reales donde no resulta factible la asignación aleatoria de usuarios ni "
            "grupos de control aislados de la comunidad académica (Følstad et al., 2021). Operativamente, este diseño "
            "articuló una contrastación experimental intra-sujeto sobre el mismo banco de pruebas ciego de 50 casos entre "
            "dos condiciones tecnológicas independientes (Rama A mediante ajuste fino LoRA frente a Rama B mediante "
            "arquitectura híbrida Sipán-STAIR RAG) bajo parámetros controlados de inferencia y auditoría "
            "(Studer et al., 2021), complementada con mediciones post-prueba de usabilidad SUS con usuarios reales y "
            "contrastación temporal frente al rango histórico de atención de 5 minutos a 72 horas documentado en el "
            "diagnóstico situacional (ver Anexo H; AXELOS, 2019; Brooke, 1996)."
        ),
    ],
    "3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional": [
        (
            "El desarrollo de sistemas basados en modelos de lenguaje de gran escala involucra incertidumbre iterativa "
            "sobre la calidad del corpus, ajustes de representación semántica y riesgos continuos de desalineación fáctica "
            "que exceden el alcance de los ciclos de vida tradicionales de ingeniería de software (Crespí et al., 2025). "
            "Aunque CRISP-DM consolidó seis fases de referencia en ciencia de datos, su formulación clásica no contemplaba "
            "puntos explícitos de verificación para aprendizaje profundo generativo ni monitoreo posterior al despliegue "
            "(Crespí et al., 2025; Studer et al., 2021). Por ello, el proyecto formalizó su ciclo constructivo sobre "
            "el estándar científico **CRISP-ML(Q)** (Studer et al., 2021), el cual fusiona la comprensión del negocio y "
            "de los datos en una etapa fundacional unificada, introduce compuertas transversales de aseguramiento de "
            "calidad y mitigación de riesgos (*quality gates*) en cada fase e institucionaliza una sexta fase dedicada al "
            "mantenimiento continuo en producción."
        ),
        (
            "Complementariamente, en alineación con los lineamientos de eficiencia energética y *Green AI* "
            "(Schwartz et al., 2020; Unión Europea, 2024), el ciclo metodológico incorporó las prácticas sostenibles del "
            "marco **CRISP-ML(QS)** formulado por Garg y Mittal (2026), priorizando un conjunto de datos sintéticos "
            "compacto pero de alta densidad normativa (400 diálogos curados), cuantización paramétrica a 4 bits (`Q4_K_M`) "
            "sobre memoria unificada local y despliegue contenerizado ligero de bajo consumo. La Tabla 2 detalla el mapeo "
            "operativo completo de las seis fases ejecutadas, sus controles de calidad y los artefactos verificables "
            "generados en cada etapa."
        ),
        {"type": "table", "id": "Tabla 2"},
    ],
    "3.3. Flujo de Trabajo del Sistema": [
        (
            "El flujo de trabajo extremo a extremo del proyecto integra cuatro etapas secuenciales que enlazan la "
            "preparación documental con el contraste experimental entre dos paradigmas arquitectónicos y su evaluación "
            "integral (ver Figura 1). En la primera etapa de **ingesta y normalización documental**, los trece manuales y "
            "reglamentos vigentes seleccionados del portal institucional público fueron procesados por lotes de páginas "
            "mediante transcripción multimodal asistida por Google Gemini API (Google, 2026), preservando la jerarquía "
            "normativa, tablas de tasas y secuencias de pantallas de interfaz hasta conformar un corpus homogéneo en "
            "Markdown de 267 secciones temáticas atómicas."
        ),
        (
            "A partir de este corpus común verificado, el flujo se bifurca en dos ramas experimentales paralelas. En la "
            "**Rama A (Ajuste Fino Local en Nodo Edge)**, las secciones alimentaron la fábrica de datos sintéticos en "
            "formato `ShareGPT` (400 diálogos balanceados: 350 de entrenamiento y 50 de prueba aislada; Barati et al., "
            "2025; Unsloth AI, 2024) para ejecutar el ajuste fino QLoRA de 4 bits sobre el modelo razonador Gemma-4-E2B-it "
            "(Dettmers et al., 2023; Gemma Team, 2024; Hu et al., 2021) en una estación Mac Mini Apple Silicon M4 con "
            "aceleración *Metal Performance Shaders* (Apple Inc., 2024). Posteriormente, el modelo adaptado se exportó al "
            "formato binario `GGUF` (`Q4_K_M`) para ejecutarse en Ollama sobre `llama.cpp` (Chavan et al., 2024; "
            "Gerganov, 2024; Ollama, 2024), exponiéndose de forma cifrada bajo el principio de computación en el borde "
            "mediante *Cloudflare Tunnels* (*Zero Trust*; Cloudflare, Inc., 2026; Zhou et al., 2019). En contraste, la "
            "**Rama B (Arquitectura Sipán-STAIR RAG en Producción VPS)** extrae la estructura jerárquica canónica de "
            "contenidos (`Document.tocTree`) e indexa los artículos segmentados con *breadcrumbs* e incrustaciones "
            "vectoriales densas dentro del contenedor productivo `db-prod` de PostgreSQL 16 con la extensión `pgvector` "
            "e índices aproximados HNSW alojado en el servidor privado virtual OVHcloud (Docker Inc., 2026a; Kane, 2024; "
            "Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024). Durante cada consulta entrante, el "
            "sistema ejecuta poda del árbol de contenidos en memoria (*routeQueryToToCBranches*), recuperación híbrida "
            "por similitud de coseno y reordenamiento semántico (*reranking*) previo a la síntesis fundamentada con "
            "Google Gemini API (Gao et al., 2023; Google, 2026; Kumar et al., 2026; Zhao et al., 2024), transmitiendo "
            "la respuesta mediante Next.js App Router y *Vercel AI SDK* sobre API REST, flujo *Server-Sent Events* (SSE) "
            "y control de acceso RBAC (Fielding, 2000; Hickson, 2015; INCITS, 2012; Martin, 2017; Prisma Data, 2024; "
            "Vercel, 2024)."
        ),
        (
            "Finalmente, ambas ramas convergen sobre un protocolo uniforme de **evaluación comparativa dual** "
            "(ver Figura 1). Por un lado, un ejecutor automatizado somete simultáneamente a la Rama A y a la Rama B al "
            "banco ciego de 50 casos *Ground Truth*, audita la exactitud fáctica (`C`, `P`, `I`) y las alucinaciones "
            "mediante *Reference-Guided LLM-as-a-Judge* (Studer et al., 2021; Zheng et al., 2023), registra los tiempos "
            "cronometrados de inferencia en segundos y aplica verificación complementaria por decisiones tipadas con "
            "*TypeSafe AI Jev* (Li et al., 2026; TypeSafe AI, 2026). Por otro lado, la plataforma web productiva derivada "
            "de la Rama B es validada por una muestra intencional de usuarios finales reales mediante tareas guiadas y el "
            "cuestionario estandarizado SUS junto con ítems de satisfacción asistencial (Brooke, 1996; Gelibolu, 2026; "
            "Yu et al., 2024)."
        ),
        {"type": "figure", "id": "Figura 1"},
    ],
    "3.4. Metodología de Trabajo (Kanban)": [
        (
            "Mientras CRISP-ML(Q) y CRISP-ML(QS) gobernaron la secuencia macro de hitos científicos y controles de calidad "
            "entre datos, entrenamiento y despliegue (Crespí et al., 2025; Studer et al., 2021), la coordinación operativa "
            "diaria del desarrollo de ingeniería y experimentación entre los dos tesistas se gestionó mediante el marco "
            "ágil **Kanban** (Coleman & Vacanti, 2025). Tal como evidencian estudios previos de chatbots universitarios "
            "en el ámbito nacional (Lopez & Segura, 2023; Veliz & Velásquez, 2024) y revisiones sobre adopción de Kanban "
            "en ingeniería de software (Alaidaros et al., 2021), este enfoque visual resulta altamente pertinente frente a "
            "marcos rígidos de iteración fija porque absorbe de forma continua hallazgos exploratorios de ajuste de "
            "hiperparámetros, depuración documental y validación de infraestructura sin interrumpir el flujo de entrega."
        ),
    ],
    "3.4.1. Principios de Kanban aplicados al proyecto": [
        (
            "La operativa de equipo adoptó formalmente las prácticas fundamentales establecidas en la guía oficial de "
            "Kanban (Coleman & Vacanti, 2025), comenzando por la formulación explícita de la **Definición de Flujo de "
            "Trabajo** (*Definition of Workflow*, DoW), la cual delimitó los tipos de tarjetas aceptadas (tareas de "
            "ingesta normativa, síntesis de datos, codificación web, experimentación IA y documentación metodológica), "
            "las reglas de transición entre columnas y los criterios verificables de término (*Definition of Done*) antes "
            "de liberar cualquier componente hacia el repositorio central."
        ),
        (
            "El tablero funcionó bajo un estricto **sistema de arrastre** (*pull system*) controlado mediante límites "
            "explícitos de trabajo en curso (**WIP = 2** elementos simultáneos en cada columna activa de ejecución). "
            "Este umbral respondió directamente a la composición bipersonal del equipo investigador, restringiendo a un "
            "máximo de una tarea en ejecución por tesista para eliminar la multitarea improductiva, reducir el tiempo de "
            "ciclo (*cycle time*), visibilizar de inmediato cualquier cuello de botella técnico y asegurar revisiones "
            "cruzadas sistemáticas antes de promover cambios a la etapa de evaluación o producción (Alaidaros et al., "
            "2021; Coleman & Vacanti, 2025)."
        ),
    ],
    "3.4.2. Estructura del tablero Kanban": [
        (
            "El flujo de valor del proyecto se organizó visualmente en cinco columnas secuenciales orientadas a conectar "
            "el levantamiento documental con la puesta en producción y la auditoría empírica, aplicando las políticas de "
            "entrada, validación y límites de carga resumidos en la Tabla 3 (Alaidaros et al., 2021; Coleman & Vacanti, 2025)."
        ),
        {"type": "table", "id": "Tabla 3"},
    ],
    "3.5. Población y muestra": [
        (
            "Para preservar trazabilidad metodológica con el proyecto de tesis aprobado y asegurar validez ecológica tanto "
            "en el dominio documental como en la evaluación experimental y humana, se estructuró una cadena de muestreo "
            "escalonada desde el acervo normativo público de la institución hasta los cuatro subconjuntos operacionales del "
            "estudio (Campbell et al., 2020; Studer et al., 2021)."
        ),
    ],
    "3.5.1. Población": [
        (
            "Desde la perspectiva documental, la **población institucional** estuvo integrada por el conjunto íntegro de "
            "normativas, directivas, lineamientos, planes estratégicos y manuales de plataformas digitales publicados en "
            "el portal oficial de transparencia de la universidad privada evaluada, inventario que en el diagnóstico "
            "preliminar del proyecto aprobado totalizó 98 documentos institucionales vigentes distribuidos en documentos "
            "de gestión y estatuto, reglamentos académicos y administrativos, directivas de investigación, documentos de "
            "remuneraciones y otros manuales y guías operativas (Campbell et al., 2020; Serrano et al., 2021)."
        ),
        (
            "Complementariamente, desde la perspectiva operativa y humana, la población asistencial comprende la demanda "
            "semestral estimada de 1400 a 1500 solicitudes de soporte tecnológico reportada por el personal del área de "
            "operaciones de TI (ver Anexo H; Babar et al., 2025), así como el universo de estudiantes regulares, "
            "egresados, docentes y usuarios institucionales que interactúan cotidianamente con los servicios informáticos "
            "de campus virtual, matrícula, pagos en línea, biblioteca digital y trámites académicos (Promsiri et al., 2025)."
        ),
    ],
    "3.5.2. Muestra": [
        (
            "Debido a que la totalidad del acervo de transparencia incluye instrumentos ajenos al soporte tecnológico "
            "(como escalas remunerativas, convenios interinstitucionales o directivas exclusivas de investigación) y a que "
            "la evaluación conversacional demanda casos estratificados de cobertura funcional, se empleó un **muestreo no "
            "probabilístico intencional por criterios operativos** (Campbell et al., 2020), conformándose cuatro muestras "
            "articuladas entre sí que cubren la fuente documental, el corpus de entrenamiento sintético, el banco ciego "
            "de evaluación y la validación con usuarios finales."
        ),
    ],
    "a. Muestra documental institucional (Los 13 documentos de operaciones de TI)": [
        (
            "A partir de los 98 documentos inventariados en la población institucional pública, se seleccionó "
            "intencionalmente una muestra operativa de **13 documentos oficiales vigentes** (Campbell et al., 2020) "
            "aplicando tres criterios de inclusión: (i) pertinencia directa frente a las incidencias y consultas de "
            "primer contacto (`Tier-1`) gestionadas por operaciones de TI (ver Anexo H; Babar et al., 2025), "
            "(ii) vigencia reglamentaria comprobada al momento de la captura en el portal de transparencia pública y "
            "(iii) acceso íntegro en formato PDF estructurable para su transcripción técnica verificable. Se excluyeron "
            "explícitamente normativas de remuneraciones, reglamentos deportivos, convenios administrativos internos y "
            "manuales de aplicaciones no estudiantiles. Los 13 textos resultantes fueron agrupados en cinco módulos "
            "temáticos operativos cuyas cuotas de cobertura se consolidan en la Tabla 4."
        ),
        {"type": "table", "id": "Tabla 4"},
    ],
    "b. Muestra del dataset sintético (400 conversaciones ShareGPT)": [
        (
            "Ante la inexistencia de historiales públicos de tickets de atención depurados y la presencia de restricciones "
            "estrictas de privacidad sobre registros reales estudiantiles, se aplicó una metodología de Generación de "
            "Datos Sintéticos (*Synthetic Data Generation*) guiada explícitamente por los trece documentos normativos "
            "transcritos (Barati et al., 2025; Xu et al., 2026; Ziegler et al., 2025). Tras segmentar el corpus Markdown "
            "en 267 secciones temáticas atómicas, se sintetizó mediante salidas estructuradas de Google Gemini API "
            "(Google, 2026) un dataset balanceado de **400 conversaciones** en formato JSONL *ShareGPT* con etiquetado "
            "explícito de roles (`system`, `human`, `gpt`) compatible de forma nativa con plataformas de ajuste fino "
            "eficiente como Unsloth (Unsloth AI, 2024)."
        ),
        (
            "La síntesis respetó una matriz de cuotas estratificada (ver Tabla 4) que asignó el **70%** a interacciones "
            "monoturno (280 diálogos) y el **30%** a secuencias multiturno con seguimiento contextual (120 diálogos), "
            "equilibradas entre tres arquetipos discursivos (134 consultas informales, 133 consultas protocolares y 133 "
            "consultas docentes) y particionadas determinísticamente en 350 ejemplos de entrenamiento y 50 casos "
            "reservados para validación. De acuerdo con Fan et al. (2026) y el principio de conjuntos curados de tamaño "
            "compacto (*smaller curated datasets*) propuesto por Garg y Mittal (2026), esta estratificación controlada "
            "privilegia la densidad semántica verificada sobre el volumen ruidoso."
        ),
    ],
    "c. Muestra del banco de pruebas (50 casos Ground Truth independientes)": [
        (
            "Para ejecutar el protocolo experimental de evaluación comparativa en condiciones ciegas libres de fuga de "
            "datos (*data leakage*), se conformó un banco independiente de **50 casos de prueba** (*Ground Truth*) "
            "estrictamente segregado del subconjunto de entrenamiento empleado en la Rama A (Crespí et al., 2025; "
            "Studer et al., 2021). Cada caso incorpora la consulta representativa del usuario, la respuesta canónica "
            "certificada, el documento oficial de origen y la sección o artículo reglamentario exacto para verificación "
            "trazable."
        ),
        (
            "Su composición cubrió proporcionalmente los cinco módulos operativos de TI (14 casos de Campus Virtual y "
            "Aprendizaje, 12 de Pagos y Cobranzas, 10 de Matrícula y Registros, 8 de Biblioteca Virtual y 6 de Normativa "
            "y Trámites; ver Tabla 4), con una distribución efectiva de 34 consultas monoturno y 16 diálogos multiturno "
            "alineada con la proporción diseño `70%` / `30%`, garantizando un marco homogéneo para auditar exactitud "
            "fáctica y tasa de alucinación tanto bajo *Reference-Guided LLM-as-a-Judge* como mediante validación auxiliar "
            "tipada (Li et al., 2026; Zheng et al., 2023)."
        ),
    ],
    "d. Muestra de usuarios para la validación humana": [
        (
            "Para satisfacer el Objetivo Específico 5 referente a la evaluación con el usuario final, se definió una "
            "muestra no probabilística intencional de miembros activos de la comunidad universitaria (estudiantes y "
            "personal vinculado a procesos académicos y tecnológicos) bajo el **criterio práctico de 15 a 30 "
            "participantes** (Campbell et al., 2020; Følstad et al., 2021). La literatura especializada en ingeniería "
            "de usabilidad respalda la suficiencia estadística de este tamaño muestral para la Escala de Usabilidad del "
            "Sistema (SUS), demostrando que grupos desde 12 evaluadores alcanzan estabilidad y concordancia plena en la "
            "detección de brechas de usabilidad en aplicaciones web interactivas (Brooke, 1996; Khan et al., 2025; "
            "Lorincz et al., 2026)."
        ),
        (
            "Los participantes ejecutaron un protocolo controlado de navegación mediante tareas guiadas representativas "
            "sobre la plataforma web productiva desplegada (consultas sobre restablecimiento de acceso al campus virtual, "
            "canales de pago habilitados y requisitos de trámites reglamentarios) antes de responder de forma anónima el "
            "cuestionario SUS (Anexo G) junto con los reactivos de satisfacción del usuario final y calidad informativa "
            "(Gelibolu, 2026; Ma et al., 2026; Promsiri et al., 2025; Yu et al., 2024)."
        ),
    ],
    "3.6. Técnicas, instrumentos, equipos y materiales": [
        (
            "La ejecución experimental y operativa del estudio se sustentó en un conjunto coherente de técnicas empíricas, "
            "instrumentos estandarizados, equipamiento híbrido de cómputo e infraestructura de software modular alineada "
            "con atributos de calidad funcional, seguridad y mantenibilidad del estándar ISO/IEC 25010:2023 "
            "(Dawadi et al., 2021; Følstad et al., 2021; ISO, 2023)."
        ),
    ],
    "3.6.1. Técnicas": [
        (
            "Se aplicaron cuatro técnicas complementarias de recolección y evaluación de datos vinculadas directamente a la "
            "matriz de operacionalización de variables (ver Tabla 1). En primer lugar, la técnica de **análisis "
            "documentario** sistematizó los 13 manuales y reglamentos institucionales vigentes (ver Tabla 4), extrayendo "
            "su jerarquía de títulos, requisitos procedimentales y artículos normativos como materia prima verificable "
            "para la estructuración del corpus y el árbol de navegación (Kumar et al., 2026; Serrano et al., 2021; "
            "Studer et al., 2021). En segundo lugar, la **entrevista diagnóstica estructurada** dirigida al personal "
            "técnico del área de operaciones de TI (Anexo H) recolectó indicadores de carga asistencial, causas de "
            "escalamiento entre áreas y tiempos históricos de respuesta entre canales convencionales (AXELOS, 2019; "
            "Babar et al., 2025)."
        ),
        (
            "En tercer lugar, mediante **pruebas experimentales automatizadas (benchmarking controlado)** se ejecutaron "
            "corridas reproducibles sobre los 50 casos *Ground Truth*, contrastando la exactitud fáctica, tasa de "
            "alucinación, concordancia por decisiones tipadas y latencia por consulta entre la Rama A y la Rama B "
            "(Asgari et al., 2025; Li et al., 2026; Studer et al., 2021; Zheng et al., 2023). Por último, la técnica de "
            "**encuesta estructurada con tareas guiadas** permitió capturar la usabilidad percibida y satisfacción "
            "asistencial de usuarios finales tras interactuar en condiciones reales con la interfaz web desplegada "
            "(Brooke, 1996; Følstad et al., 2021; Gelibolu, 2026; Lorincz et al., 2026; Yu et al., 2024)."
        ),
    ],
    "3.6.2. Instrumentos": [
        (
            "La medición técnica y organizacional se instrumentalizó mediante cuatro herramientas validadas y trazables "
            "hacia los anexos metodológicos del informe: (i) la **matriz de cobertura documental institucional**, que "
            "registra los 13 documentos oficiales, módulos temáticos y 267 secciones normalizadas (ver Tabla 4; "
            "Barati et al., 2025); (ii) la **guía de entrevista diagnóstica** (ver Anexo H), compuesta por reactivos "
            "abiertos orientados a relevar la volumetría semestral y el rango base de atención de 5 minutos a 72 horas "
            "(AXELOS, 2019; Babar et al., 2025); y (iii) la **suite automatizada de evaluación comparativa** (ver "
            "Anexo F), que implementa la rúbrica *Reference-Guided LLM-as-a-Judge* de tres niveles (`C = 1,0`, "
            "`P = 0,5`, `I = 0,0`; Fawcett, 2006; Zheng et al., 2023), el registro cronometrado de latencias (`s` y `ms`) "
            "y el evaluador auxiliar *TypeSafe AI Jev* (*System One*) para contrastación mediante decisiones tipadas "
            "calibradas (*Choice*, *Noul* y *Score*; Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "Para la validación humana de la variable dependiente se empleó el **cuestionario estandarizado** *System "
            "Usability Scale* (SUS), integrado por diez ítems en escala tipo Likert de cinco puntos con polaridad "
            "alternada (ver Anexo G; Brooke, 1996; Khan et al., 2025; Mol et al., 2020), acompañado por una **encuesta "
            "de satisfacción del usuario final** conformada por reactivos adaptados de instrumentos empíricos validados "
            "sobre calidad de respuesta, utilidad percibida y facilidad de interacción con chatbots en educación superior "
            "(Gelibolu, 2026; Promsiri et al., 2025; Yu et al., 2024)."
        ),
    ],
    "3.6.3. Equipos": [
        (
            "En el anteproyecto aprobado se estimó preliminarmente utilizar una computadora de escritorio convencional "
            "(Intel Core i5 de 2,9 GHz con 16 GB de RAM) apoyada en sesiones transitorias en Google Colab. No obstante, "
            "la ejecución real del ajuste fino supervisado, la cuantización de modelos razonadores con preservación "
            "estricta de la privacidad institucional y el requerimiento de disponibilidad continua 24/7 para la plataforma "
            "web motivaron la transición justificada hacia una **arquitectura híbrida de dos nodos especializados**, "
            "en concordancia con los principios de Inteligencia en el Borde (Zhou et al., 2019), co-diseño sobre memoria "
            "unificada (Chavan et al., 2024; Wang et al., 2025), eficiencia computacional *Green AI* (Garg & Mittal, 2026; "
            "Schwartz et al., 2020) y aislamiento productivo mediante contenedores (Docker Inc., 2026b)."
        ),
        (
            "Las características verificadas y la responsabilidad experimental de ambos nodos se especifican en la "
            "Tabla 5, resguardando los identificadores de red privados de la infraestructura desplegada conforme a buenas "
            "prácticas de seguridad operativa (OWASP Foundation, 2021)."
        ),
        {"type": "table", "id": "Tabla 5"},
    ],
    "3.6.4. Materiales": [
        (
            "El ecosistema de materiales tecnológicos e ingeniería de software del proyecto se articuló en tres capas "
            "desacopladas conformes al patrón *Clean Architecture* y al estándar ISO/IEC 25010:2023 (ISO, 2023; Martin, "
            "2017). En la capa de **contenerización, automatización CI/CD y red perimetral**, el empaquetado aplicacional "
            "se construyó con **Docker y Docker Compose** mediante compilación multietapa sobre la imagen base ligera "
            "`node:22-alpine` bajo ejecución no privilegiada (`nextjs`; Docker Inc., 2026a, 2026b; Merkel, 2014). La "
            "integración y despliegue continuos se automatizaron mediante **GitHub Actions** y el registro privado de "
            "imágenes **GitHub Container Registry (`ghcr.io`)** con actualización remota declarativa (GitHub, Inc., 2026), "
            "mientras que el enrutamiento perimetral, DNS autoritativo, cifrado SSL/TLS y el conducto cifrado *Zero "
            "Trust* hacia el nodo Edge se gestionaron con **Cloudflare** y *Cloudflare Tunnels* (Cloudflare, Inc., 2026)."
        ),
        (
            "En la capa de **persistencia relacional, indexación vectorial y plataforma web**, los entornos aislados de "
            "desarrollo utilizaron ramificación lógica en **Neon** (Neon, 2024), en tanto el entorno productivo ejecutó un "
            "contenedor dedicado de **PostgreSQL 16** con la extensión **`pgvector`** (`db-prod`) habilitada con índices "
            "aproximados HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024) gobernados "
            "mediante esquemas tipados y migraciones reproducibles en **Prisma ORM** (Prisma Data, 2024). La aplicación "
            "web conversacional se implementó sobre **Next.js** (*App Router*) y **React 19** (Meta Platforms, 2024; "
            "Vercel, 2024), incorporando exclusivamente la biblioteca de código abierto **Vercel AI SDK** como capa de "
            "abstracción en servidor para transmisión de tokens SSE e interoperabilidad de modelos de forma totalmente "
            "independiente del alojamiento en el VPS OVHcloud (Hickson, 2015; Vercel, 2024), integrada sobre API REST y "
            "control de acceso basado en roles RBAC (Fielding, 2000; InterNational Committee for Information Technology "
            "Standards [INCITS], 2012; OWASP Foundation, 2021)."
        ),
        (
            "Finalmente, la capa de **entrenamiento, inferencia y evaluación de inteligencia artificial** empleó **Unsloth** "
            "para ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada (Dettmers et al., 2023; Hu et al., 2021; "
            "Unsloth AI, 2024), **`llama.cpp`** y **Ollama** para servir localmente modelos en formato `GGUF` "
            "(Gemma Team, 2024; Gerganov, 2024; Ollama, 2024), la **Google Gemini API** (`google-genai`) para la "
            "transcripción documental multimodal, síntesis `ShareGPT`, generación de embeddings vectoriales, respuesta "
            "RAG fundamentada y arbitraje evaluativo *LLM-as-a-Judge* (Google, 2026; Zheng et al., 2023), así como el "
            "evaluador **TypeSafe AI Jev** (*System One*) para auditoría experimental auxiliar por decisiones tipadas "
            "(Li et al., 2026; TypeSafe AI, 2026)."
        ),
    ],
    "3.6.5. Aspectos éticos de la investigación": [
        (
            "La investigación se desarrolló en estricto apego a los principios éticos de integridad científica, privacidad "
            "de la información y uso responsable de sistemas de inteligencia artificial. En primer término, la ingesta "
            "documental se restringió exclusivamente a los 13 manuales y reglamentos públicos alojados en el portal "
            "institucional de transparencia, evitando acceder a bases de datos académicas internas, historiales privados "
            "de tickets estudiantiles ni información confidencial del personal o alumnado (Barati et al., 2025; "
            "Xu et al., 2026). Tanto en el dataset sintético de 400 diálogos `ShareGPT` como en el banco de pruebas de "
            "50 casos se garantizó la generación ficticia controlada y la supresión sistemática de toda información de "
            "identificación personal (PII), resguardando la privacidad de los sujetos desde el diseño (Ziegler et al., 2025)."
        ),
        (
            "Asimismo, se aplicó una anonimización rigurosa de la entidad universitaria evaluada y de los participantes "
            "humanos en cumplimiento del Decreto Supremo N.° 016-2024-JUS, que aprueba el Reglamento de la Ley N.° 29733, "
            "Ley de Protección de Datos Personales en el Perú (Ministerio de Justicia y Derechos Humanos del Perú, 2024) "
            "y en consonancia con la agenda ética interdisciplinaria para investigación en chatbots formulada por Følstad "
            "et al. (2021). Para la entrevista diagnóstica al equipo de soporte (Anexo H) y la validación de usabilidad "
            "mediante la escala SUS (Anexo G), se aseguró la participación voluntaria, el anonimato en el registro de "
            "respuestas y la obtención de consentimiento informado previo explicando el propósito estrictamente académico "
            "del estudio (Følstad et al., 2021; Khan et al., 2025)."
        ),
        (
            "De forma transparente, se deja constancia explícita de que las denominaciones técnicas «SipánGPT» y "
            "«Sipán-STAIR» fueron adoptadas como nomenclatura científica del proyecto en homenaje al patrimonio histórico "
            "y cultural de la región Lambayeque, encontrándose completamente desvinculadas de cualquier marca comercial o "
            "institución educativa privada particular. Finalmente, en observancia del Reglamento de Inteligencia Artificial "
            "de la Unión Europea (Unión Europea, 2024) y las recomendaciones de sostenibilidad de la Green Software "
            "Foundation (2024), el sistema mitiga los riesgos de desinformación mediante anclaje documental obligatorio "
            "con citas verificables y privilegia hardware de borde de bajo consumo energético para los experimentos de "
            "adaptación paramétrica (Garg & Mittal, 2026; Schwartz et al., 2020)."
        ),
    ],
}

# =========================================================================
# 4. HELPERS DE FORMATO, VALIDACIÓN Y CONSTRUCCIÓN DOCX/MD
# =========================================================================


def sort_key(text: str) -> str:
    """Normaliza una referencia bibliográfica para ordenamiento alfabético APA 7 (incluyendo caracteres nórdicos)."""
    plain = (
        text.replace("*", "")
        .replace("ø", "o")
        .replace("Ø", "O")
        .replace("ł", "l")
        .replace("Ł", "L")
    )
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0, force_bold: bool = False) -> None:
    """Agrega runs de Word respetando negritas (**...**) y cursivas (*...*) en Times New Roman."""
    for tok in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", md_text):
        if not tok:
            continue
        bold = force_bold
        italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**"):
            content, bold = tok[2:-2], True
        elif tok.startswith("*") and tok.endswith("*"):
            content, italic = tok[1:-1], True
        # Evitar backticks literales en DOCX manteniendo texto limpio
        content = content.replace("`", "")
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if bold:
            r.bold = True
        if italic:
            r.italic = True


def style_body_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing: float = 1.5, space_after: float = 6.0) -> None:
    """Aplica propiedades estandarizadas de cuerpo académico al párrafo."""
    p.style = p.part.document.styles["Normal"]
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)


def make_index_tab_para(doc, title: str, page_str: str):
    """Crea un párrafo de índice con tabulación derecha con relleno de puntos a 8504 dxa (15,0 cm)."""
    np_ = doc.add_paragraph()
    np_.style = doc.styles["Normal"]
    p_pr = np_._p.get_or_add_pPr()
    p_pr.append(
        parse_xml(
            f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="8504"/></w:tabs>'
        )
    )
    r1 = np_.add_run(title)
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12.0)
    r1.font.color.rgb = RGBColor(0, 0, 0)
    r2 = np_.add_run(f"\t{page_str}")
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(12.0)
    r2.font.color.rgb = RGBColor(0, 0, 0)
    return np_


def build_apa_table_docx(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    bold_last_row: bool = False,
):
    """Construye una tabla en estilo APA 7 limpio (15,0 cm, bordes horizontales, sin líneas verticales)."""
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    ns_w = nsdecls("w")
    col_widths_dxa = [int(round(cm / 2.54 * 1440)) for cm in col_widths_cm]
    total_dxa = sum(col_widths_dxa)

    tbl_pr = tbl._tbl.tblPr
    for old_tag in ("tblW", "tblLayout", "tblBorders", "tblCellMar"):
        found = tbl_pr.find(f"{{{W_NS}}}{old_tag}")
        if found is not None:
            tbl_pr.remove(found)

    tbl_pr.append(parse_xml(f'<w:tblW {ns_w} w:w="{total_dxa}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {ns_w} w:type="fixed"/>'))
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblBorders {ns_w}>
                <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"/>
                <w:left w:val="none"/>
                <w:right w:val="none"/>
                <w:insideV w:val="none"/>
            </w:tblBorders>
            """
        )
    )
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblCellMar {ns_w}>
                <w:top w:w="70" w:type="dxa"/>
                <w:bottom w:w="70" w:type="dxa"/>
                <w:left w:w="90" w:type="dxa"/>
                <w:right w:w="90" w:type="dxa"/>
            </w:tblCellMar>
            """
        )
    )

    tbl_grid = tbl._tbl.tblGrid
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in col_widths_dxa:
        tbl_grid.append(parse_xml(f'<w:gridCol {ns_w} w:w="{w_dxa}"/>'))

    def set_cell(cell, w_dxa: int, text: str, header: bool = False, bold_cell: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT):
        tc_pr = cell._tc.get_or_add_tcPr()
        old_w = tc_pr.find(f"{{{W_NS}}}tcW")
        if old_w is not None:
            tc_pr.remove(old_w)
        tc_pr.append(parse_xml(f'<w:tcW {ns_w} w:w="{w_dxa}" w:type="dxa"/>'))

        if header:
            tc_pr.append(parse_xml(f'<w:shd {ns_w} w:val="clear" w:color="auto" w:fill="F2F2F2"/>'))
            tc_pr.append(
                parse_xml(
                    f"""
                    <w:tcBorders {ns_w}>
                        <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                        <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                    </w:tcBorders>
                    """
                )
            )

        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER if header else WD_ALIGN_VERTICAL.TOP
        p = cell.paragraphs[0]
        p.text = ""
        p.alignment = align
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        add_formatted_runs(p, text, font_size_pt=9.5, force_bold=header or bold_cell)

    row0 = tbl.rows[0]
    tr_pr0 = row0._tr.get_or_add_trPr()
    tr_pr0.append(parse_xml(f"<w:tblHeader {ns_w}/>"))
    tr_pr0.append(parse_xml(f"<w:cantSplit {ns_w}/>"))
    for c_idx, h_text in enumerate(headers):
        set_cell(row0.cells[c_idx], col_widths_dxa[c_idx], h_text, header=True)

    for r_offset, row_data in enumerate(rows, start=1):
        row = tbl.rows[r_offset]
        row._tr.get_or_add_trPr().append(parse_xml(f"<w:cantSplit {ns_w}/>"))
        is_last = r_offset == len(rows)
        for c_idx, cell_text in enumerate(row_data):
            is_bold = (bold_last_row and is_last) or (c_idx == 0)
            align = WD_ALIGN_PARAGRAPH.CENTER if cell_text.replace("(", "").replace(")", "").replace("/", "").replace(" ", "").isdigit() else WD_ALIGN_PARAGRAPH.LEFT
            set_cell(row.cells[c_idx], col_widths_dxa[c_idx], cell_text, bold_cell=is_bold, align=align)

    for c_idx in range(len(headers)):
        tc_pr = tbl.cell(len(rows), c_idx)._tc.get_or_add_tcPr()
        tc_pr.append(
            parse_xml(
                f"""
                <w:tcBorders {ns_w}>
                    <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                </w:tcBorders>
                """
            )
        )
    return tbl


TABLE_SPECS = {
    "Tabla 2": (TABLA_2_NUM, TABLA_2_TITLE, TABLA_2_HEADERS, TABLA_2_ROWS, TABLA_2_WIDTHS_CM, TABLA_2_SOURCE, False),
    "Tabla 3": (TABLA_3_NUM, TABLA_3_TITLE, TABLA_3_HEADERS, TABLA_3_ROWS, TABLA_3_WIDTHS_CM, TABLA_3_SOURCE, False),
    "Tabla 4": (TABLA_4_NUM, TABLA_4_TITLE, TABLA_4_HEADERS, TABLA_4_ROWS, TABLA_4_WIDTHS_CM, TABLA_4_SOURCE, True),
    "Tabla 5": (TABLA_5_NUM, TABLA_5_TITLE, TABLA_5_HEADERS, TABLA_5_ROWS, TABLA_5_WIDTHS_CM, TABLA_5_SOURCE, False),
}


def bookmarks(p) -> list[str]:
    """Retorna todos los nombres de marcadores Word contenidos en un párrafo."""
    return [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def ref_paras(doc) -> list:
    """Extrae los párrafos no vacíos de la sección 8. REFERENCIAS."""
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


def md_table(headers: list[str], rows: list[list[str]]) -> str:
    """Formatea una tabla Markdown estándar alineada por columnas."""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join([":---"] * len(headers)) + " |",
    ]
    for r in rows:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)


def preflight_texts(md_path: Path) -> None:
    """Audita todos los textos, citas, estilo y ausencia de datos sensibles o métricas de Cap. 4."""
    fig_path = get_workspace_path(str(FIG1_REL))
    assert fig_path.exists(), f"No existe Figura 1: {fig_path}"

    blocks: list[str] = []
    for items in CHAPTER_3_CONTENT.values():
        for it in items:
            if isinstance(it, str):
                blocks.append(it)
    for num, title, headers, rows, _, src, _ in TABLE_SPECS.values():
        blocks.extend([num, title, src] + headers + [c for r in rows for c in r])
    blocks.extend([FIGURA_1_NUM, FIGURA_1_TITLE, FIGURA_1_NOTE])
    blocks.extend([t for t, _ in FIG_INDEX_ENTRIES + TBL_INDEX_ENTRIES])
    blocks.extend(NEW_REFS)

    for idx, blk in enumerate(blocks):
        plain = blk.replace("*", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford} -> {plain[:80]!r}"
        assert "—" not in plain, f"Em-dash prohibido en bloque {idx}: {plain[:80]!r}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}"
        for bad in ("USS", "uss.edu.pe", "15.204", "vps-0a7f", "Señor de Sipán"):
            assert bad not in plain, f"Cadena prohibida {bad!r} en bloque {idx}"

    cap3_only = [
        x for items in CHAPTER_3_CONTENT.values() for x in items if isinstance(x, str)
    ] + [c for _, _, _, rows, _, _, _ in TABLE_SPECS.values() for r in rows for c in r]
    cap3_blob = "\n".join(cap3_only)
    for bad_metric in ("99,00%", "5,00%", "45,00 s", "13,64 s", "92,0%", "26,00%", "1,00%"):
        assert bad_metric not in cap3_blob, f"Métrica del Cap. 4 filtrada en Cap. 3: {bad_metric}"

    # Verificar que todas las citas in-text usadas en Cap. 3 existan en las 107 referencias
    md_text = md_path.read_text(encoding="utf-8").replace("\r\n", "\n")
    m = re.search(r"# 8\. REFERENCIAS\s*\n\n(.*?)\n---\s*\n\n# 9\. ANEXOS", md_text, flags=re.DOTALL)
    assert m is not None
    all_refs = [x.strip() for x in m.group(1).strip().split("\n\n") if x.strip()] + NEW_REFS
    assert len(all_refs) == 107, f"Se esperaban 107 refs combinadas, hay {len(all_refs)}"
    refs_blob = "\n".join(all_refs)

    # Extraer años citados junto a un autor en los textos nuevos del Cap. 3
    for token in ("Adamopoulou", "Alaidaros", "Apple Inc.", "Asgari", "AXELOS", "Babar", "Banu", "Barati",
                  "Brooke", "Campbell", "Chavan", "Cloudflare", "Coleman", "Crespí", "Dawadi", "Dettmers",
                  "Docker Inc.", "Fan", "Fawcett", "Fielding", "Følstad", "Gao", "Garg", "Gelibolu",
                  "Gemma Team", "Gerganov", "GitHub", "Google", "Green Software Foundation", "Hickson", "Hu",
                  "INCITS", "ISO", "Kane", "Khan", "Kumar", "Li", "Lopez", "Lorincz", "Ma", "Malkov", "Martin",
                  "Merkel", "Meta Platforms", "Ministerio de Justicia", "Neon", "Ollama", "OWASP",
                  "PostgreSQL", "Prisma", "Promsiri", "Schwartz", "Serrano", "Studer", "TypeSafe AI",
                  "Unión Europea", "Unsloth AI", "Veliz", "Vercel", "Wang", "Wei", "Xu", "Yu", "Zhao",
                  "Zheng", "Zhou", "Ziegler"):
        if token == "INCITS":
            assert "InterNational Committee for Information Technology Standards" in refs_blob
        elif token == "ISO":
            assert "International Organization for Standardization" in refs_blob
        elif token == "Lopez":
            assert "Lopez Huaringa" in refs_blob
        elif token == "Veliz":
            assert "Veliz Maza" in refs_blob
        else:
            assert token in refs_blob, f"Autor citado sin referencia en Sección 8: {token}"


def insert_apa_table_block(doc, anchor_next_p, table_id: str) -> None:
    """Inserta título APA 7, tabla estructurada y nota Fuente justo antes de `anchor_next_p`."""
    num, title, headers, rows, widths, source, bold_last = TABLE_SPECS[table_id]

    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    add_formatted_runs(p_num, f"**{num}**", font_size_pt=12.0)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{title}*", font_size_pt=12.0)

    tbl = build_apa_table_docx(doc, headers, rows, widths, bold_last_row=bold_last)
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_src.paragraph_format.space_before = Pt(4)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_src, source, font_size_pt=10.0)


def insert_apa_figure_block(doc, anchor_next_p, fig_path: Path) -> None:
    """Inserta título APA 7, imagen a 15,0 cm (300 DPI) y nota de figura justo antes de `anchor_next_p`."""
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    add_formatted_runs(p_num, f"**{FIGURA_1_NUM}**", font_size_pt=12.0)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{FIGURA_1_TITLE}*", font_size_pt=12.0)

    p_img = anchor_next_p.insert_paragraph_before("")
    p_img.style = doc.styles["Normal"]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(fig_path), width=Cm(15.0))

    p_note = anchor_next_p.insert_paragraph_before("")
    p_note.style = doc.styles["Normal"]
    p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(8)
    p_note.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_note, FIGURA_1_NOTE, font_size_pt=10.0)


def apply_docx(path: Path) -> tuple[list[str], list[str]]:
    """Inyecta el Capítulo 3 completo, tablas, Figura 1, índices y 5 referencias en .docx."""
    doc = docx.Document(str(path))
    orig_refs = [p.text.strip() for p in ref_paras(doc)]
    assert len(orig_refs) == 102, f"Se esperaban 102 referencias previas; halladas {len(orig_refs)}"

    # Capturar marcadores _Toc del Capítulo 3 y Capítulo 4 antes de editar
    cap3_bms_before: list[str] = []
    in_c3 = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c3 = True
        if t == "4. RESULTADOS":
            cap3_bms_before.extend(bm for bm in bookmarks(p) if bm.startswith("_Toc"))
            break
        if in_c3:
            cap3_bms_before.extend(bm for bm in bookmarks(p) if bm.startswith("_Toc"))
    assert len(cap3_bms_before) == 21, f"Se esperaban 21 marcadores _Toc Cap.3+4.RESULTADOS; hay {len(cap3_bms_before)}"

    fig_path = get_workspace_path(str(FIG1_REL))

    # 1. Reemplazar los 20 marcadores [Redacción correspondiente a ...] dentro del Capítulo 3
    for heading_text, items in CHAPTER_3_CONTENT.items():
        idx_h = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == heading_text), None)
        assert idx_h is not None, f"Encabezado no encontrado en DOCX: {heading_text!r}"
        marker_p = doc.paragraphs[idx_h + 1]
        assert marker_p.text.strip().startswith("[Redacción correspondiente a"), (
            f"Párrafo tras {heading_text!r} no es marcador: {marker_p.text!r}"
        )

        # Primer elemento siempre es un párrafo narrativo
        assert isinstance(items[0], str)
        marker_p.text = ""
        style_body_para(marker_p)
        add_formatted_runs(marker_p, items[0], font_size_pt=12.0)

        # Anchor inmediato después del marker_p para inserción ordenada
        anchor_after = doc.paragraphs[idx_h + 2]
        for extra in items[1:]:
            if isinstance(extra, str):
                np_ = anchor_after.insert_paragraph_before("")
                style_body_para(np_)
                add_formatted_runs(np_, extra, font_size_pt=12.0)
            elif isinstance(extra, dict) and extra.get("type") == "table":
                insert_apa_table_block(doc, anchor_after, extra["id"])
            elif isinstance(extra, dict) and extra.get("type") == "figure":
                insert_apa_figure_block(doc, anchor_after, fig_path)
            else:
                raise ValueError(f"Elemento desconocido en {heading_text}: {extra!r}")

    # 2. Actualizar Índice de figuras e Índice de tablas en los preliminares
    idx_fig_head = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "Índice de figuras")
    p_fig_break = doc.paragraphs[idx_fig_head + 1]
    assert "w:br" in p_fig_break._p.xml, "Se esperaba salto de página tras Índice de figuras"
    for fig_title, fig_pg in FIG_INDEX_ENTRIES:
        np_fig = make_index_tab_para(doc, fig_title, fig_pg)
        p_fig_break._p.addprevious(np_fig._p)

    p_tbl1_idx = next(p for p in doc.paragraphs if p.text.strip().startswith("Tabla 1: Operacionalización"))
    curr_tbl_idx = p_tbl1_idx._p
    for tbl_title, tbl_pg in TBL_INDEX_ENTRIES:
        np_tbl = make_index_tab_para(doc, tbl_title, tbl_pg)
        curr_tbl_idx.addnext(np_tbl._p)
        curr_tbl_idx = np_tbl._p

    # 3. Insertar las 5 nuevas referencias en orden alfabético estricto (102 -> 107) sin alterar previas
    items = [(sort_key(p.text.strip()), p._p) for p in ref_paras(doc)]
    for ref in sorted(NEW_REFS, key=sort_key):
        np_ = doc.add_paragraph()
        np_.style = doc.styles["Normal"]
        np_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = np_.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(6)
        pf.left_indent = Cm(1.27)
        pf.first_line_indent = Cm(-1.27)
        add_formatted_runs(np_, ref)
        sk = sort_key(ref)
        idx = next((i for i, (k, _) in enumerate(items) if sk < k), len(items))
        if idx == len(items):
            items[-1][1].addnext(np_._p)
        else:
            items[idx][1].addprevious(np_._p)
        items.insert(idx, (sk, np_._p))

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return orig_refs, cap3_bms_before


def render_md_section_items(items: list) -> str:
    """Convierte los párrafos, tablas y Figura 1 de una subsección a Markdown limpio."""
    chunks: list[str] = []
    for it in items:
        if isinstance(it, str):
            chunks.append(it)
        elif isinstance(it, dict) and it.get("type") == "table":
            num, title, headers, rows, _, src, _ = TABLE_SPECS[it["id"]]
            chunks.append(f"**{num}**  \n*{title}*")
            chunks.append(md_table(headers, rows))
            chunks.append(src)
        elif isinstance(it, dict) and it.get("type") == "figure":
            chunks.append(f"**{FIGURA_1_NUM}**  \n*{FIGURA_1_TITLE}*")
            chunks.append(f"![{FIGURA_1_TITLE}]({FIG1_REL.as_posix()})")
            chunks.append(FIGURA_1_NOTE)
    return "\n\n".join(chunks)


def apply_md(path: Path, docx_refs: list[str]) -> list[str]:
    """Actualiza Capítulo 3, Índice de figuras, Índice de tablas y 5 referencias en TESIS.md."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    c = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. Actualizar # Índice de figuras y # Índice de tablas
    fig_block_md = (
        "# Índice de figuras\n\n"
        "| Figura | Pág. |\n"
        "| :--- | :---: |\n"
        + "\n".join(f"| {t} | {pg} |" for t, pg in FIG_INDEX_ENTRIES)
    )
    assert "\n# Índice de figuras\n\n---\n" in c
    c = c.replace("\n# Índice de figuras\n\n---\n", f"\n{fig_block_md}\n\n---\n", 1)

    tbl1_line = "| Tabla 1: Operacionalización de variables del proyecto | 51 |"
    assert c.count(tbl1_line) == 1
    new_tbl_lines = "\n".join(f"| {t} | {pg} |" for t, pg in TBL_INDEX_ENTRIES)
    c = c.replace(tbl1_line, f"{tbl1_line}\n{new_tbl_lines}", 1)

    # 2. Reemplazar los 20 marcadores del Capítulo 3
    heading_prefix_map = {
        "3. DISEÑO METODOLÓGICO": "# 3. DISEÑO METODOLÓGICO",
        "3.1. Tipo de investigación": "## 3.1. Tipo de investigación",
        "3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional": "## 3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional",
        "3.3. Flujo de Trabajo del Sistema": "## 3.3. Flujo de Trabajo del Sistema",
        "3.4. Metodología de Trabajo (Kanban)": "## 3.4. Metodología de Trabajo (Kanban)",
        "3.4.1. Principios de Kanban aplicados al proyecto": "### 3.4.1. Principios de Kanban aplicados al proyecto",
        "3.4.2. Estructura del tablero Kanban": "### 3.4.2. Estructura del tablero Kanban",
        "3.5. Población y muestra": "## 3.5. Población y muestra",
        "3.5.1. Población": "### 3.5.1. Población",
        "3.5.2. Muestra": "### 3.5.2. Muestra",
        "a. Muestra documental institucional (Los 13 documentos de operaciones de TI)": "#### a. Muestra documental institucional (Los 13 documentos de operaciones de TI)",
        "b. Muestra del dataset sintético (400 conversaciones ShareGPT)": "#### b. Muestra del dataset sintético (400 conversaciones ShareGPT)",
        "c. Muestra del banco de pruebas (50 casos Ground Truth independientes)": "#### c. Muestra del banco de pruebas (50 casos Ground Truth independientes)",
        "d. Muestra de usuarios para la validación humana": "#### d. Muestra de usuarios para la validación humana",
        "3.6. Técnicas, instrumentos, equipos y materiales": "## 3.6. Técnicas, instrumentos, equipos y materiales",
        "3.6.1. Técnicas": "### 3.6.1. Técnicas",
        "3.6.2. Instrumentos": "### 3.6.2. Instrumentos",
        "3.6.3. Equipos": "### 3.6.3. Equipos",
        "3.6.4. Materiales": "### 3.6.4. Materiales",
        "3.6.5. Aspectos éticos de la investigación": "### 3.6.5. Aspectos éticos de la investigación",
    }

    for heading_text, items in CHAPTER_3_CONTENT.items():
        md_head = heading_prefix_map[heading_text]
        placeholder = f"[Redacción correspondiente a {heading_text}]"
        target = f"{md_head}\n\n{placeholder}"
        cnt = c.count(target)
        assert cnt == 1, f"Se esperaba 1 bloque {target!r}; hallados {cnt}"
        replacement = f"{md_head}\n\n{render_md_section_items(items)}"
        c = c.replace(target, replacement, 1)

    # 3. Referencias (102 -> 107) solo inserción alfabética
    pat = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m = re.search(pat, c, flags=re.DOTALL)
    assert m is not None
    orig_md_refs = [x.strip() for x in m.group(2).strip().split("\n\n") if x.strip()]
    assert len(orig_md_refs) == 102, f"Se esperaban 102 refs MD previas; halladas {len(orig_md_refs)}"

    merged = list(orig_md_refs)
    for ref in sorted(NEW_REFS, key=sort_key):
        sk = sort_key(ref)
        idx = next((i for i, cur in enumerate(merged) if sk < sort_key(cur)), len(merged))
        merged.insert(idx, ref)

    assert len(merged) == 107
    assert set(orig_md_refs).issubset(set(merged))
    assert [x.replace("*", "") for x in merged] == docx_refs, "Desajuste MD vs DOCX en referencias"

    c = c[: m.start(2)] + "\n\n".join(merged) + "\n" + c[m.end(2) :]
    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(c)
    return orig_md_refs


def verify(
    docx_path: Path,
    md_path: Path,
    orig_docx_refs: list[str],
    orig_md_refs: list[str],
    expected_bms: list[str],
) -> None:
    """Verifica cero marcadores en Cap. 3, 5 tablas, 1 figura, 107 referencias y marcadores intactos."""
    d = docx.Document(str(docx_path))

    # 1. Cero marcadores pendientes dentro del Capítulo 3 en DOCX
    in_c3 = False
    cap3_texts = []
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c3 = True
        if t == "4. RESULTADOS":
            break
        if in_c3:
            cap3_texts.append(t)
            assert not t.startswith("[Redacción correspondiente a"), f"Marcador sin redactar en Cap.3: {t}"
            assert "*" not in p.text and "`" not in p.text, f"Marcado crudo en DOCX Cap.3: {p.text[:80]!r}"

    # 2. Tablas (5 en total) e imagen (Figura 1) en DOCX
    assert len(d.tables) == 5, f"Se esperaban 5 tablas en DOCX; hay {len(d.tables)}"
    for tbl in d.tables[1:]:
        for row in tbl.rows:
            for cell in row.cells:
                assert "*" not in cell.text and "`" not in cell.text, f"Marcado crudo en tabla: {cell.text[:60]!r}"

    inline_shapes = len(d.inline_shapes)
    assert inline_shapes >= 1, f"Se esperaba Figura 1 embebida en DOCX; inline_shapes={inline_shapes}"

    # 3. Marcadores _Toc capturados antes de editar preservados intactos
    all_bms = [bm for p in d.paragraphs for bm in bookmarks(p)]
    for expected in expected_bms:
        assert expected in all_bms, f"Marcador perdido en DOCX: {expected}"

    # 4. Referencias: 102 -> 107 solo inserción, orden alfabético, Følstad y Ziegler en posición correcta
    final_refs = [p.text.strip() for p in ref_paras(d)]
    assert len(final_refs) == 107
    assert set(orig_docx_refs).issubset(set(final_refs))
    assert final_refs == sorted(final_refs, key=sort_key)
    idx_f = next(i for i, r in enumerate(final_refs) if r.startswith("Følstad"))
    assert final_refs[idx_f - 1].startswith("Fielding") and final_refs[idx_f + 1].startswith("Gao")
    idx_z = next(i for i, p in enumerate(d.paragraphs) if p.text.startswith("Ziegler, I."))
    assert "w:br" in d.paragraphs[idx_z + 1]._p.xml and d.paragraphs[idx_z + 2].text.strip() == "9. ANEXOS"

    # 5. Verificación MD: cero marcadores entre Cap. 3 y Cap. 4
    md = md_path.read_text(encoding="utf-8")
    cap3_md = md.split("# 3. DISEÑO METODOLÓGICO")[1].split("# 4. RESULTADOS")[0]
    assert "[Redacción correspondiente a" not in cap3_md
    assert "figura_1_flujo_sistema.png" in cap3_md
    assert md.count("Tabla 2") >= 2 and md.count("Tabla 5") >= 2
    assert len(orig_md_refs) == 102

    print(
        "[OK] Capítulo 3 redactado al 100% (20 secciones), Figura 1 (300 DPI) + Tablas 2–5 APA 7, "
        "Índices de figuras/tablas actualizados, marcadores intactos y 107 referencias (102 previas intactas)."
    )


def main() -> None:
    """Ejecuta validaciones previas, respaldo, actualización dual DOCX/MD y verificación final."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    preflight_texts(ws_md)
    print("[PREFLIGHT] Textos, citas (107 referencias), estilo y límites de capítulo validados.")
    if "--dry-run" in sys.argv:
        print("[DRY-RUN] Validación completada sin modificar archivos.")
        return

    try:
        # Comprobar bloqueo de escritura antes de iniciar respaldo/edición
        with open(ws_docx, "r+b"):
            pass
        create_backup(ws_docx)
        orig_docx, expected_bms = apply_docx(ws_docx)
    except PermissionError as exc:
        print(f"[BLOQUEO] El archivo {ws_docx.name} está bloqueado por Microsoft Word: {exc}")
        sys.exit(2)

    docx_refs = [p.text.strip() for p in ref_paras(docx.Document(str(ws_docx)))]
    orig_md = apply_md(ws_md, docx_refs)
    verify(ws_docx, ws_md, orig_docx, orig_md, expected_bms)


if __name__ == "__main__":
    main()
