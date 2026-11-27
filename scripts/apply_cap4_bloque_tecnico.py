"""
Redacta e inyecta el Bloque Técnico completo del Capítulo 4 (secciones 4 a 4.5.3) en
TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx (con guardado dual en OneDrive) y en TESIS.md:
- Embebe 10 figuras a 300 DPI (Figura 2 a Figura 11, incluyendo 3 capturas anonimizadas en producción).
- Construye 9 tablas en formato APA 7 (Tabla 6 a Tabla 14) de 15,0 cm sin bordes verticales y row 0 keep_with_next.
- Preserva intactos todos los encabezados/marcadores _Toc del Capítulo 4, las secciones reservadas 4.5.4 y 4.5.5
  y las 107 referencias existentes en la Sección 8.
- Actualiza dinámicamente Índice de figuras (_RefFig2.._RefFig11) e Índice de tablas (_RefTab6.._RefTab14) con PAGEREF.
"""

from __future__ import annotations

import re
import sys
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
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement, parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm, Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# =========================================================================
# 1. ESPECIFICACIÓN DE TABLAS (Tabla 6 – Tabla 14) EN FORMATO APA 7
# =========================================================================

TABLE_SPECS: dict[str, dict] = {
    "Tabla 6": {
        "num": "Tabla 6",
        "title": "Inventario cuantitativo de los 13 documentos oficiales sometidos a ingesta y transcripción multimodal",
        "headers": ["Documento institucional", "Módulo temático (Año)", "Págs.", "PDF (KB)", "MD (KB)", "Palabras"],
        "widths_cm": [5.2, 3.6, 1.3, 1.6, 1.5, 1.8],
        "bold_last": True,
        "page_break_before": True,
        "cached_pg": "74",
        "bm": "_RefTab6",
        "rows": [
            ["Manual de usuario del aula virtual docente", "Campus Virtual y Aprendizaje (2026)", "57", "5100,7", "83,7", "12 719"],
            ["Manual de usuario del sistema de gestión docente del campus virtual", "Campus Virtual y Aprendizaje (2025)", "53", "6062,3", "86,9", "11 983"],
            ["Manual de usuario del sistema de aprendizaje virtual para estudiantes", "Campus Virtual y Aprendizaje (2024)", "27", "2578,2", "41,5", "6099"],
            ["Manual de usuario del sistema de videoconferencia Zoom para docentes", "Campus Virtual y Aprendizaje (2020)", "24", "1980,8", "33,6", "4988"],
            ["Manual de usuario del sistema de videoconferencia Zoom para estudiantes", "Campus Virtual y Aprendizaje (2020)", "14", "1023,7", "16,4", "2463"],
            ["Manual de usuario de matrícula en línea", "Matrícula y Registros (2026)", "34", "8275,2", "52,8", "7843"],
            ["Manual de usuario del sistema de registros académicos orientado al estudiante y egresado", "Matrícula y Registros (2025)", "34", "2435,2", "55,8", "7616"],
            ["Reglamento de matrícula", "Matrícula y Registros (2025)", "15", "444,4", "32,1", "4387"],
            ["Reglamento de cobranza", "Pagos y Cobranzas (2026)", "30", "1047,4", "59,5", "10 368"],
            ["Manual de usuario de pagos virtuales", "Pagos y Cobranzas (2026)", "12", "927,7", "21,6", "3382"],
            ["Reglamento de grados y títulos", "Normativa y Trámites (2025)", "22", "563,6", "53,7", "7969"],
            ["Reglamento del estudiante", "Normativa y Trámites (2025)", "23", "493,6", "51,5", "7661"],
            ["Manual de usuario del sistema de gestión de biblioteca y catálogo en línea", "Biblioteca Virtual (2025)", "15", "1632,2", "16,9", "2429"],
            ["Total consolidado (13 documentos / 267 secciones atómicas)", "5 módulos operativos (2020–2026)", "360", "32 565,0", "606,0", "89 907"],
        ],
        "source": (
            "*Fuente:* Elaboración propia a partir de la ejecución del pipeline de ingesta multimodal "
            "(Google, 2026; Xu et al., 2026)."
        ),
    },
    "Tabla 7": {
        "num": "Tabla 7",
        "title": "Distribución estadística de longitud léxica e integridad estructural del dataset sintético ShareGPT (400 diálogos)",
        "headers": ["Métrica auditada", "Intervención usuario (human)", "Respuesta asistente (gpt)", "Conversación completa"],
        "widths_cm": [4.5, 3.5, 3.5, 3.5],
        "bold_last": False,
        "compact": True,
        "page_break_before": False,
        "cached_pg": "76",
        "bm": "_RefTab7",
        "rows": [
            ["Mínimo (palabras)", "13", "39", "178"],
            ["Máximo (palabras)", "84", "320", "548"],
            ["Media aritmética (palabras)", "42,3", "148,5", "306,1"],
            ["Mediana (palabras)", "42,0", "149,0", "295,0"],
            ["Desviación estándar (palabras)", "11,0", "64,5", "64,6"],
            ["Integridad y arquetipos", "134 frustrado_informal (33,50%); 133 formal_protocolar (33,25%); 133 docente (33,25%)", "280 monoturno (70,0%) y 120 multiturno (30,0%); peso consolidado: 1895,64 KB", "400 / 400 válidos (100,0%); 0 errores sintácticos; 0 IDs duplicados"],
        ],
        "source": (
            "*Fuente:* Reporte automático de auditoría estructural sobre el corpus consolidado "
            "(Barati et al., 2025; Ziegler et al., 2025)."
        ),
    },
    "Tabla 8": {
        "num": "Tabla 8",
        "title": "Estratificación por módulo temático y tipo de turno entre los subconjuntos Train (350) y Test (50)",
        "headers": ["Módulo temático", "Total ShareGPT", "Train (87,5%)", "Test (12,5%)", "Test monoturno", "Test multiturno"],
        "widths_cm": [4.6, 2.2, 2.0, 2.0, 2.1, 2.1],
        "bold_last": True,
        "page_break_before": False,
        "cached_pg": "78",
        "bm": "_RefTab8",
        "rows": [
            ["Campus Virtual y Aprendizaje", "130", "116", "14", "9", "5"],
            ["Matrícula y Registros", "110", "100", "10", "7", "3"],
            ["Pagos y Cobranzas", "70", "58", "12", "8", "4"],
            ["Normativa y Trámites", "55", "49", "6", "5", "1"],
            ["Biblioteca Virtual", "35", "27", "8", "5", "3"],
            ["Total consolidado", "400", "350", "50", "34 (68,0%)", "16 (32,0%)"],
        ],
        "source": (
            "*Fuente:* Elaboración propia a partir de la partición estratificada Train/Test aplicada sin fuga de datos "
            "(Garg & Mittal, 2026; Studer et al., 2021)."
        ),
    },
    "Tabla 9": {
        "num": "Tabla 9",
        "title": "Configuración experimental LoRA, telemetría registrada y balance energético estimado en Apple Silicon M4",
        "headers": ["Categoría", "Parámetro o métrica registrada", "Valor experimental observado"],
        "widths_cm": [3.5, 5.2, 6.3],
        "bold_last": False,
        "page_break_before": True,
        "cached_pg": "80",
        "bm": "_RefTab9",
        "rows": [
            ["Hardware y entorno", "Nodo de cómputo y runtime de ajuste", "Apple Mac Mini M4 (10 núcleos ARM64, 16 GB de memoria unificada) con Unsloth Studio y framework Apple MLX sobre GPU Metal"],
            ["Arquitectura y adaptadores LoRA", "Modelo base y configuración PEFT", "unsloth/gemma-4-E2B-it; LoRA rango r = 8, alfa = 8 (escala 1,0), dropout = 0,0 en 275 tensores (35 capas)"],
            ["Módulos lineales adaptados", "Capas de autoatención y MLP intervenidas", "q_proj, o_proj, gate_proj, up_proj, down_proj, per_layer_projection y per_layer_input_gate (35 capas); k_proj y v_proj (capas 0–14)"],
            ["Optimización", "Algoritmo, regularización y ventana", "AdamW 8 bits (weight_decay = 0,001), Cut Cross-Entropy (use_cce = true), secuencia máxima = 2048 tokens, semilla 3407"],
            ["Agenda de entrenamiento", "Lote efectivo, tasa y pasos globales", "Lote por paso = 2 con acumulación = 4 (lote efectivo = 8); 3,0 épocas; 132 pasos; warmup 5 pasos hasta 2,00 × 10⁻⁴ y decaimiento lineal hasta 1,57 × 10⁻⁶"],
            ["Telemetría en memoria y velocidad", "RAM unificada pico/media y throughput", "Pico de 13,99 GB (87,4% de 16 GB); media de 13,92 GB; velocidad media de 89,47 tokens/s (rango 63,42–99,43 tokens/s; 307 821 tokens totales)"],
            ["Duración medida en disco", "Ventana temporal exacta (logs del servidor)", "Entrenamiento LoRA: 4004 s (1 h 6 min 44 s); exportación GGUF: 309,8 s (5 min 9,8 s); total: 1 h 11 min 54 s"],
            ["Balance energético estimado", "Modelo analítico E = P × t sobre SoC M4", "SoC (~25 W entrenamiento / ~20 W cuantización): ~27,8 Wh + ~1,72 Wh = ~29,5 Wh en chip (~37,8 Wh totales en toma eléctrica)"],
        ],
        "source": (
            "*Fuente:* Registros oficiales `trainer_state.json` y `adapter_config.json` de Unsloth; estimación "
            "energética basada en tiempos medidos y envolvente térmica del Apple M4 según lineamientos de Green AI "
            "(Hannun et al., 2023; Schwartz et al., 2020; Unsloth AI, 2024)."
        ),
    },
    "Tabla 10": {
        "num": "Tabla 10",
        "title": "Artefactos exportados tras la cuantización GGUF y configuración de servicio local en Ollama",
        "headers": ["Artefacto o servicio", "Especificación técnica", "Tamaño / Tiempo", "Rol en la infraestructura Edge"],
        "widths_cm": [3.8, 5.2, 2.7, 3.3],
        "bold_last": False,
        "page_break_before": False,
        "cached_pg": "84",
        "bm": "_RefTab10",
        "rows": [
            ["Modelo cuantizado de lenguaje", "gemma-4-E2B-it.Q4_K_M.gguf (esquema k-quants de 4 bits)", "~3,41 GB (ahorro superior a 64% vs. ~9,5 GB BF16)", "Artefacto ejecutable principal para inferencia autorregresiva local con mapeo en memoria (Gerganov, 2024)"],
            ["Proyector multimodal", "gemma-4-E2B-it.BF16-mmproj.gguf (precisión bfloat16)", "~986 MB (exportado en 309,8 s totales)", "Codificador de características visuales acoplable para entradas multimodales de la familia Gemma 4"],
            ["Servidor de inferencia local", "Ollama (alias operativo sipangpt) con aceleración Metal", "Operación residente en Apple Silicon M4", "Expone API REST local optimizada para comparación directa frente a Sipán-STAIR (Ollama, 2024)"],
            ["Túnel cifrado Zero Trust", "Cloudflare Tunnel hacia subdominio ai-desa.sipangpt.com", "Latencia de enlace remota verificada (Tanda 4)", "Conecta de forma cifrada el nodo Edge local con la nube sin abrir puertos en el enrutador (Cloudflare, Inc., 2026)"],
        ],
        "source": (
            "*Fuente:* Metadatos de exportación Unsloth (`export_metadata.json`), bitácora de servidor GGUF y "
            "especificación técnica de Ollama y Cloudflare (Cloudflare, Inc., 2026; Gerganov, 2024; Ollama, 2024)."
        ),
    },
    "Tabla 11": {
        "num": "Tabla 11",
        "title": "Evaluación técnica y económica comparada: arquitectura contenerizada en VPS OVHcloud frente a despliegue serverless",
        "headers": ["Criterio de ingeniería", "Arquitectura serverless convencional", "Despliegue elegido (Next.js standalone + Docker en VPS OVHcloud)"],
        "widths_cm": [3.3, 5.5, 6.2],
        "bold_last": False,
        "page_break_before": False,
        "cached_pg": "90",
        "bm": "_RefTab11",
        "rows": [
            ["Tolerancia a latencia y timeouts", "Límites rígidos de ejecución por invocación HTTP (10 s a 60 s en planes estándar) que truncan flujos SSE complejos.", "Ejecución persistente en contenedor Docker (`node:22-alpine`) sin cortes prematuros ante los 45,00 s medios (hasta 176,02 s máx.) del razonamiento RAG."],
            ["Arranque en frío (cold starts)", "Penalización periódica de cientos de milisegundos a segundos al inicializar runtime y cliente Prisma tras inactividad.", "Proceso Node.js residente (`server.js`) con grupo de conexiones PostgreSQL caliente y respuesta inmediata de primer byte (Vercel, 2024)."],
            ["Co-ubicación con la base de datos", "Consultas externas a través de red pública con sobrecosto de red para recuperar árbol tocTree y fragmentos JSONB.", "Contenedores `app` y `db-prod` enlazados mediante red interna Docker Compose en un mismo nodo, minimizando latencia de lectura (Docker Inc., 2026a)."],
            ["Predictibilidad y costo mensual", "Facturación elástica por gigabyte-segundo y volumen de invocaciones, expuesta a picos en campañas de matrícula.", "Tarifa mensual fija y acotada en VPS Ubuntu 22.04 LTS (2 vCores, 4 GB RAM, 40 GB SSD) con respaldos automatizados y alta viabilidad institucional."],
        ],
        "source": (
            "*Fuente:* Elaboración propia sustentada en métricas reales de latencia del sistema e infraestructura "
            "productiva (Docker Inc., 2026a, 2026b; Vercel, 2024)."
        ),
    },
    "Tabla 12": {
        "num": "Tabla 12",
        "title": "Progresión experimental comparativa de las cuatro tandas de evaluación automatizada (N = 50 casos Ground Truth)",
        "headers": ["Tanda", "Condición experimental y modelos evaluados", "Exactitud Gemma-4 FT", "Exactitud Sipán-STAIR RAG", "Latencia media FT / RAG", "Hallazgo metodológico clave"],
        "widths_cm": [1.8, 3.9, 1.9, 2.2, 2.4, 2.8],
        "bold_last": True,
        "page_break_before": False,
        "cached_pg": "96",
        "bm": "_RefTab12",
        "rows": [
            ["Tanda 1", "Red de conectividad limitada; maxOutputTokens = 600, top_k = 3; Gemma-4 local vs. Gemini base; Juez gemini-3.5-flash y prueba exploratoria Jev", "14,00% (3 C / 8 P / 39 I)", "55,00% (22 C / 11 P / 17 I)", "11,89 s / 91,76 s", "Alta penalización de red en RAG; primera confirmación de superioridad fáctica (+41,00 puntos porcentuales)."],
            ["Tanda 2", "Red optimizada con precarga en memoria; maxOutputTokens = 600, top_k = 3; Juez gemini-3.5-flash", "6,00% (1 C / 4 P / 45 I)", "45,00% (19 C / 7 P / 24 I)", "12,15 s / 7,47 s", "Reversión temporal: con red estable, RAG resultó 38,5% más veloz que la inferencia local de Gemma-4."],
            ["Tanda 3", "Actualización a gemini-3.8-flash (razonamiento medio) aún con maxOutputTokens = 600, top_k = 3 e índice sin filtrar documentos DEINDEXED", "13,00% (5 C / 3 P / 42 I)", "20,00% (7 C / 6 P / 37 I)", "11,47 s / 8,43 s", "Tope de 600 tokens truncó 38/50 respuestas RAG (59,0 palabras medias) y se recuperaron 3 docs. fuera de alcance (0,0% alucinaciones)."],
            ["Tanda 4 (Oficial)", "Índice depurado (13 manuales INDEXED), maxOutputTokens = 2048, top_k = 4, ToC flexibilizado + gemini-3.8-flash vs. Gemma-4 remoto (ai-desa.sipangpt.com)", "5,00% (1 C / 3 P / 46 I)", "99,00% (49 C / 1 P / 0 I)", "13,64 s / 45,00 s", "0/50 truncamientos (241,1 palabras medias) y 0,0% alucinaciones en RAG frente a 92,0% en FT (+94,00 pp)."],
        ],
        "source": (
            "*Fuente:* Matriz consolidada de ejecuciones `tanda_1` a `tanda_4` y trazabilidad de calibración en el "
            "repositorio del sistema, auditadas bajo protocolo Reference-Guided LLM-as-a-Judge (Gu et al., 2026; "
            "Studer et al., 2021; Zheng et al., 2023)."
        ),
    },
    "Tabla 13": {
        "num": "Tabla 13",
        "title": "Resultados oficiales vigentes (Cuarta Tanda): métricas globales y desglose por módulo temático (N = 50)",
        "headers": ["Dimensión o módulo evaluado", "Gemma-4 Fine-Tuned (LoRA)", "Sipán-STAIR RAG", "Brecha / Impacto fáctico"],
        "widths_cm": [4.9, 3.2, 3.2, 3.7],
        "bold_last": False,
        "page_break_before": True,
        "cached_pg": "98",
        "bm": "_RefTab13",
        "rows": [
            ["Exactitud fáctica global (N = 50)", "5,00% (1 C, 3 P, 46 I)", "99,00% (49 C, 1 P, 0 I)", "+94,00 puntos porcentuales a favor de RAG"],
            ["Tasa de alucinación / respuesta incorrecta", "92,0% (46 casos)", "0,0% (0 casos)", "-92,0 puntos porcentuales (eliminación total)"],
            ["Cobertura de citas normativas verificables", "0,0% (0 / 50 respuestas)", "100,0% (50 / 50; media 1,30 citas)", "Trazabilidad completa hacia documentos oficiales"],
            ["Latencia total (media / mediana / DE)", "13,64 s / 13,79 s / 2,52 s", "45,00 s / 38,26 s / 28,45 s", "Recuperación ToC + coseno: 0,67 s medios (0,21 s mediana)"],
            ["Módulo: Campus Virtual y Aprendizaje (n = 14)", "7,14% (13,70 s)", "100,00% (46,57 s)", "+92,86 puntos porcentuales de exactitud"],
            ["Módulo: Pagos y Cobranzas (n = 12)", "0,00% (14,26 s)", "100,00% (47,74 s)", "+100,00 puntos porcentuales (cero alucinaciones)"],
            ["Módulo: Matrícula y Registros (n = 10)", "10,00% (13,45 s)", "95,00% (50,97 s)", "+85,00 puntos porcentuales (único caso parcial sin alucinación)"],
            ["Módulo: Biblioteca Virtual (n = 8)", "6,25% (13,33 s)", "100,00% (38,62 s)", "+93,75 puntos porcentuales de exactitud"],
            ["Módulo: Normativa y Trámites (n = 6)", "0,00% (13,00 s)", "100,00% (34,38 s)", "+100,00 puntos porcentuales en trámites críticos"],
        ],
        "source": (
            "*Fuente:* Registros JSON auditados de la Cuarta Tanda (`judge_evaluations_cache.json`, "
            "`run_sipan_stair_rag.json` y `run_gemma4_finetuned.json`), evaluados según Zheng et al. (2023)."
        ),
    },
    "Tabla 14": {
        "num": "Tabla 14",
        "title": "Validación experimental auxiliar con decisiones tipadas calibradas TypeSafe AI Jev (System One)",
        "headers": ["Métrica o módulo evaluado", "Gemma-4 Fine-Tuned (LoRA)", "Sipán-STAIR RAG", "Tendencia comparativa"],
        "widths_cm": [4.9, 3.2, 3.2, 3.7],
        "bold_last": False,
        "page_break_before": False,
        "cached_pg": "101",
        "bm": "_RefTab14",
        "rows": [
            ["Veredictos calibrados (C / P / I)", "0 C (0,0%) / 1 P (2,0%) / 49 I (98,0%)", "5 C (10,0%) / 16 P (32,0%) / 29 I (58,0%)", "-40,0 puntos porcentuales en veredictos incorrectos"],
            ["Exactitud calibrada Jev (%)", "1,00%", "26,00%", "+25,00 puntos porcentuales a favor de RAG"],
            ["Banderas de alucinación (probabilidad ≥ 0,50)", "98,0% (49 / 50 casos)", "82,0% (41 / 50 casos)", "-16,0 puntos porcentuales bajo criterio estricto"],
            ["Calidad técnica media (escala 0,00 a 3,00)", "0,33 / 3,00", "1,06 / 3,00", "+0,73 puntos (3,21 veces superior en rigor técnico)"],
            ["Campus Virtual (n = 14): exactitud / calidad", "0,00% / 0,37", "25,00% / 1,07", "+25,00 puntos porcentuales"],
            ["Pagos y Cobranzas (n = 12): exactitud / calidad", "0,00% / 0,30", "33,33% / 1,16", "+33,33 puntos porcentuales"],
            ["Matrícula y Registros (n = 10): exactitud / calidad", "5,00% / 0,30", "20,00% / 0,90", "+15,00 puntos porcentuales"],
            ["Biblioteca Virtual (n = 8): exactitud / calidad", "0,00% / 0,50", "12,50% / 0,95", "+12,50 puntos porcentuales"],
            ["Normativa y Trámites (n = 6): exactitud / calidad", "0,00% / 0,14", "41,67% / 1,26", "+41,67 puntos porcentuales"],
        ],
        "source": (
            "*Fuente:* Ejecución de auditoría tipada con TypeSafe AI Jev sobre las respuestas de la Primera Tanda "
            "(`tanda_1/jev_evaluations_cache.json`; latencia media del evaluador de 1167,89 ms), fundamentado en Gu "
            "et al. (2026) y Li et al. (2026)."
        ),
    },
}

# =========================================================================
# 2. ESPECIFICACIÓN DE FIGURAS (Figura 2 – Figura 11) EN FORMATO APA 7
# =========================================================================

FIGURE_SPECS: dict[str, dict] = {
    "Figura 2": {
        "num": "Figura 2",
        "title": "Curvas de convergencia de pérdida de entropía cruzada en entrenamiento y validación del modelo Gemma-4-E2B-it con LoRA (132 pasos)",
        "rel_path": Path("figures") / "figura_2_curvas_perdida_lora.png",
        "width_cm": 14.5,
        "cached_pg": "82",
        "bm": "_RefFig2",
        "note": (
            "*Nota.* Trazado directo desde la bitácora oficial `trainer_state.json` de Unsloth sobre 3,0 épocas "
            "(Goodfellow et al., 2016; Hu et al., 2021; Unsloth AI, 2024)."
        ),
    },
    "Figura 3": {
        "num": "Figura 3",
        "title": "Evolución de la norma euclidiana L2 del gradiente y programación de la tasa de aprendizaje durante el ajuste fino",
        "rel_path": Path("figures") / "figura_3_gradiente_y_lr_lora.png",
        "width_cm": 14.8,
        "cached_pg": "83",
        "bm": "_RefFig3",
        "note": (
            "*Nota.* Panel (a): estabilización asintótica de `grad_norm` por debajo del umbral unitario hasta 0,7833 "
            "en el paso 132. Panel (b): calentamiento lineal de 5 pasos hasta 2,00 × 10⁻⁴ seguido de decaimiento "
            "lineal hasta 1,57 × 10⁻⁶ (Goodfellow et al., 2016; Unsloth AI, 2024)."
        ),
    },
    "Figura 4": {
        "num": "Figura 4",
        "title": "Diagrama arquitectónico oficial de cuatro capas de la plataforma web SipánGPT (borde, VPS Docker, inferencia híbrida y CI/CD)",
        "rel_path": Path("figures") / "figura_4_arquitectura_4_capas.png",
        "width_cm": 14.8,
        "cached_pg": "91",
        "bm": "_RefFig4",
        "note": (
            "*Nota.* Elaboración propia con base en el despliegue productivo verificado (`Dockerfile`, `.github/workflows/deploy.yml` "
            "y topología de red híbrida), conforme a Cloudflare, Inc. (2026), Docker Inc. (2026a), GitHub, Inc. (2026) "
            "y Neon (2024)."
        ),
    },
    "Figura 5": {
        "num": "Figura 5",
        "title": "Interfaz conversacional operativa de SipánGPT mostrando generación en tiempo real y panel de citas normativas RAG verificables",
        "rel_path": Path("figures") / "figura_5_ui_chat_citas.png",
        "width_cm": 14.4,
        "cached_pg": "93",
        "bm": "_RefFig5",
        "note": (
            "*Nota.* Captura funcional de la plataforma web conversacional anonimizada conforme a la política ética de "
            "privacidad (Ministerio de Justicia y Derechos Humanos del Perú, 2024)."
        ),
    },
    "Figura 6": {
        "num": "Figura 6",
        "title": "Consola administrativa RBAC para gestión de la base de conocimiento, conteo de fragmentos e ingesta documental RAG",
        "rel_path": Path("figures") / "figura_6_ui_admin_ingesta.png",
        "width_cm": 14.4,
        "cached_pg": "94",
        "bm": "_RefFig6",
        "note": (
            "*Nota.* Vista operativa restringida al rol `ADMIN` (INCITS, 2012) para indexación y administración del "
            "acervo documental, debidamente anonimizada."
        ),
    },
    "Figura 7": {
        "num": "Figura 7",
        "title": "Módulo administrativo de políticas de recuperación semántica, control del umbral mínimo de similitud de coseno y cuotas de consumo",
        "rel_path": Path("figures") / "figura_7_ui_politicas_rag.png",
        "width_cm": 14.4,
        "cached_pg": "95",
        "bm": "_RefFig7",
        "note": (
            "*Nota.* Panel de gobernanza de hiperparámetros operativos en tiempo de ejecución (umbral de coseno en 50% "
            "y control diario de tokens), anonimizado según lineamientos éticos."
        ),
    },
    "Figura 8": {
        "num": "Figura 8",
        "title": "Comparativa de exactitud fáctica porcentual por módulo temático entre Gemma-4 Fine-Tuned y Sipán-STAIR RAG (Cuarta Tanda)",
        "rel_path": Path("figures") / "figura_8_exactitud_comparada_t4.png",
        "width_cm": 14.2,
        "cached_pg": "99",
        "bm": "_RefFig8",
        "note": (
            "*Nota.* Resultados oficiales vigentes evaluados por el árbitro `gemini-3.8-flash` bajo protocolo "
            "Reference-Guided LLM-as-a-Judge sobre los cinco módulos de TI (Zheng et al., 2023)."
        ),
    },
    "Figura 9": {
        "num": "Figura 9",
        "title": "Comparativa de latencia media de inferencia por módulo temático en la Cuarta Tanda (segundos)",
        "rel_path": Path("figures") / "figura_9_latencia_boxplots_t4.png",
        "width_cm": 14.2,
        "cached_pg": "100",
        "bm": "_RefFig9",
        "note": (
            "*Nota.* Medición de tiempos de respuesta extremo a extremo en milisegundos/segundos durante la ejecución "
            "de la Cuarta Tanda (`N = 50` consultas independientes)."
        ),
    },
    "Figura 10": {
        "num": "Figura 10",
        "title": "Exactitud calibrada comparada por módulo temático obtenida mediante decisiones tipadas con TypeSafe AI Jev (System One)",
        "rel_path": Path("figures") / "figura_10_jev_exactitud.png",
        "width_cm": 14.2,
        "cached_pg": "102",
        "bm": "_RefFig10",
        "note": (
            "*Nota.* Evaluación auxiliar independiente con salidas tipadas calibradas (`typesafe-ai/jev`) sobre la "
            "Primera Tanda, ratificando la ventaja direccional de Sipán-STAIR (Gu et al., 2026; Li et al., 2026)."
        ),
    },
    "Figura 11": {
        "num": "Figura 11",
        "title": "Calidad técnica y apego normativo medio por módulo temático (escala 0 a 3) según el evaluador TypeSafe AI Jev",
        "rel_path": Path("figures") / "figura_11_jev_calidad_tecnica.png",
        "width_cm": 14.2,
        "cached_pg": "103",
        "bm": "_RefFig11",
        "note": (
            "*Nota.* Puntajes medios en calidad técnica procedimental (1,06/3,00 para Sipán-STAIR frente a 0,33/3,00 "
            "para Gemma-4 Fine-Tuned) conforme a Li et al. (2026)."
        ),
    },
}

# =========================================================================
# 3. CONTENIDO COMPLETO POR SUBSECCIÓN (4. a 4.5.3)
# =========================================================================

CHAPTER_4_CONTENT: dict[str, list] = {
    "4. RESULTADOS": [
        (
            "Los resultados de la presente investigación se organizan de forma secuencial siguiendo las fases del marco "
            "CRISP-DM extendido con compuertas de calidad CRISP-ML(Q) y criterios de sostenibilidad CRISP-ML(QS) "
            "(Garg & Mittal, 2026; Studer et al., 2021). En primer término se exponen los productos empíricos de la "
            "preparación e ingesta de datos, detallando la transcripción multimodal de los 13 documentos normativos "
            "institucionales, la síntesis balanceada de 400 diálogos en formato `ShareGPT` y la partición estratificada "
            "en subconjuntos de entrenamiento y prueba ciega."
        ),
        (
            "A continuación se documentan los hallazgos técnicos de las dos ramas experimentales contrastadas: la Rama A, "
            "centrada en el ajuste fino supervisado mediante adaptadores de bajo rango (`LoRA`) sobre hardware de borde "
            "Apple Silicon M4 con cuantización `GGUF Q4_K_M` y la Rama B, concretada en la arquitectura híbrida de "
            "recuperación jerárquica Sipán-STAIR sobre PostgreSQL, Next.js 16 y despliegue contenerizado Docker "
            "en servidor productivo (Docker Inc., 2026a; Gerganov, 2024; Hu et al., 2021; Lewis et al., 2020). "
            "Finalmente, los apartados `4.5.1` a `4.5.3` reportan la validación técnica automatizada de desempeño "
            "fáctico, latencia y auditoría tipada sobre los 50 casos de prueba, dejando reservados los apartados "
            "`4.5.4` y `4.5.5` para la posterior evaluación humana de usabilidad e inferencia estadística de hipótesis."
        ),
    ],
    "4.1. Construcción del dataset de soporte en operaciones de TI": [
        (
            "La construcción del corpus institucional de soporte en operaciones de TI se materializó mediante una "
            "cadena reproducible de dos repositorios desacoplados: un módulo de ingesta y transcripción técnica "
            "multimodal y una fábrica controlada de síntesis conversacional. Conforme a la literatura reciente sobre "
            "adaptación de modelos de lenguaje en dominios específicos mediante conjuntos sintéticos curados, la "
            "calidad del corpus se aseguró anclando cada muestra sintética a segmentos documentales verificados y "
            "eliminando toda información sensible desde el diseño (Barati et al., 2025; Xu et al., 2026; Ziegler et al., 2025)."
        ),
    ],
    "4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales": [
        (
            "A partir de los enlaces institucionales de transparencia pública catalogados en el módulo extractor, el "
            "pipeline descargó de forma automatizada los 13 archivos PDF oficiales correspondientes a cinco módulos "
            "operativos de TI (Campus Virtual y Aprendizaje, Matrícula y Registros, Pagos y Cobranzas, Normativa y "
            "Trámites, así como Biblioteca Virtual), acumulando exactamente 360 páginas y 32 565,0 KB "
            "(~31,80 MB) de documentación binaria vigente en el periodo 2020–2026."
        ),
        (
            "Para preservar tablas de tasas, cronogramas y capturas de pantallas de interfaces gráficas que suelen "
            "deteriorarse con extractores de texto plano tradicionales, cada documento fue fragmentado en memoria "
            "en lotes de 6 páginas mediante `pypdf` y transcrito con la API multimodal de Google Gemini (`google-genai`, "
            "modelo `gemini-3.5-flash` con respaldo automático en `gemini-3.5-flash-lite` y espera con retroceso "
            "exponencial ante límites HTTP 429 o 503; Google, 2026). El prompt de transcripción obligó a conservar la "
            "jerarquía de encabezados Markdown e incorporar bloques analíticos estandarizados para describir tablas e "
            "interfaces visuales, consolidando 606,0 KB de texto normalizado con 89 907 palabras (ver Tabla 6)."
        ),
        {"type": "table", "id": "Tabla 6"},
    ],
    "4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos)": [
        (
            "Sobre el corpus normalizado en Markdown, el módulo lector segmentó los 333 encabezados originales en "
            "267 secciones semánticas atómicas de densidad temática homogénea (~500 a 1500 palabras por unidad). "
            "Estas secciones alimentaron la fábrica de datos sintéticos apoyada en generación con esquema JSON "
            "estricto validado en tiempo de ejecución mediante Pydantic v2 (Pydantic Services Inc., 2025), mitigando la generación libre no verificada "
            "(Fan et al., 2026; Google, 2026; Xu et al., 2026)."
        ),
        (
            "En coherencia con la estrategia sostenible de curación de conjuntos compactos pero de alta fidelidad "
            "normativa planteada por Garg y Mittal (2026) y Ziegler et al. (2025), se produjeron exactamente 400 "
            "diálogos válidos empaquetados en formato dual nativo `ShareGPT` (campo `conversations` con roles "
            "`system`, `human` y `gpt`) y `ChatML` (campo `messages`; Kim, 2025), alcanzando 1895,64 KB en el archivo "
            "`dataset_consolidado.jsonl` con cero errores sintácticos y cero identificadores duplicados. La matriz "
            "estratificada respetó la proporción 70,0% monoturno (280 diálogos) frente a 30,0% multiturno "
            "(120 diálogos) y equilibró tres arquetipos de usuario reales en razón 1:1:1: `frustrado_informal` "
            "(134 casos; 33,50%, incorporando modismos coloquiales regionales), `formal_protocolar` (133 casos; 33,25%) "
            "y `docente` (133 casos; 33,25%), tal como se resume en la Tabla 7."
        ),
        {"type": "table", "id": "Tabla 7"},
    ],
    "4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50)": [
        (
            "Con el fin de garantizar una evaluación comparativa libre de fuga de información (*data leakage*) en "
            "observancia de las compuertas de calidad descritas por Studer et al. (2021), los 400 diálogos validados "
            "del repositorio público estructurado fueron divididos de manera estratificada en un subconjunto de "
            "entrenamiento compuesto por 350 conversaciones (`Train`, 87,5%) y un banco ciego de evaluación "
            "conformado por 50 casos independientes (`Test`, 12,5%, persistido en `benchmark_test_50.jsonl`), "
            "destinado exclusivamente a las pruebas comparativas entre las Ramas A y B."
        ),
        (
            "Como detalla la Tabla 8, la realización efectiva del subconjunto de prueba conservó cobertura "
            "proporcional sobre los cinco módulos de TI bajo estudio (14 casos en Campus Virtual y Aprendizaje, 12 en "
            "Pagos y Cobranzas, 10 en Matrícula y Registros, 8 en Biblioteca Virtual y 6 en Normativa y Trámites), "
            "distribuidos operacionalmente en 34 consultas monoturno (68,0%) y 16 interacciones multiturno (32,0%), "
            "asegurando representatividad balanceada de escenarios reales de soporte institucional (Studer et al., 2021; "
            "Ziegler et al., 2025)."
        ),
        {"type": "table", "id": "Tabla 8"},
    ],
    "4.2. Entrenamiento y comparación de modelos Transformers": [
        (
            "La Rama A experimental materializó el paradigma de aprendizaje paramétrico mediante adaptación supervisada "
            "de pesos (*Fine-Tuning*) sobre un Transformer instruccional compacto ejecutado en infraestructura local de "
            "borde, con el propósito empírico de contrastar su precisión normativa y tasa de alucinación frente a la "
            "arquitectura de recuperación aumentada sin ajuste de pesos (Hu et al., 2021; Lewis et al., 2020)."
        ),
    ],
    "4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth": [
        (
            "El ajuste fino supervisado se ejecutó íntegramente de manera local en el Nodo Edge compuesto por un "
            "equipo Apple Mac Mini con chip Apple Silicon M4 de 10 núcleos (arquitectura ARM64 y 16 GB de memoria "
            "unificada) bajo el framework Apple MLX con aceleración de GPU Metal integrada, operando sobre el entorno Unsloth Studio "
            "(Apple Inc., 2024; Hannun et al., 2023; Unsloth AI, 2024). Al emplear `Cut Cross-Entropy` (`use_cce = true`) y optimización "
            "AdamW en 8 bits (`weight_decay = 0,001`), el entrenamiento inyectó adaptadores LoRA (`r = 8`, `alfa = 8`, "
            "`dropout = 0,0`) sobre 275 tensores lineales repartidos en las 35 capas de la red dentro de una "
            "ventana de contexto de `2048` tokens (semilla aleatoria `3407`)."
        ),
        (
            "De acuerdo con la telemetría auditada en `trainer_state.json` y los registros del servidor local, las "
            "3,0 épocas (`132` pasos globales con lote efectivo de 8 muestras y 307 821 tokens procesados) "
            "demandaron 4004 s (1 h 6 min 44 s) a una velocidad promedio de 89,47 tokens/s (mínima de 63,42 y "
            "máxima de 99,43 tokens/s), registrando un consumo pico de memoria unificada de 13,99 GB (87,4% de "
            "los 16 GB físicos; promedio de 13,92 GB). Adicionalmente, la fase posterior de exportación y cuantización "
            "requirió 309,8 s (5 min 9,8 s), acumulando un tiempo total experimental de 1 h 11 min 54 s. Dado "
            "que macOS no conserva retrospectivamente series históricas continuas de vatios sin captura activa de "
            "`powermetrics`, el balance energético se estimó analíticamente bajo el paradigma Green AI mediante la "
            "ecuación `E = P × t` (Schwartz et al., 2020) considerando la envolvente térmica del SoC Apple M4 (~25 W "
            "bajo carga MLX sostenida y ~20 W en cuantización CPU), arrojando aproximadamente 27,8 Wh (0,0278 kWh) "
            "durante el entrenamiento y 1,72 Wh en exportación, para un total cercano a 29,5 Wh en el procesador "
            "(~37,8 Wh en toma eléctrica, frente a consumos órdenes de magnitud superiores en aceleradores dedicados "
            "de centro de datos; Garg & Mittal, 2026; Green Software Foundation, 2024; Unión Europea, 2024). Para "
            "auditorías energéticas futuras se recomienda registrar telemetría directa por segundo mediante la "
            "herramienta nativa `powermetrics`. Los parámetros completos se detallan en la Tabla 9."
        ),
        {"type": "table", "id": "Tabla 9"},
    ],
    "4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM)": [
        (
            "Se seleccionó la variante instruccional `unsloth/gemma-4-E2B-it` perteneciente a la familia abierta "
            "Gemma derivada de la tecnología de investigación de Google (Gemma Team, 2024; Unsloth AI, 2024). Esta "
            "elección respondió a criterios estrictos de ingeniería de borde y eficiencia en parámetros: su tamaño "
            "efectivo cercano a dos mil millones de parámetros en 35 capas Transformer equilibra capacidad de "
            "seguimiento de instrucciones, razonamiento estructurado en español y compatibilidad multimodal nativa sin "
            "desbordar el presupuesto de 16 GB de memoria unificada del nodo M4 (Chavan et al., 2024; Wang et al., 2025)."
        ),
        (
            "Frente a arquitecturas fundacionales de 7B a 70B parámetros que exigen GPU discretas de alta potencia y "
            "elevado costo eléctrico, la selección de un modelo compacto optimizado con Unsloth permitió mantener la "
            "ocupación máxima en 13,99 GB con margen operativo estable para la interfaz y los procesos del sistema "
            "operativo, materializando los postulados de sostenibilidad computacional en inteligencia artificial local "
            "(Garg & Mittal, 2026; Schwartz et al., 2020; Zhou et al., 2019)."
        ),
    ],
    "4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida": [
        (
            "La adaptación paramétrica empleó el método LoRA (*Low-Rank Adaptation*; Hu et al., 2021), mediante el "
            "cual se congelan los pesos preentrenados `W₀` y la actualización de cada matriz lineal se parametriza "
            "como `W = W₀ + (α / r)(B · A)`, restringiendo el ajuste al producto de dos matrices de rango intrínseco "
            "`r = 8` con factor de escala unitario (`α / r = 1,0`). Esta descomposición redujo drásticamente los "
            "parámetros entrenables respecto al modelo completo sin sacrificar expresividad adaptativa (Dettmers et al., 2023)."
        ),
        (
            "La evolución de la función de pérdida de entropía cruzada (*cross-entropy loss*; Goodfellow et al., 2016) "
            "registrada en los 132 pasos globales evidencia una rápida asimilación del estilo conversacional "
            "institucional sin indicios de sobreajuste (ver Figura 2). En entrenamiento, la pérdida partió de "
            "3,6829 en el paso 1 (pico transitorio de 3,8930 en el paso 4), descendió abruptamente durante la "
            "primera época hasta situarse por debajo de 1,70 alrededor del paso 28 y alcanzó 1,3430 al cierre en "
            "el paso 132 (mínimo puntual observado de 1,1069). De forma concordante, las 11 mediciones periódicas sobre "
            "el conjunto de evaluación mostraron una reducción estrictamente monotónica de `eval_loss` desde 1,7780 "
            "en el paso 13 (`perplejidad = 5,9181`) hasta 1,3219 en el paso 132 (`perplejidad = 3,7504`). Al "
            "permanecer la pérdida de validación por debajo de la pérdida final de entrenamiento (`1,3219 < 1,3430`), "
            "se verifica capacidad de generalización sintáctica y ausencia de memorización espuria (Goodfellow et al., "
            "2016; Studer et al., 2021)."
        ),
        {"type": "figure", "id": "Figura 2"},
    ],
    "4.2.4. Estabilidad del gradiente y convergencia asintótica": [
        (
            "La auditoría conjunta de la norma euclidiana `ℓ₂` del gradiente (`grad_norm`) y la programación de la "
            "tasa de aprendizaje (`learning_rate`) confirma estabilidad numérica sostenida a lo largo de las tres "
            "épocas de optimización (Goodfellow et al., 2016). Como ilustra la Figura 3, durante la ventana inicial "
            "de calentamiento (*warmup* lineal de 5 pasos) la tasa de aprendizaje ascendió progresivamente desde `0,0` "
            "en el paso 1 hasta alcanzar su valor máximo de `2,00 × 10⁻⁴` en el paso 6, conteniendo la perturbación "
            "inicial de los gradientes al adaptar pesos preentrenados hacia el dominio universitario (inicio en `16,33` "
            "y pico máximo controlado de `20,26` en el paso 3)."
        ),
        (
            "Superado el primer quinto del entrenamiento, la norma del gradiente cayó rápidamente por debajo de `2,0` "
            "y se estabilizó asintóticamente alrededor de la franja `0,55–1,20` con escasos picos transitorios "
            "acotados (máximo intermedio de 4,00 en el paso 88), acompañando el decaimiento lineal de la tasa de "
            "aprendizaje hasta `1,57 × 10⁻⁶` y concluyendo con una norma final de `0,7833` en el paso 132. "
            "Estos valores descartan fenómenos de explosión o desvanecimiento del gradiente y certifican una "
            "convergencia limpia del optimizador AdamW de 8 bits (Chavan et al., 2024; Goodfellow et al., 2016)."
        ),
        {"type": "figure", "id": "Figura 3"},
    ],
    "4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local": [
        (
            "Concluido el entrenamiento de adaptadores, Unsloth fusionó matemáticamente las matrices LoRA sobre los "
            "pesos base y ejecutó la conversión a formato binario unificado GGUF (*GPT-Generated Unified Format*; "
            "Gerganov, 2024; Unsloth AI, 2024) en 309,8 s (`5 min 9,8 s`). Se aplicó cuantización mixta de 4 bits "
            "por superbloques `Q4_K_M`, que comprime el modelo de lenguaje desde ~9,5 GB en precisión BF16 hasta "
            "~3,41 GB (reducción superior al 64% en memoria) preservando mayor resolución en matrices críticas de "
            "atención y proyecciones MLP, además de exportar de forma modular el proyector multimodal en `bfloat16` "
            "(~986 MB) conforme a las técnicas modernas de compresión descritas por Chavan et al. (2024)."
        ),
        (
            "El archivo resultante fue empaquetado como modelo `sipangpt` dentro del servidor local Ollama en el "
            "Mac Mini M4 aprovechando carga directa en memoria (`mmap`) y aceleración Metal (Apple Inc., 2024; "
            "Ollama, 2024). Para permitir las pruebas comparativas reproducibles desde equipos remotos sin exponer "
            "puertos en la red local ni comprometer la privacidad institucional, el punto de enlace local se publicó "
            "únicamente a través de un túnel cifrado de Cloudflare Tunnel bajo el subdominio dedicado "
            "`ai-desa.sipangpt.com` (Cloudflare, Inc., 2026), según resume la Tabla 10."
        ),
        {"type": "table", "id": "Tabla 10"},
    ],
    "4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR": [
        (
            "En contraste con la Rama A puramente paramétrica, la Rama B implementó la arquitectura Sipán-STAIR "
            "(*Structure-Aware Tree & Article-Indexed Retrieval*, readaptación terminológica propia derivada del "
            "marco STAIR de Kumar et al., 2026), formulada sobre los principios de Generación Aumentada por "
            "Recuperación (RAG) modular y consciente de estructura propuestos en la literatura actual (Gao et al., "
            "2023; Kumar et al., 2026; Lewis et al., 2020; Majri, 2026; Zhao et al., 2024). Antes de iniciar la "
            "recuperación documental, "
            "toda consulta entrante atraviesa el módulo normalizador de lenguaje natural (`rewriteAndExpandQuery`), que "
            "evalúa inicialmente 11 reglas heurísticas de latencia nula para intenciones frecuentes y, en consultas "
            "coloquiales complejas (≥ 8 caracteres), recurre a una expansión semántica acotada en 2500 ms con Gemini "
            "Flash-Lite, estandarizando modismos estudiantiles hacia terminología reglamentaria oficial (Google, 2026)."
        ),
    ],
    "4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree)": [
        (
            "Durante el alta administrativa de cada documento en la plataforma, el procesador `extractAndStructureToMarkdown` "
            "carga el archivo binario hacia Google Files API con mecanismo de reintentos (respaldo inline Base64 para "
            "archivos ≤ 14 MB) e invoca la transcripción multimodal estructurada con Gemini (`maxOutputTokens = 65 536`, "
            "temperatura `0,1` y hasta cinco pasadas automáticas de continuación cuando ocurre `MAX_TOKENS`), garantizando "
            "transcripción íntegra de reglamentos extensos y trazabilidad de páginas mediante marcadores `--- Página X ---` "
            "(Google, 2026)."
        ),
        (
            "Sobre el Markdown resultante, la función `extractTocTreeFromMarkdown` analiza secuencialmente los "
            "encabezados de Títulos (`#`), Capítulos (`##`) y Artículos (`###`), construyendo un árbol jerárquico "
            "canónico de Tabla de Contenidos (`DocumentTocTree`) que conserva identificadores numéricos y páginas de "
            "referencia (ver arquitectura general en Gao et al., 2023; Kumar et al., 2026; Majri, 2026). Esta estructura "
            "se persiste directamente como "
            "objeto JSONB en la columna `toc_tree` (`Document.tocTree`) de PostgreSQL 16 mediante Prisma ORM, marcando "
            "el documento en estado `INDEXED` (PostgreSQL Global Development Group, 2024; Prisma Data, 2024)."
        ),
    ],
    "4.3.2. Poda de árbol en memoria (routeQueryToToCBranches)": [
        (
            "En tiempo de inferencia, la Etapa 1 de Sipán-STAIR evita ejecutar búsquedas vectoriales ciegas sobre "
            "cientos de cláusulas irrelevantes mediante poda en memoria ejecutada por `routeQueryToToCBranches` "
            "(Gao et al., 2023; Kumar et al., 2026; Majri, 2026). El algoritmo recupera los documentos activos en estado `INDEXED` con `tocTree` no "
            "nulo en PostgreSQL 16 (hasta 50 documentos filtrables por categoría temática; PostgreSQL Global Development "
            "Group, 2024), normaliza la consulta mediante descomposición Unicode NFD sin diacríticos y descarta palabras "
            "vacías en español reteniendo términos sustantivos (≥ 3 caracteres)."
        ),
        (
            "A continuación, un evaluador heurístico jerárquico detecta referencias numéricas directas a artículos "
            "(asignando una bonificación de `+0,70` cuando coincide el artículo citado) y pondera coincidencias "
            "léxicas exactas o por raíces de al menos 5 caracteres en título del documento (`+0,20`), capítulo "
            "(`+0,25`) y artículo (`+0,35`). Todas las rutas que superan el umbral mínimo (`≥ 0,20` a nivel de artículo "
            "o `≥ 0,25` en capítulo) se ordenan descendentemente (acotadas en `1,0`) y el enrutador selecciona las "
            "6 ramas normativas candidatas más afines, acotando el espacio de búsqueda previo al cálculo vectorial "
            "(Gao et al., 2023; Kumar et al., 2026; Majri, 2026; Zhao et al., 2024)."
        ),
    ],
    "4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs": [
        (
            "Con el objetivo de corregir la fragmentación arbitraria por número fijo de tokens que trunca requisitos o "
            "condiciones legales a mitad de párrafo, `splitTextIntoStructuralChunks` segmenta cada texto tomando como "
            "frontera semántica natural los Títulos, Capítulos y Artículos del reglamento (Gao et al., 2023). Cada "
            "artículo completo se empaqueta como unidad indivisible hasta un tope de `3000` caracteres "
            "(`maxArticleChars`), subdividiéndose por saltos de párrafo únicamente cuando un artículo excepcionalmente "
            "extenso supera dicho límite e incorporando el sufijo `(Parte k/N)`."
        ),
        (
            "De manera sistemática, cada fragmento recibe en su cabecera la ruta jerárquica completa o *breadcrumb* "
            "con formato `[Título del Documento > Título > Capítulo > Artículo]`, acompañado de metadatos de control "
            "(`categoria`, `titulo`, `capitulo`, `articulo`, `nodeType`, `isLeaf`, `anio_vigencia`, `estado` y "
            "`pageNumber`). Esta técnica de enriquecimiento contextual preserva el marco normativo completo dentro de "
            "cada vector y asegura que el modelo generador cite exactamente el documento, capítulo y artículo "
            "correspondientes (Lewis et al., 2020; Zhao et al., 2024)."
        ),
    ],
    "4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2": [
        (
            "La capa de almacenamiento utiliza PostgreSQL 16 dentro del contenedor dedicado `db-prod`, donde el "
            "flujo automatizado de despliegue habilita la extensión `pgvector` (`CREATE EXTENSION IF NOT EXISTS "
            "vector`) preparada para indexación aproximada de alta escala mediante grafos HNSW (Kane, 2024; Malkov & "
            "Yashunin, 2020; PostgreSQL Global Development Group, 2024). En la etapa de ingesta, todos los fragmentos "
            "estructurales son vectorizados en sublotes controlados de `25` unidades (pausa de `600 ms` y hasta 5 "
            "reintentos adaptativos ante cuotas HTTP 429) con el modelo `gemini-embedding-2` (Google, 2026) a "
            "través de la librería Vercel AI SDK, persistiendo los vectores junto a sus metadatos en la columna "
            "`DocumentChunk.metadata.embedding` (JSONB) respaldada por índices relacionales B-Tree sobre `document_id` "
            "y `page_number` en Prisma ORM (Prisma Data, 2024)."
        ),
        (
            "Durante la Etapa 2 (*Leaf Retrieval*) de `searchKnowledgeBase`, el motor combina hasta 40 fragmentos "
            "prioritarios pertenecientes a las 6 ramas ToC podadas con fragmentos complementarios por palabras clave "
            "(hasta 60 candidatos totales, contando con una red de seguridad de 40 fragmentos recientes ante ausencia "
            "de coincidencias iniciales). Posteriormente calcula la similitud de coseno exacta frente al vector "
            "de la consulta, añade un impulso estructural (*boost*) de +0,05 a fragmentos alineados con las "
            "ramas ToC identificadas, filtra por el umbral configurable `minSimilarityScore` (`0,50` por defecto, con "
            "piso de contingencia `0,35` y respaldo léxico ante fallos de API) y retorna los `topK = 4` fragmentos "
            "de mayor relevancia al generador (Gao et al., 2023; Zhao et al., 2024)."
        ),
    ],
    "4.4. Desarrollo de la plataforma web conversacional (SipánGPT)": [
        (
            "La plataforma web productiva SipánGPT (desplegada en producción bajo `https://sipangpt.com`) integra "
            "en un aplicativo unificado de ingeniería full-stack el motor de recuperación Sipán-STAIR, la gestión "
            "documental jerárquica, el registro detallado de consumo de tokens por concepto (`TokenUsageLog`), el "
            "control de acceso por roles y la interfaz conversacional en tiempo real para la comunidad universitaria "
            "(Docker Inc., 2026a; INCITS, 2012; Vercel, 2024)."
        ),
    ],
    "4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK)": [
        (
            "La aplicación se implementó con Next.js 16.3.1 (App Router y empaquetado autónomo `output: 'standalone'`), "
            "React 19.2.8 y TypeScript 5 (Meta Platforms, 2024; Vercel, 2024), empleando Vercel AI SDK v7 "
            "(`ai ^7.0.66`) exclusivamente como biblioteca agnóstica de abstracción de flujos de streaming y conexión "
            "multi-proveedor en servidor. Si bien dicho ecosistema suele asociarse a despliegues *serverless* en la nube, "
            "la ingeniería del proyecto justificó contenerizar el binario `standalone` mediante Docker (`node:22-alpine`) "
            "sobre un VPS OVHcloud (`Ubuntu 22.04 LTS`, 2 vCores, 4 GB de RAM y 40 GB SSD) en lugar de funciones "
            "*serverless* efímeras por cuatro razones técnicas y económicas determinantes (ver Tabla 11)."
        ),
        (
            "En primer lugar, las funciones *serverless* imponen tiempos límite estrictos de ejecución por petición HTTP "
            "que interrumpirían las consultas RAG con razonamiento profundo (*thinking process*), cuya latencia media "
            "alcanzó 45,00 s (con máximos de hasta 176,02 s). En segundo lugar, el contenedor persistente suprime "
            "los arranques en frío (*cold starts*) manteniendo vivo el servidor `node server.js` y el enlace de Prisma ORM "
            "(Prisma Data, 2024). En tercer lugar, la co-ubicación de los contenedores `app` y `db-prod` dentro de una red "
            "interna Docker elimina latencia de red pública al leer `tocTree` y fragmentos `JSONB` (Docker Inc., 2026a). "
            "Finalmente, la infraestructura VPS garantiza previsibilidad presupuestaria mensual frente a cobros variables "
            "por volumen de cómputo en periodos críticos de matrícula (Docker Inc., 2026b)."
        ),
        {"type": "table", "id": "Tabla 11"},
    ],
    "4.4.2. Arquitectura general del sistema SipánGPT": [
        (
            "La topología integral implementada organiza el sistema en cuatro capas funcionales desacopladas "
            "(Figura 4). En la Capa 1 (Borde y Seguridad Perimetral), la red de Cloudflare gestiona la "
            "resolución DNS de `sipangpt.com`, terminación criptográfica SSL/TLS en modo *Full Strict* y mitigación de "
            "tráfico anómalo (Cloudflare, Inc., 2026). En la Capa 2 (Producción Contenerizada sobre VPS OVHcloud), "
            "`Docker Compose` orquesta la red interna privada que conecta el contenedor web `app` (construido mediante "
            "`Dockerfile` multietapa en tres fases: `deps`, `builder` con `prisma generate` y `runner` endurecido bajo "
            "el usuario no privilegiado `nextjs`, UID `1001`) con el contenedor `db-prod` de PostgreSQL 16 y extensión "
            "`pgvector` (Docker Inc., 2026a; Kane, 2024; Merkel, 2014)."
        ),
        (
            "En la Capa 3 (Inferencia Híbrida) convergen dos rutas de cómputo: la nube de Google Gemini API para "
            "la generación aumentada RAG, embeddings `gemini-embedding-2` y transcripción OCR (Google, 2026); junto con "
            "el enlace privado mediante Cloudflare Tunnel (`ai-desa.sipangpt.com`) hacia el nodo de borde Mac Mini "
            "M4 ejecutando Ollama para pruebas de inferencia local `GGUF Q4_K_M` (Ollama, 2024). Finalmente, la "
            "Capa 4 (CI/CD y Desarrollo Aislado) automatiza la compilación y publicación en GitHub Container "
            "Registry (`ghcr.io`) mediante GitHub Actions ante actualizaciones en `main`, `feature/V2` o etiquetas "
            "`v*.*.*`, desplegando vía SSH sobre el VPS con verificación automática de salud (`pg_isready`), activación "
            "de extensión vectorial (`CREATE EXTENSION IF NOT EXISTS vector`) y sincronización de esquema (`prisma db "
            "push`), manteniendo separada la base de datos Neon Serverless PostgreSQL exclusivamente para "
            "desarrollo y validación previa (GitHub, Inc., 2026; Neon, 2024)."
        ),
        {"type": "figure", "id": "Figura 4"},
    ],
    "4.4.3. Desarrollo del sistema web y API REST con streaming SSE": [
        (
            "Siguiendo el estilo arquitectónico REST (Fielding, 2000), el núcleo conversacional expone el punto de "
            "enlace `/api/chat` para inferencia mediante `POST` con `maxDuration = 60` (directiva heredada de "
            "Next.js que no impone corte forzado en la ejecución persistente `standalone` sobre Docker; Docker Inc., "
            "2026a; Vercel, 2024) y archivado lógico mediante `DELETE`. "
            "La autenticación soporta validación dual: sesiones web mediante NextAuth v5 (Auth.js, 2026; `PrismaAdapter` + "
            "Google OAuth con estrategia JWT y flujo de invitaciones administrativas `AdminInvitation`) y autenticación "
            "programática por cabeceras `x-api-key` o `Authorization: Bearer` (`validateInternalAuth`) destinada a la "
            "suite automatizada de evaluación."
        ),
        (
            "Antes de ejecutar el motor RAG, el servidor aplica políticas globales dinámicas almacenadas en la tabla "
            "`SystemSetting`: verificación de modo mantenimiento (HTTP `503`), límite de `20` consultas por "
            "conversación, restricción de longitud a `2000` caracteres (`maxPromptChars`), habilitación de voz o "
            "imágenes y control de cuota diaria de `50 000` tokens por usuario no administrador con reinicio automático "
            "cada ciclo de 24 horas (HTTP `429`). Superados los filtros, `streamText` y `toUIMessageStream` transmiten "
            "la respuesta mediante Server-Sent Events (SSE) conforme al estándar del W3C (Hickson, 2015), emitiendo "
            "inicialmente un evento `start` con `messageMetadata` (latencia de recuperación y citas normativas completas) "
            "seguido de fragmentos incrementales `text-delta`, para persistir al cierre (`onFinish`) el mensaje, estado "
            "de resolución, citas (`MessageCitation`), bitácora de tokens (`TokenUsageLog`) y trazabilidad de auditoría "
            "(`RequestLog`). El Control de Acceso Basado en Roles (RBAC) conforme al estándar ANSI/INCITS 359-2012 "
            "(INCITS, 2012) define cinco perfiles (`ADMIN`, `STUDENT`, `APPLICANT`, `JUROR` y `USER`) protegidos en el "
            "enrutador de servidor (`proxy.ts`), restringiendo `/chat/:path*` a usuarios autenticados y `/admin/:path*` "
            "exclusivamente al rol `ADMIN`."
        ),
    ],
    "4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma": [
        (
            "Las Figuras 5, 6 y 7 ilustran el funcionamiento operativo de la plataforma en sus vistas de usuario final "
            "y gestión administrativa, habiéndose aplicado una anonimización rigurosa sobre nombres personales, cuentas "
            "de correo, identificadores de desarrollo y denominaciones de la institución evaluada en estricto "
            "cumplimiento de los aspectos éticos declarados en la sección `3.6.5` (Ministerio de Justicia y Derechos "
            "Humanos del Perú, 2024). En la Figura 5 se aprecia el cliente web de chat con transmisión progresiva en "
            "tiempo real acompañada del panel lateral *Fuentes Oficiales Citadas*, donde cada afirmación normativa se "
            "vincula a su fragmento recuperado, ruta jerárquica *breadcrumb*, porcentaje de relevancia y enlace directo "
            "al documento oficial. Asimismo, la cabecera interactiva del cliente web habilita la selección dinámica de "
            "modelo en producción, permitiendo alternar entre la variante ligera `gemini-3.1-flash-lite` para "
            "respuestas rápidas de baja latencia y el modelo razonador `gemini-3.8-flash` (mostrado en la Figura 5 y "
            "empleado en la Cuarta Tanda oficial) cuando se prioriza máxima auditoría normativa (Google, 2026)."
        ),
        {"type": "figure", "id": "Figura 5"},
        (
            "De manera complementaria, la Figura 6 muestra la consola administrativa protegida por RBAC dedicada a la "
            "gestión de la base de conocimiento (INCITS, 2012), desde donde el administrador supervisa los documentos "
            "cargados (37 registros totales en biblioteca institucional y los 13 manuales normativos indexados activos "
            "para el experimento), consulta el conteo de fragmentos semánticos y ejecuta nuevas ingestas PDF/Markdown. "
            "Asimismo, la Figura 7 evidencia el panel de gobierno algorítmico en producción, permitiendo habilitar o "
            "restringir fuentes externas y calibrar dinámicamente el umbral mínimo de similitud de coseno (50% "
            "recomendado) y las cuotas diarias de consumo (Gao et al., 2023)."
        ),
        {"type": "figure", "id": "Figura 6"},
        {"type": "figure", "id": "Figura 7"},
    ],
    "4.5. Validación y evaluación comparativa del sistema": [
        (
            "Con el corpus normalizado, el modelo ajustado (Rama A) y la arquitectura Sipán-STAIR operativa en "
            "plataforma web (Rama B), se ejecutó la fase de validación técnica automatizada sobre los 50 casos ciegos "
            "independientes (`benchmark_test_50.jsonl`; Studer et al., 2021). Este bloque cuantitativo evalúa el "
            "desempeño algorítmico intrínseco de ambas aproximaciones mediante arbitraje reproducido (Zheng et al., "
            "2023) antes de abordar la percepción de usabilidad humana (`4.5.4`) y la contrastación inferencial de "
            "hipótesis (`4.5.5`)."
        ),
    ],
    "4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge": [
        (
            "La suite automatizada (`codigo_para_evaluar_sipangpt_benchmark`) consumió ambos enfoques en igualdad de "
            "condiciones frente al banco de pruebas de 50 preguntas (34 monoturno y 16 multiturno en cinco módulos). "
            "Para medir la exactitud fáctica sin caer en la fragilidad de métricas de superposición superficial de "
            "palabras (BLEU/ROUGE), se implementó el protocolo Reference-Guided LLM-as-a-Judge (Gu et al., 2026; "
            "Zheng et al., 2023) a temperatura determinista `0,0` con salida JSON estructurada mediante Pydantic v2 (`BenchmarkScorer`; Pydantic Services Inc., 2025), "
            "forzando una cadena de pensamiento previa (*analisis_comparativo*, *omisiones_o_errores* y "
            "*alucinacion_detectada*) contra la respuesta de referencia (*Ground Truth*)."
        ),
        (
            "Siguiendo la rúbrica de calificación ternaria sustentada en Fawcett (2006) y Zheng et al. (2023), "
            "considerando a Anaya y Rodríguez (2026) únicamente como referente regional de contraste frente a "
            "documentación institucional oficial, cada salida recibió la etiqueta Correcta (`C = 1,0` punto) cuando "
            "reprodujo todos los pasos indispensables y datos normativos exactos sin contradicciones; Parcial "
            "(`P = 0,5` puntos) cuando orientó coherentemente pero omitió un requisito o detalle operativo menor; e "
            "Incorrecta (`I = 0,0` puntos) ante alucinaciones fácticas, invención de plataformas/tasas o "
            "contradicción normativa. La exactitud porcentual global se calculó como el cociente entre la suma de "
            "puntos acumulados y el máximo posible (50,0 puntos), persistiendo cachés por caso para trazabilidad "
            "completa e integración paralela con métricas de latencia en milisegundos."
        ),
    ],
    "4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG": [
        (
            "El experimento comparativo evolucionó a través de cuatro tandas metodológicas sucesivas concebidas como "
            "compuertas iterativas de aseguramiento de calidad (*quality gates*) bajo CRISP-ML(Q) (Studer et al., "
            "2021), lo que permitió diagnosticar y aislar progresivamente el impacto de la conectividad de red, el "
            "nivel de razonamiento del árbitro LLM, los límites de generación de salida, la pureza del índice "
            "documental y la descentralización del nodo remoto Edge (ver Tabla 12; Gu et al., 2026; Zheng et al., "
            "2023). En las dos primeras corridas exploratorias con `gemini-3.5-flash` (mientras el servidor operaba "
            "aún con un tope heredado de `maxOutputTokens = 600` y `top_k = 3`), la Tanda 1 registró una ventaja "
            "inicial de `55,00%` frente a `14,00%` bajo alta latencia de enlace (`91,76 s` en RAG), mientras que la "
            "Tanda 2 (en red optimizada con precarga en memoria) revirtió el perfil temporal al demostrar que RAG "
            "puede responder un `38,5%` más rápido que la inferencia paramétrica local (`7,47 s` frente a `12,15 s`, "
            "con `45,00%` frente a `6,00%` en exactitud)."
        ),
        (
            "El salto decisivo entre la Tercera Tanda (`20,00%`) y la Cuarta Tanda Oficial (`99,00%`) bajo el mismo "
            "árbitro estricto `gemini-3.8-flash` obedece a dos causas raíz técnicas verificadas en el control de "
            "versiones del aplicativo (`feature/V2`) y en los registros JSON del benchmark, cuya subsanación "
            "ejemplifica el ciclo de depuración iterativa de CRISP-ML(Q) (Studer et al., 2021). En primer lugar, al "
            "introducir `gemini-3.8-flash` con razonamiento interno (*thinking process*) en la Tanda 3 manteniendo "
            "todavía la restricción previa de `maxOutputTokens = 600` en `/api/chat`, el presupuesto de tokens "
            "resultó insuficiente para contener simultáneamente el razonamiento y la salida procedimental completa: "
            "38 de las 50 respuestas de RAG (`76,0%`) se truncaron abruptamente a mitad de frase (desplomando la "
            "longitud media de `189,8` a `59,0` palabras, con cortes de hasta `9` palabras) y derivaron en `37` "
            "veredictos incorrectos por omisión pese a registrar `0,0%` de alucinaciones (Google, 2026). En segundo "
            "lugar, las corridas preliminares arrastraban ruido semántico por documentos institucionales adicionales "
            "ajenos a la muestra acotada de 13 manuales (llegando a recuperarse tres reglamentos fuera de alcance en "
            "la Tanda 3, circunstancia que explica los `37` registros totales en biblioteca frente a los `13` activos "
            "visibles en la Figura 6). Para la Cuarta Tanda Oficial se aplicó una depuración controlada en dos hitos: "
            "se validó el filtro `INDEXED`/`DEINDEXED` para restringir estrictamente el motor RAG a los 13 manuales "
            "oficiales y se calibraron en código los parámetros de generación y recuperación, elevando "
            "`maxOutputTokens` de `600` a `2048` (`+241,3%`), ampliando `top_k` de `3` a `4` fragmentos (con `6` "
            "ramas y `40` candidatos en la poda ToC), flexibilizando los umbrales jerárquicos de afinidad (`0,35` a "
            "`0,20` en artículos y `0,40` a `0,25` en capítulos, con red de seguridad semántica `≥ 0,35`) y "
            "ajustando el *prompt* del sistema para respuestas estructuradas paso a paso (Gao et al., 2023; Lewis et "
            "al., 2020). Con estas correcciones frente a Gemma-4 Fine-Tuned servido remotamente vía Ollama y "
            "Cloudflare Tunnel (`ai-desa.sipangpt.com`; Cloudflare, Inc., 2026; Ollama, 2024), el truncamiento cayó a "
            "`0/50` casos (`241,1` palabras medias) y la exactitud de Sipán-STAIR ascendió del `20,00%` al `99,00%` "
            "con cero alucinaciones bajo el mismo juez estricto."
        ),
        {"type": "table", "id": "Tabla 12"},
        (
            "En la Cuarta Tanda oficial (Tabla 13 y Figura 8), Sipán-STAIR RAG alcanzó 99,00% de exactitud "
            "fáctica global con 49 respuestas Correctas (98,0%), 1 respuesta Parcial (2,0%) y 0 respuestas "
            "Incorrectas (0,0% de alucinaciones), acompañando el 100,0% (50/50) de sus salidas con citas "
            "normativas verificables (promedio de 1,30 citas por respuesta; Lewis et al., 2020; Zheng et al., 2023). "
            "En contraste categórico, Gemma-4 Fine-Tuned obtuvo apenas 5,00% de exactitud global, con 1 respuesta "
            "Correcta (2,0%), 3 Parciales (6,0%) y 46 respuestas Incorrectas (92,0% de alucinaciones) sin ninguna "
            "cita documental verificable (`0/50`). Estos resultados arrojan una brecha neta de +94,00 puntos "
            "porcentuales en exactitud y una supresión absoluta de -92,0 puntos porcentuales en alucinaciones "
            "fácticas a favor de la arquitectura RAG."
        ),
        {"type": "table", "id": "Tabla 13"},
        {"type": "figure", "id": "Figura 8"},
        (
            "Por módulo temático, Sipán-STAIR logró 100,00% de exactitud en cuatro de los cinco módulos (Campus "
            "Virtual y Aprendizaje, Pagos y Cobranzas, Biblioteca Virtual y Normativa y Trámites), frente a tasas de "
            "0,00% a 7,14% del modelo ajustado por pesos (Gao et al., 2023; Zhao et al., 2024). En Matrícula y "
            "Registros alcanzó 95,00% (contra 10,00% en Fine-Tuning), registrándose allí el único caso parcial "
            "del sistema (caso #5, verificado con `alucinacion_detectada = False`), donde la respuesta proveyó el "
            "flujo normativo correcto pero generalizó etiquetas de botones de interfaz gráfica («Vista Previa», "
            "«Confirmar Matrícula»). En cuanto al tiempo de respuesta (Figura 9), la inferencia remota de Gemma-4 "
            "promedió 13,64 s (mediana 13,79 s; DE 2,52 s; rango 9,48–20,94 s), mientras Sipán-STAIR registró "
            "una media total de 45,00 s (44 997,50 ms; mediana 38,26 s; DE 28,45 s; rango 29,24–176,02 s). La "
            "descomposición interna de latencias demuestra que la etapa de recuperación en PostgreSQL "
            "(`tiempo_busqueda_ms`) consumió solo 0,67 s promedio (mediana de 0,21 s), obedeciendo el tiempo "
            "restante exclusivamente al razonamiento profundo (*thinking process*) de `gemini-3.8-flash` para blindar "
            "el 99,00% de fidelidad normativa sin riesgo de desinformación (Google, 2026)."
        ),
        {"type": "figure", "id": "Figura 9"},
    ],
    "4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)": [
        (
            "Como auditoría cruzada independiente al árbitro conversacional principal siguiendo el principio de "
            "triangulación multifuente de evaluadores (Gu et al., 2026), se ejecutó una validación experimental "
            "complementaria sobre las respuestas generadas en la Primera Tanda (Tanda 1, en paralelo con la "
            "evaluación inicial de `gemini-3.5-flash`; ver Tabla 12) utilizando el evaluador de decisiones tipadas "
            "TypeSafe AI Jev (System One) consumido mediante Vercel AI Gateway (Li et al., 2026; Vercel, 2026). A diferencia del "
            "razonamiento discursivo libre token a token, Jev recibe el estado completo del caso (pregunta, verdad "
            "terreno y respuesta candidata) y emite salidas tipadas probabilísticamente calibradas sobre tres "
            "variables: clasificación categórica `choice` (`C`, `P`, `I`), detección booleana probabilística de "
            "alucinación (`alucinacion`) y puntaje ordinal `score` de calidad técnica y apego normativo en escala de "
            "0 a 3 (Li et al., 2026; TypeSafe AI, 2026)."
        ),
        (
            "Los hallazgos reportados en la Tabla 14 y visualizados en las Figuras 10 y 11 ratifican de manera "
            "independiente la misma tendencia estructural bajo un criterio aún más severo respecto a literales "
            "procedimentales: Sipán-STAIR RAG alcanzó 26,00% de exactitud calibrada (5 C, 16 P y 29 I) frente a "
            "apenas 1,00% obtenido por Gemma-4 Fine-Tuned (0 C, 1 P y 49 I), superándolo por +25,00 puntos "
            "porcentuales y reduciendo los veredictos incorrectos en 40,0 puntos porcentuales. De igual modo, la "
            "calidad técnica media asignada por Jev a Sipán-STAIR (1,06 / 3,00) superó en más de 3,2 veces a "
            "la del modelo fine-tuneado (0,33 / 3,00), destacando en los módulos normativos más estrictos "
            "(Normativa y Trámites con 41,67% y 1,26/3,00; Pagos y Cobranzas con 33,33% y 1,16/3,00). Finalmente, Jev "
            "resolvió cada juicio tipado con una latencia media de 1167,89 ms (mediana de 635,45 ms), "
            "demostrando su viabilidad como mecanismo de verificación rápida (*guardrail*) en entornos productivos "
            "(Li et al., 2026)."
        ),
        (
            "Metodológicamente, la diferencia en escala absoluta entre la Tabla 13 (99,00% de exactitud y 0,0% "
            "de alucinaciones para Sipán-STAIR) y la Tabla 14 (26,00% de exactitud calibrada y 82,0% de banderas "
            "de alucinación) responde a dos factores controlados. En primer lugar, `jev_evaluations_cache.json` se "
            "ejecutó exclusivamente sobre las respuestas de la Primera Tanda (Tanda 1), donde el propio árbitro "
            "principal (`gemini-3.5-flash`) había asignado 55,00% a Sipán-STAIR frente a 14,00% a Gemma-4 antes de depurar el índice documental y ampliar el límite de tokens de salida en la Cuarta Tanda (Tabla 12). En segundo lugar, conforme a la envolvente operativa de "
            "los evaluadores de decisión de un solo paso delimitada en la sección `2.2.2.8` (Li et al., 2026) y a la "
            "sensibilidad interevaluador frente a la extensión y concreción documental reportada por Gu et al. "
            "(2026), un modelo tipado sin cadena de pensamiento explícita penaliza de forma conservadora las "
            "respuestas extensas de RAG enriquecidas con artículos y citas reglamentarias adicionales (196,8 palabras "
            "promedio en Tanda 1) al contrastarlas con referencias canónicas concisas. Por consiguiente, los valores "
            "absolutos de Jev constituyen una cota inferior estricta y su valor científico radica en ratificar de "
            "manera independiente la amplia brecha direccional a favor de la arquitectura Sipán-STAIR RAG (Gu et al., "
            "2026; Li et al., 2026)."
        ),
        {"type": "table", "id": "Tabla 14"},
        {"type": "figure", "id": "Figura 10"},
        {"type": "figure", "id": "Figura 11"},
    ],
}

# =========================================================================
# 4. HELPERS OPENXML, VALIDACIÓN Y SINCRONIZACIÓN DUAL DOCX / MARKDOWN
# =========================================================================


def strip_all_children_except_ppr(p) -> None:
    """Vacía todos los hijos de un párrafo OpenXML conservando w:pPr."""
    p_el = p._p
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0, force_bold: bool = False) -> None:
    """Agrega runs en Times New Roman protegiendo literales entre `...`, **negrita** y *cursiva*."""
    for tok in re.split(r"(`[^`]+`|\*\*[^*]+\*\*|\*[^*]+\*)", md_text):
        if not tok:
            continue
        bold = force_bold
        italic = False
        content = tok
        if tok.startswith("`") and tok.endswith("`"):
            content = tok[1:-1]
        elif tok.startswith("**") and tok.endswith("**"):
            content, bold = tok[2:-2].replace("`", ""), True
        elif tok.startswith("*") and tok.endswith("*"):
            content, italic = tok[1:-1].replace("`", ""), True
        else:
            content = tok.replace("`", "")
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if bold:
            r.bold = True
        if italic:
            r.italic = True


def style_body_para(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing: float = 1.5, space_after: float = 6.0) -> None:
    """Aplica estilo académico estándar al párrafo del cuerpo."""
    p.style = p.part.document.styles["Normal"]
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)


def wrap_para_with_bookmark(p, bm_name: str, bm_id: int) -> None:
    """Envuelve el contenido de un párrafo con un marcador _Ref* sin alterar w:pPr."""
    existing = [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]
    if bm_name in existing:
        return
    p_el = p._p
    p_pr = p_el.find(qn("w:pPr"))
    bs = OxmlElement("w:bookmarkStart")
    bs.set(qn("w:id"), str(bm_id))
    bs.set(qn("w:name"), bm_name)
    be = OxmlElement("w:bookmarkEnd")
    be.set(qn("w:id"), str(bm_id))
    if p_pr is not None:
        p_pr.addnext(bs)
    else:
        p_el.insert(0, bs)
    p_el.append(be)


def next_bookmark_id(doc) -> int:
    """Obtiene el próximo identificador entero disponible para marcadores del cuerpo."""
    ids = [int(b.get(qn("w:id"))) for b in doc.element.body.iter(qn("w:bookmarkStart")) if (b.get(qn("w:id")) or "").isdigit()]
    return (max(ids) if ids else 0) + 1


def make_index_pageref_para(doc, label_text: str, bm_name: str, cached_page: str):
    """Construye un párrafo de índice con tabulación derecha de puntos y campo PAGEREF dinámico."""
    p = doc.add_paragraph()
    p.style = doc.styles["Normal"]
    p_el = p._p
    p_pr = p_el.get_or_add_pPr()
    for old_tabs in list(p_pr.findall(qn("w:tabs"))):
        p_pr.remove(old_tabs)
    p_pr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="8504"/></w:tabs>'))

    r_pr_xml = (
        f'<w:rPr {nsdecls("w")}>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        '<w:color w:val="000000"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        "</w:rPr>"
    )
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:t xml:space="preserve">{label_text}</w:t></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:tab/></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> PAGEREF {bm_name} \\h </w:instrText></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:t>{cached_page}</w:t></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>'))
    return p


def build_apa_table_docx(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    bold_last_row: bool = False,
    compact_table: bool = False,
):
    """Construye tabla APA 7 (15,0 cm / 8504 dxa, bordes horizontales, fila 0 keep_with_next)."""
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    ns_w = nsdecls("w")
    col_widths_dxa = [int(round(cm / 2.54 * 1440)) for cm in col_widths_cm]
    # Ajustar suma exacta a 8504 dxa (15,0 cm)
    col_widths_dxa[-1] += 8504 - sum(col_widths_dxa)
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
    mar_v = 45 if compact_table else 70
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblCellMar {ns_w}>
                <w:top w:w="{mar_v}" w:type="dxa"/>
                <w:bottom w:w="{mar_v}" w:type="dxa"/>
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

    def set_cell(
        cell,
        w_dxa: int,
        text: str,
        header: bool = False,
        bold_cell: bool = False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        keep_next: bool = False,
    ):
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
        strip_all_children_except_ppr(p)
        p.alignment = align
        p.paragraph_format.line_spacing = 1.08 if compact_table else 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0.5 if compact_table else 2)
        if header or keep_next:
            p.paragraph_format.keep_with_next = True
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
            compact = cell_text.replace("(", "").replace(")", "").replace("/", "").replace("%", "").replace(",", "").replace(" ", "")
            align = WD_ALIGN_PARAGRAPH.CENTER if compact.isdigit() else WD_ALIGN_PARAGRAPH.LEFT
            set_cell(
                row.cells[c_idx],
                col_widths_dxa[c_idx],
                cell_text,
                bold_cell=is_bold,
                align=align,
                keep_next=(compact_table and is_last),
            )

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


def insert_apa_table_block(doc, anchor_next_p, table_id: str, bm_id: int) -> None:
    """Inserta título APA 7 (2 líneas), tabla y nota fuente antes de `anchor_next_p`."""
    spec = TABLE_SPECS[table_id]
    is_compact = spec.get("compact", False)
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6 if is_compact else 8)
    p_num.paragraph_format.space_after = Pt(1 if is_compact else 2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    if spec["page_break_before"]:
        p_num.paragraph_format.page_break_before = True
    add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    tbl = build_apa_table_docx(
        doc,
        spec["headers"],
        spec["rows"],
        spec["widths_cm"],
        bold_last_row=spec["bold_last"],
        compact_table=is_compact,
    )
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(3 if is_compact else 4)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_src, spec["source"], font_size_pt=10.0)


def insert_apa_figure_block(doc, anchor_next_p, fig_id: str, bm_id: int) -> None:
    """Inserta título APA 7 (2 líneas), imagen a 300 DPI y nota antes de `anchor_next_p`."""
    spec = FIGURE_SPECS[fig_id]
    fig_path = get_workspace_path(str(spec["rel_path"]))
    assert fig_path.exists(), f"Falta imagen {fig_path}"

    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    p_img = anchor_next_p.insert_paragraph_before("")
    p_img.style = doc.styles["Normal"]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(fig_path), width=Cm(spec["width_cm"]))

    p_note = anchor_next_p.insert_paragraph_before("")
    p_note.style = doc.styles["Normal"]
    p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(8)
    p_note.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_note, spec["note"], font_size_pt=10.0)


def md_table(headers: list[str], rows: list[list[str]]) -> str:
    """Genera una tabla Markdown estándar."""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join([":---"] * len(headers)) + " |",
    ]
    for r in rows:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)


def preflight_texts(md_path: Path) -> None:
    """Valida todos los textos, citas, estilo y ausencia de fugas antes de tocar archivos."""
    for spec in FIGURE_SPECS.values():
        fp = get_workspace_path(str(spec["rel_path"]))
        assert fp.exists(), f"Figura faltante: {fp}"

    blocks: list[str] = []
    for items in CHAPTER_4_CONTENT.values():
        for it in items:
            if isinstance(it, str):
                blocks.append(it)
    for sp in TABLE_SPECS.values():
        blocks.extend([sp["num"], sp["title"], sp["source"]] + sp["headers"] + [c for r in sp["rows"] for c in r])
    for sp in FIGURE_SPECS.values():
        blocks.extend([sp["num"], sp["title"], sp["note"]])

    for idx, blk in enumerate(blocks):
        assert "$" not in blk, f"'$' prohibido en bloque {idx}: {blk[:80]!r}"
        plain = blk.replace("*", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford} -> {plain[:100]!r}"
        assert "—" not in plain, f"Em-dash prohibido en bloque {idx}: {plain[:80]!r}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}: {plain[:80]!r}"
        for bad in ("USS", "uss.edu.pe", "15.204", "vps-0a7f", "Señor de Sipán", "jhangomez25"):
            assert bad not in plain, f"Cadena prohibida {bad!r} en bloque {idx}: {plain[:80]!r}"
        rendered_parts = []
        for tok in re.split(r"(`[^`]+`|\*\*[^*]+\*\*|\*[^*]+\*)", blk):
            if not tok:
                continue
            if tok.startswith("`") and tok.endswith("`"):
                rendered_parts.append(tok[1:-1])
            elif tok.startswith("**") and tok.endswith("**"):
                rendered_parts.append(tok[2:-2].replace("`", ""))
            elif tok.startswith("*") and tok.endswith("*"):
                rendered_parts.append(tok[1:-1].replace("`", ""))
            else:
                rendered_parts.append(tok.replace("`", ""))
        rendered = (
            "".join(rendered_parts)
            .replace("v*.*.*", "")
            .replace("/chat/:path*", "")
            .replace("/admin/:path*", "")
        )
        assert "*" not in rendered and "`" not in rendered, f"Sintaxis anidada/desbalanceada en bloque {idx}: {rendered[:100]!r}"

    # Verificar que los textos de Capítulo 4 no alteran ni filtran 4.5.4 ni 4.5.5
    assert "4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)" not in CHAPTER_4_CONTENT
    assert "4.5.5. Contrastación de las hipótesis de investigación" not in CHAPTER_4_CONTENT

    # Validar citas contra las 115 referencias existentes
    md_text = md_path.read_text(encoding="utf-8").replace("\r\n", "\n")
    m = re.search(r"# 8\. REFERENCIAS\s*\n\n(.*?)\n---\s*\n\n# 9\. ANEXOS", md_text, flags=re.DOTALL)
    assert m is not None
    all_refs = [x.strip() for x in m.group(1).strip().split("\n\n") if x.strip()]
    assert len(all_refs) == 115, f"Se esperaban 115 refs existentes, hay {len(all_refs)}"
    refs_blob = "\n".join(all_refs)

    cited_authors = [
        "Anaya Sánchez", "Apple Inc.", "Auth.js", "Barati", "Chavan", "Cloudflare, Inc.", "Dettmers",
        "Docker Inc.", "Fan", "Fawcett", "Fielding", "Gao", "Garg", "Gemma Team", "Gerganov",
        "GitHub, Inc.", "Goodfellow", "Google", "Green Software Foundation", "Gu", "Hannun", "Hickson", "Hu",
        "InterNational Committee for Information Technology Standards", "Kane", "Kim", "Kumar", "Lewis", "Li",
        "Majri", "Malkov", "Merkel", "Meta Platforms", "Ministerio de Justicia y Derechos Humanos del Perú",
        "Neon", "Ollama", "PostgreSQL Global Development Group", "Prisma Data", "Pydantic Services Inc.", "Schwartz",
        "Studer", "TypeSafe AI", "Unión Europea", "Unsloth AI", "Vercel", "Wang", "Xu", "Zhao", "Zheng",
        "Zhou", "Ziegler",
    ]
    for auth in cited_authors:
        assert auth in refs_blob, f"Autor citado sin entrada en 8. REFERENCIAS: {auth}"


def bookmarks(p) -> list[str]:
    """Retorna nombres de marcadores Word contenidos en un párrafo."""
    return [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def ref_paras(doc) -> list:
    """Devuelve los párrafos no vacíos de la sección 8. REFERENCIAS."""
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


def apply_docx(path: Path) -> tuple[list[str], list[str]]:
    """Inyecta 4. a 4.5.3, Tablas 6–14, Figuras 2–11 e índices dinámicos en .docx."""
    doc = docx.Document(str(path))
    orig_refs = [p.text.strip() for p in ref_paras(doc)]
    assert len(orig_refs) == 115

    # Capturar todos los marcadores _Toc actuales de Cap. 4 y 5. DISCUSIÓN
    cap4_bms_before: list[str] = []
    in_c4 = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "4. RESULTADOS":
            in_c4 = True
        if t == "5. DISCUSIÓN DE RESULTADOS":
            cap4_bms_before.extend(bm for bm in bookmarks(p) if bm.startswith("_Toc"))
            break
        if in_c4:
            cap4_bms_before.extend(bm for bm in bookmarks(p) if bm.startswith("_Toc"))
    assert len(cap4_bms_before) == 28, f"Se esperaban 28 marcadores _Toc en Cap.4+5; hay {len(cap4_bms_before)}"

    bm_id = next_bookmark_id(doc)

    # 1. Reemplazar los 24 marcadores [Redacción correspondiente a ...] entre 4. y 4.5.3
    for heading_text, items in CHAPTER_4_CONTENT.items():
        idx_h = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip() == heading_text), None)
        assert idx_h is not None, f"Encabezado no encontrado en DOCX: {heading_text!r}"
        marker_p = doc.paragraphs[idx_h + 1]
        assert marker_p.text.strip().startswith("[Redacción correspondiente a"), (
            f"Párrafo tras {heading_text!r} no es marcador: {marker_p.text!r}"
        )

        assert isinstance(items[0], str)
        strip_all_children_except_ppr(marker_p)
        style_body_para(marker_p)
        add_formatted_runs(marker_p, items[0], font_size_pt=12.0)

        anchor_after = doc.paragraphs[idx_h + 2]
        for extra in items[1:]:
            if isinstance(extra, str):
                np_ = anchor_after.insert_paragraph_before("")
                style_body_para(np_)
                add_formatted_runs(np_, extra, font_size_pt=12.0)
            elif isinstance(extra, dict) and extra.get("type") == "table":
                insert_apa_table_block(doc, anchor_after, extra["id"], bm_id)
                bm_id += 1
            elif isinstance(extra, dict) and extra.get("type") == "figure":
                insert_apa_figure_block(doc, anchor_after, extra["id"], bm_id)
                bm_id += 1
            else:
                raise ValueError(f"Elemento desconocido en {heading_text}: {extra!r}")

    # 2. Actualizar Índice de figuras (Figura 2..11 con PAGEREF) antes del salto tras Figura 1
    idx_fig_head = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "Índice de figuras")
    p_fig_break = next(
        p for p in doc.paragraphs[idx_fig_head + 1 : idx_fig_head + 10] if "w:br" in p._p.xml
    )
    for fig_num in range(2, 12):
        sp = FIGURE_SPECS[f"Figura {fig_num}"]
        label = f"{sp['num']}: {sp['title']}"
        np_fig = make_index_pageref_para(doc, label, sp["bm"], sp["cached_pg"])
        p_fig_break._p.addprevious(np_fig._p)

    # 3. Actualizar Índice de tablas (Tabla 6..14 con PAGEREF) justo después de Tabla 5
    p_tbl5_idx = next(
        p for p in doc.paragraphs[:40] if p.style.name == "Normal" and p.text.strip().startswith("Tabla 5:")
    )
    curr_tbl_idx = p_tbl5_idx._p
    for tbl_num in range(6, 15):
        sp = TABLE_SPECS[f"Tabla {tbl_num}"]
        label = f"{sp['num']}: {sp['title']}"
        np_tbl = make_index_pageref_para(doc, label, sp["bm"], sp["cached_pg"])
        curr_tbl_idx.addnext(np_tbl._p)
        curr_tbl_idx = np_tbl._p

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return orig_refs, cap4_bms_before


def render_md_section_items(items: list) -> str:
    """Convierte la lista de párrafos, tablas y figuras a Markdown limpio."""
    chunks: list[str] = []
    for it in items:
        if isinstance(it, str):
            chunks.append(it)
        elif isinstance(it, dict) and it.get("type") == "table":
            sp = TABLE_SPECS[it["id"]]
            chunks.append(f"**{sp['num']}**  \n*{sp['title']}*")
            chunks.append(md_table(sp["headers"], sp["rows"]))
            chunks.append(sp["source"])
        elif isinstance(it, dict) and it.get("type") == "figure":
            sp = FIGURE_SPECS[it["id"]]
            chunks.append(f"**{sp['num']}**  \n*{sp['title']}*")
            chunks.append(f"![{sp['title']}]({sp['rel_path'].as_posix()})")
            chunks.append(sp["note"])
    return "\n\n".join(chunks)


def apply_md(path: Path) -> None:
    """Sincroniza Capítulo 4 (4. a 4.5.3), Índice de figuras e Índice de tablas en TESIS.md."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    c = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. Actualizar # Índice de figuras
    fig1_line = "| Figura 1: Flujo de trabajo extremo a extremo del sistema SipánGPT | 64 |"
    assert c.count(fig1_line) == 1
    new_fig_lines = "\n".join(
        f"| {FIGURE_SPECS[f'Figura {n}']['num']}: {FIGURE_SPECS[f'Figura {n}']['title']} | {FIGURE_SPECS[f'Figura {n}']['cached_pg']} |"
        for n in range(2, 12)
    )
    c = c.replace(fig1_line, f"{fig1_line}\n{new_fig_lines}", 1)

    # 2. Actualizar # Índice de tablas
    tbl5_line = "| Tabla 5: Especificaciones técnicas y función operativa de los dos nodos de hardware implementados | 72 |"
    assert c.count(tbl5_line) == 1
    new_tbl_lines = "\n".join(
        f"| {TABLE_SPECS[f'Tabla {n}']['num']}: {TABLE_SPECS[f'Tabla {n}']['title']} | {TABLE_SPECS[f'Tabla {n}']['cached_pg']} |"
        for n in range(6, 15)
    )
    c = c.replace(tbl5_line, f"{tbl5_line}\n{new_tbl_lines}", 1)

    # 3. Reemplazar los 24 marcadores de 4. a 4.5.3 en TESIS.md
    heading_prefix_map = {
        "4. RESULTADOS": "# 4. RESULTADOS",
        "4.1. Construcción del dataset de soporte en operaciones de TI": "## 4.1. Construcción del dataset de soporte en operaciones de TI",
        "4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales": "### 4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales",
        "4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos)": "### 4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos)",
        "4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50)": "### 4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50)",
        "4.2. Entrenamiento y comparación de modelos Transformers": "## 4.2. Entrenamiento y comparación de modelos Transformers",
        "4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth": "### 4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth",
        "4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM)": "### 4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM)",
        "4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida": "### 4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida",
        "4.2.4. Estabilidad del gradiente y convergencia asintótica": "### 4.2.4. Estabilidad del gradiente y convergencia asintótica",
        "4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local": "### 4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local",
        "4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR": "## 4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR",
        "4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree)": "### 4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree)",
        "4.3.2. Poda de árbol en memoria (routeQueryToToCBranches)": "### 4.3.2. Poda de árbol en memoria (routeQueryToToCBranches)",
        "4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs": "### 4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs",
        "4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2": "### 4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2",
        "4.4. Desarrollo de la plataforma web conversacional (SipánGPT)": "## 4.4. Desarrollo de la plataforma web conversacional (SipánGPT)",
        "4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK)": "### 4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK)",
        "4.4.2. Arquitectura general del sistema SipánGPT": "### 4.4.2. Arquitectura general del sistema SipánGPT",
        "4.4.3. Desarrollo del sistema web y API REST con streaming SSE": "### 4.4.3. Desarrollo del sistema web y API REST con streaming SSE",
        "4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma": "### 4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma",
        "4.5. Validación y evaluación comparativa del sistema": "## 4.5. Validación y evaluación comparativa del sistema",
        "4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge": "### 4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge",
        "4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG": "### 4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG",
        "4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)": "### 4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)",
    }

    for heading_text, items in CHAPTER_4_CONTENT.items():
        md_head = heading_prefix_map[heading_text]
        placeholder = f"[Redacción correspondiente a {heading_text}]"
        target = f"{md_head}\n\n{placeholder}"
        cnt = c.count(target)
        assert cnt == 1, f"Se esperaba 1 bloque {target!r} en TESIS.md; hallados {cnt}"
        c = c.replace(target, f"{md_head}\n\n{render_md_section_items(items)}", 1)

    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(c)


def verify(docx_path: Path, md_path: Path, orig_refs: list[str], expected_bms: list[str]) -> None:
    """Ejecuta verificación integral post-inyección en DOCX y TESIS.md."""
    d = docx.Document(str(docx_path))
    body = d.element.body

    # 1. Cero '$' en todo el DOCX
    for p in d.paragraphs:
        assert "$" not in p.text, f"'$' residual en DOCX: {p.text[:80]!r}"
    for t in d.tables:
        for r in t.rows:
            for cell in r.cells:
                assert "$" not in cell.text, f"'$' residual en tabla DOCX: {cell.text[:80]!r}"

    # 2. Cero placeholders entre 4. y 4.5.4; 4.5.4 y 4.5.5 preservados intactos
    in_c4, before_454 = False, True
    seen_454, seen_455 = False, False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "4. RESULTADOS":
            in_c4 = True
        if t.startswith("4.5.4."):
            before_454 = False
        if t == "[Redacción correspondiente a 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]":
            seen_454 = True
        if t == "[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]":
            seen_455 = True
        if t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if in_c4 and before_454:
            assert not t.startswith("[Redacción correspondiente a"), f"Marcador sin redactar: {t}"
            assert "*" not in p.text.replace("v*.*.*", "").replace("/chat/:path*", "").replace("/admin/:path*", "") and "`" not in p.text, f"Marcado crudo en DOCX Cap.4: {p.text[:80]!r}"
            for bad in ("USS", "uss.edu.pe", "15.204", "vps-0a7f", "Señor de Sipán", "jhangomez25"):
                assert bad not in p.text, f"Cadena prohibida {bad!r} en DOCX Cap.4: {p.text[:80]!r}"

    assert seen_454 and seen_455, "Se alteraron los marcadores reservados 4.5.4 / 4.5.5"
    p_442 = next(p for p in d.paragraphs if "GitHub Container Registry (ghcr.io)" in p.text and "Neon Serverless PostgreSQL" in p.text)
    assert "v*.*.*" in p_442.text and "v..*" not in p_442.text, f"Etiqueta semver dañada en 4.4.2: {p_442.text!r}"

    # 3. 14 tablas y 11 imágenes en DOCX, 0 markdown crudo ni textos prohibidos en tablas
    assert len(d.tables) == 14, f"Se esperaban 14 tablas en DOCX; hay {len(d.tables)}"
    assert len(d.inline_shapes) == 11, f"Se esperaban 11 imágenes en DOCX; hay {len(d.inline_shapes)}"
    for tbl in d.tables[5:]:
        for cell in tbl.rows[0].cells:
            assert all(cp.paragraph_format.keep_with_next is True for cp in cell.paragraphs)
        for r in tbl.rows:
            for cell in r.cells:
                assert "*" not in cell.text and "`" not in cell.text, f"Marcado crudo en tabla: {cell.text[:60]!r}"
                for bad in ("USS", "uss.edu.pe", "15.204", "vps-0a7f", "Señor de Sipán", "jhangomez25"):
                    assert bad not in cell.text, f"Cadena prohibida {bad!r} en tabla DOCX: {cell.text[:60]!r}"

    # 4. Marcadores _Toc preservados y campos PAGEREF para Figuras 1..11 y Tablas 1..14
    all_bms = [bm for p in d.paragraphs for bm in bookmarks(p)]
    for expected in expected_bms:
        assert expected in all_bms, f"Marcador _Toc perdido: {expected}"

    instrs = [it.text for p in d.paragraphs[:65] for it in p._p.iter(qn("w:instrText"))]
    for n in range(1, 12):
        bm = f"_RefFig{n}"
        assert bm in all_bms, f"Falta marcador {bm}"
        assert any(f"PAGEREF {bm}" in (it or "") for it in instrs), f"Falta PAGEREF {bm}"
    for m in range(1, 15):
        bm = f"_RefTab{m}"
        assert bm in all_bms, f"Falta marcador {bm}"
        assert any(f"PAGEREF {bm}" in (it or "") for it in instrs), f"Falta PAGEREF {bm}"

    # 5. Referencias intactas (exactamente 115)
    final_refs = [p.text.strip() for p in ref_paras(d)]
    assert final_refs == orig_refs and len(final_refs) == 115

    # 6. Verificación MD
    md = md_path.read_text(encoding="utf-8")
    cap4_block = md.split("# 4. RESULTADOS")[1].split("### 4.5.4.")[0]
    assert "[Redacción correspondiente a" not in cap4_block
    assert "[Redacción correspondiente a 4.5.4." in md and "[Redacción correspondiente a 4.5.5." in md
    for n in range(1, 12):
        assert f"Figura {n}:" in md.split("# Índice de tablas")[0]
    for m in range(1, 15):
        assert f"Tabla {m}:" in md.split("# 1. INTRODUCCIÓN")[0]

    print(
        "[OK] Capítulo 4 (4. a 4.5.3) inyectado en DOCX y TESIS.md: "
        "11 figuras (300 DPI), 14 tablas APA 7, índices PAGEREF completos, 4.5.4/4.5.5 intactos y 115 referencias sin cambios."
    )


def main() -> None:
    """Ejecuta validación previa, respaldo, inyección dual DOCX/MD y verificación final."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    preflight_texts(ws_md)
    print("[PREFLIGHT] Textos Cap. 4 (4. a 4.5.3), 9 tablas, 10 figuras, citas (115 refs) y reglas gramaticales validados.")
    if "--dry-run" in sys.argv:
        print("[DRY-RUN] Validación completada sin modificar archivos.")
        return

    try:
        with open(ws_docx, "r+b"):
            pass
        create_backup(ws_docx)
        orig_refs, expected_bms = apply_docx(ws_docx)
    except PermissionError as exc:
        print(f"[BLOQUEO] Cierra Microsoft Word antes de ejecutar: {exc}")
        sys.exit(2)

    apply_md(ws_md)
    verify(ws_docx, ws_md, orig_refs, expected_bms)


if __name__ == "__main__":
    main()
