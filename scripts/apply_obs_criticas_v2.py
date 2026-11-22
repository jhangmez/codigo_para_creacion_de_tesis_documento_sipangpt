"""Subsanación técnica y bibliográfica (pgvector/JSONB, Apple MLX, Perplejidad, ChatML, Pydantic v2, NextAuth v5 y Vercel AI Gateway).

Aplica en forma sincronizada sobre .docx (respaldo + guardado dual) y TESIS.md:
1. Alinea la arquitectura de recuperación real (db-prod con JSONB y similitud de coseno exacta sobre
   ≤ 60 candidatos ToC, manteniendo pgvector habilitado para escalabilidad HNSW) en Tabla 2, 3.3,
   Figura 1 y 3.6.4.
2. Reincrusta la Figura 1 regenerada a 300 DPI (width=15,0 cm).
3. Declara y define formalmente Apple MLX (2.2.3.1, 3.3, 4.2.1 y Tabla 9), manteniendo "bajo carga MLX
   sostenida" en 4.2.1; incorpora definición de perplejidad PPL = exp(L) en 2.2.2.5 (Jurafsky & Martin, 2025),
   AdamW 8-bit y Cut Cross-Entropy en 2.2.3.3 (Dettmers et al., 2023; Unsloth AI, 2024), ChatML en 2.2.2.5 y 4.1.2
   (Kim, 2025), Pydantic v2 en 3.6.4, 4.1.2 y 4.5.1 (Pydantic Services Inc., 2025), y NextAuth v5 + Vercel AI Gateway
   en 2.2.4.3, 3.6.4, 4.4.3 y 4.5.3 (Auth.js, 2026; Vercel, 2026).
4. Agrega en 4.4.4 la aclaración sobre selección dinámica de modelo (gemini-3.1-flash-lite vs. gemini-3.8-flash).
5. Inserta en orden alfabético estricto 5 nuevas referencias APA 7 en Capítulo 8 (108 -> 113) sin alterar las previas.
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
FIG_DIR = BASE_DIR / "figures"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Cada tupla: (etiqueta, old_md, new_md, old_docx, new_docx_markup)
TEXT_CHANGES: list[tuple[str, str, str, str, str]] = [
    (
        "2.2.2.5 Perplejidad",
        "o sobreajuste (*overfitting*) (Goodfellow et al., 2016).",
        (
            "o sobreajuste (*overfitting*) (Goodfellow et al., 2016). Como indicador intrínseco complementario "
            "de ajuste lingüístico, se reporta la perplejidad (`PPL = exp(L)`), definida como la exponencial de la "
            "pérdida de entropía cruzada promedio por token sobre el conjunto de validación, donde valores decrecientes "
            "reflejan menor incertidumbre predictiva del modelo ante las secuencias normativas objetivo (Jurafsky & Martin, 2025)."
        ),
        ") (Goodfellow et al., 2016).",
        (
            ") (Goodfellow et al., 2016). Como indicador intrínseco complementario de ajuste lingüístico, "
            "se reporta la perplejidad (PPL = exp(L)), definida como la exponencial de la pérdida de entropía "
            "cruzada promedio por token sobre el conjunto de validación, donde valores decrecientes reflejan "
            "menor incertidumbre predictiva del modelo ante las secuencias normativas objetivo (Jurafsky & Martin, 2025)."
        ),
    ),
    (
        "2.2.2.5 ChatML",
        "fundamentada en la fuente oficial).",
        (
            "fundamentada en la fuente oficial). De forma complementaria para interoperabilidad con plantillas de "
            "entrenamiento e inferencia de modelos abiertos, los diálogos se empaquetan también en el esquema *ChatML* "
            "(*Chat Markup Language*), formato estructurado basado en mensajes con roles explícitos (`system`, `user` "
            "y `assistant`) delimitados mediante marcadores especiales (`<|im_start|>` y `<|im_end|>`) que garantizan "
            "la separación inequívoca de turnos y bloques de razonamiento (Kim, 2025)."
        ),
        "fundamentada en la fuente oficial).",
        (
            "fundamentada en la fuente oficial). De forma complementaria para interoperabilidad con plantillas de "
            "entrenamiento e inferencia de modelos abiertos, los diálogos se empaquetan también en el esquema *ChatML* "
            "(*Chat Markup Language*), formato estructurado basado en mensajes con roles explícitos (`system`, `user` "
            "y `assistant`) delimitados mediante marcadores especiales (`<|im_start|>` y `<|im_end|>`) que garantizan "
            "la separación inequívoca de turnos y bloques de razonamiento (Kim, 2025)."
        ),
    ),
    (
        "2.2.3.1 Apple MLX",
        (
            "A través del marco de trabajo *Metal Performance Shaders* (MPS), Apple Inc. (2024) provee primitivas de "
            "cómputo altamente optimizadas para multiplicar matrices densas y cuantizadas directamente sobre los "
            "núcleos gráficos unificados."
        ),
        (
            "A través del marco de trabajo *Metal Performance Shaders* (MPS; Apple Inc., 2024) y el entorno de "
            "aprendizaje automático de código abierto *Apple MLX* (Hannun et al., 2023), el ecosistema Apple Silicon "
            "provee primitivas de cómputo y arreglos con evaluación perezosa (*lazy evaluation*) directamente sobre "
            "memoria unificada y GPU Metal, permitiendo ejecutar rutinas de ajuste fino LoRA y cuantización sin copias "
            "redundantes entre CPU y GPU."
        ),
        (
            " (MPS), Apple Inc. (2024) provee primitivas de cómputo altamente optimizadas para multiplicar matrices "
            "densas y cuantizadas directamente sobre los núcleos gráficos unificados."
        ),
        (
            " (MPS; Apple Inc., 2024) y el entorno de aprendizaje automático de código abierto *Apple MLX* "
            "(Hannun et al., 2023), el ecosistema Apple Silicon provee primitivas de cómputo y arreglos con "
            "evaluación perezosa (*lazy evaluation*) directamente sobre memoria unificada y GPU Metal, permitiendo "
            "ejecutar rutinas de ajuste fino LoRA y cuantización sin copias redundantes entre CPU y GPU."
        ),
    ),
    (
        "2.2.3.3 AdamW 8 bits y Cut Cross-Entropy",
        "en núcleos (*kernels*) personalizados escritos en Triton y CUDA.",
        (
            "en núcleos (*kernels*) personalizados y rutinas nativas de bajo nivel, complementados con el optimizador "
            "cuantizado AdamW de 8 bits (que comprime los estados del optimizador en memoria frente a la precisión "
            "estándar de 32 bits; Dettmers et al., 2023) y el algoritmo *Cut Cross-Entropy*, que evalúa la pérdida "
            "de entropía cruzada por bloques sin materializar la matriz completa de *logits* del vocabulario en memoria "
            "(Unsloth AI, 2024)."
        ),
        ") personalizados escritos en Triton y CUDA.",
        (
            ") personalizados y rutinas nativas de bajo nivel, complementados con el optimizador cuantizado AdamW de "
            "8 bits (que comprime los estados del optimizador en memoria frente a la precisión estándar de 32 bits; "
            "Dettmers et al., 2023) y el algoritmo *Cut Cross-Entropy*, que evalúa la pérdida de entropía cruzada por "
            "bloques sin materializar la matriz completa de *logits* del vocabulario en memoria (Unsloth AI, 2024)."
        ),
    ),
    (
        "2.2.4.3 NextAuth v5 y Vercel AI Gateway",
        "antes de ejecutar consultas sobre los repositorios institucionales.",
        (
            "antes de ejecutar consultas sobre los repositorios institucionales. Operativamente, la gestión de sesiones "
            "web federadas se instrumenta sobre NextAuth.js v5 (Auth.js, 2026) acoplando proveedores OAuth/OIDC, "
            "persistencia relacional mediante `PrismaAdapter` y sesiones firmadas en JWT compatibles con enrutadores de "
            "borde (`proxy.ts`), mientras que el enrutamiento unificado y control de credenciales hacia proveedores "
            "externos de evaluación de IA se centraliza mediante Vercel AI Gateway (Vercel, 2026)."
        ),
        "antes de ejecutar consultas sobre los repositorios institucionales.",
        (
            "antes de ejecutar consultas sobre los repositorios institucionales. Operativamente, la gestión de sesiones "
            "web federadas se instrumenta sobre NextAuth.js v5 (Auth.js, 2026) acoplando proveedores OAuth/OIDC, "
            "persistencia relacional mediante PrismaAdapter y sesiones firmadas en JWT compatibles con enrutadores de "
            "borde (proxy.ts), mientras que el enrutamiento unificado y control de credenciales hacia proveedores "
            "externos de evaluación de IA se centraliza mediante Vercel AI Gateway (Vercel, 2026)."
        ),
    ),
    (
        "3.3 Rama A Apple MLX",
        "en una estación Mac Mini Apple Silicon M4 con aceleración *Metal Performance Shaders* (Apple Inc., 2024).",
        "en una estación Mac Mini Apple Silicon M4 mediante el framework *Apple MLX* y aceleración *Metal Performance Shaders* (Apple Inc., 2024; Hannun et al., 2023).",
        "en una estación Mac Mini Apple Silicon M4 con aceleración ",
        "en una estación Mac Mini Apple Silicon M4 mediante el framework *Apple MLX* y aceleración ",
    ),
    (
        "3.3 Rama A cita Hannun",
        "en una estación Mac Mini Apple Silicon M4 mediante el framework *Apple MLX* y aceleración *Metal Performance Shaders* (Apple Inc., 2024; Hannun et al., 2023).",
        "en una estación Mac Mini Apple Silicon M4 mediante el framework *Apple MLX* y aceleración *Metal Performance Shaders* (Apple Inc., 2024; Hannun et al., 2023).",
        " (Apple Inc., 2024). Posteriormente,",
        " (Apple Inc., 2024; Hannun et al., 2023). Posteriormente,",
    ),
    (
        "3.3 Rama B JSONB + pgvector futuro (parte 1)",
        (
            "e indexa los artículos segmentados con *breadcrumbs* e incrustaciones vectoriales densas dentro del "
            "contenedor productivo `db-prod` de PostgreSQL 16 con la extensión `pgvector` e índices aproximados HNSW "
            "alojado en el servidor privado virtual OVHcloud (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; "
            "PostgreSQL Global Development Group, 2024). Durante cada consulta entrante, el sistema ejecuta poda del "
            "árbol de contenidos en memoria (*routeQueryToToCBranches*)"
        ),
        (
            "y persiste los artículos segmentados con *breadcrumbs* e incrustaciones vectoriales densas en campos JSONB "
            "dentro del contenedor productivo `db-prod` de PostgreSQL 16 alojado en el servidor privado virtual OVHcloud, "
            "manteniendo habilitada la extensión `pgvector` para escalabilidad futura con índices aproximados HNSW "
            "(Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024), dado "
            "que sobre el acervo acotado de 13 manuales (267 secciones) la poda del árbol de contenidos en memoria "
            "(*routeQueryToToCBranches*)"
        ),
        (
            " e incrustaciones vectoriales densas dentro del contenedor productivo db-prod de PostgreSQL 16 con la "
            "extensión pgvector e índices aproximados HNSW alojado en el servidor privado virtual OVHcloud "
            "(Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024). "
            "Durante cada consulta entrante, el sistema ejecuta poda del árbol de contenidos en memoria ("
        ),
        (
            " e incrustaciones vectoriales densas en campos JSONB dentro del contenedor productivo db-prod de PostgreSQL "
            "16 alojado en el servidor privado virtual OVHcloud, manteniendo habilitada la extensión pgvector para "
            "escalabilidad futura con índices aproximados HNSW (Docker Inc., 2026a; Kane, 2024; Malkov & Yashunin, 2020; "
            "PostgreSQL Global Development Group, 2024), dado que sobre el acervo acotado de 13 manuales (267 secciones) "
            "la poda del árbol de contenidos en memoria ("
        ),
    ),
    (
        "3.3 Rama B coseno exacto ≤ 60 (parte 2)",
        "), recuperación híbrida por similitud de coseno y reordenamiento semántico (*reranking*)",
        ") reduce el espacio candidato a un máximo de 60 fragmentos y permite ejecutar similitud de coseno exacta con cero pérdida de aproximación ANN (mediana de 0,21 s) antes del reordenamiento estructural (*reranking*)",
        "), recuperación híbrida por similitud de coseno y reordenamiento semántico (",
        ") reduce el espacio candidato a un máximo de 60 fragmentos y permite ejecutar similitud de coseno exacta con cero pérdida de aproximación ANN (mediana de 0,21 s) antes del reordenamiento estructural (",
    ),
    (
        "3.6.4 Materiales PostgreSQL/JSONB",
        (
            "un contenedor dedicado de PostgreSQL 16 con la extensión `pgvector` (`db-prod`) habilitada con índices "
            "aproximados HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024)"
        ),
        (
            "un contenedor dedicado de PostgreSQL 16 (`db-prod`) con la extensión `pgvector` habilitada para "
            "escalabilidad futura con índices aproximados HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global "
            "Development Group, 2024), resolviendo sobre el acervo acotado la búsqueda exacta por similitud de coseno "
            "en vectores JSONB tras la poda jerárquica ToC (≤ 60 candidatos, 0% de pérdida ANN y mediana de 0,21 s)"
        ),
        (
            "un contenedor dedicado de PostgreSQL 16 con la extensión pgvector (db-prod) habilitada con índices "
            "aproximados HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024)"
        ),
        (
            "un contenedor dedicado de PostgreSQL 16 (db-prod) con la extensión pgvector habilitada para escalabilidad "
            "futura con índices aproximados HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development "
            "Group, 2024), resolviendo sobre el acervo acotado la búsqueda exacta por similitud de coseno en vectores "
            "JSONB tras la poda jerárquica ToC (≤ 60 candidatos, 0% de pérdida ANN y mediana de 0,21 s)"
        ),
    ),
    (
        "3.6.4 Materiales NextAuth v5",
        "Standards [INCITS], 2012; OWASP Foundation, 2021).",
        "Standards [INCITS], 2012; OWASP Foundation, 2021). La autenticación web federada y el control de sesiones se gestionaron mediante NextAuth v5 (`PrismaAdapter`, Google OAuth y estrategia JWT en `proxy.ts`; Auth.js, 2026).",
        "Standards [INCITS], 2012; OWASP Foundation, 2021).",
        "Standards [INCITS], 2012; OWASP Foundation, 2021). La autenticación web federada y el control de sesiones se gestionaron mediante NextAuth v5 (PrismaAdapter, Google OAuth y estrategia JWT en proxy.ts; Auth.js, 2026).",
    ),
    (
        "3.6.4 Materiales Pydantic v2",
        ", así como el evaluador TypeSafe AI Jev (*System One*)",
        ", la biblioteca Pydantic v2 para validación estricta de esquemas JSON en Python (Pydantic Services Inc., 2025), así como el evaluador TypeSafe AI Jev (*System One*)",
        ", así como el evaluador TypeSafe AI Jev (",
        ", la biblioteca Pydantic v2 para validación estricta de esquemas JSON en Python (Pydantic Services Inc., 2025), así como el evaluador TypeSafe AI Jev (",
    ),
    (
        "3.6.4 Materiales Vercel AI Gateway",
        "para auditoría experimental auxiliar por decisiones tipadas (Li et al., 2026; TypeSafe AI, 2026).",
        "consumido a través de Vercel AI Gateway para auditoría experimental auxiliar por decisiones tipadas (Li et al., 2026; TypeSafe AI, 2026; Vercel, 2026).",
        ") para auditoría experimental auxiliar por decisiones tipadas (Li et al., 2026; TypeSafe AI, 2026).",
        ") consumido a través de Vercel AI Gateway para auditoría experimental auxiliar por decisiones tipadas (Li et al., 2026; TypeSafe AI, 2026; Vercel, 2026).",
    ),
    (
        "4.1.2 Cita Pydantic v2",
        "validado en tiempo de ejecución mediante Pydantic v2, mitigando",
        "validado en tiempo de ejecución mediante Pydantic v2 (Pydantic Services Inc., 2025), mitigando",
        "validado en tiempo de ejecución mediante Pydantic v2, mitigando",
        "validado en tiempo de ejecución mediante Pydantic v2 (Pydantic Services Inc., 2025), mitigando",
    ),
    (
        "4.1.2 Cita ChatML",
        "y `ChatML` (campo `messages`),",
        "y `ChatML` (campo `messages`; Kim, 2025),",
        "y ChatML (campo messages),",
        "y ChatML (campo messages; Kim, 2025),",
    ),
    (
        "4.2.1 Apple MLX y Hannun et al.",
        "bajo aceleración de GPU integrada con Metal, operando sobre el entorno Unsloth Studio (Apple Inc., 2024; Unsloth AI, 2024).",
        "bajo el framework Apple MLX con aceleración de GPU Metal integrada, operando sobre el entorno Unsloth Studio (Apple Inc., 2024; Hannun et al., 2023; Unsloth AI, 2024).",
        "bajo aceleración de GPU integrada con Metal, operando sobre el entorno Unsloth Studio (Apple Inc., 2024; Unsloth AI, 2024).",
        "bajo el framework Apple MLX con aceleración de GPU Metal integrada, operando sobre el entorno Unsloth Studio (Apple Inc., 2024; Hannun et al., 2023; Unsloth AI, 2024).",
    ),
    (
        "4.4.3 Cita Auth.js NextAuth v5",
        "sesiones web mediante NextAuth v5 (`PrismaAdapter` + Google OAuth con estrategia JWT",
        "sesiones web mediante NextAuth v5 (Auth.js, 2026; `PrismaAdapter` + Google OAuth con estrategia JWT",
        "sesiones web mediante NextAuth v5 (PrismaAdapter + Google OAuth con estrategia JWT",
        "sesiones web mediante NextAuth v5 (Auth.js, 2026; PrismaAdapter + Google OAuth con estrategia JWT",
    ),
    (
        "4.4.4 Selección dinámica de modelo (Figura 5)",
        "porcentaje de relevancia y enlace directo al documento oficial.",
        (
            "porcentaje de relevancia y enlace directo al documento oficial. Asimismo, la cabecera interactiva del cliente "
            "web habilita la selección dinámica de modelo en producción, permitiendo alternar entre la variante ligera "
            "`gemini-3.1-flash-lite` para respuestas rápidas de baja latencia y el modelo razonador `gemini-3.8-flash` "
            "(mostrado en la Figura 5 y empleado en la Cuarta Tanda oficial) cuando se prioriza máxima auditoría normativa "
            "(Google, 2026)."
        ),
        "porcentaje de relevancia y enlace directo al documento oficial.",
        (
            "porcentaje de relevancia y enlace directo al documento oficial. Asimismo, la cabecera interactiva del cliente "
            "web habilita la selección dinámica de modelo en producción, permitiendo alternar entre la variante ligera "
            "gemini-3.1-flash-lite para respuestas rápidas de baja latencia y el modelo razonador gemini-3.8-flash "
            "(mostrado en la Figura 5 y empleado en la Cuarta Tanda oficial) cuando se prioriza máxima auditoría normativa "
            "(Google, 2026)."
        ),
    ),
    (
        "4.5.1 Cita Pydantic v2",
        "salida JSON estructurada mediante Pydantic v2 (`BenchmarkScorer`),",
        "salida JSON estructurada mediante Pydantic v2 (`BenchmarkScorer`; Pydantic Services Inc., 2025),",
        "salida JSON estructurada mediante Pydantic v2 (BenchmarkScorer),",
        "salida JSON estructurada mediante Pydantic v2 (BenchmarkScorer; Pydantic Services Inc., 2025),",
    ),
    (
        "4.5.3 Cita Vercel AI Gateway",
        "consumido mediante Vercel AI Gateway (Li et al., 2026).",
        "consumido mediante Vercel AI Gateway (Li et al., 2026; Vercel, 2026).",
        "consumido mediante Vercel AI Gateway (Li et al., 2026).",
        "consumido mediante Vercel AI Gateway (Li et al., 2026; Vercel, 2026).",
    ),
]

# Reemplazos en Tabla 2, Tabla 9 y nota Fuente de Tabla 9
TABLE_2_OLD = (
    "Rama A: ajuste fino QLoRA 4 bits de Gemma-4 con Unsloth en Apple Silicon M4 y exportación GGUF Q4_K_M en Ollama. "
    "Rama B: poda ToC, pgvector HNSW (db-prod) y generación RAG con Gemini API."
)
TABLE_2_NEW = (
    "Rama A: ajuste fino QLoRA 4 bits de Gemma-4 con Unsloth/Apple MLX en Apple Silicon M4 y exportación GGUF Q4_K_M en Ollama. "
    "Rama B: poda ToC en memoria, similitud de coseno exacta sobre vectores JSONB en db-prod (con pgvector habilitado para "
    "escalabilidad HNSW) y generación RAG con Gemini API."
)
TABLE_9_OLD = "Apple Mac Mini M4 (10 núcleos ARM64, 16 GB de memoria unificada) con Unsloth Studio y backend Metal"
TABLE_9_NEW = "Apple Mac Mini M4 (10 núcleos ARM64, 16 GB de memoria unificada) con Unsloth Studio y framework Apple MLX sobre GPU Metal"
TABLE_9_SRC_OLD = "(Schwartz et al., 2020; Unsloth AI, 2024)."
TABLE_9_SRC_NEW = "(Hannun et al., 2023; Schwartz et al., 2020; Unsloth AI, 2024)."

# 5 nuevas referencias APA 7: (clave_orden, lista de segmentos (texto, es_cursiva), md_completo)
NEW_REFS: list[tuple[str, list[tuple[str, bool]], str]] = [
    (
        "Auth.js",
        [
            ("Auth.js. (2026, 11 de junio). ", False),
            ("Upgrade guide (NextAuth.js v5)", True),
            (". Auth.js Documentation. https://authjs.dev/getting-started/migrating-to-v5", False),
        ],
        "Auth.js. (2026, 11 de junio). *Upgrade guide (NextAuth.js v5)*. Auth.js Documentation. https://authjs.dev/getting-started/migrating-to-v5",
    ),
    (
        "Hannun",
        [
            ("Hannun, A., Digani, J., Katharopoulos, A., & Collobert, R. (2023). ", False),
            ("MLX: Efficient and flexible machine learning on Apple silicon", True),
            (" [Software de computadora]. GitHub. https://github.com/ml-explore/mlx", False),
        ],
        "Hannun, A., Digani, J., Katharopoulos, A., & Collobert, R. (2023). *MLX: Efficient and flexible machine learning on Apple silicon* [Software de computadora]. GitHub. https://github.com/ml-explore/mlx",
    ),
    (
        "Kim",
        [
            ("Kim, J. (2025, 9 de agosto). ", False),
            ("ChatML vs Harmony: Understanding the new format from OpenAI", True),
            (". Hugging Face. https://huggingface.co/blog/kuotient/chatml-vs-harmony", False),
        ],
        "Kim, J. (2025, 9 de agosto). *ChatML vs Harmony: Understanding the new format from OpenAI*. Hugging Face. https://huggingface.co/blog/kuotient/chatml-vs-harmony",
    ),
    (
        "Pydantic Services Inc.",
        [
            ("Pydantic Services Inc. (2025). ", False),
            ("Pydantic Validation documentation (Version 2)", True),
            (". https://pydantic.dev/docs/validation/latest/get-started/", False),
        ],
        "Pydantic Services Inc. (2025). *Pydantic Validation documentation (Version 2)*. https://pydantic.dev/docs/validation/latest/get-started/",
    ),
    (
        "Vercel. (2026",
        [
            ("Vercel. (2026). ", False),
            ("Vercel AI Gateway documentation", True),
            (". Vercel Inc. https://vercel.com/docs/ai-gateway", False),
        ],
        "Vercel. (2026). *Vercel AI Gateway documentation*. Vercel Inc. https://vercel.com/docs/ai-gateway",
    ),
]


def _sort_key(text: str) -> str:
    """Normaliza Unicode sin diacríticos en minúsculas para ordenar alfabéticamente según APA 7."""
    norm = unicodedata.normalize("NFD", text.strip())
    stripped = "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")
    return stripped.lower()


def _parse_markup_segments(markup: str) -> list[tuple[str, bool]]:
    """Convierte segmentos *cursiva* y `código` en tuplas (texto_limpio, es_cursiva)."""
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
    """Crea un elemento XML <w:r> preservando el w:rPr plantilla y ajustando cursiva."""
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


def _replace_markup_in_para(p, old_plain: str, new_markup: str) -> bool:
    """Reemplaza `old_plain` por `new_markup` preservando exactamente estilos y cursivas vecinos."""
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
    for k in range(start_run, end_run + 1):
        assert not runs[k].italic and not runs[k].bold, (
            f"Coincidencia cruzó run con formato especial en '{p.text[:50]}': {runs[k].text!r}"
        )

    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]
    segments = _parse_markup_segments(new_markup)

    # Caso rápido sin cursivas: mantener run inicial intacto
    if all(not is_it for _, is_it in segments):
        plain_new = "".join(seg for seg, _ in segments)
        runs[start_run].text = prefix + plain_new + suffix
        for k in range(start_run + 1, end_run + 1):
            runs[k].text = ""
        return True

    # Insertar nuevos <w:r> con rPr clonado tras runs[start_run]
    template_rpr = runs[start_run]._r.find(qn("w:rPr"))
    anchor = runs[start_run]._r
    combined: list[tuple[str, bool]] = []
    if prefix:
        combined.append((prefix, False))
    combined.extend(segments)
    if suffix:
        combined.append((suffix, False))

    first_text, first_it = combined[0]
    runs[start_run].text = first_text
    if first_it:
        runs[start_run].italic = True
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
    png_path = FIG_DIR / "figura_1_flujo_sistema.png"
    assert png_path.exists(), f"Falta imagen PNG: {png_path}"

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
    p_img.add_run().add_picture(str(png_path), width=Cm(15.0))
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
    """Inserta alfabéticamente las 5 nuevas referencias APA 7 sin tocar las 108 existentes."""
    existing = _ref_paragraphs_docx(doc)
    assert len(existing) == 108, f"Se esperaban 108 referencias iniciales, hay {len(existing)}"
    orig_texts = [p.text.strip() for p in existing]

    for _, segments, _ in NEW_REFS:
        current = _ref_paragraphs_docx(doc)
        new_full = "".join(txt for txt, _ in segments).strip()
        new_key = _sort_key(new_full)

        # Ubicar el primer párrafo existente con clave >= new_key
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
    assert len(final) == 113, f"Se esperaban 113 referencias tras inserción, hay {len(final)}"
    final_set = {p.text.strip() for p in final}
    assert set(orig_texts).issubset(final_set), "Se modificó alguna de las 108 referencias originales en .docx"
    return orig_texts


def apply_docx() -> tuple[Path, list[str]]:
    """Aplica todas las modificaciones sobre .docx y guarda respaldo + copia dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    # 1. Textos en Cap. 2, 3 y 4 (Nota: la fila "3.3 Rama A cita Hannun" comparte texto MD idéntico,
    # pero en .docx se aplica después de "3.3 Rama A Apple MLX" sobre el run posterior a la cursiva)
    for label, _, _, old_docx, new_docx_markup in TEXT_CHANGES:
        hits = sum(1 for p in doc.paragraphs if _replace_markup_in_para(p, old_docx, new_docx_markup))
        assert hits == 1, f"{label}: se esperaba 1 coincidencia en .docx, halladas={hits}"
        print(f"[OK DOCX] {label}")

    # 2. Tabla 2 (índice 1) y Tabla 9 (índice 8) + Fuente Tabla 9
    t2_hits = 0
    for row in doc.tables[1].rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if _replace_markup_in_para(p, TABLE_2_OLD, TABLE_2_NEW):
                    t2_hits += 1
    assert t2_hits == 1, f"Tabla 2: esperadas 1, halladas={t2_hits}"
    print("[OK DOCX] Tabla 2 (Fila 3 pgvector/JSONB + Apple MLX)")

    t9_hits = 0
    for row in doc.tables[8].rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                if _replace_markup_in_para(p, TABLE_9_OLD, TABLE_9_NEW):
                    t9_hits += 1
    assert t9_hits == 1, f"Tabla 9: esperadas 1, halladas={t9_hits}"
    t9_src_hits = sum(1 for p in doc.paragraphs if _replace_markup_in_para(p, TABLE_9_SRC_OLD, TABLE_9_SRC_NEW))
    assert t9_src_hits == 1, f"Tabla 9 Fuente: esperadas 1, halladas={t9_src_hits}"
    print("[OK DOCX] Tabla 9 (Fila 1 + Fuente Hannun et al., 2023)")

    # 3. Figura 1 regenerada
    _reembed_figura1(doc)

    # 4. 5 nuevas referencias APA 7 en solo-inserción alfabética
    orig_refs = _insert_new_refs_docx(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def apply_md(orig_refs_docx: list[str]) -> Path:
    """Sincroniza TESIS.md con paridad exacta respecto al documento Word."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # 1. Reemplazos de párrafos compartidos (omitiendo el sub-paso exclusivo de splits de Word)
    for label, old_md, new_md, _, _ in TEXT_CHANGES:
        if label == "3.3 Rama A cita Hannun":
            continue
        count = text.count(old_md)
        assert count == 1, f"{label} en TESIS.md: esperadas 1, halladas={count}"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    # 2. Tabla 2 y Tabla 9 en TESIS.md
    for label, old_s, new_s in [
        ("Tabla 2 Fila 3", TABLE_2_OLD, TABLE_2_NEW),
        ("Tabla 9 Fila 1", TABLE_9_OLD, TABLE_9_NEW),
        ("Tabla 9 Fuente", TABLE_9_SRC_OLD, TABLE_9_SRC_NEW),
    ]:
        count = text.count(old_s)
        assert count == 1, f"{label} en TESIS.md: esperadas 1, halladas={count}"
        text = text.replace(old_s, new_s, 1)
        print(f"[OK MD]   {label}")

    # 3. 5 nuevas referencias APA 7 en # 8. REFERENCIAS (solo inserción alfabética)
    ref_match = re.search(r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)", text, flags=re.DOTALL)
    assert ref_match is not None
    refs_list = [x.strip() for x in ref_match.group(2).strip().split("\n\n") if x.strip()]
    assert len(refs_list) == 108, f"Se esperaban 108 refs en TESIS.md, hay {len(refs_list)}"

    for _, _, new_md_ref in NEW_REFS:
        refs_list.append(new_md_ref)
    refs_list.sort(key=_sort_key)
    assert len(refs_list) == 113

    # Verificar preservación byte a byte de las 108 previas en Markdown también
    plain_md_refs = {re.sub(r"\*([^*]+)\*", r"\1", r) for r in refs_list}
    assert set(orig_refs_docx).issubset(plain_md_refs), "Discrepancia en referencias preservadas entre DOCX y MD"

    new_refs_block = "\n\n".join(refs_list) + "\n"
    text = text[: ref_match.start(2)] + new_refs_block + text[ref_match.end(2) :]
    ws_md.write_text(text, encoding="utf-8", newline="\n")
    print("[OK MD]   8. REFERENCIAS (108 -> 113 solo-inserción alfabética)")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str]) -> None:
    """Valida todos los invariantes estructurales, ortotipográficos y bibliográficos."""
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # 1. Cero $ en cuerpo .docx
    dollar_paras = [i for i, p in enumerate(doc.paragraphs) if "$" in p.text]
    assert not dollar_paras, f"Signos '$' detectados en .docx: {dollar_paras}"

    # 2. Cero negritas inline en prosa corrida de Cap. 3 y Cap. 4
    in_c3_c4 = False
    bold_hits: list[str] = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if p.style.name == "Heading 1":
            if t.startswith("3.") or t.startswith("4."):
                in_c3_c4 = True
            elif in_c3_c4:
                in_c3_c4 = False
        if not in_c3_c4 or p.style.name != "Normal" or not t:
            continue
        if re.match(r"^(Tabla|Figura)\s+\d+$", t) or t.startswith("Nota.") or t.startswith("Fuente:"):
            continue
        for r in p.runs:
            if r.bold and not r.text.strip().endswith(":") and not r.text.strip().endswith("."):
                if not p._p.xpath("./w:pPr/w:numPr"):
                    bold_hits.append(f"{t[:40]} -> [{r.text}]")
    assert not bold_hits, f"Negritas inline detectadas en Cap. 3-4: {bold_hits}"

    # 3. Conteo de figuras, tablas, PAGEREF y referencias
    total_drawings = len(doc.element.body.findall(f".//{{{W_NS}}}drawing"))
    assert total_drawings == 11, f"Drawings={total_drawings} (esperado 11)"
    assert len(doc.tables) == 14, f"Tablas={len(doc.tables)} (esperado 14)"

    instr_texts = "".join(el.text or "" for el in doc.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF\s+_RefFig\d+", instr_texts))
    tab_refs = len(re.findall(r"PAGEREF\s+_RefTab\d+", instr_texts))
    assert fig_refs == 11 and tab_refs == 14, f"PAGEREF Fig={fig_refs}, Tab={tab_refs}"

    final_docx_refs = [p.text.strip() for p in _ref_paragraphs_docx(doc)]
    assert len(final_docx_refs) == 113 and set(orig_refs).issubset(set(final_docx_refs))

    # 4. Verificación de orden alfabético en DOCX y presencia en ambos formatos
    keys = [_sort_key(r) for r in final_docx_refs]
    assert keys == sorted(keys), "Las referencias en .docx no están en orden alfabético estricto"

    all_docx_txt = "\n".join(p.text for p in doc.paragraphs)
    for needle in (
        "PPL = exp(L)",
        "Jurafsky & Martin, 2025",
        "ChatML (Chat Markup Language)",
        "Kim, 2025",
        "Apple MLX",
        "Hannun et al., 2023",
        "Cut Cross-Entropy",
        "AdamW de 8 bits",
        "NextAuth.js v5 (Auth.js, 2026)",
        "Vercel AI Gateway (Vercel, 2026)",
        "Pydantic Services Inc., 2025",
        "similitud de coseno exacta con cero pérdida de aproximación ANN",
        "selección dinámica de modelo en producción",
        "bajo carga MLX sostenida",
    ):
        assert needle in all_docx_txt, f"Falta en .docx: {needle}"
        # En MD algunos términos llevan cursivas/backticks, comparar eliminando * y `
        clean_md = md_text.replace("*", "").replace("`", "")
        assert needle in clean_md, f"Falta en TESIS.md: {needle}"

    print(
        f"[VERIFICACION OK] Drawings={total_drawings}, Tablas={len(doc.tables)}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Refs={len(final_docx_refs)}, "
        "OrdenAlf=OK, BoldProseCap34=0, Dollars=0"
    )


def main() -> None:
    ws_docx, orig_refs = apply_docx()
    ws_md = apply_md(orig_refs)
    verify(ws_docx, ws_md, orig_refs)


if __name__ == "__main__":
    main()
