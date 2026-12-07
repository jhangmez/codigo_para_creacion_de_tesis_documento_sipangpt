"""
Constructor quirúrgico e idempotente del Informe Final de Tesis V2 (`provisional`).

Parte de la copia íntegra de `projects/ISV24025/TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`,
`projects/ISV24025/TESIS.md` y sus 12 figuras oficiales a 300 DPI, aplicando 17 ediciones
quirúrgicas verificadas para alinear el documento con el nuevo título, problema, hipótesis,
objetivo general, cinco objetivos específicos (OE1–OE5 en correspondencia 1-a-1 con 4.1–4.5),
operacionalización de variables (Tabla 1), grafía sin tilde (`Gomez Padilla`), rol/asesor y
precisión técnica (`LoRA` + cuantización post-entrenamiento a 4 bits en GGUF Q4_K_M), sin
regenerar ni alterar las 28 tablas, figuras embebidas, TOC SDT ni los 105 hipervínculos nativos.
"""

from __future__ import annotations

import json
import re
import shutil
import sys
from pathlib import Path

import docx

PROJECT_DIR = Path(__file__).resolve().parent.parent
REPO_ROOT = PROJECT_DIR.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from core.audit import audit_text_content  # noqa: E402
from core.hyperlinks import verify_hyperlinks  # noqa: E402

LEGACY_DIR = REPO_ROOT / "projects" / "ISV24025"
LEGACY_DOCX = LEGACY_DIR / "TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx"
LEGACY_MD = LEGACY_DIR / "TESIS.md"
LEGACY_FIGURES = LEGACY_DIR / "figures"

TARGET_DOCX = PROJECT_DIR / "TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx"
TARGET_MD = PROJECT_DIR / "TESIS.md"
TARGET_FIGURES = PROJECT_DIR / "figures"
LOCAL_PII_PATH = PROJECT_DIR / "datos_personales.local.json"

OFFICIAL_FIGURES = [
    "figura_1_flujo_sistema.png",
    "figura_2_curvas_perdida_lora.png",
    "figura_3_gradiente_y_lr_lora.png",
    "figura_4_arquitectura_4_capas.png",
    "figura_5_ui_chat_citas.png",
    "figura_6_ui_admin_ingesta.png",
    "figura_7_ui_politicas_rag.png",
    "figura_8_ablacion_exactitud_3vias.png",
    "figura_9_ablacion_latencia_3vias.png",
    "figura_10_heldout_exactitud_3vias.png",
    "figura_11_heldout_latencia_3vias.png",
    "figura_10_evolucion_tandas_5_10.png",
]

V2_TITLE = (
    "Asistente conversacional basado en recuperación jerárquica híbrida "
    "contrastado con ajuste fino local para soporte de TI en una universidad privada de Lambayeque"
)
V2_VAR_X = (
    "Asistente conversacional basado en recuperación jerárquica híbrida "
    "contrastado con ajuste fino local"
)

V2_OES = [
    (
        "1. Construir y estructurar un corpus documental multimodal y un conjunto de datos "
        "conversacional sintético en formato ShareGPT/ChatML a partir de los manuales de usuario "
        "y reglamentos vigentes de soporte en operaciones de TI."
    ),
    (
        "2. Implementar y entrenar un modelo Transformer compacto mediante ajuste fino eficiente "
        "de bajo rango (LoRA) con cuantización a 4 bits en formato GGUF sobre infraestructura local "
        "de borde como línea base de adaptación paramétrica."
    ),
    (
        "3. Diseñar e implementar una arquitectura de recuperación jerárquica híbrida guiada por "
        "tabla de contenidos sobre un modelo de lenguaje Transformer en nube vía API, integrando "
        "poda estructural en memoria, búsqueda denso-léxica (KNN + BM25 + RRF) y expansión "
        "contextual de fragmentos."
    ),
    (
        "4. Desarrollar y desplegar una plataforma web conversacional contenerizada con transmisión "
        "reactiva en tiempo real (SSE), panel de citación normativa verificable, soporte multimodelo "
        "y control de acceso basado en roles (RBAC)."
    ),
    (
        "5. Contrastar experimentalmente mediante un diseño de ablación de tres vías (ajuste fino "
        "local LoRA, control Zero-Shot vía API sin recuperación y recuperación jerárquica híbrida) "
        "la exactitud fáctica, tasa de alucinación, recuperación documental y latencia en validación "
        "y prueba fuera de muestra (held-out) bajo arbitraje ciego Reference-Guided LLM-as-a-Judge, "
        "así como evaluar la usabilidad percibida (escala SUS) y satisfacción con usuarios finales."
    ),
]


def load_advisor_label() -> str:
    """Lee únicamente el nombre del asesor desde `datos_personales.local.json` si existe."""
    if LOCAL_PII_PATH.exists():
        try:
            pdata = json.loads(LOCAL_PII_PATH.read_text(encoding="utf-8"))
            asesor = str(pdata.get("asesor_nombre", "")).strip()
            if asesor:
                return asesor
        except Exception:
            pass
    return "[Por asignar]"


def _find_unique_para(doc, anchor: str):
    matches = [p for p in doc.paragraphs if anchor in p.text]
    assert len(matches) == 1, f"Se esperaba exactamente 1 párrafo para ancla {anchor!r}; hallados={len(matches)}"
    return matches[0]


def _find_unique_cell(doc, anchor: str):
    matches = [
        cell
        for tbl in doc.tables
        for row in tbl.rows
        for cell in row.cells
        if anchor in cell.text
    ]
    assert len(matches) == 1, f"Se esperaba exactamente 1 celda para ancla {anchor!r}; halladas={len(matches)}"
    return matches[0]


def _replace_in_paragraph_runs(p, old: str, new: str, expected_hits: int = 1) -> None:
    hits = 0
    for r in p.runs:
        if old in r.text:
            hits += r.text.count(old)
            r.text = r.text.replace(old, new)
    assert hits == expected_hits, (
        f"En párrafo {p.text[:70]!r} se esperaban {expected_hits} coincidencia(s) de run para {old!r}; halladas={hits}"
    )


def _replace_in_cell_runs(cell, old: str, new: str, expected_hits: int = 1) -> None:
    hits = 0
    for p in cell.paragraphs:
        for r in p.runs:
            if old in r.text:
                hits += r.text.count(old)
                r.text = r.text.replace(old, new)
    assert hits == expected_hits, (
        f"En celda {cell.text[:70]!r} se esperaban {expected_hits} coincidencia(s) de run para {old!r}; halladas={hits}"
    )


def _replace_md_exact(md_text: str, old: str, new: str, expected_count: int = 1) -> str:
    cnt = md_text.count(old)
    assert cnt == expected_count, (
        f"En TESIS.md se esperaba {expected_count} coincidencia(s) de {old[:80]!r}; halladas={cnt}"
    )
    return md_text.replace(old, new)


def sync_figures() -> int:
    """Copia únicamente las 12 figuras oficiales referenciadas en el informe."""
    TARGET_FIGURES.mkdir(parents=True, exist_ok=True)
    for existing in TARGET_FIGURES.glob("*.png"):
        if existing.name not in OFFICIAL_FIGURES:
            existing.unlink()
    copied = 0
    for fig_name in OFFICIAL_FIGURES:
        src = LEGACY_FIGURES / fig_name
        assert src.exists(), f"Falta figura oficial en legacy: {src}"
        shutil.copy2(src, TARGET_FIGURES / fig_name)
        copied += 1
    return copied


def apply_docx_edits(doc, asesor_label: str) -> None:
    """Aplica las 17 ediciones quirúrgicas sobre el archivo `.docx` preservando estilos e hipervínculos."""
    # 1. Carátula - Título
    p_title = _find_unique_para(
        doc,
        '"Chatbot basado en Transformers como asistente de soporte en operaciones de TI',
    )
    _replace_in_paragraph_runs(
        p_title,
        '"Chatbot basado en Transformers como asistente de soporte en operaciones de TI en una universidad privada en la región Lambayeque"',
        f'"{V2_TITLE}"',
    )

    # 2. Carátula - Autores (Gomez sin tilde) y Asesor
    p_authors = _find_unique_para(doc, "Autores:\nBach. Jhan Carlos Gómez Padilla")
    _replace_in_paragraph_runs(p_authors, "Gómez Padilla", "Gomez Padilla")
    _replace_in_paragraph_runs(p_authors, "Dr. Ing. Juan Elías Villegas Cubas", asesor_label)

    # 3. Aprobación del jurado
    p_aprob = _find_unique_para(doc, "Resolución Decanal N.° 749-2024: Presidente")
    _replace_in_paragraph_runs(
        p_aprob,
        p_aprob.text,
        f"[Redacción correspondiente a APROBACIÓN DEL JURADO. Por completar antes de la entrega final con las "
        f"firmas y nombres oficiales exactos según la resolución decanal de designación de jurado del proyecto V2 "
        f"(código PROVISIONAL): Presidente ([Por asignar]), Secretario ([Por asignar]), Vocal ([Por asignar]) y "
        f"Asesor ({asesor_label}).]",
    )

    # 4. Dedicatoria (Gomez sin tilde)
    p_ded = _find_unique_para(doc, "[Redacción correspondiente a DEDICATORIA.")
    _replace_in_paragraph_runs(p_ded, "Gómez Padilla", "Gomez Padilla")

    # 5. Agradecimientos (sin asesor 2024)
    p_agr = _find_unique_para(doc, "[Redacción correspondiente a AGRADECIMIENTOS.")
    _replace_in_paragraph_runs(p_agr, "Dr. Ing. Juan Elías Villegas Cubas", asesor_label)

    # 6. Resumen y Palabras claves
    p_res = _find_unique_para(doc, "esta investigación tuvo como objetivo desarrollar un chatbot basado en Transformers")
    _replace_in_paragraph_runs(
        p_res,
        "esta investigación tuvo como objetivo desarrollar un chatbot basado en Transformers para optimizar el soporte tecnológico institucional.",
        "esta investigación tuvo como objetivo desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar el soporte tecnológico institucional.",
    )
    p_kw_es = _find_unique_para(doc, "Palabras claves: Chatbot, Arquitectura Transformers")
    _replace_in_paragraph_runs(
        p_kw_es,
        "Chatbot, Arquitectura Transformers,",
        "Asistente conversacional, Recuperación jerárquica híbrida, Arquitectura Transformers,",
    )

    # 7. Abstract and Keywords
    p_abs = _find_unique_para(doc, "this research aimed to develop a Transformer-based chatbot")
    _replace_in_paragraph_runs(
        p_abs,
        "this research aimed to develop a Transformer-based chatbot to optimize institutional technical support.",
        "this research aimed to develop and validate a conversational assistant based on hierarchical hybrid retrieval over Transformer models, experimentally contrasted with local LoRA fine-tuning, to optimize institutional technical support.",
    )
    p_kw_en = _find_unique_para(doc, "Keywords: Chatbot, Transformer Architecture")
    _replace_in_paragraph_runs(
        p_kw_en,
        "Chatbot, Transformer Architecture,",
        "Conversational Assistant, Hierarchical Hybrid Retrieval, Transformer Architecture,",
    )

    # 8. 1.2 Formulación del problema
    p_prob = _find_unique_para(doc, "¿Cómo puede un Chatbot basado en Transformers mejorar la eficiencia")
    _replace_in_paragraph_runs(
        p_prob,
        p_prob.text,
        "¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con un "
        "modelo Transformer compacto con ajuste fino local y una línea base sin recuperación (Zero-Shot), optimiza "
        "el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de "
        "operaciones de TI de una universidad privada de Lambayeque?",
    )

    # 9. 1.3.1 Hipótesis general
    p_hg = _find_unique_para(doc, "frente a esquemas de ajuste fino aislado sin recuperación.")
    _replace_in_paragraph_runs(
        p_hg,
        "frente a esquemas de ajuste fino aislado sin recuperación.",
        "frente a la adaptación paramétrica local aislada (LoRA) y a la generación directa sin recuperación documental (Zero-Shot).",
    )

    # 10. 1.3.2 Hipótesis específica 2 (H2)
    p_h2 = _find_unique_para(doc, "• Hipótesis específica 2 (H2):")
    _replace_in_paragraph_runs(
        p_h2,
        "frente a un modelo de lenguaje adaptado mediante ajuste fino por adaptación de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.",
        "tanto frente al control sin recuperación (Zero-Shot) sobre el mismo modelo vía API como frente al modelo Transformer compacto local adaptado mediante ajuste fino de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.",
    )

    # 11. 1.4.1 Objetivo General
    p_og = _find_unique_para(doc, "Desarrollar un Chatbot basado en Transformers como asistente en las operaciones de TI")
    _replace_in_paragraph_runs(
        p_og,
        p_og.text,
        "Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos "
        "Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar la atención de "
        "consultas de soporte en operaciones de TI en una universidad privada de Lambayeque.",
    )

    # 12. 1.4.2 Objetivos específicos (OE1-OE5 alineados 1-a-1 con 4.1-4.5)
    old_oes = [
        "1. Identificar fuentes bibliográficas sobre Chatbots basados en Transformers.",
        "2. Generar el Dataset según las preguntas más frecuentes de operaciones de TI.",
        "3. Construir un modelo de Transformers adaptado al dominio institucional.",
        "4. Desarrollar una interfaz gráfica para la interacción con el modelo.",
        "5. Evaluar el modelo con el usuario final y contrastar su desempeño operativo.",
    ]
    for old_oe, new_oe in zip(old_oes, V2_OES):
        p_oe = _find_unique_para(doc, old_oe)
        _replace_in_paragraph_runs(p_oe, old_oe, new_oe)

    # 13. 1.6 Estructura del informe
    p_est = _find_unique_para(doc, "El Capítulo 4 expone los resultados empíricos derivados del desarrollo de la solución")
    _replace_in_paragraph_runs(
        p_est,
        "El Capítulo 4 expone los resultados empíricos derivados del desarrollo de la solución, el entrenamiento local del modelo, la implementación de la plataforma web y los hallazgos cuantitativos del benchmark de exactitud y latencia.",
        "El Capítulo 4 expone los resultados empíricos en correspondencia uno a uno con los cinco objetivos específicos (OE1 a OE5): construcción del corpus multimodal y dataset ShareGPT/ChatML (4.1), entrenamiento local LoRA y cuantización GGUF a 4 bits (4.2), arquitectura de recuperación jerárquica híbrida Sipán-STAIR (4.3), plataforma web contenerizada SipánGPT (4.4) y validación comparativa mediante ablación de tres vías, prueba held-out y evaluación con usuarios finales (4.5).",
    )

    # 14. 2.3 Operacionalización de variables + Tabla 1
    p_23 = _find_unique_para(doc, "conformado por una variable independiente (X:")
    _replace_in_paragraph_runs(p_23, "Chatbot basado en Transformers", V2_VAR_X)

    p_231 = _find_unique_para(doc, "Variable Independiente (X): Chatbot basado en Transformers.")
    _replace_in_paragraph_runs(
        p_231,
        "Variable Independiente (X): Chatbot basado en Transformers.",
        f"Variable Independiente (X): {V2_VAR_X}.",
    )

    p_232 = _find_unique_para(doc, "Funcionalidad y desempeño técnico del chatbot")
    _replace_in_paragraph_runs(
        p_232,
        "Funcionalidad y desempeño técnico del chatbot",
        "Desempeño técnico y fidelidad algorítmica",
    )

    tbl_op = doc.tables[0]
    _replace_in_cell_runs(tbl_op.rows[1].cells[0], " Chatbot basado en Transformers", f" {V2_VAR_X}")
    if tbl_op.rows[2].cells[0]._tc is not tbl_op.rows[1].cells[0]._tc:
        _replace_in_cell_runs(tbl_op.rows[2].cells[0], " Chatbot basado en Transformers", f" {V2_VAR_X}")
    _replace_in_cell_runs(
        tbl_op.rows[1].cells[1],
        "Funcionalidad y desempeño técnico del chatbot",
        "Desempeño técnico y fidelidad algorítmica",
    )

    # 15. Precisión técnica Rama A: LoRA + cuantización a 4 bits en GGUF Q4_K_M (4 ubicaciones)
    p_33 = _find_unique_para(doc, "para ejecutar el ajuste fino QLoRA de 4 bits sobre el modelo razonador Gemma-4-E2B-it")
    _replace_in_paragraph_runs(
        p_33,
        "para ejecutar el ajuste fino QLoRA de 4 bits sobre el modelo razonador Gemma-4-E2B-it (Dettmers et al., 2023; ",
        "para ejecutar el ajuste fino eficiente de bajo rango (LoRA) sobre el modelo razonador Gemma-4-E2B-it (",
    )
    _replace_in_paragraph_runs(
        p_33,
        "al formato binario GGUF (Q4_K_M)",
        "con cuantización post-entrenamiento a 4 bits en formato GGUF (Q4_K_M)",
    )

    p_364 = _find_unique_para(doc, "para ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada")
    _replace_in_paragraph_runs(
        p_364,
        "para ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada (Dettmers et al., 2023; ",
        "para ajuste fino acelerado con LoRA y exportación cuantizada a 4 bits en GGUF (",
    )

    c_t2 = _find_unique_cell(doc, "Rama A: ajuste fino QLoRA 4 bits de Gemma-4")
    _replace_in_cell_runs(
        c_t2,
        "Rama A: ajuste fino QLoRA 4 bits de Gemma-4 con Unsloth/Apple MLX",
        "Rama A: ajuste fino LoRA (r = 8, alfa = 8) de Gemma-4 con Unsloth/Apple MLX",
    )

    c_t5 = _find_unique_cell(doc, "ajuste fino supervisado LoRA/QLoRA con Unsloth, cuantización binaria GGUF Q4_K_M")
    _replace_in_cell_runs(
        c_t5,
        "ajuste fino supervisado LoRA/QLoRA con Unsloth, cuantización binaria GGUF Q4_K_M",
        "ajuste fino supervisado LoRA con Unsloth, cuantización a 4 bits en formato GGUF Q4_K_M",
    )

    # 16. Trazabilidad OE1–OE5 en la introducción del Capítulo 4
    p_c4_1 = _find_unique_para(doc, "En primer término se exponen los productos empíricos de la preparación e ingesta de datos")
    _replace_in_paragraph_runs(
        p_c4_1,
        "En primer término se exponen los productos empíricos de la preparación e ingesta de datos",
        "En primer término (sección 4.1, en cumplimiento del OE1) se exponen los productos empíricos de la preparación e ingesta de datos",
    )

    p_c4_2 = _find_unique_para(doc, "A continuación se documentan los hallazgos técnicos de las dos ramas experimentales contrastadas:")
    _replace_in_paragraph_runs(
        p_c4_2,
        "la Rama A, centrada en el ajuste fino supervisado mediante adaptadores de bajo rango (LoRA) sobre hardware de borde Apple Silicon M4 con cuantización GGUF Q4_K_M y la Rama B, concretada en la arquitectura híbrida de recuperación jerárquica Sipán-STAIR sobre PostgreSQL, Next.js 16 y despliegue contenerizado Docker en servidor productivo",
        "la Rama A (sección 4.2, OE2), centrada en el ajuste fino supervisado mediante adaptadores de bajo rango (LoRA) sobre hardware de borde Apple Silicon M4 con cuantización GGUF Q4_K_M y la Rama B (secciones 4.3 y 4.4, OE3 y OE4), concretada en la arquitectura híbrida de recuperación jerárquica Sipán-STAIR y la plataforma web contenerizada SipánGPT sobre PostgreSQL, Next.js 16 y Docker en servidor productivo",
    )
    _replace_in_paragraph_runs(
        p_c4_2,
        "Finalmente, los apartados 4.5.1 a 4.5.4 reportan la validación técnica automatizada",
        "Finalmente, en cumplimiento del OE5 (sección 4.5), los apartados 4.5.1 a 4.5.4 reportan la validación técnica automatizada",
    )

    # 17. Guía 6. CONCLUSIONES (mapeo 1-a-1 con OE1–OE5 V2, sin Resolución 749-2024)
    p_conc = _find_unique_para(doc, "los cinco Objetivos Específicos de la Resolución Decanal N.° 749-2024")
    _replace_in_paragraph_runs(
        p_conc,
        p_conc.text,
        "[Redacción correspondiente a 6. CONCLUSIONES. Por completar tras cerrar Cap. 4 y Cap. 5 redactando "
        "exactamente 1 conclusión general y 5 conclusiones específicas en correspondencia 1-a-1 con los cinco "
        "Objetivos Específicos del proyecto V2 (OE1 / 4.1: corpus multimodal de 13 manuales y 400 diálogos "
        "ShareGPT/ChatML sin PII; OE2 / 4.2: entrenamiento local de Gemma-4-E2B-it con LoRA y cuantización a 4 bits "
        "GGUF Q4_K_M en Apple Silicon M4; OE3 / 4.3: arquitectura de recuperación jerárquica híbrida Sipán-STAIR "
        "con poda ToC, KNN + BM25 + RRF y expansión contextual; OE4 / 4.4: plataforma web contenerizada SipánGPT con "
        "streaming SSE, citas normativas verificables y control RBAC; OE5 / 4.5: ablación de tres vías LoRA vs. "
        "Zero-Shot vs. Sipán-STAIR en Dev N = 50 y Held-Out N = 25, contrastación inferencial H1/H2, usabilidad SUS, "
        "alfa de Cronbach y satisfacción), respaldando cada conclusión exclusivamente con cifras definitivas verificadas.]",
    )


def apply_markdown_edits(md_text: str, asesor_label: str) -> str:
    """Aplica las mismas 17 ediciones quirúrgicas sobre el espejo `TESIS.md`."""
    replacements = [
        # 1. Título
        (
            '# "Chatbot basado en Transformers como asistente de soporte en operaciones de TI en una universidad privada en la región Lambayeque"',
            f'# "{V2_TITLE}"',
            1,
        ),
        # 2. Autores y asesor (Gomez sin tilde)
        ("Bach. Jhan Carlos Gómez Padilla", "Bach. Jhan Carlos Gomez Padilla", 2),
        (
            f"**Asesor:**  \nDr. Ing. Juan Elías Villegas Cubas",
            f"**Asesor:**  \n{asesor_label}",
            1,
        ),
        # 3. Aprobación del jurado
        (
            "[Redacción correspondiente a APROBACIÓN DEL JURADO. Por completar antes de la entrega final con las firmas y nombres oficiales exactos según la Resolución Decanal N.° 749-2024: Presidente (Dr. Ing. Alberto Enrique Samillán Ayala), Secretario (MSc. Ing. Omar Wilton Saavedra Salazar), Vocal (MSc. Ing. Oscar Efraín Capuñay Uceda) y Asesor (Dr. Ing. Juan Elías Villegas Cubas).]",
            f"[Redacción correspondiente a APROBACIÓN DEL JURADO. Por completar antes de la entrega final con las firmas y nombres oficiales exactos según la resolución decanal de designación de jurado del proyecto V2 (código PROVISIONAL): Presidente ([Por asignar]), Secretario ([Por asignar]), Vocal ([Por asignar]) y Asesor ({asesor_label}).]",
            1,
        ),
        # 5. Agradecimientos
        ("al asesor Dr. Ing. Juan Elías Villegas Cubas,", f"al asesor {asesor_label},", 1),
        # 6. Resumen y Palabras claves
        (
            "esta investigación tuvo como objetivo desarrollar un chatbot basado en Transformers para optimizar el soporte tecnológico institucional.",
            "esta investigación tuvo como objetivo desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar el soporte tecnológico institucional.",
            1,
        ),
        (
            "***Palabras claves:*** *Chatbot, Arquitectura Transformers,",
            "***Palabras claves:*** *Asistente conversacional, Recuperación jerárquica híbrida, Arquitectura Transformers,",
            1,
        ),
        # 7. Abstract y Keywords
        (
            "this research aimed to develop a Transformer-based chatbot to optimize institutional technical support.",
            "this research aimed to develop and validate a conversational assistant based on hierarchical hybrid retrieval over Transformer models, experimentally contrasted with local LoRA fine-tuning, to optimize institutional technical support.",
            1,
        ),
        (
            "***Keywords:*** *Chatbot, Transformer Architecture,",
            "***Keywords:*** *Conversational Assistant, Hierarchical Hybrid Retrieval, Transformer Architecture,",
            1,
        ),
        # 8. 1.2 Formulación del problema
        (
            "> **¿Cómo puede un Chatbot basado en Transformers mejorar la eficiencia y calidad de la atención en las operaciones de TI de una universidad privada, específicamente en la región Lambayeque, al automatizar la respuesta a las consultas más frecuentes de los usuarios?**",
            "> **¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con un modelo Transformer compacto con ajuste fino local y una línea base sin recuperación (Zero-Shot), optimiza el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de operaciones de TI de una universidad privada de Lambayeque?**",
            1,
        ),
        # 9. 1.3.1 Hipótesis general
        (
            "frente a esquemas de ajuste fino aislado sin recuperación.",
            "frente a la adaptación paramétrica local aislada (LoRA) y a la generación directa sin recuperación documental (Zero-Shot).",
            1,
        ),
        # 10. 1.3.2 Hipótesis específica H2
        (
            "frente a un modelo de lenguaje adaptado mediante ajuste fino por adaptación de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.",
            "tanto frente al control sin recuperación (Zero-Shot) sobre el mismo modelo vía API como frente al modelo Transformer compacto local adaptado mediante ajuste fino de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.",
            1,
        ),
        # 11. 1.4.1 Objetivo General
        (
            "Desarrollar un Chatbot basado en Transformers como asistente en las operaciones de TI en una universidad privada en la región Lambayeque.",
            "Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar la atención de consultas de soporte en operaciones de TI en una universidad privada de Lambayeque.",
            1,
        ),
        # 12. 1.4.2 Objetivos específicos
        (
            "1. Identificar fuentes bibliográficas sobre Chatbots basados en Transformers.\n"
            "2. Generar el Dataset según las preguntas más frecuentes de operaciones de TI.\n"
            "3. Construir un modelo de Transformers adaptado al dominio institucional.\n"
            "4. Desarrollar una interfaz gráfica para la interacción con el modelo.\n"
            "5. Evaluar el modelo con el usuario final y contrastar su desempeño operativo.",
            "\n".join(V2_OES),
            1,
        ),
        # 13. 1.6 Estructura del informe
        (
            "El Capítulo 4 expone los resultados empíricos derivados del desarrollo de la solución, el entrenamiento local del modelo, la implementación de la plataforma web y los hallazgos cuantitativos del benchmark de exactitud y latencia.",
            "El Capítulo 4 expone los resultados empíricos en correspondencia uno a uno con los cinco objetivos específicos (OE1 a OE5): construcción del corpus multimodal y dataset ShareGPT/ChatML (4.1), entrenamiento local LoRA y cuantización GGUF a 4 bits (4.2), arquitectura de recuperación jerárquica híbrida Sipán-STAIR (4.3), plataforma web contenerizada SipánGPT (4.4) y validación comparativa mediante ablación de tres vías, prueba held-out y evaluación con usuarios finales (4.5).",
            1,
        ),
        # 14. 2.3 Operacionalización de variables y Tabla 1 (4 ocurrencias de Chatbot basado en Transformers)
        ("Chatbot basado en Transformers", V2_VAR_X, 4),
        ("Funcionalidad y desempeño técnico del chatbot", "Desempeño técnico y fidelidad algorítmica", 2),
        # 15. Precisión técnica Rama A
        (
            "para ejecutar el ajuste fino QLoRA de 4 bits sobre el modelo razonador Gemma-4-E2B-it (Dettmers et al., 2023; ",
            "para ejecutar el ajuste fino eficiente de bajo rango (LoRA) sobre el modelo razonador Gemma-4-E2B-it (",
            1,
        ),
        (
            "al formato binario `GGUF` (`Q4_K_M`)",
            "con cuantización post-entrenamiento a 4 bits en formato `GGUF` (`Q4_K_M`)",
            1,
        ),
        (
            "para ajuste fino acelerado con LoRA/QLoRA y exportación cuantizada (Dettmers et al., 2023; ",
            "para ajuste fino acelerado con LoRA y exportación cuantizada a 4 bits en GGUF (",
            1,
        ),
        (
            "Rama A: ajuste fino QLoRA 4 bits de Gemma-4 con Unsloth/Apple MLX",
            "Rama A: ajuste fino LoRA (r = 8, alfa = 8) de Gemma-4 con Unsloth/Apple MLX",
            1,
        ),
        (
            "ajuste fino supervisado LoRA/QLoRA con Unsloth, cuantización binaria GGUF Q4_K_M",
            "ajuste fino supervisado LoRA con Unsloth, cuantización a 4 bits en formato GGUF Q4_K_M",
            1,
        ),
        # 16. Trazabilidad OE1–OE5 en la introducción del Capítulo 4
        (
            "En primer término se exponen los productos empíricos de la preparación e ingesta de datos",
            "En primer término (sección 4.1, en cumplimiento del OE1) se exponen los productos empíricos de la preparación e ingesta de datos",
            1,
        ),
        (
            "la Rama A, centrada en el ajuste fino supervisado mediante adaptadores de bajo rango (`LoRA`) sobre hardware de borde Apple Silicon M4 con cuantización `GGUF Q4_K_M` y la Rama B, concretada en la arquitectura híbrida de recuperación jerárquica Sipán-STAIR sobre PostgreSQL, Next.js 16 y despliegue contenerizado Docker en servidor productivo",
            "la Rama A (sección 4.2, OE2), centrada en el ajuste fino supervisado mediante adaptadores de bajo rango (`LoRA`) sobre hardware de borde Apple Silicon M4 con cuantización `GGUF Q4_K_M` y la Rama B (secciones 4.3 y 4.4, OE3 y OE4), concretada en la arquitectura híbrida de recuperación jerárquica Sipán-STAIR y la plataforma web contenerizada SipánGPT sobre PostgreSQL, Next.js 16 y Docker en servidor productivo",
            1,
        ),
        (
            "Finalmente, los apartados `4.5.1` a `4.5.4` reportan la validación técnica automatizada",
            "Finalmente, en cumplimiento del OE5 (sección 4.5), los apartados `4.5.1` a `4.5.4` reportan la validación técnica automatizada",
            1,
        ),
        # 17. Guía 6. CONCLUSIONES
        (
            "[Redacción correspondiente a 6. CONCLUSIONES. Por completar tras cerrar Cap. 4 y Cap. 5 redactando exactamente 1 conclusión general y 5 conclusiones específicas en correspondencia 1-a-1 con los cinco Objetivos Específicos de la Resolución Decanal N.° 749-2024 (OE1: corpus de 13 manuales y 400 diálogos ShareGPT/ChatML sin PII; OE2: contraste empírico LoRA vs. Zero-Shot vs. Sipán-STAIR en Dev N = 50 y Held-Out N = 25; OE3: plataforma web contenerizada e índice híbrido en RAM; OE4: contrastación inferencial H1/H2, recuperación IR y TCO productivo; OE5: usabilidad SUS, alfa de Cronbach y satisfacción reportados en 4.5.5), respaldando cada conclusión exclusivamente con cifras definitivas verificadas.]",
            "[Redacción correspondiente a 6. CONCLUSIONES. Por completar tras cerrar Cap. 4 y Cap. 5 redactando exactamente 1 conclusión general y 5 conclusiones específicas en correspondencia 1-a-1 con los cinco Objetivos Específicos del proyecto V2 (OE1 / 4.1: corpus multimodal de 13 manuales y 400 diálogos ShareGPT/ChatML sin PII; OE2 / 4.2: entrenamiento local de Gemma-4-E2B-it con LoRA y cuantización a 4 bits GGUF Q4_K_M en Apple Silicon M4; OE3 / 4.3: arquitectura de recuperación jerárquica híbrida Sipán-STAIR con poda ToC, KNN + BM25 + RRF y expansión contextual; OE4 / 4.4: plataforma web contenerizada SipánGPT con streaming SSE, citas normativas verificables y control RBAC; OE5 / 4.5: ablación de tres vías LoRA vs. Zero-Shot vs. Sipán-STAIR en Dev N = 50 y Held-Out N = 25, contrastación inferencial H1/H2, usabilidad SUS, alfa de Cronbach y satisfacción), respaldando cada conclusión exclusivamente con cifras definitivas verificadas.]",
            1,
        ),
    ]

    for old, new, cnt in replacements:
        md_text = _replace_md_exact(md_text, old, new, expected_count=cnt)
    return md_text


def validate_outputs(doc, md_text: str) -> None:
    """Ejecuta aserciones estrictas de consistencia, estilo APA 7 e integridad OpenXML."""
    docx_texts = [p.text for p in doc.paragraphs] + [
        c.text for tbl in doc.tables for row in tbl.rows for c in row.cells
    ]
    joined_docx = "\n".join(docx_texts)

    forbidden_both = [
        "Gómez",
        "GÓMEZ",
        "749-2024",
        "Villegas Cubas",
        "Samillán Ayala",
        "Saavedra Salazar",
        "Capuñay Uceda",
        "Chatbot basado en Transformers",
        "Identificar fuentes bibliográficas",
        "cuantización binaria",
        "LoRA/QLoRA",
        "ajuste fino QLoRA 4 bits",
        "ajuste fino QLoRA de 4 bits",
    ]
    for label, haystack in (("DOCX", joined_docx), ("TESIS.md", md_text)):
        for term in forbidden_both:
            assert term not in haystack, f"Término inconsistente {term!r} hallado en {label}"
        assert haystack.count("Dettmers") >= 3, f"Referencia Dettmers por debajo de 3 en {label}"

    # Verificar que los 12 archivos de figura referenciados en TESIS.md existan en figures/
    fig_refs = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", md_text)
    assert len(fig_refs) == 12, f"Se esperaban 12 referencias de figura en TESIS.md; halladas={len(fig_refs)}"
    for rel_path in fig_refs:
        assert (PROJECT_DIR / rel_path).exists(), f"Figura faltante en provisional: {rel_path}"

    # Auditoría de estilo APA 7 y español
    issues_docx = audit_text_content("DOCX_V2", joined_docx, allow_drafts=False, check_dollars=True)
    assert not issues_docx, f"Errores de estilo en DOCX V2: {issues_docx}"
    issues_md = audit_text_content("MD_V2", md_text, allow_drafts=False, check_dollars=False)
    assert not issues_md, f"Errores de estilo en TESIS.md V2: {issues_md}"

    # Verificación de hipervínculos OpenXML nativos intactos
    hl = verify_hyperlinks(doc)
    assert not hl["errors"], f"Errores en hipervínculos OpenXML: {hl['errors']}"
    assert hl["plain_urls"] == 0, f"Se detectaron URLs planas residuales: {hl['plain_urls']}"
    assert hl["external_hyperlinks"] == 105, (
        f"Se esperaban exactamente 105 hipervínculos externos preservados; hallados={hl['external_hyperlinks']}"
    )


def main() -> int:
    assert LEGACY_DOCX.exists(), f"No existe archivo fuente legacy: {LEGACY_DOCX}"
    assert LEGACY_MD.exists(), f"No existe Markdown fuente legacy: {LEGACY_MD}"

    asesor_label = load_advisor_label()
    copied_figs = sync_figures()

    doc = docx.Document(str(LEGACY_DOCX))
    apply_docx_edits(doc, asesor_label)

    md_text = LEGACY_MD.read_text(encoding="utf-8")
    md_text = apply_markdown_edits(md_text, asesor_label)

    validate_outputs(doc, md_text)

    doc.save(str(TARGET_DOCX))
    TARGET_MD.write_text(md_text, encoding="utf-8", newline="\n")

    print(f"[OK] Figuras oficiales copiadas: {copied_figs} en {TARGET_FIGURES}")
    print(f"[OK] Informe Final V2 DOCX: {TARGET_DOCX}")
    print(f"[OK] Informe Final V2 MD:   {TARGET_MD}")
    print("[OK] 17 ediciones quirúrgicas validadas (0 inconsistencias, 105 hyperlinks intactos, 0 '$').")
    return 0


if __name__ == "__main__":
    sys.exit(main())
