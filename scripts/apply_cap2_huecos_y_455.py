"""
Cierra 3 huecos teóricos críticos y 3 micro-refuerzos en el Capítulo 2, actualiza 2.3.2 y Tabla 1
con las citas de TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026), renombra 4.5.5 tanto en el
índice como en el Capítulo 4, e inserta en modo solo-inserción alfabética 10 referencias verificadas
(92 -> 102) manteniendo paridad estricta entre el archivo .docx y TESIS.md.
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
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm, Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- Hueco 1: Escala de Usabilidad del Sistema (SUS, Brooke, 1996) al final de 2.2.1.4 ---
SUS_PARAS = [
    (
        "Para cuantificar de forma estandarizada la usabilidad percibida por el usuario final al interactuar con un "
        "sistema digital de soporte, la ingeniería de usabilidad emplea ampliamente la Escala de Usabilidad del Sistema "
        "(*System Usability Scale*, SUS), instrumento psicométrico desarrollado por Brooke (1996) bajo una estructura "
        "de diez ítems evaluados en una escala tipo Likert de cinco puntos que oscila entre 1 (*totalmente en "
        "desacuerdo*) y 5 (*totalmente de acuerdo*). Con el propósito de controlar el sesgo de aquiescencia y fomentar "
        "una lectura reflexiva de cada reactivo, la escala alterna cinco afirmaciones redactadas en sentido positivo "
        "(ítems impares) con cinco afirmaciones en sentido negativo (ítems pares) (Brooke, 1996; Mol et al., 2020). "
        "La puntuación global estandarizada en un rango de 0 a 100 puntos se obtiene convirtiendo cada respuesta según "
        "su polaridad: a cada ítem impar se le resta una unidad (*x* − 1) y cada ítem par se resta de cinco (5 − *x*); "
        "posteriormente, la suma de las diez contribuciones individuales (rango de 0 a 40) se multiplica por un factor "
        "de 2,5 (Brooke, 1996; Khan et al., 2025; Lorincz et al., 2026). Estudios psicométricos recientes confirman "
        "una elevada consistencia interna de la escala en sistemas web y aplicaciones digitales de servicio, con "
        "coeficientes alfa de Cronbach comprendidos entre 0,86 y 0,91 y valores omega de McDonald entre 0,89 y 0,91 "
        "(Khan et al., 2025; Mol et al., 2020)."
    ),
    (
        "En cuanto a su baremo normativo de interpretación, un puntaje SUS de 68 puntos representa el promedio "
        "referencial correspondiente al percentil 50 de la industria: puntuaciones superiores a 68 evidencian una "
        "usabilidad aceptable y por encima del promedio; valores a partir de 70 puntos se asocian con un desempeño "
        "calificado como bueno (grado C+ o superior en la escala de aceptabilidad); y puntuaciones inferiores a 50 "
        "indican deficiencias severas de usabilidad inaceptables para despliegue productivo (Khan et al., 2025; "
        "Lorincz et al., 2026). Aunque la investigación factorial confirmatoria reconoce que el cuestionario puede "
        "desglosarse en dos factores correlacionados de usabilidad (ocho ítems) y facilidad de aprendizaje (ítems 4 y "
        "10), la evidencia psicométrica respalda el uso de la puntuación compuesta global unidimensional como indicador "
        "robusto de usabilidad general del sistema (Khan et al., 2025; Mol et al., 2020). No obstante, dado que la "
        "escala SUS fue concebida para interfaces genéricas y no captura por sí sola dimensiones específicas del diálogo "
        "inteligente como la calidad informativa o la pertinencia semántica (Ma et al., 2026), en la evaluación de "
        "asistentes conversacionales universitarios resulta pertinente complementarla con mediciones directas de "
        "satisfacción del usuario final (Gelibolu, 2026; Yu et al., 2024) y auditorías objetivas de exactitud fáctica."
    ),
]

# --- Micro-Refuerzo 2 (cross-entropy loss / gradient norm) + Hueco 3 (Datos Sintéticos + ShareGPT) en 2.2.2.5 ---
APPEND_2225 = (
    " Durante el proceso iterativo de ajuste fino supervisado (SFT), la convergencia numérica del modelo se audita "
    "mediante la reducción progresiva de la función de pérdida de entropía cruzada (*cross-entropy loss*) sobre los "
    "tokens objetivo y la estabilidad de la norma del gradiente (*gradient norm*), verificando el equilibrio entre "
    "aprendizaje y generalización para prevenir divergencias de optimización o sobreajuste (*overfitting*) "
    "(Goodfellow et al., 2016)."
)

SYNTHETIC_SHAREGPT_PARAS = [
    (
        "En dominios institucionales especializados donde los historiales reales de tickets de soporte son escasos, "
        "presentan información heterogénea o contienen datos personales y credenciales sujetas a restricciones de "
        "privacidad, la Generación de Datos Sintéticos (*Synthetic Data Generation*) guiada por documentos oficiales "
        "constituye una metodología científicamente respaldada para construir conjuntos de entrenamiento instruccional "
        "sin exponer registros sensibles (Barati et al., 2025; Xu et al., 2026; Ziegler et al., 2025). Marcos "
        "metodológicos recientes como *CRAFT* (Ziegler et al., 2025), *SearchInstruct* (Barati et al., 2025) y "
        "*DS²-Instruct* (Xu et al., 2026) demuestran que la síntesis de pares de instrucción y respuesta fundamentados "
        "explícitamente en fragmentos de corpus verificados permite destilar el conocimiento procedimental de modelos "
        "docentes hacia modelos compactos, elevando significativamente la adaptación al dominio frente a conjuntos "
        "genéricos. Asimismo, la calidad del conjunto sintético puede refinarse mediante ciclos de filtrado y "
        "optimización guiada por rúbricas para maximizar la diversidad semántica y la fidelidad normativa (Fan et al., "
        "2026). Este enfoque converge directamente con el principio de conjuntos de datos curados de tamaño compacto "
        "(*smaller curated datasets*) propuesto en el marco sostenible CRISP-ML(QS) por Garg y Mittal (2026), según el "
        "cual privilegiar la densidad informativa y la calidad verificada de los ejemplos reduce tanto el costo "
        "energético del entrenamiento como el riesgo de memorización de ruido."
    ),
    (
        "Desde el punto de vista de la ingeniería de datos, los diálogos sintéticos derivados de los manuales y "
        "reglamentos institucionales se serializan habitualmente bajo el esquema conversacional estructurado "
        "*ShareGPT* en formato JSONL (*JSON Lines*). Cada registro de este estándar almacena una secuencia ordenada de "
        "turnos etiquetados explícitamente según el emisor del mensaje mediante los roles *system* (directivas de "
        "comportamiento, tono asistencial y restricciones normativas), *human* (consulta o seguimiento formulado por el "
        "usuario) y *gpt* (respuesta esperada fundamentada en la fuente oficial). Esta representación soporta de forma "
        "nativa tanto interacciones monoturno como conversaciones multiturno con preservación del historial contextual "
        "previo, facilitando la aplicación directa de plantillas de diálogo (*chat templates*) y el enmascaramiento de "
        "la pérdida exclusivamente sobre los tokens de respuesta del asistente en plataformas de ajuste fino eficiente "
        "como Unsloth (Unsloth AI, 2024)."
    ),
]

# --- Micro-Refuerzo 1: Embeddings densos, similitud de coseno y reranking en 2.2.2.6 ---
RAG_RERANK_PARA = (
    "Operativamente, la recuperación densa en un sistema RAG transforma tanto los fragmentos documentales indexados "
    "como la consulta del usuario en incrustaciones vectoriales densas (*dense embeddings*), es decir, vectores "
    "numéricos continuos en un espacio semántico de alta dimensionalidad que capturan relaciones de significado más "
    "allá de la coincidencia léxica exacta (Gao et al., 2023; Zhao et al., 2024). La relevancia inicial entre la "
    "consulta y los pasajes candidatos se estima calculando la similitud de coseno entre sus vectores respectivos; no "
    "obstante, debido a que la búsqueda bi-codificadora de primera etapa puede recuperar fragmentos temáticamente "
    "afines pero normativamente imprecisos, las arquitecturas modulares incorporan una segunda etapa de reordenamiento "
    "semántico (*reranking*) que reevalúa y filtra los candidatos más pertinentes antes de inyectar el contexto final "
    "al modelo generador (Gao et al., 2023; Zhao et al., 2024)."
)

# --- Hueco 2: Decisiones Tipadas (TypeSafe AI Jev / System One) al cierre de 2.2.2.8 ---
JEV_PARA = (
    "Como mecanismo de control auxiliar complementario al arbitraje generativo libre, la literatura reciente introduce "
    "paradigmas de evaluación estructurada basados en decisiones tipadas (*typed decisions*), materializados en motores "
    "de decisión directa como *System One* (Jev) desarrollado por TypeSafe AI (2026) y estudiado empíricamente bajo "
    "el enfoque *JEV-as-a-Judge* por Li et al. (2026). A diferencia de un árbitro generativo convencional que produce "
    "explicaciones extensas en texto libre, un evaluador de solo decisión restringe la salida a un contrato tipado "
    "estricto (primitivas *Choice* para clasificación discreta, *Noul* para juicios binarios y *Score* para escalas "
    "ordinales) devolviendo una distribución calibrada de probabilidades sobre las etiquetas permitidas junto con un "
    "índice escalar de confianza (*q* = max *p*) (Li et al., 2026; TypeSafe AI, 2026). En una evaluación sistemática "
    "sobre 5172 juicios de referencia frente a dieciséis árbitros generativos y modelos de recompensa con adjudicación "
    "humana a ciegas, Li et al. (2026) comprobaron que Jev alcanzó un 100% de validez de contrato, una latencia "
    "mediana de 0,15 s y un costo equivalente al 0,36% de un juez razonador de frontera, situándose en detección de "
    "alucinaciones (*HaluEval*) a 1,1 puntos porcentuales bajo etiquetas originales (87,3% frente a 88,4%) y a 2,5 "
    "puntos bajo adjudicación humana (95,8% frente a 98,3%), mientras que el enrutamiento en cascada por umbral de "
    "confianza superó al juez razonador en 0,9 puntos porcentuales sobre 1610 pares reservados con el 41% del costo. "
    "Asimismo, los autores delimitan su envolvente operativa al advertir que el desempeño de un evaluador de solo "
    "decisión disminuye en tareas que exigen derivación simbólica multipaso (como matemática, programación o lógica "
    "formal) o prosa abierta sin referencia, lo cual justifica metodológicamente emplear TypeSafe AI Jev en la "
    "presente investigación exclusivamente como validación experimental auxiliar sobre veredictos tipados en "
    "complemento al arbitraje principal *Reference-Guided LLM-as-a-Judge*."
)

# --- Micro-Refuerzo 3: Vercel AI SDK independiente del proveedor de infraestructura en 2.2.4.4 ---
APPEND_2244 = (
    " Complementariamente, la capa de servidor incorpora *Vercel AI SDK* exclusivamente como biblioteca de código "
    "abierto en TypeScript para abstraer la interoperabilidad con múltiples proveedores de modelos y la transmisión "
    "progresiva de tokens mediante SSE, operando de manera completamente independiente del proveedor de alojamiento "
    "e infraestructura desplegado sobre el servidor privado virtual contenerizado (Hickson, 2015; Vercel, 2024)."
)

# --- 4.5.5: Renombre estructural (Índice General + Capítulo 4) ---
OLD_455_TITLE = "4.5.5. Análisis comparativo de los resultados frente a los antecedentes"
NEW_455_TITLE = "4.5.5. Contrastación de las hipótesis de investigación"
OLD_455_PLACEHOLDER = f"[Redacción correspondiente a {OLD_455_TITLE}]"
NEW_455_PLACEHOLDER = f"[Redacción correspondiente a {NEW_455_TITLE}]"

# --- Vinculación de citas de Jev en 2.3.2 y Tabla 1 ---
OLD_232_JEV = " (TypeSafe AI Jev)"
NEW_232_JEV = " mediante decisiones tipadas con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026)"

OLD_TABLA1_JEV = "Validación auxiliar System One (TypeSafe AI Jev)"
NEW_TABLA1_JEV = "Validación auxiliar System One con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026)"

OLD_FUENTE_MID = "Gelibolu (2026), Serrano et al. (2021), Yu et al. (2024)"
NEW_FUENTE_MID = "Gelibolu (2026), Li et al. (2026), Serrano et al. (2021), TypeSafe AI (2026), Yu et al. (2024)"

# --- 10 Referencias nuevas verificadas (Open Access / Documentación Oficial, APA 7, Solo Inserción: 92 -> 102) ---
NEW_REFS = [
    (
        "Barati, I., Amiri, M., & Faili, H. (2025). SearchInstruct: Enhancing domain adaptation via "
        "retrieval-based instruction dataset creation. *arXiv preprint arXiv:2509.10708*. "
        "https://doi.org/10.48550/arXiv.2509.10708"
    ),
    (
        "Fan, Z., Chen, R., Hu, T., Peng, R., Huang, Z., Xu, H., Chen, Y., Wu, J., Zhao, J., & Liu, Z. (2026). "
        "OptimSyn: Influence-guided rubrics optimization for synthetic data generation. *International Conference on "
        "Learning Representations (ICLR 2026)*. https://doi.org/10.48550/arXiv.2604.00536"
    ),
    (
        "Khan, Q., Hickie, I. B., Loblay, V., Ekambareshwar, M., Zahed, I. U. M., Naderbagi, A., Song, Y. J. C., & "
        "LaMonica, H. M. (2025). Psychometric evaluation of the System Usability Scale in the context of a "
        "childrearing app co-designed for low- and middle-income countries. *Digital Health*, 11, 1–12. "
        "https://doi.org/10.1177/20552076251335413"
    ),
    (
        "Li, Y., Miao, Y., Krishnan, R., & Padman, R. (2026). JEV-as-a-Judge: Accept when confident, escalate when "
        "unsure. *arXiv preprint arXiv:2609.26550*. https://doi.org/10.48550/arXiv.2609.26550"
    ),
    (
        "Lorincz, J., Barišić, K., & Vlahović, V. (2026). Usability testing and the System Usability Scale "
        "effectiveness assessment on different sensing devices of prototype and live web system counterpart. "
        "*Sensors*, 26(2), Artículo 679. https://doi.org/10.3390/s26020679"
    ),
    (
        "Ma, H., Pei, R., Li, S., Wang, A., Tang, X., & Piao, M. (2026). Chatbot Usability Scale in Chinese users: "
        "Cross-cultural adaptation and validation study. *JMIR Human Factors*, 13, Artículo e84971. "
        "https://doi.org/10.2196/84971"
    ),
    (
        "Mol, M., van Schaik, A., Dozeman, E., Ruwaard, J., Vis, C., Ebert, D. D., Etzelmueller, A., Mathiasen, K., "
        "Moles, B., Mora, T., Pedersen, C. D., Skjøth, M. M., Peleteiro Pensado, L., Piera-Jimenez, J., Gokcay, D., "
        "Ünlü Ince, B., Russi, A., Sacco, Y., Zanalda, E., ... Smit, J. H. (2020). Dimensionality of the System "
        "Usability Scale among professionals using internet-based interventions for depression: A confirmatory factor "
        "analysis. *BMC Psychiatry*, 20, Artículo 218. https://doi.org/10.1186/s12888-020-02627-8"
    ),
    (
        "TypeSafe AI. (2026). *TypeSafe API reference and Jev System One decision engine documentation*. "
        "https://docs.typesafe.ai"
    ),
    (
        "Xu, R., Samia, N. I., & Liu, H. (2026). DS²-Instruct: Domain-specific data synthesis for large language "
        "models instruction tuning. *Findings of the Association for Computational Linguistics: EACL 2026*, 3368–3384. "
        "https://doi.org/10.18653/v1/2026.findings-eacl.176"
    ),
    (
        "Ziegler, I., Köksal, A., Elliott, D., & Schütze, H. (2025). CRAFT your dataset: Task-specific synthetic "
        "dataset generation through corpus retrieval and augmentation. *Transactions of the Association for "
        "Computational Linguistics*, 13, 1693–1721. https://doi.org/10.1162/tacl.a.56"
    ),
]


def sort_key(text: str) -> str:
    """Normaliza una referencia bibliográfica para ordenamiento alfabético APA 7."""
    plain = text.replace("*", "")
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0) -> None:
    """Agrega runs de Word respetando negritas (**...**) y cursivas (*...*) en Times New Roman."""
    for tok in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", md_text):
        if not tok:
            continue
        bold = italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**"):
            content, bold = tok[2:-2], True
        elif tok.startswith("*") and tok.endswith("*"):
            content, italic = tok[1:-1], True
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if bold:
            r.bold = True
        if italic:
            r.italic = True


def insert_body_para_before(doc, anchor_p, md_text: str):
    """Inserta un párrafo de cuerpo académico justificado con interlineado 1.5 antes de `anchor_p`."""
    np_ = anchor_p.insert_paragraph_before("")
    np_.style = doc.styles["Normal"]
    np_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    np_.paragraph_format.line_spacing = 1.5
    np_.paragraph_format.space_after = Pt(6)
    add_formatted_runs(np_, md_text)
    return np_


def bookmarks(p) -> list[str]:
    """Lista los nombres de marcadores Word contenidos en un párrafo."""
    return [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def ref_paras(doc) -> list:
    """Retorna todos los párrafos no vacíos pertenecientes a la sección 8. REFERENCIAS."""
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


def replace_single_run(runs, old: str, new: str, label: str) -> None:
    """Reemplaza `old` por `new` dentro de un único run preservando su formato XML original."""
    matches = [r for r in runs if old in r.text]
    assert len(matches) == 1, f"Se esperaba 1 run con {old!r} en {label}; hallados {len(matches)}"
    matches[0].text = matches[0].text.replace(old, new, 1)


def find_unique_para(doc, style_prefix: str | None, needle: str):
    """Localiza exactamente un párrafo cuyo texto contiene `needle`."""
    matches = [
        p
        for p in doc.paragraphs
        if needle in p.text and (style_prefix is None or p.style.name.startswith(style_prefix))
    ]
    assert len(matches) == 1, f"Se esperaba 1 párrafo con {needle!r}; hallados {len(matches)}"
    return matches[0]


def preflight_texts() -> None:
    """Audita previamente todos los bloques nuevos para garantizar cero anomalías estilísticas."""
    blocks = (
        SUS_PARAS
        + [APPEND_2225]
        + SYNTHETIC_SHAREGPT_PARAS
        + [RAG_RERANK_PARA, JEV_PARA, APPEND_2244, NEW_455_TITLE]
        + NEW_REFS
    )
    for idx, blk in enumerate(blocks):
        plain = blk.replace("*", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford}"
        assert "—" not in plain, f"Em-dash en bloque {idx}"
        assert "`" not in plain, f"Backtick en bloque {idx}"
        assert not re.findall(r"\[\d+(?:,\s*\d+)*\]", plain), f"Cita numérica en bloque {idx}"


def apply_docx(path: Path) -> list[str]:
    """Aplica todas las actualizaciones sobre el documento Word manteniendo estilos y marcadores."""
    doc = docx.Document(str(path))
    orig_refs = [p.text.strip() for p in ref_paras(doc)]
    assert len(orig_refs) == 92, f"Se esperaban 92 referencias iniciales; halladas {len(orig_refs)}"
    assert not any("factor de 2,5" in p.text for p in doc.paragraphs), "SUS ya inyectado"
    assert not any("JEV-as-a-Judge" in p.text for p in doc.paragraphs), "Jev ya inyectado"

    # 1. Hueco 1 (SUS) al cierre de 2.2.1.4 (antes de 2.2.2)
    p_222 = find_unique_para(
        doc, "Heading 3", "2.2.2. Bases teóricas de Inteligencia Artificial y Procesamiento de Lenguaje Natural"
    )
    for txt in SUS_PARAS:
        insert_body_para_before(doc, p_222, txt)

    # 2. Micro-Refuerzo 2 (cross-entropy loss / gradient norm) + Hueco 3 (Datos Sintéticos + ShareGPT) en 2.2.2.5
    p_2225_body = find_unique_para(doc, "Normal", "directamente en hardware local sin depender de clústeres de servidores externos.")
    add_formatted_runs(p_2225_body, APPEND_2225)
    p_2226 = find_unique_para(doc, "Heading 4", "2.2.2.6. Generación Aumentada por Recuperación (RAG)")
    for txt in SYNTHETIC_SHAREGPT_PARAS:
        insert_body_para_before(doc, p_2226, txt)

    # 3. Micro-Refuerzo 1 (dense embeddings, similitud de coseno y reranking) en 2.2.2.6
    p_2227 = find_unique_para(doc, "Heading 4", "2.2.2.7. Arquitectura STAIR")
    insert_body_para_before(doc, p_2227, RAG_RERANK_PARA)

    # 4. Hueco 2 (Decisiones tipadas / Jev) al cierre de 2.2.2.8 (antes de 2.2.3)
    p_223 = find_unique_para(doc, "Heading 3", "2.2.3. Bases teóricas de Hardware y Entorno de Inferencia")
    insert_body_para_before(doc, p_223, JEV_PARA)

    # 5. Micro-Refuerzo 3 (Vercel AI SDK desacoplado de hosting) en 2.2.4.4
    p_2244_p2 = find_unique_para(doc, "Normal", "puntos de enlace /api/chat con soporte directo para transmisión de eventos SSE.")
    add_formatted_runs(p_2244_p2, APPEND_2244)

    # 6. Citas de TypeSafe AI Jev en 2.3.2 y Tabla 1 (y Fuente)
    p_232_x = find_unique_para(doc, "Normal", "validación experimental auxiliar System One (TypeSafe AI Jev)")
    replace_single_run(p_232_x.runs, OLD_232_JEV, NEW_232_JEV, "2.3.2 P188")

    cell_instr = doc.tables[0].rows[1].cells[4]
    replace_single_run(cell_instr.paragraphs[0].runs, OLD_TABLA1_JEV, NEW_TABLA1_JEV, "Tabla 1 R1C4")

    p_fuente = find_unique_para(doc, "Normal", "Elaboración propia, adaptado de Adamopoulou y Moussiades")
    replace_single_run(p_fuente.runs, OLD_FUENTE_MID, NEW_FUENTE_MID, "Fuente Tabla 1")

    # 7. Renombre estructural 4.5.5 (SDT0 TOC + Heading 3 + Placeholder)
    sdt = doc.element.body.findall(f".//{{{W_NS}}}sdt")[0]
    toc_hits = [t for t in sdt.iter(qn("w:t")) if t.text == OLD_455_TITLE]
    assert len(toc_hits) == 1, f"Se esperaba 1 entrada TOC de 4.5.5; halladas {len(toc_hits)}"
    toc_hits[0].text = NEW_455_TITLE

    p_455_h = find_unique_para(doc, "Heading 3", OLD_455_TITLE)
    assert "_Toc246101960" in bookmarks(p_455_h), "Falta marcador _Toc246101960 en 4.5.5"
    replace_single_run(p_455_h.runs, OLD_455_TITLE, NEW_455_TITLE, "Heading 3 4.5.5")

    p_455_ph = find_unique_para(doc, "Normal", OLD_455_PLACEHOLDER)
    replace_single_run(p_455_ph.runs, OLD_455_PLACEHOLDER, NEW_455_PLACEHOLDER, "Placeholder 4.5.5")

    # 8. Referencias: inserción alfabética estricta (92 -> 102) sin alterar las existentes
    # Nota: items[-1][1].addnext(np_._p) inserta Ziegler justo después de Zhou y antes del salto de página de 9. ANEXOS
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

    try:
        dual_save(doc, DOCUMENT_DEFAULT_NAME)
    except PermissionError as exc:
        print(f"[BLOQUEO] Cierra Microsoft Word: {exc}")
        sys.exit(2)
    return orig_refs


def replace_once(text: str, old: str, new: str, label: str) -> str:
    """Reemplaza exactamente una ocurrencia en texto plano o falla explícitamente."""
    cnt = text.count(old)
    assert cnt == 1, f"Se esperaba 1 ocurrencia de {label}; halladas {cnt}"
    return text.replace(old, new, 1)


def apply_md(path: Path, docx_refs: list[str]) -> list[str]:
    """Replica exactamente todas las modificaciones en TESIS.md y verifica paridad de referencias."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    c_norm = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. Hueco 1 (SUS)
    anchor_222 = "\n### 2.2.2. Bases teóricas de Inteligencia Artificial y Procesamiento de Lenguaje Natural\n"
    c_norm = replace_once(c_norm, anchor_222, "\n" + "\n\n".join(SUS_PARAS) + "\n" + anchor_222, "MD 2.2.2")

    # 2. Micro-Refuerzo 2 + Hueco 3 (Datos Sintéticos + ShareGPT)
    anchor_2225_end = "directamente en hardware local sin depender de clústeres de servidores externos."
    c_norm = replace_once(c_norm, anchor_2225_end, anchor_2225_end + APPEND_2225, "MD 2.2.2.5 append")
    anchor_2226 = "\n#### 2.2.2.6. Generación Aumentada por Recuperación (RAG)\n"
    c_norm = replace_once(
        c_norm, anchor_2226, "\n" + "\n\n".join(SYNTHETIC_SHAREGPT_PARAS) + "\n" + anchor_2226, "MD 2.2.2.6"
    )

    # 3. Micro-Refuerzo 1 (RAG dense embeddings + reranking)
    anchor_2227 = "\n#### 2.2.2.7. Arquitectura STAIR (Structure-Aware Information Retriever)\n"
    c_norm = replace_once(c_norm, anchor_2227, "\n" + RAG_RERANK_PARA + "\n" + anchor_2227, "MD 2.2.2.7")

    # 4. Hueco 2 (Jev / System One)
    anchor_223 = "\n### 2.2.3. Bases teóricas de Hardware y Entorno de Inferencia\n"
    c_norm = replace_once(c_norm, anchor_223, "\n" + JEV_PARA + "\n" + anchor_223, "MD 2.2.3")

    # 5. Micro-Refuerzo 3 (Vercel AI SDK)
    anchor_2244_end = "con soporte directo para transmisión de eventos SSE."
    c_norm = replace_once(c_norm, anchor_2244_end, anchor_2244_end + APPEND_2244, "MD 2.2.4.4 append")

    # 6. Citas de Jev en 2.3.2 y Tabla 1 (y Fuente)
    c_norm = replace_once(
        c_norm,
        "*System One*" + OLD_232_JEV,
        "*System One*" + NEW_232_JEV,
        "MD 2.3.2 Jev",
    )
    c_norm = replace_once(c_norm, OLD_TABLA1_JEV, NEW_TABLA1_JEV, "MD Tabla 1 Jev")
    c_norm = replace_once(c_norm, OLD_FUENTE_MID, NEW_FUENTE_MID, "MD Fuente Tabla 1")

    # 7. Renombre estructural 4.5.5 (exactamente 3 apariciones: TOC, Heading y Placeholder)
    assert c_norm.count(OLD_455_TITLE) == 3, f"Se esperaban 3 apariciones MD de 4.5.5; {c_norm.count(OLD_455_TITLE)}"
    c_norm = c_norm.replace(OLD_455_TITLE, NEW_455_TITLE)

    # 8. Referencias (92 -> 102) solo-inserción alfabética
    pat = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m = re.search(pat, c_norm, flags=re.DOTALL)
    assert m is not None, "Bloque 8. REFERENCIAS no hallado en TESIS.md"
    orig_md_refs = [x.strip() for x in m.group(2).strip().split("\n\n") if x.strip()]
    assert len(orig_md_refs) == 92, f"Se esperaban 92 refs MD; halladas {len(orig_md_refs)}"

    merged = list(orig_md_refs)
    for ref in sorted(NEW_REFS, key=sort_key):
        sk = sort_key(ref)
        idx = next((i for i, cur in enumerate(merged) if sk < sort_key(cur)), len(merged))
        merged.insert(idx, ref)

    assert len(merged) == 102
    assert set(orig_md_refs).issubset(set(merged))
    assert [x.replace("*", "") for x in merged] == docx_refs, "Desajuste exacto MD vs DOCX en Referencias"

    c_norm = c_norm[: m.start(2)] + "\n\n".join(merged) + "\n" + c_norm[m.end(2) :]
    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(c_norm)
    return orig_md_refs


def verify(docx_path: Path, md_path: Path, orig_docx_refs: list[str], orig_md_refs: list[str]) -> None:
    """Valida integridad estructural, marcadores TOC, referencias y paridad MD/DOCX."""
    d = docx.Document(str(docx_path))

    # 1. Cero remanentes del antiguo título 4.5.5
    assert not any(OLD_455_TITLE in p.text for p in d.paragraphs)
    assert not any(OLD_455_TITLE in c.text for t in d.tables for r in t.rows for c in r.cells)
    sdt = d.element.body.findall(f".//{{{W_NS}}}sdt")[0]
    assert not any(OLD_455_TITLE in (t.text or "") for t in sdt.iter(qn("w:t")))
    assert sum(1 for t in sdt.iter(qn("w:t")) if t.text == NEW_455_TITLE) == 1

    # 2. Marcador _Toc246101960 preservado en 4.5.5 y enlace en TOC
    p_455 = find_unique_para(d, "Heading 3", NEW_455_TITLE)
    assert "_Toc246101960" in bookmarks(p_455)
    assert any("_Toc246101960" in (it.text or "") for it in sdt.iter(qn("w:instrText")))
    find_unique_para(d, "Normal", NEW_455_PLACEHOLDER)

    # 3. Validación de 92 -> 102 referencias en modo solo-inserción + ubicación antes del salto de página de Anexos
    final_refs = [p.text.strip() for p in ref_paras(d)]
    assert len(final_refs) == 102, len(final_refs)
    assert set(orig_docx_refs).issubset(set(final_refs)), "Se alteró una referencia previa en DOCX"
    assert final_refs == sorted(final_refs, key=sort_key), "Referencias desordenadas en DOCX"
    assert final_refs[-2].startswith("Zhou, Z.") and final_refs[-1].startswith("Ziegler, I.")

    new_prefixes = tuple(r.split(",")[0].split("(")[0].strip() for r in NEW_REFS)
    for p in ref_paras(d):
        if p.text.startswith(new_prefixes):
            assert p.paragraph_format.left_indent == Cm(1.27), p.text[:50]
            assert p.paragraph_format.first_line_indent == Cm(-1.27), p.text[:50]
            assert any(r.italic for r in p.runs), f"Falta cursiva en referencia: {p.text[:60]}"
            assert "*" not in p.text and "`" not in p.text

    # Comprobar que inmediatamente después de Ziegler está el salto de página antes de 9. ANEXOS
    idx_ziegler = next(i for i, p in enumerate(d.paragraphs) if p.text.startswith("Ziegler, I."))
    assert "w:br" in d.paragraphs[idx_ziegler + 1]._p.xml and d.paragraphs[idx_ziegler + 1].text.strip() == ""
    assert d.paragraphs[idx_ziegler + 2].text.strip() == "9. ANEXOS"

    # 4. Cero asteriscos o backticks literales en los párrafos recién creados o ampliados
    new_needles = (
        "factor de 2,5",
        "baremo normativo de interpretación",
        "Synthetic Data Generation",
        "esquema conversacional estructurado ShareGPT",
        "dense embeddings",
        "typed decisions",
        "gradient norm",
        "independiente del proveedor de alojamiento e infraestructura",
    )
    for needle in new_needles:
        p = find_unique_para(d, "Normal", needle)
        assert "*" not in p.text and "`" not in p.text, f"Marcado crudo en {needle}"

    # 5. Validar citas de Jev en 2.3.2 y Tabla 1 (con tamaño 10 pt preservado en tabla/fuente)
    p_232 = find_unique_para(d, "Normal", NEW_232_JEV.strip())
    assert any(r.italic and r.text == "System One" for r in p_232.runs)
    r_tab = [r for r in doc_cell_runs(d) if NEW_TABLA1_JEV in r.text]
    assert len(r_tab) == 1 and r_tab[0].font.size == 127000

    # 6. Verificación MD final
    md = md_path.read_text(encoding="utf-8")
    assert md.count(OLD_455_TITLE) == 0
    assert md.count(NEW_455_TITLE) == 3
    assert "(Li et al., 2026; TypeSafe AI, 2026)" in md
    assert len(orig_md_refs) == 92

    print(
        "[OK] Cap. 2 completado (3 huecos + 3 micro-refuerzos), 2.3.2/Tabla 1 vinculados, "
        "4.5.5 renombrado en TOC y cuerpo (_Toc246101960 intacto), 102 referencias (92 previas intactas)."
    )


def doc_cell_runs(d):
    """Retorna los runs de la celda de Instrumentos de la Fila 1 de la Tabla 1."""
    return d.tables[0].rows[1].cells[4].paragraphs[0].runs


def main() -> None:
    """Orquesta auditoría previa, respaldo, actualización dual DOCX/MD y verificación final."""
    preflight_texts()
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    try:
        create_backup(ws_docx)
    except PermissionError as exc:
        print(f"[BLOQUEO] Cierra Microsoft Word: {exc}")
        sys.exit(2)
    orig_docx = apply_docx(ws_docx)
    docx_refs = [p.text.strip() for p in ref_paras(docx.Document(str(ws_docx)))]
    orig_md = apply_md(ws_md, docx_refs)
    verify(ws_docx, ws_md, orig_docx, orig_md)


if __name__ == "__main__":
    main()
