"""Actualización del Capítulo 2 (Diseño Teórico) y Referencias hacia la migración tanda_10.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. 2.2.2.6 (RAG): Agrega un tercer párrafo fundamentando recuperación híbrida denso-léxica
   (KNN + BM25; Robertson & Zaragoza, 2009), Fusión Recíproca de Rangos (RRF; Cormack et al., 2009),
   expansión de vecinos (chunkIndex ± 1) y diversidad documental (Brown et al., 2025; Gao et al., 2023).
2. 2.2.2.8 (LLM-as-a-Judge): Elimina el segundo párrafo dedicado a TypeSafe AI Jev y lo reemplaza
   por el fundamento estricto de Gu et al. (2026) sobre arbitraje ciego entre proveedores distintos
   (cross-provider blind evaluation), mitigación de self-enhancement bias y compassion-fade bias (p. 14)
   y meta-evaluación mediante porcentaje de acuerdo y coeficiente kappa de Cohen (κ) (p. 13).
3. 2.2.3: Suaviza afirmaciones absolutas a "alta fidelidad fáctica y trazabilidad normativa verificable"
   y "rigor normativo verificable".
4. 2.2.4.3: Retira la cláusula final sobre Vercel AI Gateway (Vercel, 2026).
5. 2.2.4.5 (PostgreSQL y pgvector): Agrega precisión sobre hidratación en índice exacto RAM
   (Float32Array KNN) en servidores VPS persistentes manteniendo pgvector habilitado para HNSW.
6. 2.3.2, Tabla 1 y nota *Fuente:* de Tabla 1: Retira toda mención a TypeSafe AI Jev, System One,
   Li et al. (2026) y TypeSafe AI (2026), sustituyéndola por arbitraje ciego cross-provider
   (Gu et al., 2026; Zheng et al., 2023) y motor híbrido Float32Array KNN + BM25 + RRF.
7. 8. REFERENCIAS: Inserta alfabéticamente 2 nuevas fuentes APA 7 (113 -> 115) sin alterar
   ninguna de las 113 referencias previas (manteniendo Li et al., TypeSafe AI y Vercel mientras
   Capítulos 3 y 4 aún los citen).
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

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- Contenidos y reemplazos ---

# 1. 2.2.2.6: nuevo 3.º párrafo
ANCHOR_2226_END = (
    "que reevalúa y filtra los candidatos más pertinentes antes de inyectar el contexto final "
    "al modelo generador (Gao et al., 2023; Zhao et al., 2024)."
)

NEW_2226_P3_MD = (
    "Asimismo, en acervos normativos y administrativos donde coexisten formulaciones conceptuales abiertas "
    "con identificadores literales (tasas, códigos de trámite y números de artículo), la búsqueda puramente "
    "vectorial puede subestimar coincidencias exactas de términos clave. Para superar esta limitación, la "
    "literatura propone esquemas de recuperación híbrida denso-léxica (`KNN + BM25`) que combinan la "
    "similitud vectorial mediante vecinos más cercanos con la función probabilística de relevancia *BM25* "
    "propuesta por Robertson y Zaragoza (2009), integrando ambas listas ordenadas mediante Fusión Recíproca "
    "de Rangos (*Reciprocal Rank Fusion*, RRF; Cormack et al., 2009), técnica robusta basada en posiciones "
    "ordinales que prescinde de recalibrar escalas heterogéneas de puntaje. Complementariamente, para evitar "
    "la fragmentación de artículos extensos tras la recuperación inicial, el contexto se consolida mediante "
    "expansión contextual de fragmentos vecinos (`chunkIndex ± 1`) y criterios de diversidad documental por "
    "fuente, asegurando coherencia discursiva y cobertura multi-documento antes de la generación "
    "(Brown et al., 2025; Gao et al., 2023)."
)

NEW_2226_P3_DOCX = NEW_2226_P3_MD.replace("`KNN + BM25`", "KNN + BM25").replace(
    "`chunkIndex ± 1`", "chunkIndex ± 1"
)

# 2. 2.2.2.8: reemplazo total del 2.º párrafo (TypeSafe AI Jev -> Gu et al., 2026)
OLD_2228_MD = (
    "Como mecanismo de control auxiliar complementario al arbitraje generativo libre, la literatura reciente "
    "introduce paradigmas de evaluación estructurada basados en decisiones tipadas (*typed decisions*), "
    "materializados en motores de decisión directa como *System One* (Jev) desarrollado por TypeSafe AI (2026) "
    "y estudiado empíricamente bajo el enfoque *JEV-as-a-Judge* por Li et al. (2026). A diferencia de un árbitro "
    "generativo convencional que produce explicaciones extensas en texto libre, un evaluador de solo decisión "
    "restringe la salida a un contrato tipado estricto (primitivas *Choice* para clasificación discreta, "
    "*Noul* para juicios binarios y *Score* para escalas ordinales) devolviendo una distribución calibrada de "
    "probabilidades sobre las etiquetas permitidas junto con un índice escalar de confianza (*q* = max *p*) "
    "(Li et al., 2026; TypeSafe AI, 2026). En una evaluación sistemática sobre 5172 juicios de referencia frente "
    "a dieciséis árbitros generativos y modelos de recompensa con adjudicación humana a ciegas, Li et al. (2026) "
    "comprobaron que Jev alcanzó un 100% de validez de contrato, una latencia mediana de 0,15 s y un costo "
    "equivalente al 0,36% de un juez razonador de frontera, situándose en detección de alucinaciones "
    "(*HaluEval*) a 1,1 puntos porcentuales bajo etiquetas originales (87,3% frente a 88,4%) y a 2,5 puntos "
    "bajo adjudicación humana (95,8% frente a 98,3%), mientras que el enrutamiento en cascada por umbral de "
    "confianza superó al juez razonador en 0,9 puntos porcentuales sobre 1610 pares reservados con el 41% del "
    "costo. Asimismo, los autores delimitan su envolvente operativa al advertir que el desempeño de un "
    "evaluador de solo decisión disminuye en tareas que exigen derivación simbólica multipaso (como matemática, "
    "programación o lógica formal) o prosa abierta sin referencia, lo cual justifica metodológicamente emplear "
    "TypeSafe AI Jev en la presente investigación exclusivamente como validación experimental auxiliar sobre "
    "veredictos tipados en complemento al arbitraje principal *Reference-Guided LLM-as-a-Judge*."
)

NEW_2228_MARKUP = (
    "Para preservar la validez metodológica de este paradigma y evitar sesgos sistemáticos durante la "
    "calificación automatizada, la literatura sobre *LLM-as-a-Judge* advierte que evaluar las respuestas con "
    "un modelo perteneciente a la misma familia o proveedor del sistema evaluado introduce un sesgo de "
    "auto-mejora (*self-enhancement bias*), mediante el cual el árbitro favorece sus propios patrones "
    "estilísticos y de razonamiento (Gu et al., 2026, p. 14). Asimismo, Gu et al. (2026) señalan el riesgo de "
    "sesgo por identificación nominal (*compassion-fade bias*), fenómeno en el que el evaluador otorga "
    "puntuaciones más benévolas o severas cuando reconoce la identidad del modelo generador (p. 14). En "
    "consecuencia, recomiendan instrumentar protocolos de evaluación ciega entre proveedores distintos "
    "(*cross-provider blind evaluation*) ocultando la procedencia de las salidas y validando la "
    "confiabilidad del árbitro mediante métricas de meta-evaluación de concordancia inter-evaluador, "
    "específicamente el porcentaje de acuerdo (*percentage agreement*) y el coeficiente kappa de Cohen (κ) "
    "respecto al juicio humano de referencia (Gu et al., 2026, p. 13). De este modo, en la presente "
    "investigación el arbitraje principal *Reference-Guided LLM-as-a-Judge* se ejecuta a ciegas mediante "
    "un proveedor externo independiente, eliminando la afinidad arquitectónica entre generador y juez."
)

# 3. 2.2.3: matiz en expresiones absolutas
REPLACEMENTS_223 = [
    (
        "exigen una fidelidad fáctica casi absoluta",
        "exigen una alta fidelidad fáctica y trazabilidad normativa verificable",
    ),
    (
        "privacidad y rigor normativo absoluto.",
        "privacidad y rigor normativo verificable.",
    ),
]

# 4. 2.2.4.3: retiro de cláusula final Vercel AI Gateway
OLD_2243_TAIL = (
    ", mientras que el enrutamiento unificado y control de credenciales hacia proveedores externos de "
    "evaluación de IA se centraliza mediante Vercel AI Gateway (Vercel, 2026)."
)
NEW_2243_TAIL = "."

# 5. 2.2.4.5: hidratación RAM Float32Array KNN + escalabilidad HNSW pgvector
ANCHOR_2245_END = (
    "que aloja la aplicación web, minimizando la latencia interna de red y consolidando la "
    "administración productiva."
)
NEW_2245_APPEND_MD = (
    " Asimismo, en servidores productivos contenerizados y persistentes (VPS), los vectores almacenados en "
    "PostgreSQL pueden hidratarse al arranque en un índice exacto residente en memoria RAM mediante arreglos "
    "tipados (`Float32Array` KNN), evitando la sobrecarga de ida y vuelta por consulta y la pérdida por "
    "aproximación de índices ANN sobre acervos documentales medianos. Esta estrategia conserva simultáneamente "
    "la extensión `pgvector` habilitada en la base de datos para escalar sin fricciones hacia índices HNSW "
    "cuando el volumen del corpus lo requiera (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global "
    "Development Group, 2024)."
)
NEW_2245_APPEND_DOCX = NEW_2245_APPEND_MD.replace("`Float32Array`", "Float32Array").replace(
    "`pgvector`", "pgvector"
)

# 6. 2.3.2, Tabla 1 y nota *Fuente:* de Tabla 1
OLD_232_JUDGE_MD = (
    "mediante el protocolo *Reference-Guided LLM-as-a-Judge* (Zheng et al., 2023) y validación experimental "
    "auxiliar *System One* mediante decisiones tipadas con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026), "
    "cuantificando"
)
OLD_232_JUDGE_PLAIN = (
    "mediante el protocolo Reference-Guided LLM-as-a-Judge (Zheng et al., 2023) y validación experimental "
    "auxiliar System One mediante decisiones tipadas con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026), "
    "cuantificando"
)
NEW_232_JUDGE_MARKUP = (
    "mediante el protocolo de evaluación ciega entre proveedores distintos (*cross-provider "
    "Reference-Guided LLM-as-a-Judge*; Gu et al., 2026; Zheng et al., 2023), cuantificando"
)

OLD_232_RAG_MD = "y el pipeline RAG modular sobre PostgreSQL con `pgvector`, así como"
OLD_232_RAG_PLAIN = "y el pipeline RAG modular sobre PostgreSQL con pgvector, así como"
NEW_232_RAG_MD = (
    "y el pipeline RAG modular híbrido (índice exacto en RAM `Float32Array` KNN, BM25, fusión RRF y "
    "expansión de vecinos sobre PostgreSQL con `pgvector` habilitado), así como"
)
NEW_232_RAG_PLAIN = NEW_232_RAG_MD.replace("`Float32Array`", "Float32Array").replace("`pgvector`", "pgvector")

TAB1_R1C4_OLD = (
    "Suite de evaluación Reference-Guided LLM-as-a-Judge (Zheng et al., 2023) sobre banco de pruebas de 50 "
    "casos; Validación auxiliar System One con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026); "
    "Registros cronometrados (logs) de inferencia"
)
TAB1_R1C4_NEW = (
    "Suite de evaluación ciega cross-provider Reference-Guided LLM-as-a-Judge (Gu et al., 2026; "
    "Zheng et al., 2023) sobre banco de pruebas de 50 casos; Registros cronometrados (logs) de inferencia"
)

TAB1_R2C2_OLD = (
    "Cobertura documental estructurada en árbol ToC (Sipán-STAIR); Operatividad comparada entre ajuste fino "
    "LoRA cuantizado (GGUF Q4_K_M) y RAG modular (PostgreSQL + pgvector); Integración web vía API REST, flujo "
    "SSE y control RBAC"
)
TAB1_R2C2_NEW = (
    "Cobertura documental estructurada en árbol ToC (Sipán-STAIR); Operatividad comparada entre ajuste fino "
    "LoRA cuantizado (GGUF Q4_K_M) y RAG modular híbrido (Float32Array KNN + BM25 + RRF y expansión de vecinos "
    "sobre PostgreSQL con pgvector habilitado); Integración web vía API REST, flujo SSE y control RBAC"
)

TAB1_SRC_OLD = (
    " Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Gelibolu (2026), "
    "Li et al. (2026), Serrano et al. (2021), TypeSafe AI (2026), Yu et al. (2024) y Zheng et al. (2023)."
)
TAB1_SRC_NEW = (
    " Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Gelibolu (2026), "
    "Gu et al. (2026), Serrano et al. (2021), Yu et al. (2024) y Zheng et al. (2023)."
)

# 7. 2 nuevas referencias APA 7 (113 -> 115)
NEW_REFS: list[tuple[list[tuple[str, bool]], str]] = [
    (
        [
            ("Cormack, G. V., Clarke, C. L. A., & Büttcher, S. (2009). Reciprocal rank fusion outperforms Condorcet and individual rank learning methods. ", False),
            ("Proceedings of the 32nd International ACM SIGIR Conference on Research and Development in Information Retrieval (SIGIR '09)", True),
            (", 758–759. https://doi.org/10.1145/1571941.1572114", False),
        ],
        "Cormack, G. V., Clarke, C. L. A., & Büttcher, S. (2009). Reciprocal rank fusion outperforms Condorcet and individual rank learning methods. *Proceedings of the 32nd International ACM SIGIR Conference on Research and Development in Information Retrieval (SIGIR '09)*, 758–759. https://doi.org/10.1145/1571941.1572114",
    ),
    (
        [
            ("Robertson, S., & Zaragoza, H. (2009). The probabilistic relevance framework: BM25 and beyond. ", False),
            ("Foundations and Trends in Information Retrieval", True),
            (", ", False),
            ("3", True),
            ("(4), 333–389. https://doi.org/10.1561/1500000019", False),
        ],
        "Robertson, S., & Zaragoza, H. (2009). The probabilistic relevance framework: BM25 and beyond. *Foundations and Trends in Information Retrieval*, *3*(4), 333–389. https://doi.org/10.1561/1500000019",
    ),
]


# --- Utilidades XML / python-docx ---

def _sort_key(text: str) -> str:
    """Normaliza Unicode sin diacríticos en minúsculas para ordenar alfabéticamente según APA 7."""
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

    # Caso rápido sin cursivas en un rango sin formato previo
    if not allow_formatted and all(not is_it for _, is_it in segments):
        plain_new = "".join(seg for seg, _ in segments)
        runs[start_run].text = prefix + plain_new + suffix
        for k in range(start_run + 1, end_run + 1):
            runs[k].text = ""
        return True

    # Tomar rPr base de un run romano si existe para no heredar w:i por accidente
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


def _insert_paragraph_after(anchor_p, markup: str, doc: docx.Document) -> None:
    """Inserta un nuevo párrafo Normal justificado inmediatamente después de `anchor_p`."""
    new_p_xml = OxmlElement("w:p")
    anchor_p._p.addnext(new_p_xml)
    new_p = docx.text.paragraph.Paragraph(new_p_xml, anchor_p._parent)
    _write_runs_with_italics(new_p, markup, doc)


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
    """Inserta alfabéticamente las 2 nuevas referencias APA 7 sin alterar las 113 existentes."""
    existing = _ref_paragraphs_docx(doc)
    assert len(existing) == 113, f"Se esperaban 113 referencias iniciales, hay {len(existing)}"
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
    assert len(final) == 115, f"Se esperaban 115 referencias tras inserción, hay {len(final)}"
    final_set = {p.text.strip() for p in final}
    assert set(orig_texts).issubset(final_set), "Se modificó alguna de las 113 referencias originales en .docx"
    return orig_texts


def _insert_new_refs_md(text: str, orig_refs_docx: list[str]) -> str:
    """Inserta alfabéticamente las 2 nuevas referencias en TESIS.md preservando las 113 previas."""
    m = re.search(
        r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)",
        text,
        flags=re.DOTALL,
    )
    assert m is not None, "No se encontró bloque # 8. REFERENCIAS en TESIS.md"
    entries = [e.strip() for e in m.group(2).strip().split("\n\n") if e.strip()]
    assert len(entries) == 113, f"Se esperaban 113 refs MD, hay {len(entries)}"
    orig_md_entries = list(entries)

    for _, md_ref in NEW_REFS:
        plain_new = md_ref.replace("*", "")
        new_key = _sort_key(plain_new)
        idx = next((i for i, e in enumerate(entries) if _sort_key(e.replace("*", "")) > new_key), len(entries))
        entries.insert(idx, md_ref)
        print(f"[REF MD]   + {plain_new[:72]}...")

    assert len(entries) == 115
    assert set(orig_md_entries).issubset(set(entries)), "Se alteró una referencia previa en TESIS.md"
    plain_md = [e.replace("*", "") for e in entries]
    for orig in orig_refs_docx:
        assert orig in plain_md, f"Referencia DOCX faltante en MD: {orig[:60]}"

    new_block = "\n\n".join(entries)
    return text[: m.start(2)] + new_block + text[m.end(2) :]


def apply_docx() -> tuple[Path, list[str]]:
    """Aplica todas las modificaciones de Cap. 2 y Referencias en .docx con respaldo previo."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    # 1. 2.2.2.6: nuevo 3.º párrafo
    hits_2226 = [p for p in doc.paragraphs if p.text.endswith(ANCHOR_2226_END)]
    assert len(hits_2226) == 1, f"2.2.2.6 ancla: esperados 1, hallados={len(hits_2226)}"
    _insert_paragraph_after(hits_2226[0], NEW_2226_P3_DOCX, doc)
    print("[OK DOCX] 2.2.2.6 (3.º párrafo: KNN+BM25, RRF, chunkIndex ± 1)")

    # 2. 2.2.2.8: reemplazo del 2.º párrafo (Jev -> Gu et al., 2026)
    hits_2228 = [
        p
        for p in doc.paragraphs
        if p.text.startswith("Como mecanismo de control auxiliar complementario al arbitraje generativo libre")
    ]
    assert len(hits_2228) == 1, f"2.2.2.8 párrafo Jev: esperados 1, hallados={len(hits_2228)}"
    _write_runs_with_italics(hits_2228[0], NEW_2228_MARKUP, doc)
    print("[OK DOCX] 2.2.2.8 (Gu et al., 2026: cross-provider, sesgos y kappa de Cohen)")

    # 3. 2.2.3: matiz de expresiones absolutas
    for old_s, new_s in REPLACEMENTS_223:
        hits = sum(1 for p in doc.paragraphs if _replace_span_in_para(p, old_s, new_s))
        assert hits == 1, f"2.2.3 '{old_s}': esperados 1, hallados={hits}"
    print("[OK DOCX] 2.2.3 (matiz de fidelidad y rigor normativo verificable)")

    # 4. 2.2.4.3: retirar cláusula final Vercel AI Gateway
    hits_2243 = sum(1 for p in doc.paragraphs if _replace_span_in_para(p, OLD_2243_TAIL, NEW_2243_TAIL))
    assert hits_2243 == 1, f"2.2.4.3 tail: esperados 1, hallados={hits_2243}"
    print("[OK DOCX] 2.2.4.3 (retiro de cláusula Vercel AI Gateway)")

    # 5. 2.2.4.5: hidratación RAM Float32Array KNN
    hits_2245 = [p for p in doc.paragraphs if p.text.endswith(ANCHOR_2245_END)]
    assert len(hits_2245) == 1, f"2.2.4.5 ancla: esperados 1, hallados={len(hits_2245)}"
    last_r = hits_2245[0].runs[-1]
    assert not last_r.italic and not last_r.bold
    last_r.text = last_r.text + NEW_2245_APPEND_DOCX
    print("[OK DOCX] 2.2.4.5 (hidratación Float32Array KNN en RAM + pgvector HNSW)")

    # 6. 2.3.2
    hits_232_j = sum(
        1
        for p in doc.paragraphs
        if _replace_span_in_para(p, OLD_232_JUDGE_PLAIN, NEW_232_JUDGE_MARKUP, allow_formatted=True)
    )
    assert hits_232_j == 1, f"2.3.2 juez: esperados 1, hallados={hits_232_j}"
    hits_232_r = sum(
        1 for p in doc.paragraphs if _replace_span_in_para(p, OLD_232_RAG_PLAIN, NEW_232_RAG_PLAIN)
    )
    assert hits_232_r == 1, f"2.3.2 RAG: esperados 1, hallados={hits_232_r}"
    print("[OK DOCX] 2.3.2 (arbitraje cross-provider y pipeline híbrido)")

    # 7. Tabla 1 (doc.tables[0]) y su nota al pie
    t1_c4 = sum(
        1
        for cell in doc.tables[0].rows[1].cells
        for p in cell.paragraphs
        if _replace_span_in_para(p, TAB1_R1C4_OLD, TAB1_R1C4_NEW)
    )
    assert t1_c4 == 1, f"Tabla 1 R1C4: esperados 1, hallados={t1_c4}"
    t1_c2 = sum(
        1
        for cell in doc.tables[0].rows[2].cells
        for p in cell.paragraphs
        if _replace_span_in_para(p, TAB1_R2C2_OLD, TAB1_R2C2_NEW)
    )
    assert t1_c2 == 1, f"Tabla 1 R2C2: esperados 1, hallados={t1_c2}"

    hits_src = sum(1 for p in doc.paragraphs if _replace_span_in_para(p, TAB1_SRC_OLD, TAB1_SRC_NEW))
    assert hits_src == 1, f"Tabla 1 Fuente: esperados 1, hallados={hits_src}"
    print("[OK DOCX] Tabla 1 y nota Fuente")

    # 8. 2 nuevas referencias en orden alfabético
    orig_refs = _insert_new_refs_docx(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def apply_md(orig_refs_docx: list[str]) -> Path:
    """Sincroniza TESIS.md con paridad exacta respecto al documento Word."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # 1. 2.2.2.6
    assert text.count(ANCHOR_2226_END) == 1
    text = text.replace(ANCHOR_2226_END, ANCHOR_2226_END + "\n\n" + NEW_2226_P3_MD, 1)
    print("[OK MD]   2.2.2.6")

    # 2. 2.2.2.8
    assert text.count(OLD_2228_MD) == 1
    text = text.replace(OLD_2228_MD, NEW_2228_MARKUP, 1)
    print("[OK MD]   2.2.2.8")

    # 3. 2.2.3
    for old_s, new_s in REPLACEMENTS_223:
        assert text.count(old_s) == 1, f"MD 2.2.3 '{old_s}'"
        text = text.replace(old_s, new_s, 1)
    print("[OK MD]   2.2.3")

    # 4. 2.2.4.3
    assert text.count(OLD_2243_TAIL) == 1
    text = text.replace(OLD_2243_TAIL, NEW_2243_TAIL, 1)
    print("[OK MD]   2.2.4.3")

    # 5. 2.2.4.5
    assert text.count(ANCHOR_2245_END) == 1
    text = text.replace(ANCHOR_2245_END, ANCHOR_2245_END + NEW_2245_APPEND_MD, 1)
    print("[OK MD]   2.2.4.5")

    # 6. 2.3.2
    assert text.count(OLD_232_JUDGE_MD) == 1
    text = text.replace(OLD_232_JUDGE_MD, NEW_232_JUDGE_MARKUP, 1)
    assert text.count(OLD_232_RAG_MD) == 1
    text = text.replace(OLD_232_RAG_MD, NEW_232_RAG_MD, 1)
    print("[OK MD]   2.3.2")

    # 7. Tabla 1 + Fuente
    for label, old_s, new_s in [
        ("Tabla 1 R1C4", TAB1_R1C4_OLD, TAB1_R1C4_NEW),
        ("Tabla 1 R2C2", TAB1_R2C2_OLD, TAB1_R2C2_NEW),
        ("Tabla 1 Fuente", TAB1_SRC_OLD, TAB1_SRC_NEW),
    ]:
        assert text.count(old_s) == 1, f"MD {label}"
        text = text.replace(old_s, new_s, 1)
    print("[OK MD]   Tabla 1 y Fuente")

    # 8. Referencias
    text = _insert_new_refs_md(text, orig_refs_docx)

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str]) -> None:
    """Verifica invariantes de Cap. 2, referencias (115), dibujos, tablas y campos PAGEREF."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    forbidden_cap2 = [
        "TypeSafe AI",
        "System One",
        "Li et al.",
        "Jev",
        "JEV-as-a-Judge",
        "Vercel AI Gateway",
        "fidelidad fáctica casi absoluta",
        "rigor normativo absoluto",
    ]

    # Extraer bloque Cap. 2 en DOCX
    cap2_docx_parts: list[str] = []
    in_c2 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "2. DISEÑO TEÓRICO":
            in_c2 = True
            continue
        if in_c2 and t.startswith("3. DISEÑO METODOLÓGICO"):
            break
        if in_c2:
            cap2_docx_parts.append(p.text)
    for cell in [c for row in d.tables[0].rows for c in row.cells]:
        cap2_docx_parts.append(cell.text)
    cap2_docx_blob = "\n".join(cap2_docx_parts)

    # Extraer bloque Cap. 2 en MD
    cap2_md_blob = md.split("# 2. DISEÑO TEÓRICO")[1].split("# 3. DISEÑO METODOLÓGICO")[0]

    for tok in forbidden_cap2:
        assert tok not in cap2_docx_blob, f"Término residual en Cap. 2 DOCX: {tok}"
        assert tok not in cap2_md_blob, f"Término residual en Cap. 2 MD: {tok}"

    required_cap2 = [
        "Robertson y Zaragoza (2009)",
        "Cormack et al., 2009",
        "chunkIndex ± 1",
        "self-enhancement bias",
        "compassion-fade bias",
        "percentage agreement",
        "kappa de Cohen (κ)",
        "Float32Array",
    ]
    for tok in required_cap2:
        assert tok in cap2_docx_blob, f"Falta en Cap. 2 DOCX: {tok}"
        assert tok in cap2_md_blob, f"Falta en Cap. 2 MD: {tok}"

    # Verificar invariantes globales
    refs = _ref_paragraphs_docx(d)
    assert len(refs) == 115, f"Refs DOCX={len(refs)}"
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
