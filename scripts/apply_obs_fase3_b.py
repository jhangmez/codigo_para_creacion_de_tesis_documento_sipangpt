"""
Aplica las observaciones 2 y 3 del jurado y la referencia Gu et al. (2026) en
TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md:
1. Fundamenta pilares de fiabilidad, sesgos del juicio y mitigación en 2.2.2.8 (Gu et al., 2026).
2. Aclara maxDuration = 60 en 4.4.3 (directiva heredada de Next.js sin corte forzado en Docker standalone).
3. Añade cita Gu et al. (2026) en 4.5.1 (protocolo LLM-as-a-Judge).
4. Blinda 4.5.3 (Jev vs. árbitro principal): precisa ejecución sobre Primera Tanda (Tanda 1),
   vincula la envolvente operativa de Li et al. (2026) y la sensibilidad a longitud/concreción
   de Gu et al. (2026), y actualiza Fuente de Tabla 14 y Nota de Figura 10.
5. Inserta Gu et al. (2026) en orden alfabético APA 7 en 8. REFERENCIAS (108 referencias totales).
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
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches, Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Cadenas canónicas de verificación y sincronización
APPEND_2228_PREFIX = (
    " Asimismo, la revisión sistemática de Gu et al. (2026) formaliza la fiabilidad de los evaluadores "
    "automatizados en torno a tres pilares ejecutables (concordancia con el juicio humano, calibración de sesgos "
    "y robustez frente a perturbaciones), advirtiendo la persistencia de sesgos específicos del juicio tales como "
    "la sensibilidad a la longitud, el sesgo de concreción por exceso de detalles citados, el sesgo posicional "
    "y el sesgo de automejora. Para mitigar tales distorsiones y evitar la fragilidad de la extracción libre de "
    "texto, Gu et al. (2026) recomiendan combinar esquemas de salida estructurada en JSON (decodificación "
    "restringida), descomposición explícita de pasos mediante cadena de pensamiento ("
)
APPEND_2228_ITALIC = "Chain-of-Thought"
APPEND_2228_SUFFIX = ") y triangulación multifuente mediante evaluadores heterogéneos."

NEW_443_OPENING_DOCX = (
    "Siguiendo el estilo arquitectónico REST (Fielding, 2000), el núcleo conversacional expone el punto de enlace "
    "/api/chat para inferencia mediante POST con maxDuration = 60 (directiva heredada de Next.js que no impone "
    "corte forzado en la ejecución persistente standalone sobre Docker; Docker Inc., 2026a; Vercel, 2024) y "
    "archivado lógico mediante DELETE."
)
OLD_443_OPENING_MD = (
    "Siguiendo el estilo arquitectónico REST (Fielding, 2000), el núcleo conversacional expone el punto de "
    "enlace `/api/chat` (`POST` para inferencia con `maxDuration = 60` y `DELETE` para archivado lógico)."
)
NEW_443_OPENING_MD = (
    "Siguiendo el estilo arquitectónico REST (Fielding, 2000), el núcleo conversacional expone el punto de "
    "enlace `/api/chat` para inferencia mediante `POST` con `maxDuration = 60` (directiva heredada de Next.js "
    "que no impone corte forzado en la ejecución persistente `standalone` sobre Docker; Docker Inc., 2026a; "
    "Vercel, 2024) y archivado lógico mediante `DELETE`."
)

OLD_453_P1_LEAD = (
    "Como auditoría cruzada independiente al árbitro conversacional principal, se ejecutó una validación "
    "experimental complementaria utilizando el evaluador de decisiones tipadas "
)
NEW_453_P1_LEAD = (
    "Como auditoría cruzada independiente al árbitro conversacional principal siguiendo el principio de "
    "triangulación multifuente de evaluadores (Gu et al., 2026), se ejecutó una validación experimental "
    "complementaria sobre las respuestas generadas en la Primera Tanda (Tanda 1, en paralelo con la evaluación "
    "inicial de gemini-3.5-flash; ver Tabla 12) utilizando el evaluador de decisiones tipadas "
)
NEW_453_P1_LEAD_MD = (
    "Como auditoría cruzada independiente al árbitro conversacional principal siguiendo el principio de "
    "triangulación multifuente de evaluadores (Gu et al., 2026), se ejecutó una validación experimental "
    "complementaria sobre las respuestas generadas en la Primera Tanda (Tanda 1, en paralelo con la evaluación "
    "inicial de `gemini-3.5-flash`; ver Tabla 12) utilizando el evaluador de decisiones tipadas "
)

SHIELD_453_MD = (
    "Metodológicamente, la diferencia en escala absoluta entre la **Tabla 13** (99,00% de exactitud y 0,0% de "
    "alucinaciones para Sipán-STAIR) y la **Tabla 14** (26,00% de exactitud calibrada y 82,0% de banderas de "
    "alucinación) responde a dos factores controlados. En primer lugar, `jev_evaluations_cache.json` se ejecutó "
    "exclusivamente sobre las respuestas de la **Primera Tanda (Tanda 1)**, donde el propio árbitro principal "
    "(`gemini-3.5-flash`) había asignado 55,00% a Sipán-STAIR frente a 14,00% a Gemma-4 antes de la calibración "
    "final de la Cuarta Tanda (Tabla 12). En segundo lugar, conforme a la envolvente operativa de los evaluadores "
    "de decisión de un solo paso delimitada en la sección `2.2.2.8` (Li et al., 2026) y a la sensibilidad "
    "interevaluador frente a la extensión y concreción documental reportada por Gu et al. (2026), un modelo "
    "tipado sin cadena de pensamiento explícita penaliza de forma conservadora las respuestas extensas de RAG "
    "enriquecidas con artículos y citas reglamentarias adicionales (196,8 palabras promedio en Tanda 1) al "
    "contrastarlas con referencias canónicas concisas. Por consiguiente, los valores absolutos de Jev constituyen "
    "una cota inferior estricta y su valor científico radica en ratificar de manera independiente la amplia "
    "brecha direccional a favor de la arquitectura Sipán-STAIR RAG (Gu et al., 2026; Li et al., 2026)."
)

OLD_TABLA14_SRC_MD = (
    "*Fuente:* Ejecución de auditoría tipada con TypeSafe AI Jev (`jev_evaluations_cache.json`; latencia media "
    "del evaluador de 1167,89 ms), fundamentado en Li et al. (2026)."
)
NEW_TABLA14_SRC_MD = (
    "*Fuente:* Ejecución de auditoría tipada con TypeSafe AI Jev sobre las respuestas de la Primera Tanda "
    "(`tanda_1/jev_evaluations_cache.json`; latencia media del evaluador de 1167,89 ms), fundamentado en Gu et al. "
    "(2026) y Li et al. (2026)."
)

OLD_FIG10_NOTE_MD = (
    "*Nota.* Evaluación auxiliar independiente con salidas tipadas calibradas (`typesafe-ai/jev`), ratificando la "
    "ventaja estructural de Sipán-STAIR (Li et al., 2026)."
)
NEW_FIG10_NOTE_MD = (
    "*Nota.* Evaluación auxiliar independiente con salidas tipadas calibradas (`typesafe-ai/jev`) sobre la Primera "
    "Tanda, ratificando la ventaja direccional de Sipán-STAIR (Gu et al., 2026; Li et al., 2026)."
)

GU_REF_PREFIX = (
    "Gu, J., Jiang, X., Shi, Z., Tan, H., Zhai, X., Xu, C., Li, W., Shen, Y., Ma, S., Liu, H., Wang, S., "
    "Zhang, K., Lin, Z., Zhang, B., Ni, L., Gao, W., Wang, Y., & Guo, J. (2026). A survey on LLM-as-a-judge. "
)
GU_REF_JOURNAL = "The Innovation"
GU_REF_SUFFIX = ", 7(6), 101253. https://doi.org/10.1016/j.xinn.2025.101253"
GU_REF_MD = f"{GU_REF_PREFIX}*{GU_REF_JOURNAL}*{GU_REF_SUFFIX}"


def add_run_tnr(
    p,
    text: str,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 12.0,
    explicit_font: bool = True,
) -> None:
    """Agrega un run negro con formato Times New Roman opcionalmente explícito."""
    r = p.add_run(text)
    if explicit_font:
        r.font.name = "Times New Roman"
        r.font.size = Pt(size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
    if bold:
        r.bold = True
    if italic:
        r.italic = True


def add_formatted_runs_tnr(p, md_text: str, size_pt: float = 12.0) -> None:
    """Convierte **negrita**, *cursiva* y `código` en runs Times New Roman negros."""
    tokens = re.split(r"(`[^`]+`|\*\*[^*]+\*\*|\*[^*]+\*)", md_text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("`") and tok.endswith("`"):
            add_run_tnr(p, tok[1:-1], size_pt=size_pt)
        elif tok.startswith("**") and tok.endswith("**"):
            add_run_tnr(p, tok[2:-2], bold=True, size_pt=size_pt)
        elif tok.startswith("*") and tok.endswith("*"):
            add_run_tnr(p, tok[1:-1], italic=True, size_pt=size_pt)
        else:
            add_run_tnr(p, tok, size_pt=size_pt)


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


def apply_docx(path: Path) -> None:
    """Aplica las 5 ediciones quirúrgicas sobre el documento Word."""
    doc = docx.Document(str(path))

    # 1. Ampliar 2.2.2.8 con Gu et al. (2026)
    p_2228 = next(
        p for p in doc.paragraphs if "frente al banco institucional de preguntas y respuestas oficiales." in p.text
    )
    assert "Gu et al." not in p_2228.text, "2.2.2.8 ya contiene Gu et al."
    add_run_tnr(p_2228, APPEND_2228_PREFIX, explicit_font=False)
    add_run_tnr(p_2228, APPEND_2228_ITALIC, italic=True, explicit_font=False)
    add_run_tnr(p_2228, APPEND_2228_SUFFIX, explicit_font=False)

    # 2. Aclarar maxDuration = 60 en 4.4.3 preservando runs posteriores (incluida negrita NextAuth v5)
    p_443 = next(p for p in doc.paragraphs if "POST para inferencia con maxDuration = 60" in p.text)
    p443_runs = list(p_443.runs)
    idx_del_anchor = next(i for i, r in enumerate(p443_runs) if " para archivado lógico)." in r.text)
    tail_runs_spec: list[tuple[str, bool | None, bool | None]] = []
    tail_first = p443_runs[idx_del_anchor].text.replace(" para archivado lógico).", "")
    if tail_first:
        tail_runs_spec.append((tail_first, p443_runs[idx_del_anchor].bold, p443_runs[idx_del_anchor].italic))
    for r in p443_runs[idx_del_anchor + 1 :]:
        tail_runs_spec.append((r.text, r.bold, r.italic))

    for child in list(p_443._p):
        if child.tag != qn("w:pPr"):
            p_443._p.remove(child)
    add_run_tnr(p_443, NEW_443_OPENING_DOCX, size_pt=12.0)
    for txt, is_b, is_i in tail_runs_spec:
        add_run_tnr(p_443, txt, bold=bool(is_b), italic=bool(is_i), size_pt=12.0)

    # 3. Citar Gu et al. (2026) junto a Zheng et al. (2023) en 4.5.1
    p_451 = next(p for p in doc.paragraphs if "(Zheng et al., 2023) a temperatura determinista" in p.text)
    replaced_451 = False
    for r in p_451.runs:
        if "(Zheng et al., 2023)" in r.text:
            r.text = r.text.replace("(Zheng et al., 2023)", "(Gu et al., 2026; Zheng et al., 2023)")
            replaced_451 = True
    assert replaced_451, "No se pudo actualizar cita en 4.5.1"

    # 4. Blindar 4.5.3 (Jev vs. árbitro principal)
    p_453_1 = next(p for p in doc.paragraphs if p.text.startswith(OLD_453_P1_LEAD))
    assert p_453_1.runs[0].text == OLD_453_P1_LEAD, f"Run 0 inesperado en 4.5.3: {p_453_1.runs[0].text!r}"
    p_453_1.runs[0].text = NEW_453_P1_LEAD
    assert p_453_1.runs[-1].text.endswith("de 0 a 3.")
    p_453_1.runs[-1].text = p_453_1.runs[-1].text[:-1] + " (Li et al., 2026; TypeSafe AI, 2026)."

    p_tab14_num = next(p for p in doc.paragraphs if p.style.name == "Normal" and p.text.strip() == "Tabla 14")
    p_shield = p_tab14_num.insert_paragraph_before("")
    p_shield.style = doc.styles["Normal"]
    p_shield.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_shield.paragraph_format.line_spacing = 1.5
    p_shield.paragraph_format.space_before = Pt(0)
    p_shield.paragraph_format.space_after = Pt(6)
    add_formatted_runs_tnr(p_shield, SHIELD_453_MD, size_pt=12.0)

    p_t14_src = next(
        p for p in doc.paragraphs if "Ejecución de auditoría tipada con TypeSafe AI Jev (jev_evaluations_cache.json" in p.text
    )
    for child in list(p_t14_src._p):
        if child.tag != qn("w:pPr"):
            p_t14_src._p.remove(child)
    add_formatted_runs_tnr(p_t14_src, NEW_TABLA14_SRC_MD, size_pt=10.0)

    p_f10_note = next(
        p for p in doc.paragraphs if "Evaluación auxiliar independiente con salidas tipadas calibradas (typesafe-ai/jev)" in p.text
    )
    for child in list(p_f10_note._p):
        if child.tag != qn("w:pPr"):
            p_f10_note._p.remove(child)
    add_formatted_runs_tnr(p_f10_note, NEW_FIG10_NOTE_MD, size_pt=10.0)

    # 5. Insertar Gu et al. (2026) en 8. REFERENCIAS en orden alfabético (Green -> Gu -> Han)
    refs_before = ref_paras(doc)
    assert len(refs_before) == 107, f"Se esperaban 107 refs iniciales, hay {len(refs_before)}"
    p_han = next(p for p in refs_before if p.text.strip().startswith("Han, K., Xiao, A., Wu, E."))
    p_gu = p_han.insert_paragraph_before("")
    p_gu.style = doc.styles["Normal"]
    p_gu.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_gu.paragraph_format.left_indent = Inches(0.5)
    p_gu.paragraph_format.first_line_indent = Inches(-0.5)
    add_run_tnr(p_gu, GU_REF_PREFIX, explicit_font=False)
    add_run_tnr(p_gu, GU_REF_JOURNAL, italic=True, explicit_font=False)
    add_run_tnr(p_gu, GU_REF_SUFFIX, explicit_font=False)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)


def apply_md(path: Path) -> None:
    """Sincroniza las 5 ediciones en TESIS.md preservando saltos de línea originales."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    text = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. 2.2.2.8
    old_2228_end = "permitiendo certificar la fidelidad fáctica del chatbot frente al banco institucional de preguntas y respuestas oficiales."
    new_2228_end = (
        old_2228_end + APPEND_2228_PREFIX + f"*{APPEND_2228_ITALIC}*" + APPEND_2228_SUFFIX
    )
    assert text.count(old_2228_end) == 1
    text = text.replace(old_2228_end, new_2228_end, 1)

    # 2. 4.4.3 maxDuration
    assert text.count(OLD_443_OPENING_MD) == 1
    text = text.replace(OLD_443_OPENING_MD, NEW_443_OPENING_MD, 1)

    # 3. 4.5.1 Gu et al. (2026)
    old_451_frag = "**Reference-Guided LLM-as-a-Judge** (Zheng et al., 2023) a temperatura determinista"
    new_451_frag = "**Reference-Guided LLM-as-a-Judge** (Gu et al., 2026; Zheng et al., 2023) a temperatura determinista"
    assert text.count(old_451_frag) == 1
    text = text.replace(old_451_frag, new_451_frag, 1)

    # 4. 4.5.3
    old_453_p1 = (
        "Como auditoría cruzada independiente al árbitro conversacional principal, se ejecutó una validación "
        "experimental complementaria utilizando el evaluador de decisiones tipadas **TypeSafe AI Jev (System One)** "
        "consumido mediante Vercel AI Gateway (Li et al., 2026). A diferencia del razonamiento discursivo libre "
        "token a token, Jev recibe el estado completo del caso (pregunta, verdad terreno y respuesta candidata) "
        "y emite salidas tipadas probabilísticamente calibradas sobre tres variables: clasificación categórica "
        "`choice` (`C`, `P`, `I`), detección booleana probabilística de alucinación (`alucinacion`) y puntaje "
        "ordinal `score` de calidad técnica y apego normativo en escala de 0 a 3."
    )
    new_453_p1 = (
        NEW_453_P1_LEAD_MD
        + "**TypeSafe AI Jev (System One)** "
        "consumido mediante Vercel AI Gateway (Li et al., 2026). A diferencia del razonamiento discursivo libre "
        "token a token, Jev recibe el estado completo del caso (pregunta, verdad terreno y respuesta candidata) "
        "y emite salidas tipadas probabilísticamente calibradas sobre tres variables: clasificación categórica "
        "`choice` (`C`, `P`, `I`), detección booleana probabilística de alucinación (`alucinacion`) y puntaje "
        "ordinal `score` de calidad técnica y apego normativo en escala de 0 a 3 (Li et al., 2026; TypeSafe AI, 2026)."
    )
    assert text.count(old_453_p1) == 1
    text = text.replace(old_453_p1, new_453_p1, 1)

    old_t14_anchor = "**Tabla 14**  "
    assert text.count(old_t14_anchor) == 1
    text = text.replace(old_t14_anchor, f"{SHIELD_453_MD}\n\n{old_t14_anchor}", 1)

    assert text.count(OLD_TABLA14_SRC_MD) == 1
    text = text.replace(OLD_TABLA14_SRC_MD, NEW_TABLA14_SRC_MD, 1)

    assert text.count(OLD_FIG10_NOTE_MD) == 1
    text = text.replace(OLD_FIG10_NOTE_MD, NEW_FIG10_NOTE_MD, 1)

    # 5. Insertar Gu et al. (2026) entre Green Software Foundation y Han
    old_ref_pair = (
        "Green Software Foundation. (2024, 17 de octubre). *The EU AI Act: Insights from the Green AI Committee*. "
        "https://greensoftware.foundation/articles/the-eu-ai-act-insights-from-the-green-ai-committee/\n\n"
        "Han, K., Xiao, A., Wu, E., Guo, J., Xu, C., & Wang, Y. (2021)."
    )
    new_ref_pair = (
        "Green Software Foundation. (2024, 17 de octubre). *The EU AI Act: Insights from the Green AI Committee*. "
        "https://greensoftware.foundation/articles/the-eu-ai-act-insights-from-the-green-ai-committee/\n\n"
        f"{GU_REF_MD}\n\n"
        "Han, K., Xiao, A., Wu, E., Guo, J., Xu, C., & Wang, Y. (2021)."
    )
    assert text.count(old_ref_pair) == 1
    text = text.replace(old_ref_pair, new_ref_pair, 1)

    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(text)


def verify(docx_path: Path, md_path: Path) -> None:
    """Verifica todas las ediciones y los invariantes estructurales en DOCX y TESIS.md."""
    d = docx.Document(str(docx_path))
    all_para_text = "\n".join(p.text for p in d.paragraphs)
    all_tbl_text = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)

    # 1. Cero '$', cero fugas USS y conteo intacto de tablas/figuras
    assert "$" not in all_para_text and "$" not in all_tbl_text
    for leak in ("Universidad Señor de Sipán", "uss.edu.pe"):
        assert leak not in all_para_text and leak not in all_tbl_text
    assert not re.search(r"\bUSS\b", all_para_text) and not re.search(r"\bUSS\b", all_tbl_text)
    assert len(d.tables) == 14 and len(d.inline_shapes) == 11

    # 2. PAGEREF _RefFig1..11 y _RefTab1..14
    idx_intro = next(i for i, p in enumerate(d.paragraphs) if p.text.strip() == "1. INTRODUCCIÓN")
    instrs = [it.text or "" for p in d.paragraphs[:idx_intro] for it in p._p.iter(qn("w:instrText"))]
    for i in range(1, 12):
        assert any(f"PAGEREF _RefFig{i}" in it for it in instrs), f"Falta PAGEREF _RefFig{i}"
    for i in range(1, 15):
        assert any(f"PAGEREF _RefTab{i}" in it for it in instrs), f"Falta PAGEREF _RefTab{i}"

    # 3. 2.2.2.8, 4.4.3, 4.5.1, 4.5.3 en DOCX
    p2228 = next(p for p in d.paragraphs if "frente al banco institucional de preguntas y respuestas oficiales." in p.text)
    assert "Gu et al. (2026)" in p2228.text and "Chain-of-Thought" in p2228.text
    assert any(r.italic and r.text == "Chain-of-Thought" for r in p2228.runs)

    assert all_para_text.count(
        "directiva heredada de Next.js que no impone corte forzado en la ejecución persistente standalone sobre Docker"
    ) == 1
    p443 = next(p for p in d.paragraphs if "directiva heredada de Next.js" in p.text)
    assert "DELETE. La autenticación" in p443.text
    assert any(r.bold and r.text == "NextAuth v5" for r in p443.runs)
    assert "validateInternalAuth" in p443.text

    p451 = next(p for p in d.paragraphs if "(Gu et al., 2026; Zheng et al., 2023)" in p.text)
    assert any(r.bold and r.text == "Reference-Guided LLM-as-a-Judge" for r in p451.runs)

    assert "Primera Tanda (Tanda 1" in all_para_text
    assert "196,8 palabras promedio en Tanda 1" in all_para_text
    assert "envolvente operativa de los evaluadores de decisión de un solo paso delimitada en la sección 2.2.2.8" in all_para_text
    p_shield = next(p for p in d.paragraphs if "196,8 palabras promedio en Tanda 1" in p.text)
    bold_shield = [r.text for r in p_shield.runs if r.bold]
    assert bold_shield == ["Tabla 13", "Tabla 14", "Primera Tanda (Tanda 1)"], bold_shield
    assert "tanda_1/jev_evaluations_cache.json" in all_para_text
    assert "sobre la Primera Tanda, ratificando la ventaja direccional de Sipán-STAIR (Gu et al., 2026; Li et al., 2026)." in all_para_text

    # 4. Exactamente 108 referencias con Gu et al. (2026) entre Green Software Foundation y Han
    refs = ref_paras(d)
    assert len(refs) == 108, f"Se esperaban 108 referencias en DOCX, hay {len(refs)}"
    idx_green = next(i for i, p in enumerate(refs) if p.text.startswith("Green Software Foundation."))
    p_gu = refs[idx_green + 1]
    p_han = refs[idx_green + 2]
    assert p_gu.text.startswith("Gu, J., Jiang, X.,") and "101253" in p_gu.text
    assert p_han.text.startswith("Han, K., Xiao, A.,")
    assert p_gu.paragraph_format.left_indent == 457200
    assert p_gu.paragraph_format.first_line_indent == -457200
    assert any(r.italic and r.text == "The Innovation" for r in p_gu.runs)

    # 5. Placeholders 4.5.4 y 4.5.5 intactos
    assert "[Redacción correspondiente a 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]" in all_para_text
    assert "[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]" in all_para_text

    # 6. Verificación espejo en TESIS.md
    md = md_path.read_text(encoding="utf-8").replace("\r\n", "\n")
    assert "Gu et al. (2026)" in md
    assert md.count("directiva heredada de Next.js que no impone corte forzado en la ejecución persistente `standalone` sobre Docker") == 1
    assert "(Gu et al., 2026; Zheng et al., 2023)" in md
    assert "196,8 palabras promedio en Tanda 1" in md
    assert "`tanda_1/jev_evaluations_cache.json`" in md
    assert "sobre la Primera Tanda, ratificando la ventaja direccional de Sipán-STAIR (Gu et al., 2026; Li et al., 2026)." in md

    m_refs = re.search(r"# 8\. REFERENCIAS\s*\n\n(.*?)\n---\s*\n\n# 9\. ANEXOS", md, flags=re.DOTALL)
    assert m_refs is not None
    md_refs = [x.strip() for x in m_refs.group(1).strip().split("\n\n") if x.strip()]
    assert len(md_refs) == 108, f"Se esperaban 108 refs en TESIS.md, hay {len(md_refs)}"
    md_idx_green = next(i for i, r in enumerate(md_refs) if r.startswith("Green Software Foundation."))
    assert md_refs[md_idx_green + 1] == GU_REF_MD
    assert md_refs[md_idx_green + 2].startswith("Han, K., Xiao, A.,")

    print(
        "[OK] Observaciones 2 y 3 + Gu et al. (2026) aplicados y verificados en DOCX y TESIS.md: "
        "2.2.2.8 ampliada, maxDuration aclarado en 4.4.3, 4.5.1 citada, 4.5.3 blindada (Tanda 1 + Li/Gu), "
        "Tabla 14/Fig. 10 actualizadas y 108 referencias ordenadas alfabéticamente."
    )


def main() -> None:
    """Respalda, aplica cambios en DOCX y TESIS.md, y ejecuta la verificación completa."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    try:
        with open(ws_docx, "r+b"):
            pass
        create_backup(ws_docx)
        apply_docx(ws_docx)
    except PermissionError as exc:
        print(f"[BLOQUEO] Cierra Microsoft Word antes de ejecutar: {exc}")
        sys.exit(2)

    apply_md(ws_md)
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
