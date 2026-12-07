"""
Script quirúrgico para:
1. Subsanar el Punto 4 (reemplazar la cita incorrecta de Winkler et al., 2020 en encuesta de satisfacción
   por Gelibolu, 2026; Yu et al., 2024 en 2.3.2 y Tabla 1), manteniendo intacta a Winkler et al. (2020)
   en 2.1.2 (Antecedentes Internacionales) y en 8. REFERENCIAS.
2. Reemplazar en toda la tesis las 3 referencias antiguas o con paywall (Meuter et al., 2000;
   Noguchi et al., 2016; Parasuraman et al., 1988) por 3 artículos Open Access 2024–2026 verificados
   (Gelibolu, 2026; Promsiri et al., 2025; Yu et al., 2024) en 1.1, 1.5, 2.2.1.3, 2.2.1.4, 2.3.1
   y 8. REFERENCIAS, conservando intactas las otras 84 referencias (87 en total).

No altera las menciones de SERVQUAL dentro de antecedentes de terceros en 2.1.1.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Cadenas exactas de los 8 ajustes en cuerpo y tabla
OLD_11_SENT = (
    "Tal como sostienen Noguchi et al. (2016) en el estudio de operaciones de servicio, "
    "la longitud indeterminada del tiempo de respuesta degrada significativamente la percepción del usuario, "
    "principio directamente aplicable a los servicios tecnológicos educativos, "
    "pues la celeridad y la consistencia informativa son los determinantes principales de la satisfacción del servicio."
)
NEW_11_SENT = (
    "Tal como demuestran empíricamente Promsiri et al. (2025) en el análisis de servicios de atención mediante chatbots, "
    "la prontitud de respuesta y la entrega oportuna de información precisa constituyen los determinantes principales "
    "de la satisfacción del usuario, principio directamente aplicable a los servicios tecnológicos educativos frente "
    "a las demoras prolongadas de los canales tradicionales."
)

OLD_15_CITE = "(Banu, 2023; Noguchi et al., 2016)"
NEW_15_CITE = "(Banu, 2023; Promsiri et al., 2025)"

OLD_2213_P1 = (
    "La incorporación de canales digitales de autoservicio en instituciones de educación superior responde a la "
    "necesidad de trasladar consultas operativas rutinarias desde mostradores presenciales hacia interfaces "
    "disponibles de forma ininterrumpida. De acuerdo con la conceptualización clásica de Meuter et al. (2000) sobre "
    "tecnologías de autoservicio (*Self-Service Technologies*, SST), estos canales constituyen interfaces tecnológicas "
    "que facultan al usuario para producir y resolver un servicio sin interacción directa con el personal de atención. "
    "Meuter et al. (2000) demostraron que la satisfacción con las SST se sustenta primordialmente en la inmediatez "
    "de la resolución, la conveniencia espacial y la disponibilidad continua durante las 24 horas del día, mientras que "
    "la insatisfacción emerge ante fallos tecnológicos del sistema, diseños poco intuitivos o respuestas imprecisas "
    "que obligan al usuario a escalar su solicitud por vías tradicionales."
)
NEW_2213_P1 = (
    "La incorporación de canales digitales de autoservicio en instituciones de educación superior responde a la "
    "necesidad de trasladar consultas operativas rutinarias desde mostradores presenciales hacia interfaces "
    "conversacionales disponibles de forma ininterrumpida durante las 24 horas del día (Promsiri et al., 2025). En el "
    "contexto universitario, la evidencia empírica demuestra que la satisfacción y la intención de uso continuo hacia "
    "asistentes basados en inteligencia artificial dependen directamente de la eficiencia percibida para ahorrar tiempo "
    "en tareas cotidianas, la facilidad de uso y la utilidad práctica del canal (Yu et al., 2024). Asimismo, Gelibolu "
    "(2026) comprobó mediante un modelo integrado TAM–ISSM en estudiantes universitarios (N = 303) que la calidad e "
    "integridad de la información constituye el predictor dominante de la satisfacción estudiantil (β = 0,789; p < "
    "0,001; R² = 0,766), evidenciando que la facilidad técnica para interactuar con un chatbot resulta insuficiente "
    "si las respuestas carecen de rigor informativo o incurren en alucinaciones."
)

OLD_2214_P1 = (
    "La calidad del servicio en las operaciones de soporte tecnológico universitario depende de la correspondencia "
    "entre las expectativas de los usuarios finales y el desempeño efectivamente percibido en cada interacción. El "
    "modelo SERVQUAL formulado por Parasuraman et al. (1988) establece cinco dimensiones evaluativas transversales "
    "para cuantificar la calidad del servicio: fiabilidad (capacidad de ejecutar el servicio prometido de forma "
    "precisa y confiable), capacidad de respuesta (disposición para ayudar a los usuarios y proveer un servicio "
    "pronto), seguridad (conocimiento y veracidad transmitida), empatía y elementos tangibles. En los servicios de "
    "soporte de TI institucional, la fiabilidad de la información normativa y la capacidad de respuesta oportuna "
    "constituyen determinantes directos de la confianza comunitaria."
)
NEW_2214_P1 = (
    "La calidad del servicio en las operaciones de soporte tecnológico universitario depende de la correspondencia "
    "entre las expectativas de los usuarios finales y el desempeño efectivamente percibido en cada interacción. En el "
    "dominio específico de los servicios asistidos por chatbots, Promsiri et al. (2025) operacionalizan la calidad del "
    "servicio a través de cinco dimensiones fundamentales: tangibilidad (diseño y presentación profesional de la "
    "interfaz), fiabilidad (entrega consistente de información correcta y libre de errores), capacidad de respuesta "
    "(prontitud, pertinencia y adaptabilidad ante consultas diversas), seguridad (confianza derivada de respuestas "
    "precisas y fundamentadas) y empatía (atención personalizada a las necesidades del usuario). Complementariamente, "
    "su evaluación empírica sobre usuarios de chatbots para obtención de información y reporte de incidencias "
    "demostró que la calidad del servicio (β = 0,546; p < 0,001) y la calidad de la información (β = 0,320; p < 0,001) "
    "explican conjuntamente el 61,6% de la varianza en la satisfacción del usuario, resultados convergentes con "
    "Gelibolu (2026) respecto al papel crítico de la confiabilidad informativa en entornos universitarios."
)

OLD_2214_SENT = (
    "Como demostraron empíricamente Noguchi et al. (2016), la variabilidad e indeterminación en la longitud del tiempo "
    "de espera degradan significativamente la satisfacción global del usuario respecto a la operación completa del servicio."
)
NEW_2214_SENT = (
    "En el ámbito de asistentes conversacionales, Promsiri et al. (2025) identificaron la prontitud de respuesta "
    "durante la interacción (media de 4,01) y la entrega oportuna de información cuando se necesita (media de 3,79) "
    "como los factores más influyentes en la satisfacción, en convergencia con Yu et al. (2024), quienes confirmaron "
    "que la eficiencia temporal impulsa fuertemente la utilidad percibida (β = 0,951; p < 0,001) y esta a su vez la "
    "satisfacción estudiantil (β = 0,732; p < 0,001)."
)

OLD_231_TAIL = "y dimensiones de calidad percibida del servicio (Parasuraman et al., 1988)."
NEW_231_TAIL = (
    "y dimensiones de calidad del servicio y de la información en asistentes conversacionales "
    "(Gelibolu, 2026; Promsiri et al., 2025)."
)

OLD_232_TAIL = "y la encuesta de satisfacción del usuario final (Winkler et al., 2020)."
NEW_232_TAIL = (
    "y la encuesta de satisfacción del usuario final adaptada de instrumentos validados en educación superior "
    "(Gelibolu, 2026; Yu et al., 2024)."
)

OLD_TABLA_INSTR = "Encuesta de satisfacción del usuario final (Winkler et al., 2020)"
NEW_TABLA_INSTR = (
    "Encuesta de satisfacción del usuario final adaptada de escalas validadas en educación superior "
    "(Gelibolu, 2026; Yu et al., 2024)"
)

OLD_TABLA_FUENTE_BODY = (
    "Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Serrano et al. (2021) y Zheng et al. (2023)."
)
NEW_TABLA_FUENTE_BODY = (
    "Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Gelibolu (2026), "
    "Serrano et al. (2021), Yu et al. (2024) y Zheng et al. (2023)."
)

DELETE_REF_PREFIXES = ("Meuter, M. L.", "Noguchi, O.", "Parasuraman, A.")

NEW_REFERENCES_3 = [
    (
        "Gelibolu, M. F. (2026). Determinants and impact of AI-based chatbot adoption in higher education: "
        "A TAM–ISSM perspective. *SAGE Open*, 16(4), 1–21. https://doi.org/10.1177/21582440261495170"
    ),
    (
        "Promsiri, T., Wuittipappinyo, N., & Keerativutisest, V. (2025). Enhancing chatbot service user satisfaction. "
        "*TEM Journal*, 14(1), 216–225. https://doi.org/10.18421/TEM141-20"
    ),
    (
        "Yu, C., Yan, J., & Cai, N. (2024). ChatGPT in higher education: Factors influencing ChatGPT user satisfaction "
        "and continued use intention. *Frontiers in Education*, 9, Artículo 1354929. https://doi.org/10.3389/feduc.2024.1354929"
    ),
]


def sort_key(text: str) -> str:
    """Normaliza acentos y puntuación para ordenamiento alfabético APA 7."""
    plain = text.replace("*", "")
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


def get_bookmarks(p) -> list[str]:
    return [b.attrib.get(f"{{{W_NS}}}name") for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0) -> None:
    """Analiza **negrita** y *cursiva* y añade runs en Times New Roman."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", md_text)
    for tok in tokens:
        if not tok:
            continue
        is_bold = False
        is_italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**"):
            content = tok[2:-2]
            is_bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            content = tok[1:-1]
            is_italic = True
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_bold:
            r.bold = True
        if is_italic:
            r.italic = True


def extract_docx_ref_paras(doc: docx.Document) -> list:
    refs = []
    in_refs = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            in_refs = True
            continue
        if in_refs:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                refs.append(p)
    return refs


def replace_in_single_run(p, old: str, new: str, label: str) -> None:
    replaced = False
    for r in p.runs:
        if old in r.text:
            assert not replaced, f"Coincidencia múltiple inesperada en {label}"
            r.text = r.text.replace(old, new)
            replaced = True
    assert replaced, f"No se encontró '{old[:50]}...' en runs de {label}"


def apply_to_docx(docx_path: Path) -> tuple[list[str], str, list[str]]:
    print(f"[DOCX] Cargando {docx_path}...")
    doc = docx.Document(str(docx_path))

    # Capturar snapshots previos
    orig_ref_paras = extract_docx_ref_paras(doc)
    orig_ref_texts = [p.text.strip() for p in orig_ref_paras]
    assert len(orig_ref_texts) == 87, f"Esperadas 87 referencias previas, encontradas {len(orig_ref_texts)}"
    orig_kept_refs = [t for t in orig_ref_texts if not t.startswith(DELETE_REF_PREFIXES)]
    assert len(orig_kept_refs) == 84, f"Esperadas 84 referencias conservadas, encontradas {len(orig_kept_refs)}"

    winkler_212_before = next(p.text for p in doc.paragraphs if p.text.startswith("Winkler et al. (2020)"))
    servqual_211_before = [
        p.text
        for p in doc.paragraphs
        if "SERVQUAL" in p.text and any(p.text.startswith(k) for k in ("Lopez y Segura", "Quispe (2024)", "Vallejos (2023)"))
    ]
    assert len(servqual_211_before) == 3, "Deben existir los 3 antecedentes con SERVQUAL en 2.1.1"

    # 1. Sección 1.1
    p_11 = next((p for p in doc.paragraphs if OLD_11_SENT in p.text), None)
    assert p_11 is not None, "No se encontró párrafo objetivo en 1.1"
    replace_in_single_run(p_11, OLD_11_SENT, NEW_11_SENT, "1.1")

    # 2. Sección 1.5
    p_15 = next((p for p in doc.paragraphs if OLD_15_CITE in p.text), None)
    assert p_15 is not None, "No se encontró párrafo objetivo en 1.5"
    replace_in_single_run(p_15, OLD_15_CITE, NEW_15_CITE, "1.5")

    # 3. Sección 2.2.1.3 P1
    p_2213 = next((p for p in doc.paragraphs if "Meuter et al. (2000)" in p.text), None)
    assert p_2213 is not None, "No se encontró párrafo de Meuter et al. (2000) en 2.2.1.3"
    assert not get_bookmarks(p_2213)
    p_2213.text = ""
    p_2213.style = doc.styles["Normal"]
    p_2213.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_2213.paragraph_format.line_spacing = 1.5
    p_2213.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_2213, NEW_2213_P1, font_size_pt=12.0)

    # 4. Sección 2.2.1.4 P1
    p_2214_1 = next((p for p in doc.paragraphs if "Parasuraman et al. (1988)" in p.text and "SERVQUAL" in p.text), None)
    assert p_2214_1 is not None, "No se encontró párrafo de Parasuraman et al. (1988) en 2.2.1.4"
    assert not get_bookmarks(p_2214_1)
    p_2214_1.text = ""
    p_2214_1.style = doc.styles["Normal"]
    p_2214_1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_2214_1.paragraph_format.line_spacing = 1.5
    p_2214_1.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_2214_1, NEW_2214_P1, font_size_pt=12.0)

    # 5. Sección 2.2.1.4 P2 (preservar cursivas de First Response Time y Mean Time to Resolve)
    p_2214_2 = next((p for p in doc.paragraphs if OLD_2214_SENT in p.text), None)
    assert p_2214_2 is not None, "No se encontró párrafo de Noguchi/ITIL 4 en 2.2.1.4"
    replace_in_single_run(p_2214_2, OLD_2214_SENT, NEW_2214_SENT, "2.2.1.4 P2")

    # 6. Sección 2.3.1 (Variable Dependiente, preservar primer run en negrita)
    p_231 = next((p for p in doc.paragraphs if OLD_231_TAIL in p.text), None)
    assert p_231 is not None, "No se encontró párrafo objetivo en 2.3.1"
    replace_in_single_run(p_231, OLD_231_TAIL, NEW_231_TAIL, "2.3.1")

    # 7. Sección 2.3.2 (Punto 4, preservar cursivas de las dimensiones)
    p_232 = next((p for p in doc.paragraphs if OLD_232_TAIL in p.text), None)
    assert p_232 is not None, "No se encontró párrafo objetivo en 2.3.2"
    replace_in_single_run(p_232, OLD_232_TAIL, NEW_232_TAIL, "2.3.2")

    # 8a. Tabla 1 fila 5 col Instrumentos (preservar Times New Roman 10 pt)
    cell_t1 = doc.tables[0].rows[5].cells[4]
    assert OLD_TABLA_INSTR in cell_t1.text, "No se encontró mención a Winkler et al. (2020) en Tabla 1"
    replace_in_single_run(cell_t1.paragraphs[0], OLD_TABLA_INSTR, NEW_TABLA_INSTR, "Tabla 1 R5C4")

    # 8b. Nota Fuente debajo de Tabla 1 (preservar run en cursiva 'Fuente:')
    p_fuente = next((p for p in doc.paragraphs if OLD_TABLA_FUENTE_BODY in p.text), None)
    assert p_fuente is not None, "No se encontró nota Fuente debajo de Tabla 1"
    replace_in_single_run(p_fuente, OLD_TABLA_FUENTE_BODY, NEW_TABLA_FUENTE_BODY, "Fuente Tabla 1")

    # 9. Sección 8. REFERENCIAS: eliminar 3 obsoletas/cerradas e insertar 3 nuevas en orden alfabético
    to_remove = [p for p in orig_ref_paras if p.text.strip().startswith(DELETE_REF_PREFIXES)]
    assert len(to_remove) == 3, f"Esperadas 3 referencias a eliminar, encontradas {len(to_remove)}"
    kept_ref_paras = [p for p in orig_ref_paras if not p.text.strip().startswith(DELETE_REF_PREFIXES)]
    for rp in to_remove:
        rp._element.getparent().remove(rp._element)

    ordered_ref_items: list[tuple[str, object]] = [(sort_key(p.text.strip()), p._p) for p in kept_ref_paras]
    assert len(ordered_ref_items) == 84

    for new_ref_md in sorted(NEW_REFERENCES_3, key=sort_key):
        new_p = doc.add_paragraph()
        new_p.style = doc.styles["Normal"]
        new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        new_p.paragraph_format.line_spacing = 1.5
        new_p.paragraph_format.space_after = Pt(6)
        new_p.paragraph_format.left_indent = Cm(1.27)
        new_p.paragraph_format.first_line_indent = Cm(-1.27)
        add_formatted_runs(new_p, new_ref_md, font_size_pt=12.0)

        new_sk = sort_key(new_ref_md)
        insert_idx = len(ordered_ref_items)
        for idx, (existing_sk, _) in enumerate(ordered_ref_items):
            if new_sk < existing_sk:
                insert_idx = idx
                break

        if insert_idx == len(ordered_ref_items):
            ordered_ref_items[-1][1].addnext(new_p._p)
        else:
            ordered_ref_items[insert_idx][1].addprevious(new_p._p)

        ordered_ref_items.insert(insert_idx, (new_sk, new_p._p))

    try:
        dual_save(doc, DOCUMENT_DEFAULT_NAME)
    except PermissionError as exc:
        print(f"\n[BLOQUEO] No se pudo guardar {docx_path} ({exc}). Cierra Microsoft Word y reintenta.")
        sys.exit(2)

    return orig_kept_refs, winkler_212_before, servqual_211_before


def apply_to_markdown(md_path: Path, expected_docx_refs: list[str]) -> None:
    print(f"[MD] Cargando {md_path}...")
    content = md_path.read_text(encoding="utf-8")

    replacements = [
        (OLD_11_SENT, NEW_11_SENT, "1.1"),
        (OLD_15_CITE, NEW_15_CITE, "1.5"),
        (OLD_2213_P1, NEW_2213_P1, "2.2.1.3"),
        (OLD_2214_P1, NEW_2214_P1, "2.2.1.4 P1"),
        (OLD_2214_SENT, NEW_2214_SENT, "2.2.1.4 P2"),
        (OLD_231_TAIL, NEW_231_TAIL, "2.3.1"),
        (OLD_232_TAIL, NEW_232_TAIL, "2.3.2"),
        (OLD_TABLA_INSTR, NEW_TABLA_INSTR, "Tabla 1"),
        (OLD_TABLA_FUENTE_BODY, NEW_TABLA_FUENTE_BODY, "Fuente Tabla 1"),
    ]
    for old_s, new_s, label in replacements:
        cnt = content.count(old_s)
        assert cnt == 1, f"Se esperaba exactamente 1 ocurrencia en '{label}', encontradas {cnt}"
        content = content.replace(old_s, new_s, 1)

    # Sección 8. REFERENCIAS
    ref_sec_pat = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m_ref = re.search(ref_sec_pat, content, flags=re.DOTALL)
    assert m_ref is not None, "No se encontró '# 8. REFERENCIAS' en TESIS.md"
    orig_md_refs = [x.strip() for x in m_ref.group(2).strip().split("\n\n") if x.strip()]
    assert len(orig_md_refs) == 87, f"Esperadas 87 refs en TESIS.md, hay {len(orig_md_refs)}"

    kept_md_refs = [r for r in orig_md_refs if not r.startswith(DELETE_REF_PREFIXES)]
    assert len(kept_md_refs) == 84

    merged = list(kept_md_refs)
    for new_ref in sorted(NEW_REFERENCES_3, key=sort_key):
        sk = sort_key(new_ref)
        ins_at = len(merged)
        for k, cur in enumerate(merged):
            if sk < sort_key(cur):
                ins_at = k
                break
        merged.insert(ins_at, new_ref)

    assert len(merged) == 87
    assert merged == sorted(merged, key=sort_key), "Referencias MD desordenadas"
    assert [x.replace("*", "") for x in merged] == expected_docx_refs, "Desajuste entre referencias MD y DOCX"

    content = content[: m_ref.start(2)] + "\n\n".join(merged) + "\n" + content[m_ref.end(2) :]

    with open(md_path, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(content)
    print(f"[MD] Guardado actualizado: {md_path}")


def verify_all(
    docx_path: Path,
    md_path: Path,
    orig_kept_refs: list[str],
    winkler_212_before: str,
    servqual_211_before: list[str],
) -> list[str]:
    print("\n[VERIFY] Recargando y verificando DOCX y TESIS.md desde disco...")
    vdoc = docx.Document(str(docx_path))

    all_docx_text = "\n".join(p.text for p in vdoc.paragraphs) + "\n" + "\n".join(
        c.text for t in vdoc.tables for row in t.rows for c in row.cells
    )
    for forbidden in ("Meuter", "Noguchi", "Parasuraman"):
        assert forbidden not in all_docx_text, f"Término residual '{forbidden}' encontrado en DOCX"

    # Verificar Winkler solo en 2.1.2 y 8. REFERENCIAS
    winkler_p_hits = [p.text for p in vdoc.paragraphs if "Winkler" in p.text]
    assert len(winkler_p_hits) == 2, f"Winkler debería aparecer en 2 párrafos del DOCX (2.1.2 y Refs), hay {len(winkler_p_hits)}"
    assert winkler_p_hits[0] == winkler_212_before
    assert winkler_p_hits[1].startswith("Winkler, R., Hobert, S.")
    assert "Winkler" not in vdoc.tables[0].rows[5].cells[4].text

    # Verificar SERVQUAL intacto en los 3 antecedentes de 2.1.1
    for prev in servqual_211_before:
        assert any(p.text == prev for p in vdoc.paragraphs), "Se alteró un antecedente con SERVQUAL en 2.1.1"

    # Verificar marcador _Toc246085174 y anchos de Tabla 1 + fuente 10 pt en T0 R5 C4
    p_h = next(p for p in vdoc.paragraphs if "Tabla 1: Operacionalización de variables del proyecto" in p.text and p.style.name == "Heading 3")
    assert "_Toc246085174" in get_bookmarks(p_h)
    grid_ws = [c.get(qn("w:w")) for c in vdoc.tables[0]._tbl.tblGrid.findall(qn("w:gridCol"))]
    assert grid_ws == ["1474", "1361", "2154", "1587", "1928"]
    c_r5c4 = vdoc.tables[0].rows[5].cells[4]
    assert NEW_TABLA_INSTR in c_r5c4.text
    assert any(r.font.size == Pt(10) and r.font.name == "Times New Roman" for r in c_r5c4.paragraphs[0].runs)

    # Verificar referencias finales en DOCX (87, orden APA 7, 84 previas idénticas, formato sangría francesa + cursivas)
    final_ref_paras = extract_docx_ref_paras(vdoc)
    final_ref_texts = [p.text.strip() for p in final_ref_paras]
    assert len(final_ref_texts) == 87, f"Esperadas 87 refs en DOCX, hay {len(final_ref_texts)}"
    assert final_ref_texts == sorted(final_ref_texts, key=sort_key), "Referencias DOCX desordenadas"
    for kept in orig_kept_refs:
        assert kept in final_ref_texts, f"Referencia conservada alterada: {kept!r}"
    for new_md, journal in [
        ("Gelibolu, M. F. (2026).", "SAGE Open"),
        ("Promsiri, T., Wuittipappinyo, N., & Keerativutisest, V. (2025).", "TEM Journal"),
        ("Yu, C., Yan, J., & Cai, N. (2024).", "Frontiers in Education"),
    ]:
        rp = next((p for p in final_ref_paras if p.text.startswith(new_md)), None)
        assert rp is not None, f"Falta referencia nueva en DOCX: {new_md}"
        assert rp.paragraph_format.left_indent == Cm(1.27)
        assert rp.paragraph_format.first_line_indent == Cm(-1.27)
        assert any(r.text == journal and r.italic is True for r in rp.runs), f"Falta cursiva en revista {journal}"

    # Verificar TESIS.md
    vmd = md_path.read_text(encoding="utf-8")
    for forbidden in ("Meuter", "Noguchi", "Parasuraman"):
        assert forbidden not in vmd, f"Término residual '{forbidden}' encontrado en TESIS.md"
    assert vmd.count("Winkler") == 2, "Winkler debe aparecer exactamente 2 veces en TESIS.md (2.1.2 y Refs)"
    for term in ("Gelibolu", "Promsiri", "Yu et al."):
        assert term in vmd
    assert NEW_TABLA_INSTR in vmd

    print(
        "  [OK] Verificación completada:\n"
        "       - Punto 4 subsanado en 2.3.2 y Tabla 1 (Winkler 2020 conservado intacto en 2.1.2 y Refs).\n"
        "       - Meuter (2000), Parasuraman (1988) y Noguchi (2016) reemplazados por Gelibolu (2026), Promsiri et al. (2025) y Yu et al. (2024).\n"
        "       - 84 referencias conservadas 100% idénticas (total = 87, orden APA 7 estricto, sangría francesa y cursivas)."
    )
    return final_ref_texts


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)

    try:
        backup = create_backup(ws_docx)
        print(f"[BACKUP] Respaldo previo creado en: {backup}")
    except PermissionError as exc:
        print(f"[BLOQUEO] El archivo {ws_docx} está bloqueado ({exc}). Cierra Microsoft Word.")
        sys.exit(2)

    orig_kept_refs, winkler_212_before, servqual_211_before = apply_to_docx(ws_docx)
    vdoc_after = docx.Document(str(ws_docx))
    expected_docx_refs = [p.text.strip() for p in extract_docx_ref_paras(vdoc_after)]
    apply_to_markdown(ws_md, expected_docx_refs)
    verify_all(ws_docx, ws_md, orig_kept_refs, winkler_212_before, servqual_211_before)


if __name__ == "__main__":
    main()
