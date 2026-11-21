"""
Inserta la subsección 2.2.4.8 (CRISP-DM / CRISP-ML(Q) y Kanban) al final de 2.2.4, antes de 2.3,
en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md, actualiza la caché del TOC
y añade en modo solo-inserción alfabética 5 referencias Open Access (87 -> 92).
"""

from __future__ import annotations

import copy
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

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

TITLE_2248 = "2.2.4.8. Marcos metodológicos de proceso y gestión ágil (CRISP-DM / CRISP-ML(Q) y Kanban)"
BM_NAME = "_Toc246085170_8"
TOC_PAGE = "49"

PARAS_2248 = [
    (
        "El desarrollo de aplicaciones basadas en aprendizaje automático e inteligencia artificial conversacional supera "
        "el alcance de los ciclos de vida tradicionales de ingeniería de software debido a la dependencia central de los "
        "datos, la naturaleza experimental del modelado y la degradación potencial del desempeño en entornos dinámicos "
        "(Crespí et al., 2025). Aunque el estándar de facto CRISP-DM (*Cross-Industry Standard Process for Data Mining*) "
        "consolidó una estructura iterativa no lineal en seis fases (comprensión del negocio, comprensión de los datos, "
        "preparación de los datos, modelado, evaluación y despliegue), fue concebido originalmente para proyectos de "
        "minería de datos y carece de mecanismos explícitos de aseguramiento continuo de la calidad y mantenimiento en "
        "producción (Crespí et al., 2025; Studer et al., 2021). Para subsanar estas limitaciones, Studer et al. (2021) "
        "formularon CRISP-ML(Q) (*Cross-Industry Standard Process for Machine Learning with Quality Assurance*), modelo "
        "neutral respecto a la industria y la aplicación que introduce dos transformaciones estructurales clave: la "
        "integración de la comprensión del negocio y de los datos en una fase inicial unificada dada su estrecha "
        "interdependencia sobre la factibilidad del proyecto, así como la incorporación de una sexta fase dedicada al "
        "monitoreo y mantenimiento continuo del modelo desplegado."
    ),
    (
        "Un aporte central de CRISP-ML(Q) consiste en integrar de forma transversal una metodología de aseguramiento de "
        "calidad (QA) basada en la identificación de riesgos y en criterios de éxito definidos desde la comprensión del "
        "negocio para cada tarea del ciclo de vida (Studer et al., 2021). Este rigor metodológico abarca la verificación "
        "de la calidad de los datos, la reproducibilidad de métodos y resultados durante el modelado, la evaluación "
        "sobre conjuntos de prueba independientes y el monitoreo posterior al despliegue para mitigar la degradación del "
        "desempeño (Crespí et al., 2025; Studer et al., 2021). Complementariamente, en coherencia con el enfoque de "
        "inteligencia artificial eficiente (*Green AI*; Schwartz et al., 2020), Garg y Mittal (2026) extendieron este "
        "marco hacia CRISP-ML(QS) (*Quality and Sustainability assurance*) tras una revisión sistemática de 171 estudios, "
        "promoviendo un ciclo de desarrollo consciente del consumo energético mediante conjuntos de datos más pequeños, "
        "modelos compactos obtenidos por cuantización y estrategias de contenerización con despliegue cercano a la fuente "
        "de datos. Esta base metodológica fundamenta formalmente la adaptación iterativa aplicada al desarrollo y "
        "evaluación comparativa del presente asistente conversacional."
    ),
    (
        "Mientras CRISP-ML(Q) gobierna la secuencia macro de fases científicas y sus controles de calidad, la ejecución "
        "operativa diaria de las tareas de ingeniería de software, preparación documental e integración web requiere un "
        "marco ágil adaptable a la incertidumbre técnica propia de los sistemas de inteligencia artificial (Crespí et al., "
        "2025). En este sentido, el método ágil Kanban proporciona una estrategia de gestión de flujo orientada a optimizar "
        "la entrega continua de valor mediante la visualización explícita del trabajo en tableros de estado, la definición "
        "formal del flujo de trabajo (*Definition of Workflow*) y el control explícito del trabajo en curso (*Work in "
        "Progress*, WIP), que configura un sistema de arrastre (*pull system*) para prevenir sobrecargas y cuellos de "
        "botella (Coleman & Vacanti, 2025). Asimismo, la literatura de ingeniería de software respalda que el monitoreo "
        "continuo del flujo y la limitación del WIP favorecen el enfoque técnico, la detección temprana de bloqueos y la "
        "adaptabilidad iterativa sin la rigidez de iteraciones de duración fija (Alaidaros et al., 2021), práctica ya "
        "adoptada en el desarrollo de chatbots universitarios a nivel nacional (Lopez & Segura, 2023; Veliz & Velásquez, 2024)."
    ),
]

NEW_REFS = [
    "Alaidaros, H., Omar, M., & Romli, R. (2021). The state of the art of agile Kanban method: Challenges and opportunities. *Independent Journal of Management & Production*, 12(8), 2535–2550. https://doi.org/10.14807/ijmp.v12i8.1482",
    "Coleman, J., & Vacanti, D. (2025). *The Kanban guide*. KanbanGuides.org. https://kanbanguides.org/the-kanban-guide/2025.5/",
    "Crespí, A., Mesquida, A.-L., Monserrat, M., & Mas, A. (2025). Lifecycle models in machine learning development. *Expert Systems*, 42(4), Artículo e70029. https://doi.org/10.1111/exsy.70029",
    "Garg, S., & Mittal, G. (2026). CRISP-ML(QS): Embedding sustainability in AI-ML development lifecycle. *International Journal of Mathematical, Engineering and Management Sciences*, 11(5), 2079–2104. https://doi.org/10.33889/IJMEMS.2026.11.5.083",
    "Studer, S., Bui, T. B., Drescher, C., Hanuschkin, A., Winkler, L., Peters, S., & Müller, K.-R. (2021). Towards CRISP-ML(Q): A machine learning process model with quality assurance methodology. *Machine Learning and Knowledge Extraction*, 3(2), 392–413. https://doi.org/10.3390/make3020020",
]


def sort_key(text: str) -> str:
    plain = text.replace("*", "")
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0) -> None:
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


def bookmarks(p) -> list[str]:
    return [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def ref_paras(doc) -> list:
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


def apply_docx(path: Path) -> list[str]:
    doc = docx.Document(str(path))
    orig_refs = [p.text.strip() for p in ref_paras(doc)]
    assert len(orig_refs) == 87, len(orig_refs)
    assert not any(TITLE_2248 in p.text for p in doc.paragraphs), "2.2.4.8 ya existe"

    p_23 = next(p for p in doc.paragraphs if p.style.name == "Heading 2" and p.text.strip() == "2.3. Operacionalización de variables")
    assert "_Toc246085171" in bookmarks(p_23)

    # Encabezado Heading 4 con marcador nuevo
    bm_id = max(int(b.get(qn("w:id"))) for b in doc.element.body.iter(qn("w:bookmarkStart"))) + 1
    p_h = p_23.insert_paragraph_before("")
    p_h.style = doc.styles["Heading 4"]
    bs = OxmlElement("w:bookmarkStart")
    bs.set(qn("w:id"), str(bm_id))
    bs.set(qn("w:name"), BM_NAME)
    p_h._p.append(bs)
    p_h.add_run(TITLE_2248)
    be = OxmlElement("w:bookmarkEnd")
    be.set(qn("w:id"), str(bm_id))
    p_h._p.append(be)

    for para in PARAS_2248:
        np_ = p_23.insert_paragraph_before("")
        np_.style = doc.styles["Normal"]
        np_.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        np_.paragraph_format.line_spacing = 1.5
        np_.paragraph_format.space_after = Pt(6)
        add_formatted_runs(np_, para)

    # Caché SDT del TOC
    sdt = doc.element.body.findall(f".//{{{W_NS}}}sdt")[0]
    p_sdt = next(sp for sp in sdt.iter(qn("w:p")) if any((t.text or "").startswith("2.2.4.7.") for t in sp.iter(qn("w:t"))))
    new_sp = copy.deepcopy(p_sdt)
    for hl in new_sp.iter(qn("w:hyperlink")):
        hl.set(qn("w:anchor"), BM_NAME)
    for it in new_sp.iter(qn("w:instrText")):
        it.text = f" PAGEREF {BM_NAME} \\h "
    for t in new_sp.iter(qn("w:t")):
        if (t.text or "").startswith("2.2.4.7."):
            t.text = TITLE_2248
        elif (t.text or "").strip().isdigit():
            t.text = TOC_PAGE
    p_sdt.addnext(new_sp)

    # Referencias: solo inserción alfabética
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


def apply_md(path: Path, docx_refs: list[str]) -> None:
    c = path.read_text(encoding="utf-8")
    toc_anchor = "| 2.3. Operacionalización de variables | 35 |"
    assert c.count(toc_anchor) == 1
    c = c.replace(toc_anchor, f"| {TITLE_2248} | 35 |\n{toc_anchor}")

    body_anchor = "\n## 2.3. Operacionalización de variables\n"
    assert c.count(body_anchor) == 1
    block = f"\n#### {TITLE_2248}\n\n" + "\n\n".join(PARAS_2248) + "\n"
    c = c.replace(body_anchor, block + body_anchor)

    pat = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m = re.search(pat, c, flags=re.DOTALL)
    refs = [x.strip() for x in m.group(2).strip().split("\n\n") if x.strip()]
    assert len(refs) == 87
    merged = list(refs)
    for ref in sorted(NEW_REFS, key=sort_key):
        sk = sort_key(ref)
        idx = next((i for i, cur in enumerate(merged) if sk < sort_key(cur)), len(merged))
        merged.insert(idx, ref)
    assert [x.replace("*", "") for x in merged] == docx_refs, "Desajuste MD vs DOCX"
    c = c[: m.start(2)] + "\n\n".join(merged) + "\n" + c[m.end(2):]
    with open(path, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(c)


def verify(docx_path: Path, md_path: Path, orig_refs: list[str]) -> None:
    d = docx.Document(str(docx_path))
    heads = [p for p in d.paragraphs if p.text == TITLE_2248]
    assert len(heads) == 1 and heads[0].style.name == "Heading 4" and BM_NAME in bookmarks(heads[0])
    for name in ("_Toc246085170", "_Toc246085171", "_Toc246085174"):
        assert any(name in bookmarks(p) for p in d.paragraphs), f"Falta marcador {name}"
    sdt = d.element.body.findall(f".//{{{W_NS}}}sdt")[0]
    sdt_txt = [t.text for t in sdt.iter(qn("w:t"))]
    assert sdt_txt.count(TITLE_2248) == 1
    assert any(BM_NAME in (it.text or "") for it in sdt.iter(qn("w:instrText")))
    idx_h = d.paragraphs.index(heads[0]) if False else [i for i, p in enumerate(d.paragraphs) if p.text == TITLE_2248][0]
    assert d.paragraphs[idx_h + 4].text == "2.3. Operacionalización de variables"

    final = [p.text.strip() for p in ref_paras(d)]
    assert len(final) == 92 and final == sorted(final, key=sort_key)
    for r in orig_refs:
        assert r in final, f"Ref alterada: {r[:60]}"
    for p in ref_paras(d):
        if p.text.startswith(("Alaidaros", "Coleman", "Crespí", "Garg", "Studer")):
            assert p.paragraph_format.left_indent == Cm(1.27)
            assert any(r.italic for r in p.runs)

    md = md_path.read_text(encoding="utf-8")
    assert md.count(TITLE_2248) == 2
    print("[OK] 2.2.4.8 insertada (Heading 4 + 3 párrafos + TOC), marcadores intactos, 92 referencias (87 previas idénticas).")


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    try:
        create_backup(ws_docx)
    except PermissionError as exc:
        print(f"[BLOQUEO] Cierra Microsoft Word: {exc}")
        sys.exit(2)
    orig = apply_docx(ws_docx)
    docx_refs = [p.text.strip() for p in ref_paras(docx.Document(str(ws_docx)))]
    apply_md(ws_md, docx_refs)
    verify(ws_docx, ws_md, orig)


if __name__ == "__main__":
    main()
