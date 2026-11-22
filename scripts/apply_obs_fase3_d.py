"""Subsanación final de observaciones editoriales y de rigor metodológico (Fase 3-D).

Aplica en forma sincronizada sobre .docx (OneDrive + workspace) y TESIS.md:
- Obs. 10: Reincrusta las Figuras 8, 9, 10 y 11 regeneradas a 300 DPI con coma decimal.
- Obs. 11a: Normaliza `Gu et al. (2026)` en 8. REFERENCIAS -> `7(6), Artículo 101253.`.
- Obs. 11b: Formatea etiquetas literales en 4.5.2 -> `(«Vista Previa», «Confirmar Matrícula»)`.
- Obs. 5: Atribuye la rúbrica C/P/I en 4.5.1 a Fawcett (2006) y Zheng et al. (2023), dejando a
  Anaya y Rodríguez (2026) únicamente como referente regional de contraste.
- Obs. 6: Elimina `(Google, 2026)` fuera de lugar en el primer párrafo de 4.1.1.
- Obs. 7: Agrega citas de Kumar et al. (2026) y Majri (2026) en 4.3, 4.3.1 y 4.3.2, y precisa
  la readaptación terminológica de Sipán-STAIR en 4.3.
- Obs. 8: Sustituye `contrastación experimental intra-sujeto` por `contrastación experimental pareada`
  en 3.1.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "figures"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

FIG_REPLACEMENTS: list[tuple[str, str]] = [
    ("Figura 8", "figura_8_exactitud_comparada_t4.png"),
    ("Figura 9", "figura_9_latencia_boxplots_t4.png"),
    ("Figura 10", "figura_10_jev_exactitud.png"),
    ("Figura 11", "figura_11_jev_calidad_tecnica.png"),
]

# Reemplazos de texto (old_fragment, new_fragment) idénticos para .docx y TESIS.md
SHARED_TEXT_REPLACEMENTS: list[tuple[str, str, str]] = [
    (
        "Obs. 8 (3.1 pareada)",
        "contrastación experimental intra-sujeto sobre el mismo banco de pruebas ciego de 50 casos",
        "contrastación experimental pareada sobre el mismo banco de pruebas ciego de 50 casos",
    ),
    (
        "Obs. 6 (4.1.1 quitar Google 2026 P1)",
        "de documentación binaria vigente en el periodo 2020–2026 (Google, 2026).",
        "de documentación binaria vigente en el periodo 2020–2026.",
    ),
    (
        "Obs. 7a (4.3 aclaración STAIR + Kumar/Majri)",
        "), formulada sobre los principios de Generación Aumentada por Recuperación (RAG) modular y consciente de estructura propuestos en la literatura actual (Gao et al., 2023; Lewis et al., 2020; Zhao et al., 2024).",
        ", readaptación terminológica propia derivada del marco STAIR de Kumar et al., 2026), formulada sobre los principios de Generación Aumentada por Recuperación (RAG) modular y consciente de estructura propuestos en la literatura actual (Gao et al., 2023; Kumar et al., 2026; Lewis et al., 2020; Majri, 2026; Zhao et al., 2024).",
    ),
    (
        "Obs. 7b (4.3.1 Kumar/Majri)",
        "que conserva identificadores numéricos y páginas de referencia (ver arquitectura general en Gao et al., 2023).",
        "que conserva identificadores numéricos y páginas de referencia (ver arquitectura general en Gao et al., 2023; Kumar et al., 2026; Majri, 2026).",
    ),
    (
        "Obs. 7c (4.3.2 P1 Kumar/Majri)",
        "mediante poda en memoria ejecutada por routeQueryToToCBranches (Gao et al., 2023).",
        "mediante poda en memoria ejecutada por routeQueryToToCBranches (Gao et al., 2023; Kumar et al., 2026; Majri, 2026).",
    ),
    (
        "Obs. 7d (4.3.2 P2 Kumar/Majri)",
        "acotando el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Zhao et al., 2024).",
        "acotando el espacio de búsqueda previo al cálculo vectorial (Gao et al., 2023; Kumar et al., 2026; Majri, 2026; Zhao et al., 2024).",
    ),
    (
        "Obs. 5 (4.5.1 rúbrica Fawcett/Zheng + Anaya referente)",
        "Siguiendo la rúbrica de calificación ternaria aplicada en el antecedente regional de referencia (Anaya & Rodríguez, 2026), cada salida recibió la etiqueta Correcta",
        "Siguiendo la rúbrica de calificación ternaria sustentada en Fawcett (2006) y Zheng et al. (2023), considerando a Anaya y Rodríguez (2026) únicamente como referente regional de contraste frente a documentación institucional oficial, cada salida recibió la etiqueta Correcta",
    ),
    (
        "Obs. 11a (8. Referencias Gu et al.)",
        ", 7(6), 101253. https://doi.org/10.1016/j.xinn.2025.101253",
        ", 7(6), Artículo 101253. https://doi.org/10.1016/j.xinn.2025.101253",
    ),
]


def _replace_in_para_preserve_runs(p, old: str, new: str) -> bool:
    """Reemplaza `old` por `new` dentro de los runs existentes preservando formatos XML."""
    full_text = p.text
    idx = full_text.find(old)
    if idx == -1:
        return False

    runs = list(p.runs)
    pos = 0
    spans: list[tuple[int, int, int]] = []
    for r_idx, r in enumerate(runs):
        r_len = len(r.text)
        spans.append((r_idx, pos, pos + r_len))
        pos += r_len

    end_target = idx + len(old)
    start_run = next(i for i, s, e in spans if s <= idx < e)
    end_run = next(i for i, s, e in spans if s < end_target <= e)

    start_off = idx - spans[start_run][1]
    end_off = end_target - spans[end_run][1]

    prefix = runs[start_run].text[:start_off]
    suffix = runs[end_run].text[end_off:]
    runs[start_run].text = prefix + new + suffix
    for k in range(start_run + 1, end_run + 1):
        runs[k].text = ""
    return True


def _reembed_figure(doc: docx.Document, fig_label: str, png_name: str) -> None:
    """Reemplaza la imagen PNG de `fig_label` manteniendo título, nota y marcador."""
    png_path = FIG_DIR / png_name
    assert png_path.exists(), f"Falta imagen PNG: {png_path}"

    idx = next(
        (i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == fig_label),
        None,
    )
    assert idx is not None, f"No se encontró etiqueta '{fig_label}' en .docx"

    p_img = doc.paragraphs[idx + 2]
    drawings = p_img._p.findall(f".//{{{W_NS}}}drawing")
    assert drawings, f"El párrafo '{fig_label}' (+2) no contiene w:drawing existente"

    p_pr = p_img._p.find(qn("w:pPr"))
    for child in list(p_img._p):
        if child is not p_pr:
            p_img._p.remove(child)

    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(png_path), width=Cm(14.2))
    print(f"[IMG DOCX] {fig_label} <- {png_name} (14,2 cm)")


def apply_docx() -> Path:
    """Aplica las observaciones 5, 6, 7, 8, 10 y 11 sobre el archivo Word y guarda en espejo dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)

    doc = docx.Document(str(ws_docx))

    # 1. Reemplazos compartidos (.docx usa texto plano sin backticks en routeQueryToToCBranches)
    for tag, old, new in SHARED_TEXT_REPLACEMENTS:
        hits = sum(1 for p in doc.paragraphs if _replace_in_para_preserve_runs(p, old, new))
        assert hits == 1, f"{tag}: se esperaba exactamente 1 coincidencia en .docx, halladas={hits}"
        print(f"[OK DOCX] {tag}")

    # 2. Obs. 11b específico de .docx (sin backticks originalmente)
    old_11b = "generalizó etiquetas de botones de interfaz gráfica (Vista Previa, Confirmar Matricula)."
    new_11b = "generalizó etiquetas de botones de interfaz gráfica («Vista Previa», «Confirmar Matrícula»)."
    hits_11b = sum(1 for p in doc.paragraphs if _replace_in_para_preserve_runs(p, old_11b, new_11b))
    assert hits_11b == 1, f"Obs. 11b DOCX: coincidencias={hits_11b}"
    print("[OK DOCX] Obs. 11b (4.5.2 etiquetas con comillas angulares y tilde)")

    # Verificar que en 4.3 se conservó en cursiva Structure-Aware Tree & Article-Indexed Retrieval
    p_43 = next(p for p in doc.paragraphs if "Sipán-STAIR (" in p.text)
    assert any(
        r.italic and "Structure-Aware Tree & Article-Indexed Retrieval" in r.text
        for r in p_43.runs
    ), "Se perdió la cursiva de Structure-Aware Tree & Article-Indexed Retrieval en 4.3"

    # 3. Obs. 10: Reincrustar Figuras 8 a 11 regeneradas
    for fig_label, png_name in FIG_REPLACEMENTS:
        _reembed_figure(doc, fig_label, png_name)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza TESIS.md con los mismos cambios editoriales."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8")

    md_replacements = [
        (
            tag,
            old.replace("routeQueryToToCBranches", "`routeQueryToToCBranches`"),
            new.replace("routeQueryToToCBranches", "`routeQueryToToCBranches`"),
        )
        for tag, old, new in SHARED_TEXT_REPLACEMENTS
    ] + [
        (
            "Obs. 11b (4.5.2 etiquetas en Markdown)",
            "generalizó etiquetas de botones de interfaz gráfica (`Vista Previa`, `Confirmar Matricula`).",
            "generalizó etiquetas de botones de interfaz gráfica («Vista Previa», «Confirmar Matrícula»).",
        ),
    ]

    for tag, old, new in md_replacements:
        count = text.count(old)
        assert count == 1, f"{tag} en TESIS.md: se esperaba 1 coincidencia, hay {count}"
        text = text.replace(old, new, 1)
        print(f"[OK MD]   {tag}")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Valida invariantes estructurales, ortotipográficos y ausencia de negritas en prosa Cap. 3-4."""
    doc = docx.Document(str(ws_docx))
    all_text = "\n".join(p.text for p in doc.paragraphs)
    md_text = ws_md.read_text(encoding="utf-8")

    # Presencia de textos nuevos y ausencia de antiguos
    must_have = [
        "contrastación experimental pareada sobre el mismo banco de pruebas ciego de 50 casos",
        "readaptación terminológica propia derivada del marco STAIR de Kumar et al., 2026",
        "Kumar et al., 2026; Majri, 2026",
        "sustentada en Fawcett (2006) y Zheng et al. (2023), considerando a Anaya y Rodríguez (2026)",
        "(«Vista Previa», «Confirmar Matrícula»)",
        ", 7(6), Artículo 101253.",
    ]
    must_not_have = [
        "intra-sujeto",
        "periodo 2020–2026 (Google, 2026).",
        "Confirmar Matricula",
        "7(6), 101253.",
        "antecedente regional de referencia (Anaya & Rodríguez, 2026)",
    ]
    for s in must_have:
        assert s in all_text, f"Falta en .docx: {s}"
        assert s in md_text, f"Falta en TESIS.md: {s}"
    for s in must_not_have:
        assert s not in all_text, f"Persiste texto antiguo en .docx: {s}"
        assert s not in md_text, f"Persiste texto antiguo en TESIS.md: {s}"

    # Cero $ en cuerpo .docx
    dollar_paras = [i for i, p in enumerate(doc.paragraphs) if "$" in p.text]
    assert not dollar_paras, f"Signos '$' detectados en párrafos .docx: {dollar_paras}"

    # Cero negritas en prosa corrida de Cap. 3 y Cap. 4 (excluyendo etiquetas y notas Fuente/Nota)
    in_c3_c4 = False
    bold_prose_hits: list[str] = []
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
                # Permitir únicamente encabezados iniciales en listas numeradas/viñetas si existieran
                if not p._p.xpath("./w:pPr/w:numPr"):
                    bold_prose_hits.append(f"{t[:40]} -> [{r.text}]")
    assert not bold_prose_hits, f"Negritas en prosa corrida Cap. 3-4: {bold_prose_hits}"

    # Invariantes globales
    total_drawings = len(doc.element.body.findall(f".//{{{W_NS}}}drawing"))
    assert total_drawings == 11, f"Se esperaban 11 imágenes w:drawing, hay {total_drawings}"
    assert len(doc.tables) == 14, f"Se esperaban 14 tablas, hay {len(doc.tables)}"

    # Contar PAGEREF en todo el cuerpo del documento
    instr_texts = "".join(el.text or "" for el in doc.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF\s+_RefFig\d+", instr_texts))
    tab_refs = len(re.findall(r"PAGEREF\s+_RefTab\d+", instr_texts))
    assert fig_refs == 11, f"Se esperaban 11 PAGEREF _RefFig, hay {fig_refs}"
    assert tab_refs == 14, f"Se esperaban 14 PAGEREF _RefTab, hay {tab_refs}"

    # Contar referencias en 8. REFERENCIAS
    ref_match = re.search(r"# 8\. REFERENCIAS\s*\n\n(.*?)\n---\s*\n\n# 9\. ANEXOS", md_text, flags=re.DOTALL)
    assert ref_match is not None
    refs_count = len([x for x in ref_match.group(1).strip().split("\n\n") if x.strip()])
    assert refs_count == 108, f"Se esperaban 108 referencias en TESIS.md, hay {refs_count}"

    print(
        f"[VERIFICACION OK] Drawings={total_drawings}, Tablas={len(doc.tables)}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Refs={refs_count}, BoldProseCap34=0"
    )


def main() -> None:
    ws_docx = apply_docx()
    ws_md = apply_md()
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
