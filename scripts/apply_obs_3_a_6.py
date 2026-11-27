"""Subsanación de observaciones 3, 4, 5 y 6 (Feinstein y Cicchetti, cronología, cuotas 68%/32% y Figura 5).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Obs. 3a (2.2.2.8): amplía la aplicación de kappa de Cohen a "juicio humano de referencia o
   entre evaluadores LLM heterogéneos (Gu et al., 2026, pp. 13, 23)".
2. Obs. 3b & 4a (4.5.3 P1): actualiza cita a Gu et al. (2026, pp. 13, 23), precisa "50 respuestas
   reales de Gemma-4 Fine-Tuned capturadas en tanda_4" (eliminando "normalizadas") y atribuye la
   paradoja de prevalencia de Cohen a Feinstein y Cicchetti (1990).
3. Obs. 3c (8. REFERENCIAS): inserta alfabéticamente Feinstein & Cicchetti (1990) (114 -> 115)
   sin alterar ninguna de las 114 referencias previas.
4. Obs. 4b (Tabla 10): actualiza "Latencia de enlace remota verificada (Tandas 4 a 6; 11,28 s
   medios en línea base normalizada)".
5. Obs. 5 (2.3.2 y Tabla 1): precisa la partición exacta del banco ciego de 50 casos en
   34 consultas monoturno (68,0%) y 16 multiturno (32,0%), derivadas de la cuota global 70%/30%.
6. Obs. 6 (Nota de Figura 5): aclara explícitamente que la captura funcional se obtuvo con el
   selector dinámico de modelos en sesión previa con gemini-3.8-flash antes de la migración a
   gemini-4-hydrogen.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# (etiqueta, old_md, new_md, old_docx, new_docx)
SPAN_CHANGES: list[tuple[str, str, str, str, str]] = [
    (
        "2.2.2.8 Evaluadores heterogéneos (Gu et al., pp. 13, 23)",
        "respecto al juicio humano de referencia (Gu et al., 2026, p. 13).",
        "respecto al juicio humano de referencia o entre evaluadores LLM heterogéneos (Gu et al., 2026, pp. 13, 23).",
        "respecto al juicio humano de referencia (Gu et al., 2026, p. 13).",
        "respecto al juicio humano de referencia o entre evaluadores LLM heterogéneos (Gu et al., 2026, pp. 13, 23).",
    ),
    (
        "2.3.2 Cuotas exactas 34/16 (68,0%/32,0%)",
        "un banco ciego de 50 consultas representativas (70% monoturno y 30% multiturno distribuidas en cinco módulos operativos de TI)",
        (
            "un banco ciego de 50 consultas representativas, compuesto por 34 consultas monoturno (68,0%) y "
            "16 multiturno (32,0%) derivadas de la cuota global 70%/30% y distribuidas en cinco módulos operativos de TI"
        ),
        "un banco ciego de 50 consultas representativas (70% monoturno y 30% multiturno distribuidas en cinco módulos operativos de TI)",
        (
            "un banco ciego de 50 consultas representativas, compuesto por 34 consultas monoturno (68,0%) y "
            "16 multiturno (32,0%) derivadas de la cuota global 70%/30% y distribuidas en cinco módulos operativos de TI"
        ),
    ),
    (
        "Figura 5 Nota (selector dinámico gemini-3.8-flash vs gemini-4-hydrogen)",
        "Captura funcional de la plataforma web conversacional anonimizada conforme a la política ética de privacidad",
        (
            "Captura funcional obtenida con el selector dinámico de modelos (sesión con `gemini-3.8-flash` previa "
            "a la migración oficial a `gemini-4-hydrogen`), anonimizada conforme a la política ética de privacidad"
        ),
        "Captura funcional de la plataforma web conversacional anonimizada conforme a la política ética de privacidad",
        (
            "Captura funcional obtenida con el selector dinámico de modelos (sesión con gemini-3.8-flash previa "
            "a la migración oficial a gemini-4-hydrogen), anonimizada conforme a la política ética de privacidad"
        ),
    ),
    (
        "4.5.3 P1 Cita Gu et al. pp. 13, 23",
        "propuestas por Gu et al. (2026, p. 13),",
        "propuestas por Gu et al. (2026, pp. 13, 23),",
        "propuestas por Gu et al. (2026, p. 13),",
        "propuestas por Gu et al. (2026, pp. 13, 23),",
    ),
    (
        "4.5.3 P1 Cronología tanda_4 (no normalizadas)",
        "sobre exactamente las mismas 50 respuestas normalizadas de Gemma-4 Fine-Tuned",
        "sobre exactamente las mismas 50 respuestas reales de Gemma-4 Fine-Tuned capturadas en `tanda_4`",
        "sobre exactamente las mismas 50 respuestas normalizadas de Gemma-4 Fine-Tuned",
        "sobre exactamente las mismas 50 respuestas reales de Gemma-4 Fine-Tuned capturadas en tanda_4",
    ),
    (
        "4.5.3 P1 Atribución Feinstein & Cicchetti (1990)",
        "de concordancia empírica real entre evaluadores de familias distintas (Gu et al., 2026).",
        "de concordancia empírica real entre evaluadores de familias distintas (Feinstein & Cicchetti, 1990).",
        "de concordancia empírica real entre evaluadores de familias distintas (Gu et al., 2026).",
        "de concordancia empírica real entre evaluadores de familias distintas (Feinstein & Cicchetti, 1990).",
    ),
]

TABLE_REPL: list[tuple[int, str, str, str]] = [
    (
        0,
        "Tabla 1 R1C2 (34/16 de cuota 70%/30%)",
        "Capacidad de manejo de diálogos monoturno (70%) y multiturno (30%) en cinco módulos de TI",
        "Capacidad de manejo de 34 consultas monoturno (68,0%) y 16 multiturno (32,0%), derivadas de la cuota global 70%/30% en cinco módulos de TI",
    ),
    (
        9,
        "Tabla 10 R4C2 (Tandas 4 a 6; 11,28 s medios)",
        "Latencia de enlace remota verificada (Tanda 4)",
        "Latencia de enlace remota verificada (Tandas 4 a 6; 11,28 s medios en línea base normalizada)",
    ),
]

NEW_REF_SEGMENTS: list[tuple[str, bool]] = [
    ("Feinstein, A. R., & Cicchetti, D. V. (1990). High agreement but low kappa: I. The problems of two paradoxes. ", False),
    ("Journal of Clinical Epidemiology", True),
    (", ", False),
    ("43", True),
    ("(6), 543–549. https://doi.org/10.1016/0895-4356(90)90158-L", False),
]
NEW_REF_MD = (
    "Feinstein, A. R., & Cicchetti, D. V. (1990). High agreement but low kappa: I. The problems of two paradoxes. "
    "*Journal of Clinical Epidemiology*, *43*(6), 543–549. https://doi.org/10.1016/0895-4356(90)90158-L"
)


def _sort_key(text: str) -> str:
    """Normaliza Unicode sin diacríticos en minúsculas para ordenar alfabéticamente según APA 7."""
    norm = unicodedata.normalize("NFD", text.strip())
    stripped = "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")
    return stripped.lower()


def _replace_plain_in_para(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` en runs romanos sin alterar formato ni runs vecinos."""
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
            f"Coincidencia cruzó run formateado en '{p.text[:50]}': {runs[k].text!r}"
        )

    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]
    runs[start_run].text = prefix + new_plain + suffix
    for k in range(start_run + 1, end_run + 1):
        runs[k].text = ""
    return True


def _insert_feinstein_docx(doc: docx.Document) -> list[str]:
    """Inserta alfabéticamente Feinstein & Cicchetti (1990) sin alterar las 114 refs previas."""
    existing = cap4_base.ref_paras(doc)
    assert len(existing) == 114, f"Se esperaban 114 referencias previas, hay {len(existing)}"
    orig_texts = [p.text.strip() for p in existing]

    new_full = "".join(txt for txt, _ in NEW_REF_SEGMENTS).strip()
    new_key = _sort_key(new_full)
    anchor_para = next((p for p in existing if _sort_key(p.text) > new_key), None)
    assert anchor_para is not None, "No se encontró posición alfabética para Feinstein"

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
    for txt, is_it in NEW_REF_SEGMENTS:
        r = p_obj.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_it:
            r.italic = True
    print(f"[REF DOCX] + {new_full[:74]}...")

    final = cap4_base.ref_paras(doc)
    assert len(final) == 115
    assert set(orig_texts).issubset({p.text.strip() for p in final})
    return orig_texts


def _insert_feinstein_md(text: str, orig_refs_docx: list[str]) -> str:
    """Inserta alfabéticamente Feinstein & Cicchetti (1990) en TESIS.md preservando las 114 previas."""
    m = re.search(
        r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)",
        text,
        flags=re.DOTALL,
    )
    assert m is not None
    entries = [e.strip() for e in m.group(2).strip().split("\n\n") if e.strip()]
    assert len(entries) == 114, f"Se esperaban 114 refs MD, hay {len(entries)}"
    orig_md = list(entries)

    plain_new = NEW_REF_MD.replace("*", "")
    new_key = _sort_key(plain_new)
    idx = next((i for i, e in enumerate(entries) if _sort_key(e.replace("*", "")) > new_key), len(entries))
    entries.insert(idx, NEW_REF_MD)
    print(f"[REF MD]   + {plain_new[:74]}...")

    assert len(entries) == 115
    assert set(orig_md).issubset(set(entries))
    plain_md = [e.replace("*", "") for e in entries]
    for orig in orig_refs_docx:
        assert orig in plain_md, f"Falta ref DOCX en MD: {orig[:50]}"

    return text[: m.start(2)] + "\n\n".join(entries) + text[m.end(2) :]


def apply_docx() -> tuple[Path, list[str]]:
    """Aplica subsanaciones 3, 4, 5 y 6 sobre .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    for label, _, _, old_docx, new_docx in SPAN_CHANGES:
        hits = sum(1 for p in doc.paragraphs if _replace_plain_in_para(p, old_docx, new_docx))
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    for tbl_idx, label, old_s, new_s in TABLE_REPL:
        hits = sum(
            1
            for row in doc.tables[tbl_idx].rows
            for cell in row.cells
            for p in cell.paragraphs
            if _replace_plain_in_para(p, old_s, new_s)
        )
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    orig_refs = _insert_feinstein_docx(doc)
    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def apply_md(orig_refs_docx: list[str]) -> Path:
    """Sincroniza TESIS.md con paridad exacta respecto al documento Word."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_md, new_md, _, _ in SPAN_CHANGES:
        assert text.count(old_md) == 1, f"{label} en TESIS.md"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    for _, label, old_s, new_s in TABLE_REPL:
        assert text.count(old_s) == 1, f"{label} en TESIS.md"
        text = text.replace(old_s, new_s, 1)
        print(f"[OK MD]   {label}")

    text = _insert_feinstein_md(text, orig_refs_docx)
    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str]) -> None:
    """Verifica correcciones 3–6, orden alfabético (115 refs), 0 negritas Cap. 3–4 e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for bad in (
        "50 respuestas normalizadas de Gemma-4",
        "Latencia de enlace remota verificada (Tanda 4)",
        "50 consultas representativas (70% monoturno y 30% multiturno",
        "Capacidad de manejo de diálogos monoturno (70%) y multiturno (30%)",
    ):
        assert bad not in full_docx, f"Residual en DOCX: {bad!r}"
        assert bad not in md, f"Residual en MD: {bad!r}"

    for req in (
        "Gu et al., 2026, pp. 13, 23",
        "Feinstein & Cicchetti, 1990",
        "https://doi.org/10.1016/0895-4356(90)90158-L",
        "50 respuestas reales de Gemma-4 Fine-Tuned capturadas en",
        "Tandas 4 a 6; 11,28 s medios en línea base normalizada",
        "34 consultas monoturno (68,0%) y 16 multiturno (32,0%)",
        "sesión con",
    ):
        assert req in full_docx, f"Falta en DOCX: {req!r}"
        assert req in md, f"Falta en MD: {req!r}"

    # Cero negritas inline en prosa Cap. 3-4
    in_c34 = False
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading") or re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        for r in p.runs:
            assert not r.bold, f"Negrita inline en prosa Cap. 3-4: {t[:60]!r}"

    refs = [p.text.strip() for p in cap4_base.ref_paras(d)]
    assert len(refs) == 115
    keys = [_sort_key(r) for r in refs]
    assert keys == sorted(keys), "Desorden alfabético en 8. REFERENCIAS"
    assert set(orig_refs).issubset(set(refs))

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert drawings == 10 and tables == 14 and fig_refs == 10 and tab_refs == 14 and dollars == 0

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (OrdenAlf=OK), Drawings={drawings}, Tablas={tables}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34=0."
    )


def main() -> None:
    ws_docx, orig_refs = apply_docx()
    ws_md = apply_md(orig_refs)
    verify(ws_docx, ws_md, orig_refs)


if __name__ == "__main__":
    main()
