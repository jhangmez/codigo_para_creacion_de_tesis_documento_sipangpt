"""Subsanación de observaciones metodológicas A.1 y A.2 (2.3.2, Tabla 1 y 4.5.3).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Obs. A.1 (2.3.2 y Tabla 1): desdobla explícitamente ambos indicadores:
   (i) Tasa de fallos o veredictos incorrectos (% de etiquetas I) y
   (ii) Tasa de alucinaciones explícitas (% de casos con alucinacion_detectada = True en
   JudgeEvaluationOutput), vinculándolo con la distinción entre alucinación y omisión
   de Asgari et al. (2025) e incluyendo a Asgari et al. (2025) en la nota Fuente de Tabla 1.
2. Obs. A.2 (4.5.3, párrafos 3 y 4): precisa que la auditoría ética OCR de tanda_9 se ejecutó
   sobre "una muestra dirigida de 11 instancias no-C de tanda_9 con sospecha de discrepancia
   visual o tabular (seleccionadas entre los 23 casos P e I registrados)" y aclara que el
   caso #23 presentó simultáneamente el único error objetivo de OCR (imagen recortada) y una
   divergencia respecto al Ground Truth sintético.
"""

from __future__ import annotations

import copy
import re
import sys
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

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

# (etiqueta, old_md, new_md, old_docx, new_docx_markup, allow_formatted)
SPAN_CHANGES: list[tuple[str, str, str, str, str, bool]] = [
    (
        "2.3.2 Desdoble fallos vs alucinación",
        (
            "cuantificando la Exactitud Fáctica Global (`C = 1,0`, `P = 0,5`, `I = 0,0`), "
            "la Tasa de Alucinación (% de veredictos `I`) y la Latencia Media de respuesta en segundos"
        ),
        (
            "cuantificando la Exactitud Fáctica Global (`C = 1,0`, `P = 0,5`, `I = 0,0`), "
            "la Tasa de Fallos o veredictos incorrectos (% de etiquetas `I`), la Tasa de Alucinaciones Explícitas "
            "(% de casos con `alucinacion_detectada = True` en `JudgeEvaluationOutput`, distinguiendo entre "
            "alucinación y omisión conforme a Asgari et al., 2025) y la Latencia Media de respuesta en segundos"
        ),
        (
            "cuantificando la Exactitud Fáctica Global (C = 1,0, P = 0,5, I = 0,0), "
            "la Tasa de Alucinación (% de veredictos I) y la Latencia Media de respuesta en segundos"
        ),
        (
            "cuantificando la Exactitud Fáctica Global (C = 1,0, P = 0,5, I = 0,0), "
            "la Tasa de Fallos o veredictos incorrectos (% de etiquetas I), la Tasa de Alucinaciones Explícitas "
            "(% de casos con alucinacion_detectada = True en JudgeEvaluationOutput, distinguiendo entre "
            "alucinación y omisión conforme a Asgari et al., 2025) y la Latencia Media de respuesta en segundos"
        ),
        False,
    ),
    (
        "Tabla 1 Fuente (+ Asgari et al., 2025)",
        "Adamopoulou y Moussiades (2020), Brooke (1996),",
        "Adamopoulou y Moussiades (2020), Asgari et al. (2025), Brooke (1996),",
        "Adamopoulou y Moussiades (2020), Brooke (1996),",
        "Adamopoulou y Moussiades (2020), Asgari et al. (2025), Brooke (1996),",
        False,
    ),
    (
        "4.5.3 Muestra dirigida 11 de 23 casos no-C",
        "sobre las 11 instancias no-`C` de `tanda_9` contrastándolas",
        (
            "sobre una muestra dirigida de 11 instancias no-`C` de `tanda_9` con sospecha de discrepancia visual o "
            "tabular (seleccionadas entre los 23 casos `P` e `I` registrados), contrastándolas"
        ),
        "sobre las 11 instancias no-C de tanda_9 contrastándolas",
        (
            "sobre una muestra dirigida de 11 instancias no-C de tanda_9 con sospecha de discrepancia visual o "
            "tabular (seleccionadas entre los 23 casos P e I registrados), contrastándolas"
        ),
        False,
    ),
    (
        "4.5.3 Aclaración doble condición caso #23",
        (
            "entre el *Ground Truth* sintético generado previamente y los manuales PDF vigentes "
            "(`#23` puntaje total `6` asumido frente a `1,5` y recorte real;"
        ),
        (
            "entre el *Ground Truth* sintético generado previamente y los manuales PDF vigentes "
            "(destacando que el caso `#23` presentó simultáneamente el único error objetivo de OCR por imagen "
            "recortada y una divergencia respecto al *Ground Truth* sintético, al asumir puntaje total `6` "
            "frente a `1,5` y recorte real;"
        ),
        (
            "entre el Ground Truth sintético generado previamente y los manuales PDF vigentes "
            "(#23 puntaje total 6 asumido frente a 1,5 y recorte real;"
        ),
        (
            "entre el *Ground Truth* sintético generado previamente y los manuales PDF vigentes "
            "(destacando que el caso #23 presentó simultáneamente el único error objetivo de OCR por imagen "
            "recortada y una divergencia respecto al *Ground Truth* sintético, al asumir puntaje total 6 "
            "frente a 1,5 y recorte real;"
        ),
        True,
    ),
]

TAB1_R1C2_OLD = "Tasa de Alucinación fáctica (% de veredictos I);"
TAB1_R1C2_NEW = (
    "Tasa de fallos / veredictos incorrectos (% de etiquetas I); "
    "Tasa de alucinaciones explícitas (% de casos con alucinacion_detectada = True en JudgeEvaluationOutput; "
    "Asgari et al., 2025);"
)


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

    segments: list[tuple[str, bool]] = []
    for tok in re.split(r"(\*[^*]+\*)", new_markup):
        if not tok:
            continue
        if tok.startswith("*") and tok.endswith("*"):
            segments.append((tok[1:-1], True))
        else:
            segments.append((tok, False))

    if not allow_formatted and all(not is_it for _, is_it in segments):
        runs[start_run].text = prefix + "".join(s for s, _ in segments) + suffix
        for k in range(start_run + 1, end_run + 1):
            runs[k].text = ""
        return True

    plain_template_run = next(
        (runs[k] for k in range(start_run, end_run + 1) if not runs[k].italic and not runs[k].bold),
        runs[start_run],
    )
    template_rpr = plain_template_run._r.find(qn("w:rPr"))

    def make_r(text: str, italic: bool) -> OxmlElement:
        r = OxmlElement("w:r")
        if template_rpr is not None:
            rpr = copy.deepcopy(template_rpr)
            for ex in list(rpr.findall(qn("w:i"))):
                rpr.remove(ex)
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

    combined: list[tuple[str, bool]] = []
    if prefix:
        combined.append((prefix, start_it))
    combined.extend(segments)
    if suffix:
        combined.append((suffix, end_it))

    runs[start_run].text = combined[0][0]
    runs[start_run].italic = combined[0][1]
    for k in range(start_run + 1, end_run + 1):
        p._p.remove(runs[k]._r)

    cursor = runs[start_run]._r
    for seg_text, is_it in combined[1:]:
        new_r = make_r(seg_text, is_it)
        cursor.addnext(new_r)
        cursor = new_r
    return True


def apply_docx() -> Path:
    """Aplica subsanaciones A.1 y A.2 sobre .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    for label, _, _, old_docx, new_docx, allow_fmt in SPAN_CHANGES:
        hits = sum(
            1
            for p in doc.paragraphs
            if _replace_span_in_para(p, old_docx, new_docx, allow_formatted=allow_fmt)
        )
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    t1_hits = sum(
        1
        for row in doc.tables[0].rows
        for cell in row.cells
        for p in cell.paragraphs
        if _replace_span_in_para(p, TAB1_R1C2_OLD, TAB1_R1C2_NEW)
    )
    assert t1_hits == 1, f"Tabla 1 R1C2 en DOCX: esperadas 1, halladas={t1_hits}"
    print("[OK DOCX] Tabla 1 R1C2 (fallos vs alucinación explícita)")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza exactamente las subsanaciones A.1 y A.2 sobre TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_md, new_md, _, _, _ in SPAN_CHANGES:
        assert text.count(old_md) == 1, f"{label} en TESIS.md"
        text = text.replace(old_md, new_md, 1)
        print(f"[OK MD]   {label}")

    assert text.count(TAB1_R1C2_OLD) == 1, "Tabla 1 R1C2 en TESIS.md"
    text = text.replace(TAB1_R1C2_OLD, TAB1_R1C2_NEW, 1)
    print("[OK MD]   Tabla 1 R1C2")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica consistencia metodológica, numérica, negritas e invariantes globales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for bad in ("% de veredictos I", "% de veredictos `I`", "las 11 instancias no-C", "las 11 instancias no-`C`"):
        assert bad not in full_docx, f"Texto ambiguo residual en DOCX: {bad!r}"
        assert bad not in md, f"Texto ambiguo residual en MD: {bad!r}"

    for req in (
        "alucinacion_detectada = True",
        "JudgeEvaluationOutput",
        "Asgari et al., 2025",
        "muestra dirigida de 11 instancias no-",
        "23 casos",
        "presentó simultáneamente el único error objetivo de OCR",
    ):
        assert req in full_docx, f"Falta en DOCX: {req!r}"
        assert req in md, f"Falta en MD: {req!r}"

    # Verificar cero negritas en prosa Cap. 3-4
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
    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert len(refs) == 114 and drawings == 10 and tables == 14
    assert fig_refs == 10 and tab_refs == 14 and dollars == 0

    print(
        f"[VERIFICACION OK] Refs={len(refs)}, Drawings={drawings}, Tablas={tables}, "
        f"PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34=0."
    )


def main() -> None:
    ws_docx = apply_docx()
    ws_md = apply_md()
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
