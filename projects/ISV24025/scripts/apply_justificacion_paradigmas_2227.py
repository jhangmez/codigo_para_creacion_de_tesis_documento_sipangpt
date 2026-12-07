"""Inserta el párrafo de justificación de paradigmas (LoRA vs. RAG) al cierre de 2.2.2.7.

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
- Añade al cierre de 2.2.2.7 (justo antes de 2.2.2.8. Metodología Reference-Guided LLM-as-a-Judge)
  la fundamentación de los dos ejes ortogonales de inyección de conocimiento (memoria paramétrica
  vs. no paramétrica) y el descarte justificado de preentrenamiento, prompt engineering puro,
  inyección de contexto largo (Long-Context Prompt Stuffing) y GraphRAG.
- Reutiliza exclusivamente 8 fuentes ya existentes en 8. REFERENCIAS (115 entradas).
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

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

ANCHOR_PREV_TAIL = "mediante la extensión pgvector."
HEADING_2228_DOCX = "2.2.2.8. Metodología Reference-Guided LLM-as-a-Judge"
HEADING_2228_MD = "#### 2.2.2.8. Metodología Reference-Guided LLM-as-a-Judge"

NEW_PARA_2227 = (
    "Desde la perspectiva del diseño experimental, la decisión de contrastar exclusivamente el ajuste fino "
    "mediante LoRA frente a la recuperación aumentada responde a que ambos paradigmas representan los dos ejes "
    "ortogonales de inyección de conocimiento de dominio en la literatura científica (Farahani & Johansson, 2024; "
    "Gao et al., 2023; Lewis et al., 2020): la memoria paramétrica, que codifica el dominio en los pesos del modelo "
    "local para soberanía *Edge* y estilo homogéneo, frente a la memoria no paramétrica, que desacopla el razonamiento "
    "lingüístico del repositorio documental externo para actualización sin reentrenamiento y trazabilidad normativa. "
    "Bajo este criterio, se descartaron cuatro alternativas contemporáneas: primero, el preentrenamiento desde cero "
    "o continuo, inviable económica y ambientalmente por exigir miles de millones de tokens y clústeres GPU en "
    "contravención de *Green AI* (Schwartz et al., 2020); segundo, el *prompt engineering* puro (*zero-shot* sin "
    "recuperación), inoperante porque el modelo base desconoce normativas privadas internas vigentes (2024–2026) "
    "e incurre en elevadas tasas de alucinación (Dahl et al., 2024); tercero, la inyección de contexto largo "
    "(*Long-Context Prompt Stuffing*), que aun cuando los trece manuales de la muestra (89 907 palabras) caben en "
    "ventanas de un millón de tokens, padece *lost in the middle* y contaminación cruzada entre reglamentos "
    "(Kumar et al., 2026; Majri, 2026), dispara el costo y la huella energética por consulta (Garg & Mittal, 2026) "
    "y no escala al universo institucional superior a 98 documentos ni ofrece citación granular verificable por "
    "artículo; y cuarto, GraphRAG (grafos de conocimiento), cuyo costo de extracción y mantenimiento de tripletas "
    "resulta desproporcionado ante cada reforma normativa cuando los reglamentos universitarios poseen nativamente "
    "una jerarquía arbórea explícita (Título, Capítulo y Artículo) que un RAG guiado por ToC como Sipán-STAIR "
    "aprovecha con menor complejidad operativa (Kumar et al., 2026)."
)

REQUIRED_REFS = (
    "Farahani, M.",
    "Gao, Y.",
    "Lewis, P.",
    "Schwartz, R.",
    "Dahl, M.",
    "Kumar, V.",
    "Majri, M.",
    "Garg, S.",
)


def _locate_anchor_docx(doc: docx.Document) -> tuple[int, docx.text.paragraph.Paragraph]:
    """Localiza exactamente el encabezado 2.2.2.8 y verifica el párrafo anterior de 2.2.2.7."""
    matches = [
        (i, p)
        for i, p in enumerate(doc.paragraphs)
        if p.text.strip() == HEADING_2228_DOCX and p.style.name.startswith("Heading")
    ]
    assert len(matches) == 1, f"Se esperaba 1 encabezado '{HEADING_2228_DOCX}', hallados={len(matches)}"
    idx, h_para = matches[0]
    assert idx > 0, "Índice inválido para 2.2.2.8"
    prev_text = doc.paragraphs[idx - 1].text.strip()
    assert prev_text.endswith(ANCHOR_PREV_TAIL), (
        f"El párrafo previo a 2.2.2.8 no termina en '{ANCHOR_PREV_TAIL}': '{prev_text[-80:]}'"
    )
    plain_new = NEW_PARA_2227.replace("*", "")
    assert not any(plain_new in p.text for p in doc.paragraphs), "El párrafo 2.2.2.7 ya existe en DOCX"
    return idx, h_para


def apply_docx(dry_run: bool = False) -> Path | None:
    """Inserta el nuevo párrafo en .docx antes de 2.2.2.8 con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    _, h_2228 = _locate_anchor_docx(doc)

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    old_block_md = f"{ANCHOR_PREV_TAIL}\n\n{HEADING_2228_MD}"
    assert md_text.count(old_block_md) == 1, f"Ancla MD esperada 1 vez, count={md_text.count(old_block_md)}"
    assert NEW_PARA_2227 not in md_text, "El párrafo 2.2.2.7 ya existe en TESIS.md"

    if dry_run:
        print("[DRY-RUN OK] Ancla DOCX (2.2.2.7 -> 2.2.2.8) verificada")
        print("[DRY-RUN OK] Ancla TESIS.md verificada")
        return None

    create_backup(ws_docx)
    new_p = h_2228.insert_paragraph_before("")
    cap4_base.style_body_para(new_p)
    cap4_base.add_formatted_runs(new_p, NEW_PARA_2227, font_size_pt=12.0)
    print(f"[OK DOCX] Párrafo insertado antes de '{HEADING_2228_DOCX}' ({len(new_p.text.split())} palabras)")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Inserta el mismo párrafo al cierre de 2.2.2.7 en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    old_block_md = f"{ANCHOR_PREV_TAIL}\n\n{HEADING_2228_MD}"
    new_block_md = f"{ANCHOR_PREV_TAIL}\n\n{NEW_PARA_2227}\n\n{HEADING_2228_MD}"
    assert text.count(old_block_md) == 1, f"Ancla MD count={text.count(old_block_md)}"
    text = text.replace(old_block_md, new_block_md, 1)
    ws_md.write_text(text, encoding="utf-8", newline="\n")
    print("[OK MD]   Párrafo insertado antes de '#### 2.2.2.8'")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica ubicación, cursivas, referencias citadas e invariantes globales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    plain_new = NEW_PARA_2227.replace("*", "")
    matches_2228 = [
        i
        for i, p in enumerate(d.paragraphs)
        if p.text.strip() == HEADING_2228_DOCX and p.style.name.startswith("Heading")
    ]
    assert len(matches_2228) == 1
    idx_2228 = matches_2228[0]
    p_inserted = d.paragraphs[idx_2228 - 1]
    assert p_inserted.text.strip() == plain_new, "El párrafo inmediato anterior a 2.2.2.8 no coincide"
    assert d.paragraphs[idx_2228 - 2].text.strip().endswith(ANCHOR_PREV_TAIL), "Orden de párrafos en 2.2.2.7 alterado"

    italic_terms = {r.text for r in p_inserted.runs if r.italic}
    for term in (
        "Edge",
        "Green AI",
        "prompt engineering",
        "zero-shot",
        "Long-Context Prompt Stuffing",
        "lost in the middle",
    ):
        assert term in italic_terms, f"Falta cursiva '{term}' en párrafo insertado: {italic_terms}"
    assert not any(r.bold for r in p_inserted.runs), "El párrafo insertado no debe tener negritas inline"

    expected_md_block = f"{ANCHOR_PREV_TAIL}\n\n{NEW_PARA_2227}\n\n{HEADING_2228_MD}"
    assert md.count(expected_md_block) == 1, "Bloque esperado no encontrado exactamente una vez en TESIS.md"

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 115, f"Refs={len(refs)} != 115"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT)
    assert left_count == 115, f"LEFT={left_count}/115"
    ref_texts = [r.text for r in refs]
    for prefix in REQUIRED_REFS:
        assert any(rt.startswith(prefix) for rt in ref_texts), f"Referencia faltante: {prefix}"

    in_c34 = False
    bold_c34 = 0
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading") or re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        if any(r.bold for r in p.runs):
            bold_c34 += 1
    assert bold_c34 == 0, f"BoldProsaCap34={bold_c34}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert drawings == 10 and tables == 14 and fig_refs == 10 and tab_refs == 14 and dollars == 0, (
        f"Invariantes fallaron: Drawings={drawings}, Tablas={tables}, Fig={fig_refs}, Tab={tab_refs}, Dollars={dollars}"
    )

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT={left_count}/115, 8/8 citas OK), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34={bold_c34}."
    )


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()

    if args.dry_run:
        apply_docx(dry_run=True)
        return

    ws_docx = apply_docx(dry_run=False)
    ws_md = apply_md()
    assert ws_docx is not None
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
