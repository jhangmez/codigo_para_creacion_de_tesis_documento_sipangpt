"""Subsanación de observaciones 7, 8 y 9 (RESUMEN/ABSTRACT en 1 página, errata 4.5 y Tabla 14).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Obs. 7 (RESUMEN y ABSTRACT): compacta ambos textos al estándar UNPRG/RENATI (250–300 palabras)
   conservando todas las métricas oficiales de tanda_10, las cursivas APA y los marcadores
   [Z], [X] y [Y]% para que quepan holgadamente en una sola página sin desborde.
2. Obs. 8 (4.5): corrige la errata léxica "mediante arbitraje reproducido" a
   "mediante arbitraje reproducible".
3. Obs. 9 (Tabla 14, fila 6): sustituye los nombres largos de constantes de código por
   lenguaje técnico natural ("Penalización a resoluciones aprobatorias (0,22), impulso a tablas
   de costos (0,11), límite máximo de 3 fragmentos por documento y curación de 4 errores OCR.")
   para evitar cortes de palabra en la celda estrecha.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

import docx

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

NEW_RESUMEN = (
    "A partir del diagnóstico preliminar de operaciones de tecnologías de la información que reporta "
    "una demanda de 1400 a 1500 solicitudes por ciclo académico con demoras de hasta 72 horas en una "
    "universidad privada de la región Lambayeque (en adelante, la institución bajo estudio), la "
    "presente investigación tuvo como objetivo desarrollar un chatbot basado en arquitecturas "
    "Transformer para optimizar el soporte tecnológico institucional. Se ejecutó una investigación "
    "aplicada de enfoque mixto y diseño cuasi-experimental con post-prueba sobre una muestra "
    "documental intencional de trece manuales y reglamentos oficiales vigentes organizados en cinco "
    "módulos temáticos. Con este corpus se sintetizaron 400 diálogos en formato ShareGPT (70% "
    "monoturno y 30% multiturno) y se contrastaron dos arquitecturas: ajuste fino LoRA sobre "
    "Gemma-4-E2B-it cuantizado a GGUF frente al motor híbrido de recuperación jerárquica Sipán-STAIR "
    "sobre PostgreSQL (impulsado por gemini-4-hydrogen con búsqueda exacta en RAM Float32Array KNN + "
    "BM25 + RRF y expansión de vecinos). La evaluación comparativa sobre un banco ciego de 50 casos "
    "mediante arbitraje *cross-provider* Reference-Guided LLM-as-a-Judge con gpt-6.2-astra (Azure "
    "OpenAI) demostró que Sipán-STAIR alcanzó un 77,00% de exactitud global (32 correctas, 13 "
    "parciales y 5 incorrectas; 100,00% en *Normativa y Trámites* y 90,62% en multiturno sin fallos) "
    "frente al 2,00% de Gemma-4 Fine-Tuned (0 correctas, 2 parciales y 48 incorrectas), estableciendo "
    "una brecha neta de +75,00 puntos porcentuales (38,5× superior). Asimismo, Sipán-STAIR registró "
    "una latencia media de 12,46 segundos frente a 11,28 segundos en Fine-Tuned, redujo las "
    "alucinaciones explícitas de 96,0% (48/50) a 8,0% (4/50, -88,0 puntos porcentuales) y logró un "
    "90,0% de orientación útil verificable (45/50). La evaluación con [Z] usuarios finales reportó "
    "una media de [X] puntos en la escala SUS y [Y]% de satisfacción. Se concluye que la recuperación "
    "jerárquica híbrida sobre Transformers optimiza de manera verificable la precisión del soporte "
    "tecnológico universitario."
)

NEW_ABSTRACT = (
    "Based on a preliminary information technology operations diagnosis reporting a demand of 1,400 "
    "to 1,500 support requests per academic semester with resolution delays of up to 72 hours at a "
    "private university in the Lambayeque region (hereinafter, the university under study), this "
    "research aimed to develop a Transformer-based chatbot to optimize institutional IT support. An "
    "applied mixed-methods study with a quasi-experimental post-test design was conducted using a "
    "purposive documentary sample of thirteen active official manuals and regulations organized into "
    "five thematic modules. From this corpus, 400 ShareGPT dialogues (70% single-turn and 30% "
    "multi-turn) were synthesized to compare two architectures: LoRA fine-tuning on quantized GGUF "
    "Gemma-4-E2B-it versus the Sipán-STAIR hierarchical retrieval-augmented generation engine on "
    "PostgreSQL (powered by gemini-4-hydrogen with in-memory Float32Array KNN + BM25 + RRF search "
    "and neighbor expansion). Comparative evaluation across 50 blind benchmark cases using a blind "
    "cross-provider Reference-Guided LLM-as-a-Judge protocol with gpt-6.2-astra (Azure OpenAI) "
    "showed that Sipán-STAIR achieved 77.00% overall factual accuracy (32 correct, 13 partial, and "
    "5 incorrect; 100.00% in *Normativa y Trámites* and 90.62% in multi-turn dialogues with zero "
    "failures) compared to 2.00% for Gemma-4 Fine-Tuned (0 correct, 2 partial, and 48 incorrect), "
    "yielding a +75.00 percentage-point advantage (38.5× higher). Moreover, Sipán-STAIR averaged "
    "12.46 seconds per query versus 11.28 seconds for Fine-Tuned, reduced explicit hallucinations "
    "from 96.0% (48/50) to 8.0% (4/50, -88.0 percentage points), and reached 90.0% verifiable "
    "useful guidance (45/50). Usability evaluation with [Z] end users reported an average SUS score "
    "of [X] points and [Y]% satisfaction. It is concluded that structure-aware hybrid retrieval over "
    "Transformers significantly strengthens regulatory accuracy in higher education IT support."
)

OLD_45_ERRATA = "mediante arbitraje reproducido"
NEW_45_ERRATA = "mediante arbitraje reproducible"

OLD_TAB14_F6 = "RAG_APPROVAL_RESOLUTION_PENALTY = 0,22, RAG_COST_TABLE_BOOST = 0,11, RAG_MAX_CHUNKS_PER_DOC = 3 y curación de 4 errores OCR."
NEW_TAB14_F6 = "Penalización a resoluciones aprobatorias (0,22), impulso a tablas de costos (0,11), límite máximo de 3 fragmentos por documento y curación de 4 errores OCR."


def _rewrite_para_with_italics(p, markup: str) -> None:
    """Reescribe el texto de un párrafo en DOCX preservando Normal, justificado y cursivas *...*."""
    cap4_base.strip_all_children_except_ppr(p)
    cap4_base.style_body_para(p)
    cap4_base.add_formatted_runs(p, markup, font_size_pt=12.0)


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
            f"Coincidencia cruzó run formateado en '{p.text[:50]}'"
        )
    prefix = runs[start_run].text[: idx - spans[start_run][1]]
    suffix = runs[end_run].text[end_target - spans[end_run][1] :]
    runs[start_run].text = prefix + new_plain + suffix
    for k in range(start_run + 1, end_run + 1):
        runs[k].text = ""
    return True


def apply_docx() -> Path:
    """Aplica Obs. 7, 8 y 9 sobre .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    # 1. RESUMEN y ABSTRACT
    p_res = [p for p in doc.paragraphs[:25] if p.text.startswith("A partir del diagnóstico preliminar de operaciones")]
    assert len(p_res) == 1, f"RESUMEN: {len(p_res)}"
    _rewrite_para_with_italics(p_res[0], NEW_RESUMEN)
    print(f"[OK DOCX] RESUMEN compactado ({len(p_res[0].text.split())} palabras)")

    p_abs = [p for p in doc.paragraphs[:25] if p.text.startswith("Based on the preliminary information technology")]
    assert len(p_abs) == 1, f"ABSTRACT: {len(p_abs)}"
    _rewrite_para_with_italics(p_abs[0], NEW_ABSTRACT)
    print(f"[OK DOCX] ABSTRACT compactado ({len(p_abs[0].text.split())} palabras)")

    # 2. Errata 4.5
    hits_45 = sum(1 for p in doc.paragraphs if _replace_plain_in_para(p, OLD_45_ERRATA, NEW_45_ERRATA))
    assert hits_45 == 1, f"4.5 errata: {hits_45}"
    print("[OK DOCX] 4.5 errata ('reproducido' -> 'reproducible')")

    # 3. Tabla 14 fila 6 (doc.tables[13])
    hits_t14 = sum(
        1
        for row in doc.tables[13].rows
        for cell in row.cells
        for p in cell.paragraphs
        if _replace_plain_in_para(p, OLD_TAB14_F6, NEW_TAB14_F6)
    )
    assert hits_t14 == 1, f"Tabla 14 fila 6: {hits_t14}"
    print("[OK DOCX] Tabla 14 fila 6 (lenguaje técnico natural sin cortes)")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza Obs. 7, 8 y 9 sobre TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    m_res = re.search(r"(# RESUMEN\s*\n\n)(.*?)(\n\n\*\*\*Palabras claves:\*\*\*)", text, flags=re.DOTALL)
    assert m_res is not None
    text = text[: m_res.start(2)] + NEW_RESUMEN + text[m_res.end(2) :]
    print("[OK MD]   RESUMEN")

    m_abs = re.search(r"(# ABSTRACT\s*\n\n)(.*?)(\n\n\*\*\*Keywords:\*\*\*)", text, flags=re.DOTALL)
    assert m_abs is not None
    text = text[: m_abs.start(2)] + NEW_ABSTRACT + text[m_abs.end(2) :]
    print("[OK MD]   ABSTRACT")

    assert text.count(OLD_45_ERRATA) == 1
    text = text.replace(OLD_45_ERRATA, NEW_45_ERRATA, 1)
    print("[OK MD]   4.5 errata")

    assert text.count(OLD_TAB14_F6) == 1
    text = text.replace(OLD_TAB14_F6, NEW_TAB14_F6, 1)
    print("[OK MD]   Tabla 14 fila 6")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica conteos de palabras (250–300), erratas corregidas, negritas e invariantes globales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    p_res = next(p for p in d.paragraphs[:25] if "diagnóstico preliminar de operaciones" in p.text)
    p_abs = next(p for p in d.paragraphs[:25] if "Based on a preliminary information technology" in p.text)
    w_res = len(p_res.text.split())
    w_abs = len(p_abs.text.split())
    assert 250 <= w_res <= 300, f"RESUMEN fuera de 250–300 palabras: {w_res}"
    assert 250 <= w_abs <= 300, f"ABSTRACT fuera de 250–300 palabras: {w_abs}"
    for tok in ("[Z]", "[X]", "[Y]%", "77,00%", "12,46", "90,62%", "gpt-6.2-astra", "Float32Array"):
        assert tok in p_res.text, f"Falta {tok} en RESUMEN"
    for tok in ("[Z]", "[X]", "[Y]%", "77.00%", "12.46", "90.62%", "gpt-6.2-astra", "Float32Array"):
        assert tok in p_abs.text, f"Falta {tok} en ABSTRACT"

    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )
    assert OLD_45_ERRATA not in full_docx and OLD_45_ERRATA not in md
    assert NEW_45_ERRATA in full_docx and NEW_45_ERRATA in md
    t14_blob = "\n".join(c.text for r in d.tables[13].rows for c in r.cells)
    assert "RAG_APPROVAL_RESOLUTION_PENALTY" not in t14_blob
    assert "RAG_MAX_CHUNKS_PER_DOC" not in t14_blob
    assert NEW_TAB14_F6 in t14_blob and NEW_TAB14_F6 in md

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
    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert len(refs) == 115 and drawings == 10 and tables == 14
    assert fig_refs == 10 and tab_refs == 14 and dollars == 0

    print(
        f"[VERIFICACION OK] RESUMEN={w_res}w, ABSTRACT={w_abs}w, Refs={len(refs)}, Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34=0."
    )


def main() -> None:
    ws_docx = apply_docx()
    ws_md = apply_md()
    verify(ws_docx, ws_md)


if __name__ == "__main__":
    main()
