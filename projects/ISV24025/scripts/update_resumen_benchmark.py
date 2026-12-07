"""Actualización de los resultados oficiales de tanda_10 en RESUMEN y ABSTRACT.

Incorpora la metodología de arbitraje ciego cross-provider (gpt-6.2-astra en Azure OpenAI)
sobre el motor Sipán-STAIR optimizado (gemini-4-hydrogen, búsqueda híbrida exacta en RAM
Float32Array KNN + BM25 + RRF y expansión de vecinos) y reemplaza las cifras previas por
las métricas oficiales vigentes de tanda_10 en .docx y TESIS.md.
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
    evaluate_sync,
    get_workspace_path,
)

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

NEW_RESUMEN = (
    "A partir del diagnóstico preliminar de operaciones de tecnologías de la información que reporta una demanda "
    "asistencial estimada de 1400 a 1500 solicitudes por ciclo académico con demoras de resolución de hasta 72 horas "
    "en una universidad privada en la región Lambayeque (en adelante, la institución bajo estudio), la presente "
    "investigación tuvo como objetivo desarrollar un chatbot basado en arquitecturas Transformer para optimizar el "
    "soporte a las operaciones tecnológicas institucionales. La metodología correspondió a una investigación aplicada "
    "con enfoque mixto y diseño cuasi-experimental con post-prueba. La muestra documental comprendió trece manuales de "
    "usuario y reglamentos oficiales vigentes, seleccionados intencionalmente para el soporte de TI a partir del acervo "
    "normativo público institucional y organizados en cinco módulos. A partir de este acervo se sintetizó un corpus "
    "balanceado de 400 conversaciones en formato ShareGPT (70% monoturno y 30% multiturno), aplicándose ajuste fino "
    "mediante adaptación de bajo rango (LoRA) sobre el modelo razonador Gemma-4-E2B-it cuantizado a GGUF e "
    "implementándose paralelamente el motor optimizado de generación aumentada por recuperación jerárquica Sipán-STAIR "
    "sobre PostgreSQL (impulsado por gemini-4-hydrogen con búsqueda híbrida exacta en RAM Float32Array KNN + BM25 + "
    "RRF y expansión de vecinos). La evaluación técnica comparativa sobre un banco de pruebas ciego de 50 casos "
    "mediante el protocolo Reference-Guided LLM-as-a-Judge ciego entre proveedores distintos (*cross-provider*) con "
    "gpt-6.2-astra (Azure OpenAI), diseñado para eliminar el sesgo de auto-preferencia, evidenció que Sipán-STAIR "
    "alcanzó un 77,00% de exactitud global (32 respuestas correctas, 13 parciales y 5 incorrectas; 100,00% en "
    "*Normativa y Trámites* y 90,62% en diálogos multiturno sin fallos) frente al 2,00% obtenido por Gemma-4 "
    "Fine-Tuned (0 correctas, 2 parciales y 48 incorrectas), estableciendo una brecha de +75,00 puntos porcentuales "
    "(38,5× superior). Asimismo, Sipán-STAIR registró una latencia media de 12,46 segundos por consulta frente a "
    "11,28 segundos en Gemma-4 Fine-Tuned, reduciendo drásticamente las alucinaciones explícitas desde un 96,0% "
    "(48/50) hasta el 8,0% (4/50, -88,0 puntos porcentuales) y alcanzando un 90,0% de orientación útil verificable "
    "(45/50). La evaluación de usabilidad y satisfacción con una muestra de [Z] usuarios finales reportó una "
    "puntuación media de [X] puntos en la escala SUS y una satisfacción del [Y]%. Se concluye que la recuperación "
    "jerárquica híbrida sobre Transformers constituye una solución técnicamente viable y superior para fortalecer la "
    "precisión normativa del soporte tecnológico universitario."
)

NEW_ABSTRACT = (
    "Based on the preliminary information technology operations diagnosis reporting an estimated service demand of "
    "1,400 to 1,500 support requests per academic semester with resolution delays of up to 72 hours at a private "
    "university in the Lambayeque region (hereinafter, the university under study), this research aimed to develop "
    "an artificial intelligence chatbot based on Transformer architectures to optimize institutional technological "
    "operations support. The methodological design corresponded to applied research with a mixed approach and "
    "quasi-experimental post-test design. The documentary sample comprised thirteen active official user manuals and "
    "university regulations, purposively selected for IT support from the institution's public regulatory corpus and "
    "organized into five modules. From this corpus, a balanced dataset of 400 conversations was synthesized in "
    "ShareGPT format (70% single-turn and 30% multi-turn), applying fine-tuning via Low-Rank Adaptation (LoRA) on "
    "the quantized Gemma-4-E2B-it reasoning model in GGUF format, and concurrently implementing the optimized "
    "Sipán-STAIR hierarchical retrieval-augmented generation engine on PostgreSQL (powered by gemini-4-hydrogen with "
    "exact in-memory hybrid search via Float32Array KNN + BM25 + RRF and neighbor expansion). Technical comparative "
    "evaluation across a blind 50-case benchmark using a blind cross-provider Reference-Guided LLM-as-a-Judge protocol "
    "powered by gpt-6.2-astra (Azure OpenAI) to eliminate self-enhancement bias revealed that Sipán-STAIR achieved "
    "77.00% overall factual accuracy (32 correct, 13 partial, and 5 incorrect responses; 100.00% in *Normativa y "
    "Trámites* and 90.62% in multi-turn dialogues with zero failures) compared to 2.00% attained by Gemma-4 "
    "Fine-Tuned (0 correct, 2 partial, and 48 incorrect), establishing a net advantage of +75.00 percentage points "
    "(38.5× higher). Furthermore, Sipán-STAIR recorded an average query latency of 12.46 seconds versus 11.28 "
    "seconds for Gemma-4 Fine-Tuned, drastically reducing explicit hallucinations from 96.0% (48/50) to 8.0% "
    "(4/50, -88.0 percentage points) and achieving 90.0% verifiable useful guidance (45/50). Usability and "
    "satisfaction assessment conducted with a sample of [Z] end users reported an average score of [X] points on the "
    "System Usability Scale (SUS) and a user satisfaction level of [Y]%. It is concluded that structure-aware hybrid "
    "hierarchical retrieval over Transformers constitutes a technically viable and superior solution for strengthening "
    "regulatory accuracy in higher education technological support."
)


def _write_runs_with_italics(p, markup_text: str) -> None:
    """Reemplaza el contenido de `p` aplicando Times New Roman 12 pt y cursivas `*...*`."""
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    for part in re.split(r"(\*[^*]+\*)", markup_text):
        if not part:
            continue
        is_italic = part.startswith("*") and part.endswith("*")
        txt = part[1:-1] if is_italic else part
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_italic:
            r.italic = True


def update_docx(docx_file: Path) -> None:
    """Actualiza exactamente los párrafos de RESUMEN y ABSTRACT en el documento Word."""
    doc = docx.Document(str(docx_file))
    resumen_hits = 0
    abstract_hits = 0

    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith("A partir del diagnóstico preliminar de operaciones de tecnologías de la información"):
            _write_runs_with_italics(p, NEW_RESUMEN)
            resumen_hits += 1
        elif t.startswith("Based on the preliminary information technology operations diagnosis"):
            _write_runs_with_italics(p, NEW_ABSTRACT)
            abstract_hits += 1

    assert resumen_hits == 1, f"Se esperaba 1 párrafo RESUMEN en .docx, hallados={resumen_hits}"
    assert abstract_hits == 1, f"Se esperaba 1 párrafo ABSTRACT en .docx, hallados={abstract_hits}"
    print("[OK DOCX] RESUMEN y ABSTRACT actualizados con cifras de tanda_10.")

    _, od_path = dual_save(doc, docx_file.name)
    if od_path:
        evaluate_sync(od_path)


def update_markdown(md_file: Path) -> None:
    """Sincroniza # RESUMEN y # ABSTRACT en TESIS.md con terminadores LF."""
    content = md_file.read_text(encoding="utf-8").replace("\r\n", "\n")

    resumen_pattern = re.compile(
        r"(# RESUMEN\s*\n\n)A partir del diagnóstico preliminar.*?(?=\n\n\*\*\*Palabras claves:\*\*\*)",
        flags=re.DOTALL,
    )
    content, n_res = resumen_pattern.subn(lambda m: m.group(1) + NEW_RESUMEN, content)
    assert n_res == 1, f"Se esperaba 1 bloque RESUMEN en TESIS.md, hallados={n_res}"

    abstract_pattern = re.compile(
        r"(# ABSTRACT\s*\n\n)Based on the preliminary information technology operations diagnosis.*?(?=\n\n\*\*\*Keywords:\*\*\*)",
        flags=re.DOTALL,
    )
    content, n_abs = abstract_pattern.subn(lambda m: m.group(1) + NEW_ABSTRACT, content)
    assert n_abs == 1, f"Se esperaba 1 bloque ABSTRACT en TESIS.md, hallados={n_abs}"

    md_file.write_text(content, encoding="utf-8", newline="\n")
    print("[OK MD]   RESUMEN y ABSTRACT actualizados en TESIS.md.")


def verify(ws_docx: Path, md_file: Path) -> None:
    """Verifica ausencia de cifras antiguas en preliminares y paridad estructural global."""
    doc = docx.Document(str(ws_docx))
    md_text = md_file.read_text(encoding="utf-8").replace("\r\n", "\n")

    resumen_docx = next(
        p.text.strip()
        for p in doc.paragraphs
        if p.text.strip().startswith("A partir del diagnóstico preliminar")
    )
    abstract_docx = next(
        p.text.strip()
        for p in doc.paragraphs
        if p.text.strip().startswith("Based on the preliminary information technology")
    )

    m_res = re.search(r"# RESUMEN\s*\n\n(.*?)\n\n\*\*\*Palabras claves:\*\*\*", md_text, flags=re.DOTALL)
    m_abs = re.search(r"# ABSTRACT\s*\n\n(.*?)\n\n\*\*\*Keywords:\*\*\*", md_text, flags=re.DOTALL)
    assert m_res and m_abs
    assert m_res.group(1).strip().replace("*", "") == resumen_docx
    assert m_abs.group(1).strip().replace("*", "") == abstract_docx

    for token in (
        "gpt-6.2-astra",
        "gemini-4-hydrogen",
        "Float32Array KNN + BM25 + RRF",
        "77,00%",
        "2,00%",
        "+75,00 puntos porcentuales",
        "38,5×",
        "96,0%",
        "8,0%",
        "-88,0 puntos porcentuales",
        "90,0%",
        "100,00%",
        "90,62%",
        "12,46",
        "11,28",
        "[Z]",
        "[X]",
        "[Y]%",
    ):
        assert token in resumen_docx, f"Falta '{token}' en RESUMEN .docx"

    for token in (
        "gpt-6.2-astra",
        "gemini-4-hydrogen",
        "Float32Array KNN + BM25 + RRF",
        "77.00%",
        "2.00%",
        "+75.00 percentage points",
        "38.5×",
        "96.0%",
        "8.0%",
        "-88.0 percentage points",
        "90.0%",
        "100.00%",
        "90.62%",
        "12.46",
        "11.28",
        "[Z]",
        "[X]",
        "[Y]%",
    ):
        assert token in abstract_docx, f"Falta '{token}' en ABSTRACT .docx"

    for stale_pat in (r"(?<!\d)99,00%", r"(?<!\d)5,00%", r"(?<!\d)0,0%", r"(?<!\d)45,00\b", r"(?<!\d)13,64\b", r"total fiabilidad"):
        assert not re.search(stale_pat, resumen_docx), f"Patrón antiguo '{stale_pat}' aún presente en RESUMEN"
    for stale_pat in (
        r"(?<!\d)99\.00%",
        r"(?<!\d)5\.00%",
        r"(?<!\d)0\.0%",
        r"(?<!\d)45\.00\b",
        r"(?<!\d)13\.64\b",
        r"absolute institutional factual correctness",
    ):
        assert not re.search(stale_pat, abstract_docx), f"Patrón antiguo '{stale_pat}' aún presente en ABSTRACT"

    total_drawings = len(doc.element.body.findall(f".//{{{W_NS}}}drawing"))
    assert total_drawings == 11, f"Se esperaban 11 imágenes, hay {total_drawings}"
    assert len(doc.tables) == 14, f"Se esperaban 14 tablas, hay {len(doc.tables)}"

    m_refs = re.search(r"# 8\. REFERENCIAS\s*\n\n(.*?)\n---\s*\n\n# 9\. ANEXOS", md_text, flags=re.DOTALL)
    assert m_refs is not None
    refs_count = len([x for x in m_refs.group(1).strip().split("\n\n") if x.strip()])
    assert refs_count == 113, f"Se esperaban 113 referencias, hay {refs_count}"

    w_res = len(resumen_docx.split())
    w_abs = len(abstract_docx.split())
    print(
        f"[VERIFICACION OK] Palabras=(RESUMEN:{w_res}, ABSTRACT:{w_abs}), "
        f"Drawings={total_drawings}, Tablas={len(doc.tables)}, Refs={refs_count}"
    )


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    md_file = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    assert ws_docx.exists() and md_file.exists()

    create_backup(ws_docx)
    update_docx(ws_docx)
    update_markdown(md_file)
    verify(ws_docx, md_file)


if __name__ == "__main__":
    main()
