"""Aplicación quirúrgica de 6 observaciones de blindaje para sustentación (Cap. 1, 2, 3 y 4).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Obs. 1 (1.5 Teórica, 1.5 Green AI y 2.2.3): reemplaza la idea de articulación sinérgica en
   producción por contrastación empírica controlada entre Rama A (LoRA local) y Rama B (RAG
   productiva).
2. Obs. 2 (3.5.2.d): corrige la atribución del tamaño muestral SUS (muestras prácticas de 15 a 30
   usuarios en Brooke, 1996; Lorincz et al., 2026).
3. Obs. 3 (2.2.1.4): precisa la postura de Mol et al. (2020) frente a los subfactores de usabilidad y
   facilidad de aprendizaje de Khan et al. (2025).
4. Obs. 4 (4.2.3): añade el matiz de generalización sintáctica frente a retención fáctica normativa
   en generación abierta (referenciando la sección 4.5.2).
5. Obs. 5 (1.1): corrige "incremento exponencial" por "incremento sostenido y significativo".
6. Obs. 6 (4.2.1): aclara el salto de 29,5 Wh en procesador a ~37,8 Wh en toma eléctrica (pérdidas
   de conversión AC-DC y consumo base del sistema).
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

# Reemplazos en runs planos (idénticos en TESIS.md y .docx)
# (etiqueta, old_text, new_text)
PLAIN_REPLACEMENTS: list[tuple[str, str, str]] = [
    (
        "Obs. 1a.1 - 1.5 Teórica (articulación -> contrastación)",
        "La investigación fundamenta la articulación entre técnicas de Ajuste Fino Eficiente en Parámetros (",
        "La investigación fundamenta la contrastación empírica controlada entre técnicas de Ajuste Fino Eficiente en Parámetros (",
    ),
    (
        "Obs. 1a.2 - 1.5 Teórica (cierre contrastación experimental)",
        "Esta combinación permite demostrar que la delimitación semántica de documentos oficiales preserva la coherencia normativa y el rigor fáctico en las respuestas del sistema.",
        "Esta contrastación experimental permite evaluar el límite fáctico de la adaptación paramétrica local frente a la arquitectura RAG productiva y demostrar que la delimitación semántica de documentos oficiales preserva la coherencia normativa y el rigor fáctico en las respuestas del sistema.",
    ),
    (
        "Obs. 1b - 1.5 Green AI (sinérgica -> contrastación empírica)",
        ", complementando de forma sinérgica la arquitectura de recuperación aumentada en la nube (RAG) para preservar la soberanía y la sostenibilidad de las operaciones de TI.",
        ", permitiendo establecer una contrastación empírica controlada que evalúa el límite fáctico del nodo local de bajo consumo frente a la arquitectura productiva de recuperación aumentada (RAG) y orienta decisiones sostenibles en las operaciones de TI.",
    ),
    (
        "Obs. 2 - 3.5.2.d tamaño muestral SUS (15 a 30 usuarios)",
        (
            "La literatura especializada en ingeniería de usabilidad respalda la suficiencia estadística de este "
            "tamaño muestral para la Escala de Usabilidad del Sistema (SUS), demostrando que grupos desde 12 "
            "evaluadores alcanzan estabilidad y concordancia plena en la detección de brechas de usabilidad en "
            "aplicaciones web interactivas (Brooke, 1996; Khan et al., 2025; Lorincz et al., 2026)."
        ),
        (
            "La literatura especializada en ingeniería de usabilidad sustenta la idoneidad de este tamaño muestral "
            "para la Escala de Usabilidad del Sistema (SUS), respaldando que muestras prácticas de 15 a 30 usuarios "
            "permiten obtener estimaciones confiables de usabilidad percibida en evaluaciones empíricas de "
            "plataformas web interactivas (Brooke, 1996; Lorincz et al., 2026)."
        ),
    ),
    (
        "Obs. 3 - 2.2.1.4 postura de Khan et al. (2025) sobre SUS",
        (
            "la evidencia psicométrica respalda el uso de la puntuación compuesta global unidimensional como "
            "indicador robusto de usabilidad general del sistema (Khan et al., 2025; Mol et al., 2020)."
        ),
        (
            "la evidencia psicométrica respalda el uso de la puntuación compuesta global como indicador interpretable "
            "de usabilidad general (Mol et al., 2020), complementable con el análisis de sus subfactores de "
            "usabilidad y facilidad de aprendizaje (Khan et al., 2025)."
        ),
    ),
    (
        "Obs. 4 - 4.2.3 matiz generalización sintáctica vs. retención fáctica",
        "se verifica capacidad de generalización sintáctica y ausencia de memorización espuria (Goodfellow et al., 2016; Studer et al., 2021).",
        (
            "se verifica capacidad de generalización sintáctica y ausencia de memorización espuria "
            "(Goodfellow et al., 2016; Studer et al., 2021), estabilidad de aprendizaje sintáctico que, como se "
            "demuestra en la sección 4.5.2, no garantiza por sí sola retención fáctica normativa en generación abierta."
        ),
    ),
    (
        "Obs. 5 - 1.1 incremento sostenido y significativo",
        "la demanda asistencial dirigida a los equipos de soporte técnico experimenta un incremento exponencial (Serrano et al., 2021).",
        "la demanda asistencial dirigida a los equipos de soporte técnico experimenta un incremento sostenido y significativo (Serrano et al., 2021).",
    ),
    (
        "Obs. 6 - 4.2.1 balance energético AC-DC en toma eléctrica",
        (
            "para un total cercano a 29,5 Wh en el procesador (~37,8 Wh en toma eléctrica, frente a consumos "
            "órdenes de magnitud superiores en aceleradores dedicados de centro de datos; Garg & Mittal, 2026; "
            "Green Software Foundation, 2024; Unión Europea, 2024)."
        ),
        (
            "para un total cercano a 29,5 Wh en el procesador (~37,8 Wh en toma eléctrica, estimado considerando "
            "pérdidas de conversión AC-DC y consumo base del sistema, frente a consumos órdenes de magnitud "
            "superiores en aceleradores dedicados de centro de datos; Garg & Mittal, 2026; Green Software Foundation, "
            "2024; Unión Europea, 2024)."
        ),
    ),
]

OLD_223_MD_TAIL = (
    "En los entornos organizacionales y universitarios contemporáneos, la adopción de esquemas de inferencia y "
    "procesamiento local en el borde (*Edge Inference*) asegura que las tareas de adaptación estilística y diálogo "
    "básico se ejecuten en hardware local de consumo reducido, salvaguardando credenciales y registros sensibles "
    "dentro de la infraestructura institucional sin requerir transferencias externas constantes (Zhou et al., 2019). "
    "Por su parte, para la resolución de consultas procedimentales complejas que exigen una alta fidelidad fáctica y "
    "trazabilidad normativa verificable, la arquitectura se articula con servicios de recuperación aumentada (RAG) "
    "desplegados sobre infraestructura de nube de alto rendimiento, logrando un balance óptimo entre eficiencia "
    "energética (*Green AI*), privacidad y rigor normativo verificable."
)

NEW_223_MD_TAIL = (
    "En los entornos organizacionales y universitarios contemporáneos, la adopción de esquemas de inferencia y "
    "procesamiento local en el borde (*Edge Inference*) habilita la ejecución de modelos adaptados en hardware local "
    "de consumo reducido, salvaguardando credenciales y registros sensibles dentro de la infraestructura institucional "
    "sin requerir transferencias externas constantes (Zhou et al., 2019). Sin embargo, ante consultas procedimentales "
    "que exigen una alta fidelidad fáctica y trazabilidad normativa verificable, resulta indispensable establecer una "
    "contrastación empírica controlada entre ambos paradigmas que evalúe el límite fáctico del nodo local de bajo "
    "consumo frente a la arquitectura de recuperación aumentada (RAG) desplegada para la atención productiva, "
    "fundamentando decisiones de ingeniería basadas en evidencia entre eficiencia energética (*Green AI*), privacidad "
    "y rigor normativo verificable."
)

NEW_223_DOCX_FULL_MARKUP = (
    "La proliferación de modelos de inteligencia artificial y su creciente demanda de recursos de cómputo han "
    "impulsado una transformación de los paradigmas de despliegue, promoviendo arquitecturas híbridas que combinan "
    "la potencia de modelos de frontera en la nube con esquemas de Inteligencia en el Borde (*Edge Intelligence*). "
    "De acuerdo con la formulación teórica de Zhou et al. (2019), la inteligencia en el borde fusiona las capacidades "
    "del aprendizaje automático con la computación cercana al usuario final, resolviendo los desafíos críticos de "
    "latencia en la transmisión de datos, congestión de ancho de banda en la red institucional, costos recurrentes de "
    "licenciamiento y la vulnerabilidad en la privacidad de la información. "
    + NEW_223_MD_TAIL
)


def _replace_in_single_run_or_span(p, old_plain: str, new_plain: str) -> bool:
    """Reemplaza `old_plain` en un run único o rango de runs preservando el formato del primer run."""
    full_text = p.text
    idx = full_text.find(old_plain)
    if idx == -1:
        return False

    runs = list(p.runs)
    for r in runs:
        if old_plain in r.text:
            r.text = r.text.replace(old_plain, new_plain, 1)
            return True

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


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Valida que los 9 objetivos existan exactamente una vez en DOCX y TESIS.md."""
    for label, old_txt, _ in PLAIN_REPLACEMENTS:
        docx_hits = sum(1 for p in doc.paragraphs if old_txt in p.text)
        md_hits = md_text.count(old_txt)
        assert docx_hits == 1, f"[DRY-RUN] {label} en DOCX: {docx_hits}"
        assert md_hits == 1, f"[DRY-RUN] {label} en MD: {md_hits}"
        print(f"[DRY-RUN OK] {label}")

    old_223_docx = OLD_223_MD_TAIL.replace("*", "")
    p172_hits = sum(1 for p in doc.paragraphs if old_223_docx in p.text)
    md_223_hits = md_text.count(OLD_223_MD_TAIL)
    assert p172_hits == 1, f"[DRY-RUN] Obs. 1c 2.2.3 en DOCX: {p172_hits}"
    assert md_223_hits == 1, f"[DRY-RUN] Obs. 1c 2.2.3 en MD: {md_223_hits}"
    print("[DRY-RUN OK] Obs. 1c - 2.2.3 Inteligencia en el borde")


def apply_docx(dry_run: bool = False) -> Path | None:
    """Aplica las 6 observaciones sobre el documento .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    if dry_run:
        ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
        md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
        _check_dry_run(doc, md_text)
        return None

    create_backup(ws_docx)

    for label, old_txt, new_txt in PLAIN_REPLACEMENTS:
        hits = sum(1 for p in doc.paragraphs if _replace_in_single_run_or_span(p, old_txt, new_txt))
        assert hits == 1, f"{label} en DOCX: esperadas 1, halladas={hits}"
        print(f"[OK DOCX] {label}")

    old_223_docx = OLD_223_MD_TAIL.replace("*", "")
    targets_223 = [p for p in doc.paragraphs if old_223_docx in p.text]
    assert len(targets_223) == 1, f"Obs. 1c 2.2.3 en DOCX: esperadas 1, halladas={len(targets_223)}"
    p_223 = targets_223[0]
    cap4_base.strip_all_children_except_ppr(p_223)
    cap4_base.style_body_para(p_223)
    cap4_base.add_formatted_runs(p_223, NEW_223_DOCX_FULL_MARKUP, font_size_pt=12.0)
    print("[OK DOCX] Obs. 1c - 2.2.3 Inteligencia en el borde (cursivas preservadas)")

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx


def apply_md() -> Path:
    """Sincroniza exactamente los mismos cambios en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    for label, old_txt, new_txt in PLAIN_REPLACEMENTS:
        assert text.count(old_txt) == 1, f"{label} en TESIS.md: count={text.count(old_txt)}"
        text = text.replace(old_txt, new_txt, 1)
        print(f"[OK MD]   {label}")

    assert text.count(OLD_223_MD_TAIL) == 1, f"Obs. 1c 2.2.3 en TESIS.md: count={text.count(OLD_223_MD_TAIL)}"
    text = text.replace(OLD_223_MD_TAIL, NEW_223_MD_TAIL, 1)
    print("[OK MD]   Obs. 1c - 2.2.3 Inteligencia en el borde")

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path) -> None:
    """Verifica presencia/ausencia exacta, cursivas en P80/2.2.3 e invariantes globales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    for label, old_txt, new_txt in PLAIN_REPLACEMENTS:
        assert old_txt not in full_docx, f"Texto antiguo residual en DOCX ({label})"
        assert old_txt not in md, f"Texto antiguo residual en MD ({label})"
        assert new_txt in full_docx, f"Texto nuevo ausente en DOCX ({label})"
        assert new_txt in md, f"Texto nuevo ausente en MD ({label})"

    old_223_docx = OLD_223_MD_TAIL.replace("*", "")
    new_223_docx = NEW_223_MD_TAIL.replace("*", "")
    assert old_223_docx not in full_docx and OLD_223_MD_TAIL not in md, "Texto antiguo 2.2.3 residual"
    assert new_223_docx in full_docx and NEW_223_MD_TAIL in md, "Texto nuevo 2.2.3 ausente"

    # Cursivas preservadas en 1.5 Justificación teórica (P80) y 2.2.3
    p_15 = [p for p in d.paragraphs if "Esta contrastación experimental permite evaluar el límite fáctico" in p.text]
    assert len(p_15) == 1
    italic_runs_15 = {r.text for r in p_15[0].runs if r.italic}
    for term in ("alucinación", "PEFT / LoRA", "RAG", "Sipán-STAIR"):
        assert term in italic_runs_15, f"Falta cursiva '{term}' en 1.5 Teórica: {italic_runs_15}"

    p_223 = [p for p in d.paragraphs if "despliegue, promoviendo arquitecturas híbridas" in p.text]
    assert len(p_223) == 1
    italic_runs_223 = {r.text for r in p_223[0].runs if r.italic}
    for term in ("Edge Intelligence", "Edge Inference", "Green AI"):
        assert term in italic_runs_223, f"Falta cursiva '{term}' en 2.2.3: {italic_runs_223}"
    assert not any(r.bold for r in p_223[0].runs), "2.2.3 no debe tener negritas inline"

    # Invariantes globales
    refs = cap4_base.ref_paras(d)
    assert len(refs) == 115, f"Refs={len(refs)} != 115"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT)
    assert left_count == 115, f"LEFT={left_count}/115"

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
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT={left_count}/115), Drawings={drawings}, "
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
