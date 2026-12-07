"""
Aplica las observaciones finales de Fase 3 sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md:
1. Documenta en 4.5.2 y Tabla 12 la trazabilidad verificada en código y resultados JSON de las
   4 tandas CRISP-ML(Q) (especialmente la causa raíz del salto de 20,00% en Tanda 3 a 99,00%
   en Tanda 4: restricción previa maxOutputTokens = 600 que truncó 38/50 respuestas y ruido de
   3 documentos fuera de alcance antes del filtro INDEXED/DEINDEXED y la calibración a
   maxOutputTokens = 2048 y top_k = 4). Alinea también la referencia cruzada en 4.5.3.
2. Retira todas las negritas dentro de párrafos corridos desde 3.1 hasta 4.5.3 para homologar
   estrictamente el estilo APA 7 (sección 6.22) de los Capítulos 1 y 2, conservando títulos
   numerados, etiquetas Tabla X/Figura X, tablas completas y todas las cursivas.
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
from docx.shared import Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

TABLA12_EXPECTED_WIDTHS_DXA = [1021, 2211, 1077, 1247, 1361, 1587]

NEW_452_P1_MD = (
    "El experimento comparativo evolucionó a través de cuatro tandas metodológicas sucesivas concebidas como "
    "compuertas iterativas de aseguramiento de calidad (*quality gates*) bajo CRISP-ML(Q) (Studer et al., 2021), "
    "lo que permitió diagnosticar y aislar progresivamente el impacto de la conectividad de red, el nivel de "
    "razonamiento del árbitro LLM, los límites de generación de salida, la pureza del índice documental y la "
    "descentralización del nodo remoto Edge (ver Tabla 12; Gu et al., 2026; Zheng et al., 2023). En las dos "
    "primeras corridas exploratorias con `gemini-3.5-flash` (mientras el servidor operaba aún con un tope "
    "heredado de `maxOutputTokens = 600` y `top_k = 3`), la Tanda 1 registró una ventaja inicial de `55,00%` "
    "frente a `14,00%` bajo alta latencia de enlace (`91,76 s` en RAG), mientras que la Tanda 2 (en red "
    "optimizada con precarga en memoria) revirtió el perfil temporal al demostrar que RAG puede responder un "
    "`38,5%` más rápido que la inferencia paramétrica local (`7,47 s` frente a `12,15 s`, con `45,00%` frente a "
    "`6,00%` en exactitud)."
)

NEW_452_P2_MD = (
    "El salto decisivo entre la Tercera Tanda (`20,00%`) y la Cuarta Tanda Oficial (`99,00%`) bajo el mismo "
    "árbitro estricto `gemini-3.8-flash` obedece a dos causas raíz técnicas verificadas en el control de "
    "versiones del aplicativo (`feature/V2`) y en los registros JSON del benchmark, cuya subsanación ejemplifica "
    "el ciclo de depuración iterativa de CRISP-ML(Q) (Studer et al., 2021). En primer lugar, al introducir "
    "`gemini-3.8-flash` con razonamiento interno (*thinking process*) en la Tanda 3 manteniendo todavía la "
    "restricción previa de `maxOutputTokens = 600` en `/api/chat`, el presupuesto de tokens resultó insuficiente "
    "para contener simultáneamente el razonamiento y la salida procedimental completa: 38 de las 50 respuestas de "
    "RAG (`76,0%`) se truncaron abruptamente a mitad de frase (desplomando la longitud media de `189,8` a "
    "`59,0` palabras, con cortes de hasta `9` palabras) y derivaron en `37` veredictos incorrectos por omisión "
    "pese a registrar `0,0%` de alucinaciones (Google, 2026). En segundo lugar, las corridas preliminares "
    "arrastraban ruido semántico por documentos institucionales adicionales ajenos a la muestra acotada de 13 "
    "manuales (llegando a recuperarse tres reglamentos fuera de alcance en la Tanda 3, circunstancia que explica "
    "los `37` registros totales en biblioteca frente a los `13` activos visibles en la Figura 6). Para la Cuarta "
    "Tanda Oficial se aplicó una depuración controlada en dos hitos: se validó el filtro `INDEXED`/`DEINDEXED` "
    "para restringir estrictamente el motor RAG a los 13 manuales oficiales y se calibraron en código los "
    "parámetros de generación y recuperación, elevando `maxOutputTokens` de `600` a `2048` (`+241,3%`), "
    "ampliando `top_k` de `3` a `4` fragmentos (con `6` ramas y `40` candidatos en la poda ToC), flexibilizando "
    "los umbrales jerárquicos de afinidad (`0,35` a `0,20` en artículos y `0,40` a `0,25` en capítulos, con red "
    "de seguridad semántica `≥ 0,35`) y ajustando el *prompt* del sistema para respuestas estructuradas paso a "
    "paso (Gao et al., 2023; Lewis et al., 2020). Con estas correcciones frente a Gemma-4 Fine-Tuned servido "
    "remotamente vía Ollama y Cloudflare Tunnel (`ai-desa.sipangpt.com`; Cloudflare, Inc., 2026; Ollama, 2024), "
    "el truncamiento cayó a `0/50` casos (`241,1` palabras medias) y la exactitud de Sipán-STAIR ascendió del "
    "`20,00%` al `99,00%` con cero alucinaciones bajo el mismo juez estricto."
)

TABLA12_CELL_UPDATES = {
    (1, 1): "Red de conectividad limitada; maxOutputTokens = 600, top_k = 3; Gemma-4 local vs. Gemini base; Juez gemini-3.5-flash y prueba exploratoria Jev",
    (2, 1): "Red optimizada con precarga en memoria; maxOutputTokens = 600, top_k = 3; Juez gemini-3.5-flash",
    (3, 1): "Actualización a gemini-3.8-flash (razonamiento medio) aún con maxOutputTokens = 600, top_k = 3 e índice sin filtrar documentos DEINDEXED",
    (3, 5): "Tope de 600 tokens truncó 38/50 respuestas RAG (59,0 palabras medias) y se recuperaron 3 docs. fuera de alcance (0,0% alucinaciones).",
    (4, 1): "Índice depurado (13 manuales INDEXED), maxOutputTokens = 2048, top_k = 4, ToC flexibilizado + gemini-3.8-flash vs. Gemma-4 remoto (ai-desa.sipangpt.com)",
    (4, 5): "0/50 truncamientos (241,1 palabras medias) y 0,0% alucinaciones en RAG frente a 92,0% en FT (+94,00 pp).",
}

NEW_TABLA12_SRC_MD = (
    "*Fuente:* Matriz consolidada de ejecuciones `tanda_1` a `tanda_4` y trazabilidad de calibración en el "
    "repositorio del sistema, auditadas bajo protocolo Reference-Guided LLM-as-a-Judge (Gu et al., 2026; Studer "
    "et al., 2021; Zheng et al., 2023)."
)

OLD_453_ANCHOR = "antes de la calibración final de la Cuarta Tanda (Tabla 12)."
NEW_453_ANCHOR = "antes de depurar el índice documental y ampliar el límite de tokens de salida en la Cuarta Tanda (Tabla 12)."


def add_run_tnr(
    p,
    text: str,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 12.0,
) -> None:
    """Agrega un run negro en fuente Times New Roman."""
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size_pt)
    r.font.color.rgb = RGBColor(0, 0, 0)
    if bold:
        r.bold = True
    if italic:
        r.italic = True


def add_formatted_runs_tnr(p, md_text: str, size_pt: float = 12.0) -> None:
    """Renderiza *cursiva* y `código` en runs Times New Roman negros sin introducir negritas."""
    tokens = re.split(r"(`[^`]+`|\*[^*]+\*)", md_text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("`") and tok.endswith("`"):
            add_run_tnr(p, tok[1:-1], size_pt=size_pt)
        elif tok.startswith("*") and tok.endswith("*"):
            add_run_tnr(p, tok[1:-1], italic=True, size_pt=size_pt)
        else:
            add_run_tnr(p, tok, size_pt=size_pt)


def find_table_after(doc, para):
    """Retorna la primera tabla posterior al párrafo indicado."""
    el = para._p.getnext()
    while el is not None:
        if el.tag == qn("w:tbl"):
            return next(t for t in doc.tables if t._tbl is el)
        el = el.getnext()
    raise RuntimeError(f"No se encontró tabla tras {para.text!r}")


def find_para_after_table(doc, tbl):
    """Retorna el párrafo inmediatamente posterior a la tabla dada."""
    nxt = tbl._tbl.getnext()
    if nxt is None or nxt.tag != qn("w:p"):
        raise RuntimeError("No se encontró párrafo tras la tabla")
    return next(p for p in doc.paragraphs if p._p is nxt)


def strip_bold_from_run(r) -> None:
    """Elimina cualquier atributo o nodo XML de negrita preservando cursiva y tipografía."""
    r.bold = None
    r_pr = r._r.find(qn("w:rPr"))
    if r_pr is not None:
        for tag in ("b", "bCs"):
            for el in list(r_pr.findall(qn(f"w:{tag}"))):
                r_pr.remove(el)


def run_has_explicit_bold(r) -> bool:
    """Indica si un run posee negrita activa a nivel de propiedad o XML."""
    if r.bold:
        return True
    r_pr = r._r.find(qn("w:rPr"))
    if r_pr is None:
        return False
    for tag in ("b", "bCs"):
        el = r_pr.find(qn(f"w:{tag}"))
        if el is not None:
            val = el.get(qn("w:val"))
            if val not in ("0", "false"):
                return True
    return False


def apply_docx(path: Path) -> None:
    """Aplica la documentación de tandas en 4.5.2/Tabla 12/4.5.3 y retira negritas en prosa Cap. 3-4."""
    doc = docx.Document(str(path))

    # --- Parte A: 4.5.2, Tabla 12 y 4.5.3 ---
    p_452_1 = next(p for p in doc.paragraphs if p.text.startswith("El experimento comparativo evolucionó a través de"))
    for child in list(p_452_1._p):
        if child.tag != qn("w:pPr"):
            p_452_1._p.remove(child)
    p_452_1.style = doc.styles["Normal"]
    p_452_1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_452_1.paragraph_format.line_spacing = 1.5
    p_452_1.paragraph_format.space_before = Pt(0)
    p_452_1.paragraph_format.space_after = Pt(6)
    add_formatted_runs_tnr(p_452_1, NEW_452_P1_MD, size_pt=12.0)

    p_t12_num = next(p for p in doc.paragraphs if p.style.name == "Normal" and p.text.strip() == "Tabla 12")
    p_452_2 = p_t12_num.insert_paragraph_before("")
    p_452_2.style = doc.styles["Normal"]
    p_452_2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_452_2.paragraph_format.line_spacing = 1.5
    p_452_2.paragraph_format.space_before = Pt(0)
    p_452_2.paragraph_format.space_after = Pt(6)
    add_formatted_runs_tnr(p_452_2, NEW_452_P2_MD, size_pt=12.0)

    tbl12 = find_table_after(doc, p_t12_num)
    assert len(tbl12.rows) == 5 and len(tbl12.columns) == 6
    for (r_idx, c_idx), new_val in TABLA12_CELL_UPDATES.items():
        cp = tbl12.rows[r_idx].cells[c_idx].paragraphs[0]
        for child in list(cp._p):
            if child.tag != qn("w:pPr"):
                cp._p.remove(child)
        cp.paragraph_format.line_spacing = 1.15
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(2)
        add_run_tnr(cp, new_val, bold=(r_idx == 4), size_pt=9.5)

    p_t12_src = find_para_after_table(doc, tbl12)
    assert p_t12_src.text.strip().startswith("Fuente:"), f"Párrafo inesperado tras Tabla 12: {p_t12_src.text!r}"
    for child in list(p_t12_src._p):
        if child.tag != qn("w:pPr"):
            p_t12_src._p.remove(child)
    p_t12_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_t12_src.paragraph_format.space_before = Pt(4)
    p_t12_src.paragraph_format.space_after = Pt(8)
    p_t12_src.paragraph_format.line_spacing = 1.15
    add_formatted_runs_tnr(p_t12_src, NEW_TABLA12_SRC_MD, size_pt=10.0)

    p_453_shield = next(p for p in doc.paragraphs if OLD_453_ANCHOR in p.text)
    replaced_453 = False
    for r in p_453_shield.runs:
        if OLD_453_ANCHOR in r.text:
            r.text = r.text.replace(OLD_453_ANCHOR, NEW_453_ANCHOR)
            replaced_453 = True
    assert replaced_453, "No se halló ancla en 4.5.3 para actualizar referencia cruzada"

    # --- Parte B: Retirar TODAS las negritas de prosa corrida en Capítulos 3 y 4 ---
    in_34 = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if p.style.name == "Heading 1" and t.startswith("3."):
            in_34 = True
            continue
        if in_34 and p.style.name == "Heading 1" and t.startswith("5."):
            break
        if not in_34:
            continue
        if p.style.name.startswith("Heading"):
            continue
        if re.fullmatch(r"(?:Tabla|Figura)\s+\d+", t):
            continue
        for r in p.runs:
            strip_bold_from_run(r)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)


def apply_md(path: Path) -> None:
    """Sincroniza los cambios de tandas y el retiro de negritas en Cap. 3-4 de TESIS.md."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    text = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. Reemplazar párrafo 1 de 4.5.2 e insertar párrafo 2 antes de **Tabla 12**
    p_old_452 = re.compile(
        r"El experimento comparativo evolucionó a través de.*?(?=\n\n\*\*Tabla 12\*\*)",
        flags=re.DOTALL,
    )
    assert len(p_old_452.findall(text)) == 1
    text = p_old_452.sub(f"{NEW_452_P1_MD}\n\n{NEW_452_P2_MD}", text, count=1)

    # 2. Actualizar filas y Fuente de Tabla 12
    old_t12_table = "\n".join(
        [
            "| Tanda 1 | Red de conectividad limitada; Gemma-4 local vs. Gemini base; Juez gemini-3.5-flash y apoyo Jev | 14,00% (3 C / 8 P / 39 I) | 55,00% (22 C / 11 P / 17 I) | 11,89 s / 91,76 s | Alta penalización de red en RAG; primera confirmación de superioridad fáctica (+41,00 puntos porcentuales). |",
            "| Tanda 2 | Red optimizada con precarga en memoria; Juez gemini-3.5-flash | 6,00% (1 C / 4 P / 45 I) | 45,00% (19 C / 7 P / 24 I) | 12,15 s / 7,47 s | Reversión temporal: con red estable, RAG resultó 38,5% más veloz que la inferencia local de Gemma-4. |",
            "| Tanda 3 | Actualización de RAG y Juez LLM a gemini-3.8-flash con razonamiento medio | 13,00% (5 C / 3 P / 42 I) | 20,00% (7 C / 6 P / 37 I) | 11,47 s / 8,43 s | El juez gemini-3.8-flash incrementó drásticamente el rigor sobre citas y pasos procedimentales completos. |",
            "| Tanda 4 (Oficial) | Gemma-4 remoto vía Cloudflare Tunnel (ai-desa.sipangpt.com) vs. Sipán-STAIR completo + gemini-3.8-flash | 5,00% (1 C / 3 P / 46 I) | 99,00% (49 C / 1 P / 0 I) | 13,64 s / 45,00 s | Cero alucinaciones en RAG (0,0%) frente a 92,0% en FT; brecha neta de +94,00 puntos porcentuales. |",
        ]
    )
    new_t12_table = "\n".join(
        [
            f"| Tanda 1 | {TABLA12_CELL_UPDATES[(1, 1)]} | 14,00% (3 C / 8 P / 39 I) | 55,00% (22 C / 11 P / 17 I) | 11,89 s / 91,76 s | Alta penalización de red en RAG; primera confirmación de superioridad fáctica (+41,00 puntos porcentuales). |",
            f"| Tanda 2 | {TABLA12_CELL_UPDATES[(2, 1)]} | 6,00% (1 C / 4 P / 45 I) | 45,00% (19 C / 7 P / 24 I) | 12,15 s / 7,47 s | Reversión temporal: con red estable, RAG resultó 38,5% más veloz que la inferencia local de Gemma-4. |",
            f"| Tanda 3 | {TABLA12_CELL_UPDATES[(3, 1)]} | 13,00% (5 C / 3 P / 42 I) | 20,00% (7 C / 6 P / 37 I) | 11,47 s / 8,43 s | {TABLA12_CELL_UPDATES[(3, 5)]} |",
            f"| Tanda 4 (Oficial) | {TABLA12_CELL_UPDATES[(4, 1)]} | 5,00% (1 C / 3 P / 46 I) | 99,00% (49 C / 1 P / 0 I) | 13,64 s / 45,00 s | {TABLA12_CELL_UPDATES[(4, 5)]} |",
        ]
    )
    assert text.count(old_t12_table) == 1
    text = text.replace(old_t12_table, new_t12_table, 1)

    old_t12_src = "*Fuente:* Matriz consolidada de ejecuciones `tanda_1` a `tanda_4` auditadas bajo protocolo Reference-Guided LLM-as-a-Judge (Zheng et al., 2023)."
    assert text.count(old_t12_src) == 1
    text = text.replace(old_t12_src, NEW_TABLA12_SRC_MD, 1)

    # 3. Alinear 4.5.3
    assert text.count(OLD_453_ANCHOR) == 1
    text = text.replace(OLD_453_ANCHOR, NEW_453_ANCHOR, 1)

    # 4. Parte B: Retirar negritas en prosa corrida entre # 3. DISEÑO METODOLÓGICO y # 5. DISCUSIÓN DE RESULTADOS
    lines = text.split("\n")
    in_34 = False
    out_lines: list[str] = []
    for line in lines:
        s = line.strip()
        if s.startswith("# 3. "):
            in_34 = True
            out_lines.append(line)
            continue
        if in_34 and s.startswith("# 5. "):
            in_34 = False
            out_lines.append(line)
            continue
        if in_34:
            if s.startswith("#") or s.startswith("|") or re.fullmatch(r"\*\*(?:Tabla|Figura)\s+\d+\*\*", s):
                out_lines.append(line)
            else:
                cleaned = re.sub(r"\*\*(.+?)\*\*", r"\1", line)
                assert "**" not in cleaned, f"'**' residual en línea MD Cap. 3-4: {cleaned[:100]!r}"
                out_lines.append(cleaned)
        else:
            out_lines.append(line)

    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write("\n".join(out_lines))


def verify(docx_path: Path, md_path: Path) -> None:
    """Verifica todos los invariantes técnicos, APA 7, negritas y referencias en DOCX y MD."""
    d = docx.Document(str(docx_path))
    all_para_text = "\n".join(p.text for p in d.paragraphs)
    all_tbl_text = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)

    # 1. Cero '$', cero fugas USS y conteo de tablas/figuras
    assert "$" not in all_para_text and "$" not in all_tbl_text
    for leak in ("Universidad Señor de Sipán", "uss.edu.pe"):
        assert leak not in all_para_text and leak not in all_tbl_text
    assert not re.search(r"\bUSS\b", all_para_text) and not re.search(r"\bUSS\b", all_tbl_text)
    assert len(d.tables) == 14 and len(d.inline_shapes) == 11

    # 2. Parte A métricas verificadas presentes en DOCX
    for expected in (
        "quality gates",
        "maxOutputTokens = 600",
        "maxOutputTokens de 600 a 2048",
        "38 de las 50 respuestas de RAG (76,0%)",
        "189,8 a 59,0 palabras",
        "INDEXED/DEINDEXED",
        "top_k de 3 a 4",
        "241,1 palabras medias",
        NEW_453_ANCHOR,
    ):
        assert expected in all_para_text, f"Falta texto esperado en DOCX: {expected!r}"

    # Anchos y contenido Tabla 12
    idx_t12 = next(i for i, p in enumerate(d.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 12")
    tbl12 = find_table_after(d, d.paragraphs[idx_t12])
    grid12 = [int(c.get(qn("w:w"))) for c in tbl12._tbl.tblGrid.findall(qn("w:gridCol"))]
    assert grid12 == TABLA12_EXPECTED_WIDTHS_DXA and sum(grid12) == 8504, grid12
    assert "38/50 respuestas RAG" in tbl12.rows[3].cells[5].text
    assert "maxOutputTokens = 2048" in tbl12.rows[4].cells[1].text
    assert all(cp.runs[0].bold for cp in (tbl12.rows[4].cells[1].paragraphs[0], tbl12.rows[4].cells[5].paragraphs[0]))

    # 3. Parte B: 0 negritas en prosa corrida de Cap. 3 y 4; etiquetas Tabla/Figura y encabezados intactos
    in_34 = False
    kept_labels = 0
    for p in d.paragraphs:
        t = p.text.strip()
        if p.style.name == "Heading 1" and t.startswith("3."):
            in_34 = True
            continue
        if in_34 and p.style.name == "Heading 1" and t.startswith("5."):
            break
        if not in_34:
            continue
        if p.style.name.startswith("Heading"):
            continue
        if re.fullmatch(r"(?:Tabla|Figura)\s+\d+", t):
            assert any(r.bold for r in p.runs), f"Se perdió negrita en etiqueta: {t!r}"
            kept_labels += 1
            continue
        bad_bold = [r.text for r in p.runs if run_has_explicit_bold(r) and r.text.strip()]
        assert not bad_bold, f"Negrita residual en prosa Cap. 3-4 ({t[:40]!r}): {bad_bold}"
    assert kept_labels == 24, f"Se esperaban 24 etiquetas Tabla/Figura en Cap. 3-4, hay {kept_labels}"

    # Cabeceras de todas las tablas conservan negrita
    for t_idx, tbl in enumerate(d.tables):
        assert any(r.bold for c in tbl.rows[0].cells for cp in c.paragraphs for r in cp.runs), f"Tabla {t_idx+1} sin cabecera en negrita"

    # Cap. 1-2 conservan exactamente los 6 párrafos no-Heading con negrita
    in_12, c12 = False, 0
    for p in d.paragraphs:
        t = p.text.strip()
        if p.style.name == "Heading 1" and t.startswith("1. "):
            in_12 = True
        if p.style.name == "Heading 1" and t.startswith("3. "):
            break
        if in_12 and not p.style.name.startswith("Heading"):
            if any(run_has_explicit_bold(r) and r.text.strip() for r in p.runs):
                c12 += 1
    assert c12 == 6, f"Se esperaban 6 párrafos no-Heading con negrita en Cap. 1-2, hay {c12}"

    # Cursivas intactas en Cap. 3-4
    for it_term in ("quality gates", "thinking process", "prompt", "guardrail", "serverless", "Ground Truth", "Fuente:", "Nota."):
        assert any(
            r.italic and it_term in r.text
            for p in d.paragraphs
            if it_term in p.text
            for r in p.runs
        ), f"Falta cursiva en término: {it_term!r}"

    # 4. PAGEREF _RefFig1..11 y _RefTab1..14
    idx_intro = next(i for i, p in enumerate(d.paragraphs) if p.text.strip() == "1. INTRODUCCIÓN")
    instrs = [it.text or "" for p in d.paragraphs[:idx_intro] for it in p._p.iter(qn("w:instrText"))]
    for i in range(1, 12):
        assert any(f"PAGEREF _RefFig{i}" in it for it in instrs), f"Falta PAGEREF _RefFig{i}"
    for i in range(1, 15):
        assert any(f"PAGEREF _RefTab{i}" in it for it in instrs), f"Falta PAGEREF _RefTab{i}"

    # 5. Exactamente 108 referencias y placeholders 4.5.4/4.5.5
    inside, refs = False, []
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            inside = True
            continue
        if inside:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                refs.append(t)
    assert len(refs) == 108, f"Se esperaban 108 refs en DOCX, hay {len(refs)}"
    assert "[Redacción correspondiente a 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]" in all_para_text
    assert "[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]" in all_para_text

    # 6. Verificación espejo en TESIS.md
    md = md_path.read_text(encoding="utf-8").replace("\r\n", "\n")
    for expected_md in (
        "*quality gates*",
        "`maxOutputTokens = 600`",
        "`maxOutputTokens` de `600` a `2048`",
        "38 de las 50 respuestas de RAG (`76,0%`)",
        "`INDEXED`/`DEINDEXED`",
        "`top_k` de `3` a `4`",
        "`241,1` palabras medias",
        "Tope de 600 tokens truncó 38/50 respuestas RAG",
        NEW_453_ANCHOR,
    ):
        assert expected_md in md, f"Falta en TESIS.md: {expected_md!r}"

    cap34_md = md.split("# 3. DISEÑO METODOLÓGICO")[1].split("# 5. DISCUSIÓN DE RESULTADOS")[0]
    for line in cap34_md.split("\n"):
        s = line.strip()
        if not s or s.startswith("#") or s.startswith("|") or re.fullmatch(r"\*\*(?:Tabla|Figura)\s+\d+\*\*", s):
            continue
        assert "**" not in s, f"Negrita '**' residual en prosa de TESIS.md: {s[:100]!r}"

    print(
        "[OK] Fase 3-C verificada: trazabilidad de 4 tandas (600->2048 tokens e índice depurado) "
        "en 4.5.2/Tabla 12/4.5.3, 0 negritas en prosa Cap. 3-4 (24 etiquetas y 14 tablas intactas), "
        "cursivas/PAGEREF/108 refs verificados."
    )


def main() -> None:
    """Ejecuta respaldo, aplica cambios en DOCX y MD, y verifica íntegramente."""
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
