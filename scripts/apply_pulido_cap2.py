"""
Script quirúrgico para aplicar 3 pulidos menores en el Capítulo 2 y Referencias (Puntos 1, 2 y 3):
1. Eliminar residuos de "serverless" que friccionan con Docker/VPS:
   - En 2.2.4.2: "en entornos serverless" -> "en arquitecturas web modernas y contenerizadas"
   - En 2.2.4.6: "En sistemas *serverless*" -> "En entornos contenerizados y *serverless*"
   - En Referencias (Vercel, 2024): "*Next.js App Router and Vercel deployment documentation*"
     -> "*Next.js App Router documentation*" (manteniendo intactas las otras 86 referencias).
2. Ajustar anchos de columna y márgenes de celda de la tabla de operacionalización (doc.tables[0])
   para eliminar cortes de palabra sin guion en "Escala / Unidad" (milisegundos, automatizadas, disponibilidad):
   - Anchos (dxa, suma = 8504 = 15,00 cm): [1474, 1361, 2154, 1587, 1928] (2.6, 2.4, 3.8, 2.8, 3.4 cm)
   - tblCellMar left/right: 100 -> 80 dxa (top/bottom se mantienen en 80 dxa).
3. Renumerar "Tabla 2: Operacionalización de variables del proyecto" -> "Tabla 1: ..." en:
   - TESIS.md (TOC, encabezado y nueva entrada bajo "# Índice de tablas")
   - DOCX (Heading 3 preservando _Toc246085174, caché SDT y nueva entrada antes del sectPr de Índice de tablas).

NO realiza ninguna modificación sobre Winkler et al. (2020) (Punto 4 queda intacto para validación previa).
"""

from __future__ import annotations

import sys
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
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor, Twips
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Suma exacta = 8504 dxa (15.00 cm imprimibles: 21.0 - 3.5 - 2.5 cm)
# [Variable (2.6 cm), Dimensiones (2.4 cm), Indicadores (3.8 cm), Escala / Unidad (2.8 cm), Instrumentos (3.4 cm)]
NEW_WIDTHS_DXA = [1474, 1361, 2154, 1587, 1928]

OLD_2242_PHRASE = "en entornos serverless"
NEW_2242_PHRASE = "en arquitecturas web modernas y contenerizadas"

OLD_2246_RUN_PREFIX = "). En sistemas "
NEW_2246_RUN_PREFIX = "). En entornos contenerizados y "

OLD_VERCEL_TITLE = "Next.js App Router and Vercel deployment documentation"
NEW_VERCEL_TITLE = "Next.js App Router documentation"

OLD_TABLA_TITLE = "Tabla 2: Operacionalización de variables del proyecto"
NEW_TABLA_TITLE = "Tabla 1: Operacionalización de variables del proyecto"


def get_bookmarks(p) -> list[str]:
    return [b.attrib.get(f"{{{W_NS}}}name") for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def extract_docx_references(doc: docx.Document) -> list[str]:
    refs: list[str] = []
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
                refs.append(t)
    return refs


def apply_to_docx(docx_path: Path) -> tuple[list[str], str]:
    print(f"[DOCX] Cargando {docx_path}...")
    doc = docx.Document(str(docx_path))

    # Capturar estado previo para verificar invarianza estricta
    orig_refs = extract_docx_references(doc)
    assert len(orig_refs) == 87, f"Se esperaban 87 referencias, encontradas: {len(orig_refs)}"
    winkler_232_before = next(
        (p.text for p in doc.paragraphs if "(Winkler et al., 2020)" in p.text and "variable dependiente" in p.text.lower()),
        None,
    )
    assert winkler_232_before is not None, "No se encontró mención a (Winkler et al., 2020) en 2.3.2 del DOCX"

    # 1. Punto 1a: 2.2.4.2
    p_2242 = next((p for p in doc.paragraphs if OLD_2242_PHRASE in p.text), None)
    assert p_2242 is not None, f"No se encontró '{OLD_2242_PHRASE}' en DOCX"
    replaced_2242 = False
    for r in p_2242.runs:
        if OLD_2242_PHRASE in r.text:
            r.text = r.text.replace(OLD_2242_PHRASE, NEW_2242_PHRASE)
            replaced_2242 = True
            break
    assert replaced_2242, "No se pudo reemplazar frase en run de 2.2.4.2"

    # 1. Punto 1b: 2.2.4.6 (mantener run en cursiva 'serverless')
    p_2246 = next(
        (p for p in doc.paragraphs if "Prisma ORM" in p.text and "En sistemas serverless" in p.text),
        None,
    )
    assert p_2246 is not None, "No se encontró 'En sistemas serverless' en 2.2.4.6 en DOCX"
    replaced_2246 = False
    for idx, r in enumerate(p_2246.runs):
        if OLD_2246_RUN_PREFIX in r.text:
            assert idx + 1 < len(p_2246.runs) and p_2246.runs[idx + 1].text == "serverless"
            assert p_2246.runs[idx + 1].italic is True
            r.text = r.text.replace(OLD_2246_RUN_PREFIX, NEW_2246_RUN_PREFIX)
            replaced_2246 = True
            break
    assert replaced_2246, "No se pudo reemplazar prefijo en run de 2.2.4.6"

    # 1. Punto 1c: Vercel. (2024) en 8. REFERENCIAS
    p_vercel = next((p for p in doc.paragraphs if p.text.startswith("Vercel. (2024). ")), None)
    assert p_vercel is not None, "No se encontró referencia 'Vercel. (2024).' en DOCX"
    replaced_vercel = False
    for r in p_vercel.runs:
        if OLD_VERCEL_TITLE in r.text:
            assert r.italic is True
            r.text = r.text.replace(OLD_VERCEL_TITLE, NEW_VERCEL_TITLE)
            replaced_vercel = True
            break
    assert replaced_vercel, "No se pudo reemplazar título de Vercel. (2024) en DOCX"

    # 2. Punto 2: Ajustar anchos y márgenes internos de doc.tables[0]
    assert len(doc.tables) >= 1, "No se encontró la tabla de operacionalización en DOCX"
    tbl = doc.tables[0]._tbl

    grid_cols = tbl.tblGrid.findall(qn("w:gridCol"))
    assert len(grid_cols) == 5, f"Se esperaban 5 gridCol, encontrados {len(grid_cols)}"
    for col_el, w in zip(grid_cols, NEW_WIDTHS_DXA):
        col_el.set(qn("w:w"), str(w))

    trs = tbl.findall(qn("w:tr"))
    assert len(trs) == 6, f"Se esperaban 6 filas en la tabla, encontradas {len(trs)}"
    for tr in trs:
        tcs = tr.findall(qn("w:tc"))
        assert len(tcs) == 5, f"Se esperaban 5 <w:tc> por fila, encontrados {len(tcs)}"
        for ci, tc in enumerate(tcs):
            tc_pr = tc.find(qn("w:tcPr"))
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                tc.insert(0, tc_pr)
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(NEW_WIDTHS_DXA[ci]))
            tc_w.set(qn("w:type"), "dxa")

    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    assert tbl_w is not None and tbl_w.get(qn("w:w")) == "8504"
    tbl_cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    assert tbl_cell_mar is not None, "No se encontró <w:tblCellMar>"
    for side in ("left", "right"):
        side_el = tbl_cell_mar.find(qn(f"w:{side}"))
        assert side_el is not None, f"Falta {side} en tblCellMar"
        side_el.set(qn("w:w"), "80")
        side_el.set(qn("w:type"), "dxa")

    # 3. Punto 3a: Encabezado de tabla (Heading 3, preservar _Toc246085174)
    p_tabla_heading = next((p for p in doc.paragraphs if OLD_TABLA_TITLE in p.text), None)
    assert p_tabla_heading is not None, f"No se encontró '{OLD_TABLA_TITLE}' en DOCX"
    assert "_Toc246085174" in get_bookmarks(p_tabla_heading)
    replaced_heading = False
    for r in p_tabla_heading.runs:
        if OLD_TABLA_TITLE in r.text:
            r.text = r.text.replace(OLD_TABLA_TITLE, NEW_TABLA_TITLE)
            replaced_heading = True
            break
    assert replaced_heading, "No se pudo actualizar run del encabezado de Tabla"

    # 3. Punto 3b: Caché SDT del TOC
    sdts = doc.element.body.findall(f".//{{{W_NS}}}sdt")
    assert len(sdts) >= 1, "No se encontró SDT de Tabla de contenidos"
    sdt_updated = 0
    for sdt in sdts:
        for t_el in sdt.findall(f".//{{{W_NS}}}t"):
            if t_el.text == OLD_TABLA_TITLE:
                t_el.text = NEW_TABLA_TITLE
                sdt_updated += 1
    assert sdt_updated == 1, f"Se esperaba actualizar 1 entrada SDT, actualizadas: {sdt_updated}"

    # 3. Punto 3c: Actualizar "Índice de tablas" sin alterar <w:sectPr> del párrafo siguiente
    idx_tablas_i = next(
        (i for i, p in enumerate(doc.paragraphs) if p.style.name == "Heading 1" and p.text.strip() == "Índice de tablas"),
        None,
    )
    assert idx_tablas_i is not None, "No se encontró Heading 1 'Índice de tablas'"
    p_after_idx = doc.paragraphs[idx_tablas_i + 1]
    if NEW_TABLA_TITLE not in p_after_idx.text:
        assert "sectPr" in p_after_idx._p.xml, "El párrafo posterior a 'Índice de tablas' debe contener <w:sectPr>"
        p_entry = p_after_idx.insert_paragraph_before("")
        p_entry.style = doc.styles["Normal"]
        pf = p_entry.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(6)
        pf.line_spacing = 1.5
        pf.left_indent = None
        pf.first_line_indent = None
        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.tab_stops.add_tab_stop(Twips(8504), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

        for txt in (NEW_TABLA_TITLE, "\t", "51"):
            r = p_entry.add_run(txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)

    # Guardado dual (maneja Windows/macOS y reporta si OneDrive no está montado)
    try:
        dual_save(doc, DOCUMENT_DEFAULT_NAME)
    except PermissionError as exc:
        print(
            f"\n[BLOQUEO] No se pudo guardar {docx_path}: el archivo está abierto en Microsoft Word.\n"
            f"Detalle: {exc}\nCierra Word y vuelve a intentar."
        )
        sys.exit(2)

    return orig_refs, winkler_232_before


def apply_to_markdown(md_path: Path) -> str:
    print(f"[MD] Cargando {md_path}...")
    content = md_path.read_text(encoding="utf-8")

    # Guardar texto previo de 2.3.2 para verificar no-edición de Punto 4
    winkler_line_before = next(
        (ln for ln in content.splitlines() if "(Winkler et al., 2020)" in ln and "variable dependiente" in ln.lower()),
        None,
    )
    assert winkler_line_before is not None, "No se encontró mención a (Winkler et al., 2020) en 2.3.2 de TESIS.md"

    # Punto 1
    assert content.count(OLD_2242_PHRASE) == 1, "Se esperaba 1 ocurrencia en 2.2.4.2"
    content = content.replace(OLD_2242_PHRASE, NEW_2242_PHRASE)

    old_2246_md = "En sistemas *serverless*"
    new_2246_md = "En entornos contenerizados y *serverless*"
    assert content.count(old_2246_md) == 1, "Se esperaba 1 ocurrencia en 2.2.4.6"
    content = content.replace(old_2246_md, new_2246_md)

    assert content.count(OLD_VERCEL_TITLE) == 1, "Se esperaba 1 ocurrencia de Vercel. (2024)"
    content = content.replace(OLD_VERCEL_TITLE, NEW_VERCEL_TITLE)

    # Punto 3: TOC + Encabezado
    assert content.count(OLD_TABLA_TITLE) == 2, f"Se esperaban 2 ocurrencias de '{OLD_TABLA_TITLE}'"
    content = content.replace(OLD_TABLA_TITLE, NEW_TABLA_TITLE)

    # Punto 3: Poblar Índice de tablas en TESIS.md si aún está vacío
    idx_marker = "# Índice de tablas\n\n---"
    idx_replacement = (
        "# Índice de tablas\n\n"
        "| Tabla | Pág. |\n"
        "| :--- | :---: |\n"
        f"| {NEW_TABLA_TITLE} | 51 |\n\n"
        "---"
    )
    assert idx_marker in content, "No se encontró bloque vacío '# Índice de tablas' en TESIS.md"
    content = content.replace(idx_marker, idx_replacement, 1)

    with open(md_path, "w", encoding="utf-8", newline="\r\n") as f:
        f.write(content)

    print(f"[MD] Guardado actualizado: {md_path}")
    return winkler_line_before


def verify_all(docx_path: Path, md_path: Path, orig_refs: list[str], winkler_232_docx: str, winkler_232_md: str) -> None:
    print("\n[VERIFY] Recargando y verificando DOCX y TESIS.md desde disco...")
    vdoc = docx.Document(str(docx_path))
    full_docx_text = "\n".join(p.text for p in vdoc.paragraphs)

    # Punto 1 DOCX
    assert OLD_2242_PHRASE not in full_docx_text
    assert "En sistemas serverless" not in full_docx_text
    assert OLD_VERCEL_TITLE not in full_docx_text
    assert NEW_2242_PHRASE in full_docx_text
    assert "En entornos contenerizados y serverless" in full_docx_text
    p_2246 = next(p for p in vdoc.paragraphs if "En entornos contenerizados y serverless" in p.text)
    assert any(r.text == "serverless" and r.italic is True for r in p_2246.runs), "Se perdió cursiva en *serverless*"
    p_vercel = next(p for p in vdoc.paragraphs if p.text.startswith("Vercel. (2024). "))
    assert p_vercel.text == "Vercel. (2024). Next.js App Router documentation. Vercel Inc. https://nextjs.org/docs/app"
    assert any(r.text == NEW_VERCEL_TITLE and r.italic is True for r in p_vercel.runs), "Se perdió cursiva en Vercel. (2024)"

    # Verificar invarianza de las otras 86 referencias
    final_refs = extract_docx_references(vdoc)
    assert len(final_refs) == 87
    orig_others = [r for r in orig_refs if not r.startswith("Vercel. (2024). ")]
    final_others = [r for r in final_refs if not r.startswith("Vercel. (2024). ")]
    assert len(orig_others) == 86 and orig_others == final_others, "Se alteró alguna de las otras 86 referencias"

    # Punto 2 DOCX
    tbl = vdoc.tables[0]._tbl
    grid_ws = [c.get(qn("w:w")) for c in tbl.tblGrid.findall(qn("w:gridCol"))]
    expected_ws = [str(w) for w in NEW_WIDTHS_DXA]
    assert grid_ws == expected_ws, f"gridCol={grid_ws} != {expected_ws}"
    for ri, tr in enumerate(tbl.findall(qn("w:tr"))):
        tcs = tr.findall(qn("w:tc"))
        row_ws = [tc.find(qn("w:tcPr")).find(qn("w:tcW")).get(qn("w:w")) for tc in tcs]
        assert row_ws == expected_ws, f"Fila {ri} tcW={row_ws} != {expected_ws}"
    cm = tbl.tblPr.find(qn("w:tblCellMar"))
    assert cm.find(qn("w:left")).get(qn("w:w")) == "80"
    assert cm.find(qn("w:right")).get(qn("w:w")) == "80"

    # Punto 3 DOCX
    assert "Tabla 2" not in full_docx_text
    p_h = next(p for p in vdoc.paragraphs if NEW_TABLA_TITLE in p.text and p.style.name == "Heading 3")
    assert "_Toc246085174" in get_bookmarks(p_h), "Se perdió marcador _Toc246085174"

    sdts = vdoc.element.body.findall(f".//{{{W_NS}}}sdt")
    sdt_texts = [t.text for s in sdts for t in s.findall(f".//{{{W_NS}}}t")]
    assert NEW_TABLA_TITLE in sdt_texts
    assert OLD_TABLA_TITLE not in sdt_texts

    idx_i = next(i for i, p in enumerate(vdoc.paragraphs) if p.style.name == "Heading 1" and p.text.strip() == "Índice de tablas")
    assert vdoc.paragraphs[idx_i + 1].text == f"{NEW_TABLA_TITLE}\t51"
    assert "sectPr" in vdoc.paragraphs[idx_i + 2]._p.xml, "Se perdió <w:sectPr> tras Índice de tablas"

    # Punto 4 intacto en DOCX
    assert any(p.text == winkler_232_docx for p in vdoc.paragraphs), "Punto 4 fue alterado en 2.3.2 DOCX"
    last_row_instr = vdoc.tables[0].rows[5].cells[4].text
    assert "Encuesta de satisfacción del usuario final (Winkler et al., 2020)" in last_row_instr, (
        "Punto 4 fue alterado en fila 5 de Tabla 1 DOCX"
    )

    # Verificaciones en TESIS.md
    vmd = md_path.read_text(encoding="utf-8")
    assert OLD_2242_PHRASE not in vmd
    assert "En sistemas *serverless*" not in vmd
    assert OLD_VERCEL_TITLE not in vmd
    assert "Tabla 2" not in vmd
    assert NEW_2242_PHRASE in vmd
    assert "En entornos contenerizados y *serverless*" in vmd
    assert f"*{NEW_VERCEL_TITLE}*" in vmd
    assert vmd.count(NEW_TABLA_TITLE) == 3  # TOC + Índice de tablas + Heading 3
    assert winkler_232_md in vmd, "Punto 4 fue alterado en 2.3.2 TESIS.md"
    assert "Encuesta de satisfacción del usuario final (Winkler et al., 2020)" in vmd, (
        "Punto 4 fue alterado en Tabla 1 TESIS.md"
    )

    print(
        "  [OK] Verificación completada:\n"
        "       - Punto 1: 2.2.4.2, 2.2.4.6 y Vercel (2024) actualizados; 86 referencias restantes idénticas.\n"
        "       - Punto 2: tblGrid y 6x5 tcW actualizados a [2.6, 2.4, 3.8, 2.8, 3.4] cm (tblCellMar L/R=80 dxa).\n"
        "       - Punto 3: Tabla 2 -> Tabla 1 en Heading 3 (_Toc246085174 intacto), SDT, Índice de tablas (sectPr intacto) y MD.\n"
        "       - Punto 4: Winkler et al. (2020) 100% intacto sin modificar."
    )


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)

    try:
        backup = create_backup(ws_docx)
        print(f"[BACKUP] Respaldo previo creado en: {backup}")
    except PermissionError as exc:
        print(f"[BLOQUEO] El archivo {ws_docx} está bloqueado ({exc}). Cierra Microsoft Word.")
        sys.exit(2)

    orig_refs, winkler_232_docx = apply_to_docx(ws_docx)
    winkler_232_md = apply_to_markdown(ws_md)
    verify_all(ws_docx, ws_md, orig_refs, winkler_232_docx, winkler_232_md)


if __name__ == "__main__":
    main()
