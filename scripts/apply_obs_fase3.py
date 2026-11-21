"""
Aplica las 5 observaciones de revisión de Fase 3 en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md:
1. Corrige el título de Figura 9 en el cuerpo (4.5.2) y en el Índice de figuras preservando el campo PAGEREF _RefFig9.
2. Unifica la cita APA 7 en 4.5.1 a (Anaya & Rodríguez, 2026) manteniendo intacta la entrada en 8. REFERENCIAS.
3. Ensancha la primera columna de Tabla 12 en +0,3 cm (1,5 -> 1,8 cm; suma exacta 8504 dxa = 15,0 cm).
4. Compacta verticalmente Tabla 7 y aplica keep_with_next en su última fila para evitar el huérfano de Fuente:.
5. Suprime el salto de página previo innecesario (page_break_before) en Tabla 11 conservando keep_with_next.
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
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

OLD_FIG9_TITLE = (
    "Distribución comparada de latencias totales de inferencia por módulo temático "
    "en la Cuarta Tanda (diagramas de caja)"
)
NEW_FIG9_TITLE = (
    "Comparativa de latencia media de inferencia por módulo temático "
    "en la Cuarta Tanda (segundos)"
)

OLD_ANAYA_CITE = "(Anaya Sánchez & Rodríguez Mendoza, 2026)"
NEW_ANAYA_CITE = "(Anaya & Rodríguez, 2026)"

# Suma exacta: 1021 + 2211 + 1077 + 1247 + 1361 + 1587 = 8504 dxa (15,0 cm; col 0 = 1,8 cm)
TABLA12_NEW_WIDTHS_DXA = [1021, 2211, 1077, 1247, 1361, 1587]


def add_run_tnr(
    p,
    text: str,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 12.0,
) -> None:
    """Agrega un run con fuente Times New Roman negra."""
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size_pt)
    r.font.color.rgb = RGBColor(0, 0, 0)
    if bold:
        r.bold = True
    if italic:
        r.italic = True


def set_index_pageref_entry(p, label_text: str, bm_name: str, cached_page: str) -> None:
    """Reconstruye una línea de índice con tabulador de puntos (8504 dxa) y campo PAGEREF dinámico."""
    p_el = p._p
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)

    p_pr = p_el.get_or_add_pPr()
    for old_tabs in list(p_pr.findall(qn("w:tabs"))):
        p_pr.remove(old_tabs)
    p_pr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="8504"/></w:tabs>'))

    r_pr_xml = (
        f'<w:rPr {nsdecls("w")}>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        '<w:color w:val="000000"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        "</w:rPr>"
    )

    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:t xml:space="preserve">{label_text}</w:t></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:tab/></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>'))
    p_el.append(
        parse_xml(f'<w:r {nsdecls("w")}><w:instrText xml:space="preserve"> PAGEREF {bm_name} \\h </w:instrText></w:r>')
    )
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}>{r_pr_xml}<w:t>{cached_page}</w:t></w:r>'))
    p_el.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>'))


def find_table_after(doc, para):
    """Devuelve la primera tabla (docx.table.Table) posterior al párrafo indicado."""
    el = para._p.getnext()
    while el is not None:
        if el.tag == qn("w:tbl"):
            return next(t for t in doc.tables if t._tbl is el)
        el = el.getnext()
    raise RuntimeError(f"No se encontró tabla tras el párrafo {para.text!r}")


def find_para_after_table(doc, tbl):
    """Devuelve el párrafo inmediatamente posterior a una tabla dada."""
    nxt = tbl._tbl.getnext()
    if nxt is None or nxt.tag != qn("w:p"):
        raise RuntimeError("No se encontró párrafo tras la tabla")
    return next(p for p in doc.paragraphs if p._p is nxt)


def apply_docx(path: Path) -> None:
    """Aplica las 5 correcciones quirúrgicas sobre el archivo Word."""
    doc = docx.Document(str(path))
    ns_w = nsdecls("w")

    if doc.settings._element.find(qn("w:updateFields")) is None:
        doc.settings._element.append(parse_xml(f'<w:updateFields {ns_w} w:val="true"/>'))

    # 1. Título de Figura 9 (cuerpo 4.5.2 e Índice de figuras)
    idx_fig9 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "Figura 9")
    p_fig9_num = doc.paragraphs[idx_fig9]
    bms_fig9 = [b.get(qn("w:name")) for b in p_fig9_num._p.findall(f".//{{{W_NS}}}bookmarkStart")]
    assert "_RefFig9" in bms_fig9, f"Se esperaba marcador _RefFig9 en Figura 9, hallados: {bms_fig9}"

    p_fig9_title = doc.paragraphs[idx_fig9 + 1]
    assert p_fig9_title.text.strip() == OLD_FIG9_TITLE, f"Título inesperado en Figura 9: {p_fig9_title.text!r}"
    for child in list(p_fig9_title._p):
        if child.tag != qn("w:pPr"):
            p_fig9_title._p.remove(child)
    add_run_tnr(p_fig9_title, NEW_FIG9_TITLE, italic=True, size_pt=12.0)

    p_idx_fig9 = next(
        p
        for p in doc.paragraphs[:45]
        if p.style.name == "Normal" and p.text.strip().startswith("Figura 9:")
    )
    set_index_pageref_entry(p_idx_fig9, f"Figura 9: {NEW_FIG9_TITLE}", "_RefFig9", "100")

    # 2. Cita APA 7 en 4.5.1 (sin alterar 8. REFERENCIAS)
    body_anaya_matches = []
    for p in doc.paragraphs:
        if p.text.strip() == "8. REFERENCIAS":
            break
        if "Anaya Sánchez & Rodríguez Mendoza, 2026" in p.text:
            body_anaya_matches.append(p)
    assert len(body_anaya_matches) == 1, f"Se esperaba 1 coincidencia en cuerpo, hay {len(body_anaya_matches)}"

    p_451 = body_anaya_matches[0]
    replaced_cite = False
    for r in p_451.runs:
        if "Anaya Sánchez & Rodríguez Mendoza, 2026" in r.text:
            r.text = r.text.replace("Anaya Sánchez & Rodríguez Mendoza, 2026", "Anaya & Rodríguez, 2026")
            replaced_cite = True
    assert replaced_cite, "La cita de Anaya Sánchez & Rodríguez Mendoza, 2026 no pudo reemplazarse en un run contiguo"

    # 3. Ensanchar primera columna de Tabla 12 (+0,3 cm -> 1,8 cm = 1021 dxa; total 8504 dxa)
    idx_t12 = next(i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 12")
    tbl12 = find_table_after(doc, doc.paragraphs[idx_t12])
    assert len(tbl12.columns) == 6 and len(tbl12.rows) == 5, (
        f"Dimensiones inesperadas en Tabla 12: {len(tbl12.rows)}x{len(tbl12.columns)}"
    )

    tbl12_grid = tbl12._tbl.tblGrid
    for gc in list(tbl12_grid):
        tbl12_grid.remove(gc)
    for w_dxa in TABLA12_NEW_WIDTHS_DXA:
        tbl12_grid.append(parse_xml(f'<w:gridCol {ns_w} w:w="{w_dxa}"/>'))

    for row in tbl12.rows:
        for c_idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            old_w = tc_pr.find(qn("w:tcW"))
            if old_w is not None:
                tc_pr.remove(old_w)
            tc_pr.append(parse_xml(f'<w:tcW {ns_w} w:w="{TABLA12_NEW_WIDTHS_DXA[c_idx]}" w:type="dxa"/>'))

    # 4. Compactar Tabla 7 y mantener última fila pegada a Fuente:
    idx_t7 = next(i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 7")
    p_t7 = doc.paragraphs[idx_t7]
    p_t7_title = doc.paragraphs[idx_t7 + 1]
    tbl7 = find_table_after(doc, p_t7_title)
    p_t7_src = find_para_after_table(doc, tbl7)
    assert p_t7_src.text.strip().startswith("Fuente:"), f"Párrafo inesperado tras Tabla 7: {p_t7_src.text!r}"

    p_t7.paragraph_format.space_before = Pt(6)
    p_t7.paragraph_format.space_after = Pt(1)
    p_t7.paragraph_format.keep_with_next = True
    p_t7_title.paragraph_format.keep_with_next = True
    p_t7_src.paragraph_format.space_before = Pt(3)

    tbl7_pr = tbl7._tbl.tblPr
    old_mar = tbl7_pr.find(qn("w:tblCellMar"))
    if old_mar is not None:
        tbl7_pr.remove(old_mar)
    tbl7_pr.append(
        parse_xml(
            f"""
            <w:tblCellMar {ns_w}>
                <w:top w:w="45" w:type="dxa"/>
                <w:bottom w:w="45" w:type="dxa"/>
                <w:left w:w="90" w:type="dxa"/>
                <w:right w:w="90" w:type="dxa"/>
            </w:tblCellMar>
            """
        )
    )

    last_row_idx = len(tbl7.rows) - 1
    for r_idx, row in enumerate(tbl7.rows):
        for cell in row.cells:
            for cp in cell.paragraphs:
                cp.paragraph_format.line_spacing = 1.08
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(0.5)
                if r_idx in (0, last_row_idx):
                    cp.paragraph_format.keep_with_next = True

    # 5. Eliminar salto de página innecesario antes de Tabla 11
    idx_t11 = next(i for i, p in enumerate(doc.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 11")
    p_t11 = doc.paragraphs[idx_t11]
    p_t11_title = doc.paragraphs[idx_t11 + 1]
    tbl11 = find_table_after(doc, p_t11_title)

    p_t11.paragraph_format.page_break_before = False
    p11_pr = p_t11._p.pPr
    if p11_pr is not None:
        for pb_el in list(p11_pr.findall(qn("w:pageBreakBefore"))):
            p11_pr.remove(pb_el)

    assert p_t11.paragraph_format.keep_with_next is True
    assert p_t11_title.paragraph_format.keep_with_next is True
    for cell in tbl11.rows[0].cells:
        for cp in cell.paragraphs:
            assert cp.paragraph_format.keep_with_next is True

    dual_save(doc, DOCUMENT_DEFAULT_NAME)


def apply_md(path: Path) -> None:
    """Sincroniza los cambios textuales en TESIS.md preservando saltos de línea originales."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    text = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    assert text.count(OLD_FIG9_TITLE) == 3, f"Se esperaban 3 ocurrencias en TESIS.md, hay {text.count(OLD_FIG9_TITLE)}"
    text = text.replace(OLD_FIG9_TITLE, NEW_FIG9_TITLE)

    assert text.count(OLD_ANAYA_CITE) == 1, f"Se esperaba 1 ocurrencia de cita en TESIS.md, hay {text.count(OLD_ANAYA_CITE)}"
    text = text.replace(OLD_ANAYA_CITE, NEW_ANAYA_CITE)

    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(text)


def verify(docx_path: Path, md_path: Path) -> None:
    """Verifica programáticamente las 5 correcciones e invariantes estructurales."""
    d = docx.Document(str(docx_path))

    # 1. Título Figura 9 actualizado en cuerpo e índice, sin "diagramas de caja"
    all_para_text = "\n".join(p.text for p in d.paragraphs)
    all_tbl_text = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
    assert "diagramas de caja" not in all_para_text and "diagramas de caja" not in all_tbl_text
    assert all_para_text.count(NEW_FIG9_TITLE) == 2, (
        f"Se esperaban 2 apariciones de '{NEW_FIG9_TITLE}' en DOCX, hay {all_para_text.count(NEW_FIG9_TITLE)}"
    )

    # 2. Campos dinámicos PAGEREF intactos (11 figuras + 14 tablas antes de 1. INTRODUCCIÓN)
    idx_intro = next(i for i, p in enumerate(d.paragraphs) if p.text.strip() == "1. INTRODUCCIÓN")
    instrs = [it.text or "" for p in d.paragraphs[:idx_intro] for it in p._p.iter(qn("w:instrText"))]
    for i in range(1, 12):
        assert any(f"PAGEREF _RefFig{i}" in it for it in instrs), f"Falta campo PAGEREF _RefFig{i}"
    for i in range(1, 15):
        assert any(f"PAGEREF _RefTab{i}" in it for it in instrs), f"Falta campo PAGEREF _RefTab{i}"

    # 3. Cita APA 7 Anaya & Rodríguez en 4.5.1 y 107 referencias intactas
    assert "Anaya Sánchez & Rodríguez Mendoza, 2026" not in all_para_text
    assert "Anaya Sánchez & Rodríguez Mendoza, 2026" not in all_tbl_text
    assert all_para_text.count(NEW_ANAYA_CITE) == 1
    # Confirmar formato de negrita intacto en P402
    p402 = next(p for p in d.paragraphs if NEW_ANAYA_CITE in p.text)
    bold_runs = [r.text for r in p402.runs if r.bold]
    assert len(bold_runs) == 3, f"Se esperaban 3 runs en negrita en 4.5.1, hallados: {bold_runs}"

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
    assert len(refs) == 107, f"Se esperaban 107 referencias, hay {len(refs)}"
    assert any(r.startswith("Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026)") for r in refs)

    # 4. Tabla 12 anchos exactos
    idx_t12 = next(i for i, p in enumerate(d.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 12")
    tbl12 = find_table_after(d, d.paragraphs[idx_t12])
    grid12 = [int(c.get(qn("w:w"))) for c in tbl12._tbl.tblGrid.findall(qn("w:gridCol"))]
    assert grid12 == TABLA12_NEW_WIDTHS_DXA and sum(grid12) == 8504, grid12
    for row in tbl12.rows:
        tcws = [int(c._tc.find(f".//{qn('w:tcW')}").get(qn("w:w"))) for c in row.cells]
        assert tcws == TABLA12_NEW_WIDTHS_DXA, tcws

    # 5. Tabla 7 compactación y keep_with_next en última fila
    idx_t7 = next(i for i, p in enumerate(d.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 7")
    tbl7 = find_table_after(d, d.paragraphs[idx_t7 + 1])
    mar7 = tbl7._tbl.tblPr.find(qn("w:tblCellMar"))
    assert mar7.find(qn("w:top")).get(qn("w:w")) == "45"
    assert mar7.find(qn("w:bottom")).get(qn("w:w")) == "45"
    for r_idx, row in enumerate(tbl7.rows):
        for cell in row.cells:
            for cp in cell.paragraphs:
                assert round(cp.paragraph_format.line_spacing * 240) == 259
                if r_idx == len(tbl7.rows) - 1:
                    assert cp.paragraph_format.keep_with_next is True

    # 6. Tabla 11 sin page_break_before
    p_t11 = next(p for p in d.paragraphs if p.style.name == "Normal" and p.text.strip() == "Tabla 11")
    assert not p_t11.paragraph_format.page_break_before
    if p_t11._p.pPr is not None:
        assert p_t11._p.pPr.find(qn("w:pageBreakBefore")) is None
    assert p_t11.paragraph_format.keep_with_next is True

    # 7. Placeholders 4.5.4 y 4.5.5 intactos
    assert "[Redacción correspondiente a 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]" in all_para_text
    assert "[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]" in all_para_text

    # 8. Verificación espejo TESIS.md (índice + título figura + alt text de imagen = 3)
    md = md_path.read_text(encoding="utf-8")
    assert "diagramas de caja" not in md
    assert md.count(NEW_FIG9_TITLE) == 3, f"Se esperaban 3 apariciones en TESIS.md, hay {md.count(NEW_FIG9_TITLE)}"
    assert OLD_ANAYA_CITE not in md and md.count(NEW_ANAYA_CITE) == 1
    assert "Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026)" in md

    print(
        "[OK] 5 observaciones Fase 3 aplicadas y verificadas: "
        "Figura 9 actualizada (cuerpo + PAGEREF), (Anaya & Rodríguez, 2026) en 4.5.1, "
        "Tabla 12 col0=1021 dxa (1,8 cm), Tabla 7 compactada + Fuente: unida, "
        "Tabla 11 sin salto previo, 107 refs intactas."
    )


def main() -> None:
    """Ejecuta respaldo preventivo, aplica los 5 cambios en DOCX/MD y verifica."""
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
