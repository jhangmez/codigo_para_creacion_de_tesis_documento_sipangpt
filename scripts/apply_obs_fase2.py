"""
Aplica las 4 correcciones de cierre de Fase 2 en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md:
1. Elimina la errata LaTeX ($X$ / $Y$) en 3.1.
2. Suprime el salto de página en blanco (pág. 11) entre Tabla de contenido e Índice de figuras y convierte
   Índice de figuras e Índice de tablas en campos dinámicos PAGEREF con páginas en caché actualizadas.
3. Evita título/encabezado huérfano en Tabla 2 (y cabeceras de todas las tablas) y ensancha Límite WIP en Tabla 3.
4. Unifica Tabla 1 al formato APA 7 de dos líneas sin nivel de esquema y la retira de Tabla de contenido.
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
from docx.oxml import OxmlElement, parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Pt, RGBColor  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Anchos corregidos para Tabla 3: +0,5 cm en columna Límite WIP (1,8 -> 2,3 cm = 1304 dxa), suma exacta 15,0 cm (8504 dxa)
TABLA3_NEW_WIDTHS_DXA = [1587, 2608, 1304, 3005]

# Páginas reales actualizadas (cuerpo inicia en pág. PDF 14 = pág. numerada 1)
CACHED_FIG_PAGE = ("_RefFig1", "64")
CACHED_TBL_PAGES = [
    ("Tabla 1:", "_RefTab1", "56"),
    ("Tabla 2:", "_RefTab2", "61"),
    ("Tabla 3:", "_RefTab3", "65"),
    ("Tabla 4:", "_RefTab4", "67"),
    ("Tabla 5:", "_RefTab5", "72"),
]


def add_run_tnr(p, text: str, bold: bool = False, italic: bool = False, size_pt: float = 12.0) -> None:
    """Agrega un run con fuente Times New Roman negra."""
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size_pt)
    r.font.color.rgb = RGBColor(0, 0, 0)
    if bold:
        r.bold = True
    if italic:
        r.italic = True


def strip_toc_bookmarks(p) -> None:
    """Elimina marcadores _Toc* existentes en un párrafo conservando cualquier otro contenido."""
    toc_ids = {
        b.get(qn("w:id"))
        for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")
        if (b.get(qn("w:name")) or "").startswith("_Toc")
    }
    for tag in ("bookmarkStart", "bookmarkEnd"):
        for el in list(p._p.findall(f".//{{{W_NS}}}{tag}")):
            if el.get(qn("w:id")) in toc_ids:
                el.getparent().remove(el)


def wrap_para_with_bookmark(p, bm_name: str, bm_id: int) -> None:
    """Envuelve el contenido de runs de un párrafo con bookmarkStart/bookmarkEnd sin desplazar w:pPr."""
    existing = [b.get(qn("w:name")) for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]
    if bm_name in existing:
        return
    p_el = p._p
    p_pr = p_el.find(qn("w:pPr"))
    bs = OxmlElement("w:bookmarkStart")
    bs.set(qn("w:id"), str(bm_id))
    bs.set(qn("w:name"), bm_name)
    be = OxmlElement("w:bookmarkEnd")
    be.set(qn("w:id"), str(bm_id))
    if p_pr is not None:
        p_pr.addnext(bs)
    else:
        p_el.insert(0, bs)
    p_el.append(be)


def set_index_pageref_entry(p, label_text: str, bm_name: str, cached_page: str) -> None:
    """Convierte una línea de índice en una entrada con tabulador de puntos y campo PAGEREF dinámico."""
    p_el = p._p
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)

    p_pr = p_el.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        p_el.insert(0, p_pr)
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


def next_bookmark_id(doc) -> int:
    """Calcula el siguiente identificador entero libre para marcadores en el cuerpo."""
    ids = [int(b.get(qn("w:id"))) for b in doc.element.body.iter(qn("w:bookmarkStart")) if (b.get(qn("w:id")) or "").isdigit()]
    return (max(ids) if ids else 0) + 1


def apply_docx(path: Path) -> list[str]:
    """Aplica las 4 correcciones sobre el documento Word manteniendo referencias e integridad TOC."""
    doc = docx.Document(str(path))
    body = doc.element.body

    # 0. Asegurar actualización automática de campos en settings.xml si faltara
    if doc.settings._element.find(qn("w:updateFields")) is None:
        doc.settings._element.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))

    # 1. Observación 1: Quitar $X$ y $Y$ en 3.1
    p_31 = next(p for p in doc.paragraphs if "alcance explicativo-correlacional" in p.text)
    replaced_31 = False
    for r in p_31.runs:
        if "$X$" in r.text or "$Y$" in r.text:
            r.text = r.text.replace("$X$", "X").replace("$Y$", "Y")
            replaced_31 = True
    assert replaced_31, "No se hallaron $X$/$Y$ en 3.1 del DOCX"

    # 2. Observación 4: Unificar Tabla 1 a dos líneas APA 7 sin nivel de esquema y retirarla de SDT0
    p_t1 = next(
        p
        for p in doc.paragraphs
        if p.style.name == "Heading 3" and p.text.strip() == "Tabla 1: Operacionalización de variables del proyecto"
    )
    assert p_t1._p.getnext().tag == qn("w:tbl"), "Se esperaba Tabla 1 justo después del título Tabla 1"
    strip_toc_bookmarks(p_t1)
    for child in list(p_t1._p):
        if child.tag != qn("w:pPr"):
            p_t1._p.remove(child)
    p_t1.style = doc.styles["Normal"]
    p_t1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_t1.paragraph_format.space_before = Pt(8)
    p_t1.paragraph_format.space_after = Pt(2)
    p_t1.paragraph_format.line_spacing = 1.15
    p_t1.paragraph_format.keep_with_next = True
    add_run_tnr(p_t1, "Tabla 1", bold=True, size_pt=12.0)

    p_t1_title = doc.add_paragraph()
    p_t1_title.style = doc.styles["Normal"]
    p_t1_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_t1_title.paragraph_format.space_before = Pt(0)
    p_t1_title.paragraph_format.space_after = Pt(4)
    p_t1_title.paragraph_format.line_spacing = 1.15
    p_t1_title.paragraph_format.keep_with_next = True
    add_run_tnr(p_t1_title, "Operacionalización de variables del proyecto", italic=True, size_pt=12.0)
    p_t1._p.addnext(p_t1_title._p)

    sdt = body.findall(f".//{{{W_NS}}}sdt")[0]
    sdt_t1_hits = [
        sp
        for sp in sdt.iter(qn("w:p"))
        if "Tabla 1: Operacionalización de variables del proyecto" in "".join(t.text or "" for t in sp.iter(qn("w:t")))
    ]
    assert len(sdt_t1_hits) == 1, f"Se esperaba 1 entrada Tabla 1 en SDT0; halladas {len(sdt_t1_hits)}"
    sdt_t1_hits[0].getparent().remove(sdt_t1_hits[0])

    # 3. Observación 3: Tabla 2 con salto limpio (sin título/encabezado huérfanos), keep_with_next en row0 de todas
    # las tablas, y ensanche de columna Límite WIP en Tabla 3 (+0,5 cm)
    p_t2 = next(p for p in doc.paragraphs if p.style.name == "Normal" and p.text.strip() == "Tabla 2")
    p_t2.paragraph_format.page_break_before = True
    p_t2.paragraph_format.keep_with_next = True

    for tbl in doc.tables:
        for cell in tbl.rows[0].cells:
            for cp in cell.paragraphs:
                cp.paragraph_format.keep_with_next = True

    tbl3 = doc.tables[2]
    assert [c.text.strip() for c in tbl3.rows[0].cells] == [
        "Columna",
        "Propósito operativo",
        "Límite WIP",
        "Política explícita de paso (Definition of Done)",
    ]
    grid3 = tbl3._tbl.tblGrid
    for gc in list(grid3):
        grid3.remove(gc)
    for w_dxa in TABLA3_NEW_WIDTHS_DXA:
        grid3.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{w_dxa}"/>'))
    for row in tbl3.rows:
        for c_idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            for old_w in list(tc_pr.findall(qn("w:tcW"))):
                tc_pr.remove(old_w)
            tc_pr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{TABLA3_NEW_WIDTHS_DXA[c_idx]}" w:type="dxa"/>'))

    # 4. Observación 2: Eliminar página 11 en blanco tras SDT0 y volver dinámicos (PAGEREF) Índice de figuras y tablas
    tail_p = list(sdt.iter(qn("w:p")))[-1]
    assert tail_p.find(f".//{{{W_NS}}}fldChar[@{{{W_NS}}}fldCharType='end']") is not None
    tail_p_pr = tail_p.find(qn("w:pPr"))
    if tail_p_pr is None:
        tail_p_pr = OxmlElement("w:pPr")
        tail_p.insert(0, tail_p_pr)
    for tag in ("spacing", "rPr"):
        for old_el in list(tail_p_pr.findall(qn(f"w:{tag}"))):
            tail_p_pr.remove(old_el)
    tail_p_pr.append(parse_xml(f'<w:spacing {nsdecls("w")} w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'))
    tail_p_pr.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'))
    for r in tail_p.findall(qn("w:r")):
        r_pr = r.find(qn("w:rPr"))
        if r_pr is None:
            r_pr = OxmlElement("w:rPr")
            r.insert(0, r_pr)
        for sz_tag in ("sz", "szCs"):
            for old_sz in list(r_pr.findall(qn(f"w:{sz_tag}"))):
                r_pr.remove(old_sz)
        r_pr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="2"/>'))
        r_pr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="2"/>'))

    idx_sdt = list(body).index(sdt)
    el_after_sdt = body[idx_sdt + 1]
    after_txt = "".join(t.text or "" for t in el_after_sdt.iter(qn("w:t"))).strip()
    assert el_after_sdt.tag == qn("w:p") and after_txt == "" and el_after_sdt.find(f".//{{{W_NS}}}br") is not None, (
        "No se halló el salto de página sobrante tras SDT0"
    )
    body.remove(el_after_sdt)

    p_idx_fig = next(p for p in doc.paragraphs if p.style.name == "Heading 1" and p.text.strip() == "Índice de figuras")
    p_idx_fig.paragraph_format.page_break_before = True

    # Marcadores para Figura 1 y Tablas 1..5
    bm_id = next_bookmark_id(doc)
    p_fig1 = next(p for p in doc.paragraphs if p.style.name == "Normal" and p.text.strip() == "Figura 1")
    wrap_para_with_bookmark(p_fig1, CACHED_FIG_PAGE[0], bm_id)
    bm_id += 1

    for t_num, (_, bm_name, _) in enumerate(CACHED_TBL_PAGES, start=1):
        p_t = next(p for p in doc.paragraphs if p.style.name == "Normal" and p.text.strip() == f"Tabla {t_num}")
        wrap_para_with_bookmark(p_t, bm_name, bm_id)
        bm_id += 1

    # Reconstruir entradas de Índice de figuras e Índice de tablas con campos PAGEREF
    p_fig_entry = next(
        p for p in doc.paragraphs[:35] if p.style.name == "Normal" and p.text.strip().startswith("Figura 1:")
    )
    fig_label = p_fig_entry.text.split("\t")[0].strip()
    set_index_pageref_entry(p_fig_entry, fig_label, CACHED_FIG_PAGE[0], CACHED_FIG_PAGE[1])

    for prefix, bm_name, cached_pg in CACHED_TBL_PAGES:
        p_tbl_entry = next(
            p for p in doc.paragraphs[:35] if p.style.name == "Normal" and p.text.strip().startswith(prefix)
        )
        tbl_label = p_tbl_entry.text.split("\t")[0].strip()
        set_index_pageref_entry(p_tbl_entry, tbl_label, bm_name, cached_pg)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return [fig_label, CACHED_FIG_PAGE[1]]


def apply_md(path: Path) -> None:
    """Sincroniza las 4 correcciones sobre TESIS.md."""
    raw_bytes = path.read_bytes()
    nl = "\r\n" if b"\r\n" in raw_bytes else "\n"
    c = raw_bytes.decode("utf-8").replace("\r\n", "\n")

    # 1. Errata $X$ / $Y$ en 3.1
    old_31 = "(variable independiente $X$) incide sobre la reducción de los tiempos de primera respuesta, el incremento de la exactitud fáctica normativa, la mitigación de alucinaciones y la usabilidad percibida por el usuario final (variable dependiente $Y$)"
    new_31 = "(variable independiente X) incide sobre la reducción de los tiempos de primera respuesta, el incremento de la exactitud fáctica normativa, la mitigación de alucinaciones y la usabilidad percibida por el usuario final (variable dependiente Y)"
    assert c.count(old_31) == 1
    c = c.replace(old_31, new_31, 1)

    # 4. Unificar Tabla 1 y retirarla de # Tabla de contenido
    old_toc_t1 = "| Tabla 1: Operacionalización de variables del proyecto | 36 |\n"
    assert c.count(old_toc_t1) == 1
    c = c.replace(old_toc_t1, "", 1)

    old_body_t1 = "### Tabla 1: Operacionalización de variables del proyecto"
    new_body_t1 = "**Tabla 1**  \n*Operacionalización de variables del proyecto*"
    assert c.count(old_body_t1) == 1
    c = c.replace(old_body_t1, new_body_t1, 1)

    # 2. Actualizar páginas en Índice de figuras e Índice de tablas de TESIS.md
    old_fig_row = "| Figura 1: Flujo de trabajo extremo a extremo del sistema SipánGPT | 58 |"
    new_fig_row = "| Figura 1: Flujo de trabajo extremo a extremo del sistema SipánGPT | 64 |"
    assert c.count(old_fig_row) == 1
    c = c.replace(old_fig_row, new_fig_row, 1)

    old_tbl_block = "\n".join(
        [
            "| Tabla 1: Operacionalización de variables del proyecto | 51 |",
            "| Tabla 2: Mapeo operativo de las seis fases de CRISP-ML(Q) y prácticas sostenibles de CRISP-ML(QS) | 56 |",
            "| Tabla 3: Estructura operativa, políticas explícitas y límites WIP del tablero Kanban del proyecto | 60 |",
            "| Tabla 4: Catálogo de la muestra documental institucional (13 documentos) y distribución de cuotas | 62 |",
            "| Tabla 5: Especificaciones técnicas y función operativa de los dos nodos de hardware implementados | 65 |",
        ]
    )
    new_tbl_block = "\n".join(
        [
            "| Tabla 1: Operacionalización de variables del proyecto | 56 |",
            "| Tabla 2: Mapeo operativo de las seis fases de CRISP-ML(Q) y prácticas sostenibles de CRISP-ML(QS) | 61 |",
            "| Tabla 3: Estructura operativa, políticas explícitas y límites WIP del tablero Kanban del proyecto | 65 |",
            "| Tabla 4: Catálogo de la muestra documental institucional (13 documentos) y distribución de cuotas | 67 |",
            "| Tabla 5: Especificaciones técnicas y función operativa de los dos nodos de hardware implementados | 72 |",
        ]
    )
    assert c.count(old_tbl_block) == 1
    c = c.replace(old_tbl_block, new_tbl_block, 1)

    with open(path, "w", encoding="utf-8", newline=nl) as f:
        f.write(c)


def verify(docx_path: Path, md_path: Path) -> None:
    """Valida las 4 correcciones y la integridad completa del documento."""
    d = docx.Document(str(docx_path))
    body = d.element.body

    # 1. Cero '$' en todo el DOCX
    for p in d.paragraphs:
        assert "$" not in p.text, f"'$' residual en párrafo: {p.text[:80]!r}"
    for t in d.tables:
        for r in t.rows:
            for cell in r.cells:
                assert "$" not in cell.text, f"'$' residual en tabla: {cell.text[:80]!r}"

    # 2. Tabla 1 sin Heading 3, formato dos líneas, fuera de SDT0
    assert not any(p.style.name == "Heading 3" and "Tabla 1" in p.text for p in d.paragraphs)
    idx_t1 = next(i for i, p in enumerate(d.paragraphs) if p.style.name == "Normal" and p.text.strip() == "Tabla 1")
    p_t1 = d.paragraphs[idx_t1]
    p_t1_t = d.paragraphs[idx_t1 + 1]
    assert p_t1.runs[0].bold and p_t1_t.text.strip() == "Operacionalización de variables del proyecto" and p_t1_t.runs[0].italic
    sdt = body.findall(f".//{{{W_NS}}}sdt")[0]
    assert not any("Tabla 1" in (t.text or "") for t in sdt.iter(qn("w:t")))
    assert sdt.find(f".//{{{W_NS}}}fldChar[@{{{W_NS}}}fldCharType='end']") is not None

    # 3. Página en blanco eliminada: tras SDT0 sigue directamente Índice de figuras con page_break_before=True
    idx_sdt = list(body).index(sdt)
    el_after = body[idx_sdt + 1]
    assert "".join(t.text or "" for t in el_after.iter(qn("w:t"))).strip() == "Índice de figuras"
    p_idx_fig = next(p for p in d.paragraphs if p.text.strip() == "Índice de figuras")
    assert p_idx_fig.paragraph_format.page_break_before is True

    # 4. Campos dinámicos PAGEREF y marcadores _Ref*
    all_bms = {b.get(qn("w:name")) for b in body.iter(qn("w:bookmarkStart"))}
    instrs = [it.text for p in d.paragraphs[:35] for it in p._p.iter(qn("w:instrText"))]
    for _, bm_name, pg in [("Figura 1:", CACHED_FIG_PAGE[0], CACHED_FIG_PAGE[1])] + CACHED_TBL_PAGES:
        bm = bm_name
        assert bm in all_bms, f"Falta marcador {bm}"
        assert any(f"PAGEREF {bm}" in (it or "") for it in instrs), f"Falta campo PAGEREF {bm}"
        assert any(p.text.strip().endswith(f"\t{pg}") for p in d.paragraphs[:35]), f"Falta página {pg} en índice"

    # 5. Tabla 2 y Tabla 3
    p_t2 = next(p for p in d.paragraphs if p.style.name == "Normal" and p.text.strip() == "Tabla 2")
    assert p_t2.paragraph_format.page_break_before is True and p_t2.paragraph_format.keep_with_next is True
    for tbl in d.tables:
        for cell in tbl.rows[0].cells:
            assert all(cp.paragraph_format.keep_with_next is True for cp in cell.paragraphs)
    tc_ws = [int(c._tc.find(f".//{qn('w:tcW')}").get(qn("w:w"))) for c in d.tables[2].rows[0].cells]
    assert tc_ws == TABLA3_NEW_WIDTHS_DXA and sum(tc_ws) == 8504, tc_ws

    # 6. Conteo intacto de tablas, figura y 107 referencias
    assert len(d.tables) == 5 and len(d.inline_shapes) == 1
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
    assert len(refs) == 107

    # 7. Verificación MD
    md = md_path.read_text(encoding="utf-8")
    assert "(variable independiente $X$)" not in md and "(variable dependiente $Y$)" not in md
    assert "| Tabla 1: Operacionalización de variables del proyecto | 36 |" not in md
    assert "### Tabla 1:" not in md
    assert "| Figura 1: Flujo de trabajo extremo a extremo del sistema SipánGPT | 64 |" in md
    assert "| Tabla 5: Especificaciones técnicas y función operativa de los dos nodos de hardware implementados | 72 |" in md

    print("[OK] 4 observaciones aplicadas: 0 '$', pág. 11 eliminada, PAGEREF en índices, Tabla 1 unificada, Tabla 2/3 ajustadas, 107 refs.")


def main() -> None:
    """Orquesta respaldo, corrección dual DOCX/MD y verificación final."""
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
