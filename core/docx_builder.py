"""
Constructores OpenXML y utilidades APA 7 agnósticas de proyecto para generación
y edición quirúrgica de documentos académicos (.docx) y tablas Markdown.
"""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Optional

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def sort_key_apa(ref_text: str) -> str:
    """Normaliza tildes y mayúsculas para ordenamiento alfabético estricto APA 7 en español."""
    nfd = unicodedata.normalize("NFD", ref_text.strip().lower())
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


def create_base_academic_document(margins_cm: Optional[dict[str, float]] = None) -> docx.Document:
    """
    Crea un documento Word A4 con márgenes reglamentarios UNPRG/APA, estilos tipográficos
    (Times New Roman 12 pt, Heading 1–3 con outlineLvl) y actualización automática de campos.
    """
    doc = docx.Document()
    margins = margins_cm or {"left": 3.5, "right": 2.5, "top": 2.5, "bottom": 2.5}

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(margins.get("left", 3.5))
    sec.right_margin = Cm(margins.get("right", 2.5))
    sec.top_margin = Cm(margins.get("top", 2.5))
    sec.bottom_margin = Cm(margins.get("bottom", 2.5))

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    heading_specs = [
        ("Heading 1", 14, True, False, 18, 6, 0),
        ("Heading 2", 12, True, False, 12, 4, 1),
        ("Heading 3", 12, True, True, 6, 2, 2),
    ]
    ns_w = nsdecls("w")
    for style_name, size_pt, bold, italic, sb, sa, outline_lvl in heading_specs:
        st = doc.styles[style_name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size_pt)
        st.font.bold = bold
        st.font.italic = italic
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.space_before = Pt(sb)
        st.paragraph_format.space_after = Pt(sa)
        st.paragraph_format.keep_with_next = True
        p_pr = st._element.get_or_add_pPr()
        for old in list(p_pr.findall(qn("w:outlineLvl"))):
            p_pr.remove(old)
        p_pr.append(parse_xml(f'<w:outlineLvl {ns_w} w:val="{outline_lvl}"/>'))

    settings_el = doc.settings.element
    if settings_el.find(qn("w:updateFields")) is None:
        settings_el.append(parse_xml(f'<w:updateFields {ns_w} w:val="true"/>'))

    return doc


def strip_all_children_except_ppr(p) -> None:
    """Vacía todos los hijos de un párrafo OpenXML conservando `w:pPr`."""
    p_el = p._p
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0, force_bold: bool = False) -> None:
    """Agrega runs en Times New Roman protegiendo literales entre `...`, **negrita** y *cursiva*."""
    for tok in re.split(r"(`[^`]+`|\*\*[^*]+\*\*|\*[^*]+\*)", md_text):
        if not tok:
            continue
        bold = force_bold
        italic = False
        content = tok
        if tok.startswith("`") and tok.endswith("`"):
            content = tok[1:-1]
        elif tok.startswith("**") and tok.endswith("**"):
            content, bold = tok[2:-2].replace("`", ""), True
        elif tok.startswith("*") and tok.endswith("*"):
            content, italic = tok[1:-1].replace("`", ""), True
        else:
            content = tok.replace("`", "")
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if bold:
            r.bold = True
        if italic:
            r.italic = True


def style_body_para(
    p,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    line_spacing: float = 1.5,
    space_after: float = 6.0,
) -> None:
    """Aplica estilo académico estándar al párrafo del cuerpo."""
    p.style = p.part.document.styles["Normal"]
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)


def wrap_para_with_bookmark(p, bm_name: str, bm_id: int) -> None:
    """Envuelve el contenido de un párrafo con un marcador `_Ref*` sin alterar `w:pPr`."""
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


def next_bookmark_id(doc) -> int:
    """Obtiene el próximo identificador entero disponible para marcadores del cuerpo."""
    ids = [
        int(b.get(qn("w:id")))
        for b in doc.element.body.iter(qn("w:bookmarkStart"))
        if (b.get(qn("w:id")) or "").isdigit()
    ]
    return (max(ids) if ids else 0) + 1


def make_index_pageref_para(
    doc,
    label_text: str,
    bm_name: str,
    cached_page: str,
    tab_pos_dxa: int = 8504,
):
    """Construye un párrafo de índice con tabulación derecha de puntos guía y campo `PAGEREF` dinámico."""
    p = doc.add_paragraph()
    p.style = doc.styles["Normal"]
    p_el = p._p
    p_pr = p_el.get_or_add_pPr()
    for old_tabs in list(p_pr.findall(qn("w:tabs"))):
        p_pr.remove(old_tabs)
    p_pr.append(
        parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="{tab_pos_dxa}"/></w:tabs>')
    )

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
    return p


def build_apa_table_docx(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    bold_last_row: bool = False,
    compact_table: bool = False,
    total_dxa: int = 8504,
):
    """Construye una tabla APA 7 calibrada al ancho útil fijo (`8504 dxa` / `15,0 cm`), sin bordes verticales."""
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    ns_w = nsdecls("w")
    col_widths_dxa = [int(round(cm / 2.54 * 1440)) for cm in col_widths_cm]
    col_widths_dxa[-1] += total_dxa - sum(col_widths_dxa)
    resolved_total_dxa = sum(col_widths_dxa)

    tbl_pr = tbl._tbl.tblPr
    for old_tag in ("tblW", "tblLayout", "tblBorders", "tblCellMar"):
        found = tbl_pr.find(f"{{{W_NS}}}{old_tag}")
        if found is not None:
            tbl_pr.remove(found)

    tbl_pr.append(parse_xml(f'<w:tblW {ns_w} w:w="{resolved_total_dxa}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {ns_w} w:type="fixed"/>'))
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblBorders {ns_w}>
                <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"/>
                <w:left w:val="none"/>
                <w:right w:val="none"/>
                <w:insideV w:val="none"/>
            </w:tblBorders>
            """
        )
    )
    mar_v = 45 if compact_table else 70
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblCellMar {ns_w}>
                <w:top w:w="{mar_v}" w:type="dxa"/>
                <w:bottom w:w="{mar_v}" w:type="dxa"/>
                <w:left w:w="90" w:type="dxa"/>
                <w:right w:w="90" w:type="dxa"/>
            </w:tblCellMar>
            """
        )
    )

    tbl_grid = tbl._tbl.tblGrid
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in col_widths_dxa:
        tbl_grid.append(parse_xml(f'<w:gridCol {ns_w} w:w="{w_dxa}"/>'))

    def set_cell(
        cell,
        w_dxa: int,
        text: str,
        header: bool = False,
        bold_cell: bool = False,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        keep_next: bool = False,
    ):
        tc_pr = cell._tc.get_or_add_tcPr()
        old_w = tc_pr.find(f"{{{W_NS}}}tcW")
        if old_w is not None:
            tc_pr.remove(old_w)
        tc_pr.append(parse_xml(f'<w:tcW {ns_w} w:w="{w_dxa}" w:type="dxa"/>'))

        if header:
            tc_pr.append(parse_xml(f'<w:shd {ns_w} w:val="clear" w:color="auto" w:fill="F2F2F2"/>'))
            tc_pr.append(
                parse_xml(
                    f"""
                    <w:tcBorders {ns_w}>
                        <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                        <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                    </w:tcBorders>
                    """
                )
            )

        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER if header else WD_ALIGN_VERTICAL.TOP
        p = cell.paragraphs[0]
        strip_all_children_except_ppr(p)
        p.alignment = align
        p.paragraph_format.line_spacing = 1.08 if compact_table else 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0.5 if compact_table else 2)
        if header or keep_next:
            p.paragraph_format.keep_with_next = True
        add_formatted_runs(p, text, font_size_pt=9.5, force_bold=header or bold_cell)

    row0 = tbl.rows[0]
    tr_pr0 = row0._tr.get_or_add_trPr()
    tr_pr0.append(parse_xml(f"<w:tblHeader {ns_w}/>"))
    tr_pr0.append(parse_xml(f"<w:cantSplit {ns_w}/>"))
    for c_idx, h_text in enumerate(headers):
        set_cell(row0.cells[c_idx], col_widths_dxa[c_idx], h_text, header=True)

    for r_offset, row_data in enumerate(rows, start=1):
        row = tbl.rows[r_offset]
        row._tr.get_or_add_trPr().append(parse_xml(f"<w:cantSplit {ns_w}/>"))
        is_last = r_offset == len(rows)
        for c_idx, cell_text in enumerate(row_data):
            is_bold = (bold_last_row and is_last) or (c_idx == 0)
            compact = (
                cell_text.replace("(", "")
                .replace(")", "")
                .replace("/", "")
                .replace("%", "")
                .replace(",", "")
                .replace(" ", "")
            )
            align = WD_ALIGN_PARAGRAPH.CENTER if compact.isdigit() else WD_ALIGN_PARAGRAPH.LEFT
            set_cell(
                row.cells[c_idx],
                col_widths_dxa[c_idx],
                cell_text,
                bold_cell=is_bold,
                align=align,
                keep_next=(compact_table and is_last),
            )

    for c_idx in range(len(headers)):
        tc_pr = tbl.cell(len(rows), c_idx)._tc.get_or_add_tcPr()
        tc_pr.append(
            parse_xml(
                f"""
                <w:tcBorders {ns_w}>
                    <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                </w:tcBorders>
                """
            )
        )
    return tbl


def insert_apa_table_block(doc, anchor_next_p, spec: dict, bm_id: int) -> None:
    """Inserta título APA 7 (2 líneas), tabla y nota fuente antes de `anchor_next_p`."""
    is_compact = spec.get("compact", False)
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6 if is_compact else 8)
    p_num.paragraph_format.space_after = Pt(1 if is_compact else 2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    if spec.get("page_break_before", False):
        p_num.paragraph_format.page_break_before = True
    add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    if spec.get("bm"):
        wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    tbl = build_apa_table_docx(
        doc,
        spec["headers"],
        spec["rows"],
        spec["widths_cm"],
        bold_last_row=spec.get("bold_last", False),
        compact_table=is_compact,
    )
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(3 if is_compact else 4)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_src, spec["source"], font_size_pt=10.0)


def insert_apa_figure_block(doc, anchor_next_p, spec: dict, fig_path: Path, bm_id: int) -> None:
    """Inserta título APA 7 (2 líneas), imagen y nota antes de `anchor_next_p`."""
    assert fig_path.exists(), f"Falta imagen {fig_path}"

    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(8)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    if spec.get("bm"):
        wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    p_img = anchor_next_p.insert_paragraph_before("")
    p_img.style = doc.styles["Normal"]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(fig_path), width=Cm(spec.get("width_cm", 14.5)))

    p_note = anchor_next_p.insert_paragraph_before("")
    p_note.style = doc.styles["Normal"]
    p_note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_note.paragraph_format.space_before = Pt(2)
    p_note.paragraph_format.space_after = Pt(8)
    p_note.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_note, spec["note"], font_size_pt=10.0)


def add_toc_sdt(
    doc,
    title_text: str = "Tabla de contenido",
    levels: str = "1-3",
    tab_pos_dxa: int = 8504,
) -> None:
    """Inserta un contenedor `<w:sdt>` nativo de Word con instrucción de campo `TOC`."""
    ns_w = nsdecls("w")
    sdt_xml = f"""
    <w:sdt {ns_w}>
      <w:sdtPr>
        <w:docPartObj>
          <w:docPartGallery w:val="Table of Contents"/>
          <w:docPartUnique/>
        </w:docPartObj>
      </w:sdtPr>
      <w:sdtContent>
        <w:p>
          <w:pPr>
            <w:pStyle w:val="Heading 1"/>
            <w:jc w:val="center"/>
          </w:pPr>
          <w:r>
            <w:rPr>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
              <w:b/>
              <w:sz w:val="28"/><w:szCs w:val="28"/>
            </w:rPr>
            <w:t>{title_text}</w:t>
          </w:r>
        </w:p>
        <w:p>
          <w:pPr>
            <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{tab_pos_dxa}"/></w:tabs>
          </w:pPr>
          <w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>
          <w:r><w:instrText xml:space="preserve"> TOC \\o "{levels}" \\h \\z \\u </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r>
            <w:rPr>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
              <w:sz w:val="24"/><w:szCs w:val="24"/>
            </w:rPr>
            <w:t>Actualice este índice en Word (Ctrl+E / Cmd+E y F9).</w:t>
          </w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
      </w:sdtContent>
    </w:sdt>
    """
    doc._body._element.append(parse_xml(sdt_xml))


def apply_page_numbering_to_doc(doc, start_section_idx: int = 1, start_num: int = 1) -> None:
    """
    Limpia la foliación visible de las secciones anteriores a `start_section_idx`,
    desvincula `start_section_idx` respecto a la previa e inyecta el campo dinámico `PAGE`
    alineado a la derecha reiniciando en `start_num`.
    """
    if len(doc.sections) <= start_section_idx:
        raise ValueError(
            f"Se esperaban al menos {start_section_idx + 1} secciones en el documento; "
            f"se encontraron {len(doc.sections)}."
        )

    for idx in range(start_section_idx):
        for p in list(doc.sections[idx].footer.paragraphs):
            p.text = ""

    target_sec = doc.sections[start_section_idx]
    target_sec.footer.is_linked_to_previous = False
    footer = target_sec.footer
    for p in list(footer.paragraphs):
        p._p.getparent().remove(p._p)

    ns_w = nsdecls("w")
    footer_xml = f"""
    <w:p {ns_w}>
      <w:pPr>
        <w:pStyle w:val="Footer"/>
        <w:jc w:val="right"/>
        <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/><w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="begin"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/><w:szCs w:val="24"/>
        </w:rPr>
        <w:instrText xml:space="preserve"> PAGE </w:instrText>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/><w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="separate"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/><w:szCs w:val="24"/>
        </w:rPr>
        <w:t>{start_num}</w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/><w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="end"/>
      </w:r>
    </w:p>
    """
    footer._element.append(parse_xml(footer_xml))

    sect_pr = target_sec._sectPr
    pg_num_type = sect_pr.find(qn("w:pgNumType"))
    if pg_num_type is None:
        sect_pr.append(parse_xml(f'<w:pgNumType {ns_w} w:fmt="decimal" w:start="{start_num}"/>'))
    else:
        pg_num_type.set(qn("w:fmt"), "decimal")
        pg_num_type.set(qn("w:start"), str(start_num))


def md_table(headers: list[str], rows: list[list[str]]) -> str:
    """Genera una tabla Markdown estándar."""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join([":---"] * len(headers)) + " |",
    ]
    for r in rows:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines)
