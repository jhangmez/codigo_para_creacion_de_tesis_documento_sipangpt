"""
Script idempotente para aplicar el pulido final de Anexos (B1, C2, D1, E1, F1, F2),
trazabilidad de picos de latencia held-out en 4.4.1 / Tabla 11 y corrección de
cacofonía en 4.3.2 de forma sincronizada sobre el .docx y TESIS.md.
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

import docx
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS_DIR))

from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
import apply_native_hyperlinks as hl_mod  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

SHA256_FULL = "e3145c4fae39337463ea499a76ff5523f6ec7bcb8cc547e0ae24c78e569ef30d"
SHA256_L1 = SHA256_FULL[:32]
SHA256_L2 = SHA256_FULL[32:]

OLD_E1_R1C0 = "Repositorio del dataset (Opción anonimizada)"
NEW_E1_R1C0 = "Repositorio del dataset"

OLD_E1_R2C1 = "1 940 739 bytes (1895,25 KiB); SHA-256 e3145c4f...ef30d"
NEW_E1_R2C1_PREFIX = "1 940 739 bytes (1895,25 KiB); SHA-256:"
NEW_E1_R2C1_MD = f"{NEW_E1_R2C1_PREFIX} {SHA256_FULL}"

OLD_441_SEG = "(mediana de 12,74 s y máximos de hasta 17,85 s)"
NEW_441_PARTS = (
    "(mediana de 12,74 s y máximos de hasta 17,85 s en validación iterativa, "
    "con mediana de 9,78 s y picos puntuales de hasta 43,07 s en ",
    "held-out",
    ")",
)
NEW_441_SEG_MD = (
    "(mediana de 12,74 s y máximos de hasta 17,85 s en validación iterativa, "
    "con mediana de 9,78 s y picos puntuales de hasta 43,07 s en *held-out*)"
)

OLD_T11_SEG = "sin cortes prematuros ante los 12,46 s medios (hasta 17,85 s máx.) de Sipán-STAIR"
NEW_T11_PARTS = (
    "sin cortes prematuros ante los 12,46 s medios (máximos de 17,85 s en "
    "validación iterativa y picos puntuales de hasta 43,07 s en ",
    "held-out",
    ") de Sipán-STAIR",
)
NEW_T11_SEG_MD = (
    "sin cortes prematuros ante los 12,46 s medios (máximos de 17,85 s en "
    "validación iterativa y picos puntuales de hasta 43,07 s en *held-out*) de Sipán-STAIR"
)

OLD_432_CAC = "latencia operativa operando"
NEW_432_CAC = "latencia operativa al operar"

TABLE_WIDTH_SPECS: list[dict] = [
    {
        "name": "Tabla B1",
        "index": 21,
        "widths_cm": [4.5, 2.2, 2.7, 5.6],
        "anchor_text": "/api/admin/documents/export",
        "expected_rows": 13,
    },
    {
        "name": "Tabla C2",
        "index": 23,
        "widths_cm": [3.9, 6.4, 4.7],
        "anchor_text": "TokenUsageConcept",
        "expected_rows": 10,
    },
    {
        "name": "Tabla D1",
        "index": 24,
        "widths_cm": [2.8, 3.5, 4.5, 4.2],
        "anchor_text": "/admin/documents",
        "expected_rows": 8,
    },
    {
        "name": "Tabla F1",
        "index": 26,
        "widths_cm": [1.4, 3.0, 1.6, 3.0, 3.0, 3.0],
        "anchor_text": "Total",
        "expected_rows": 52,
    },
    {
        "name": "Tabla F2",
        "index": 27,
        "widths_cm": [1.4, 2.3, 1.3, 2.2, 2.5, 2.5, 2.8],
        "anchor_text": "Total",
        "expected_rows": 27,
    },
]


def _make_run_element(text: str, tpl_rpr, italic: bool = False, br_before: bool = False) -> OxmlElement:
    """Construye un <w:r> preservando la tipografía original y opcionalmente cursiva o salto."""
    r_el = OxmlElement("w:r")
    rpr = copy.deepcopy(tpl_rpr) if tpl_rpr is not None else OxmlElement("w:rPr")
    if italic:
        for tag in ("w:i", "w:iCs"):
            if rpr.find(qn(tag)) is None:
                rpr.append(OxmlElement(tag))
    if len(rpr) > 0:
        r_el.append(rpr)
    if br_before:
        r_el.append(OxmlElement("w:br"))
    t_el = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    r_el.append(t_el)
    return r_el


def _replace_with_italic_split_in_para(p, old_sub: str, parts: tuple[str, str, str]) -> None:
    """Reemplaza `old_sub` en el run exacto que lo contiene, partiendo con cursiva central."""
    for r in p.runs:
        if old_sub in r.text:
            r_el = r._r
            full = r.text
            idx = full.index(old_sub)
            before = full[:idx]
            after = full[idx + len(old_sub) :]
            tpl_rpr = r_el.find(qn("w:rPr"))
            parent = r_el.getparent()
            pos = list(parent).index(r_el)

            segments: list[tuple[str, bool]] = []
            seg_pre = before + parts[0]
            if seg_pre:
                segments.append((seg_pre, False))
            segments.append((parts[1], True))
            seg_post = parts[2] + after
            if seg_post:
                segments.append((seg_post, False))

            parent.remove(r_el)
            for offset, (txt, is_it) in enumerate(segments):
                parent.insert(pos + offset, _make_run_element(txt, tpl_rpr, italic=is_it))
            return
    raise AssertionError(f"No se encontró run contenedor de {old_sub!r} en párrafo: {p.text[:100]!r}")


def _set_table_widths_cm(tbl, widths_cm: list[float]) -> list[int]:
    """Fija anchos exactos (dxa) en tblW, tblLayout=fixed, tblGrid y cada celda tcW."""
    dxa_list = [int(round(cm * 567)) for cm in widths_cm]
    total_dxa = sum(dxa_list)

    tbl_el = tbl._tbl
    tbl_pr = tbl_el.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.insert(0, tbl_w)
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    grid_cols = tbl_el.tblGrid.findall(qn("w:gridCol"))
    assert len(grid_cols) == len(dxa_list), f"gridCols={len(grid_cols)} != {len(dxa_list)}"
    for g_el, w_dxa in zip(grid_cols, dxa_list):
        g_el.set(qn("w:w"), str(w_dxa))

    for tr in tbl_el.tr_lst:
        col_cursor = 0
        for tc in tr.tc_lst:
            tc_pr = tc.tcPr
            if tc_pr is None:
                tc_pr = OxmlElement("w:tcPr")
                tc.insert(0, tc_pr)
            gs_el = tc_pr.find(qn("w:gridSpan"))
            span = int(gs_el.get(qn("w:val"))) if gs_el is not None else 1
            cell_dxa = sum(dxa_list[col_cursor : col_cursor + span])
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.insert(0, tc_w)
            tc_w.set(qn("w:w"), str(cell_dxa))
            tc_w.set(qn("w:type"), "dxa")
            col_cursor += span
        assert col_cursor == len(dxa_list), f"col_cursor={col_cursor} != {len(dxa_list)}"

    return dxa_list


def preflight() -> None:
    """Valida los literales de reemplazo antes de tocar los archivos."""
    assert len(SHA256_FULL) == 64 and re.fullmatch(r"[0-9a-f]{64}", SHA256_FULL)
    assert SHA256_L1 + SHA256_L2 == SHA256_FULL
    assert round(sum(sum(s["widths_cm"]) for s in TABLE_WIDTH_SPECS), 6) == 15.0 * len(TABLE_WIDTH_SPECS)
    for spec in TABLE_WIDTH_SPECS:
        assert abs(sum(spec["widths_cm"]) - 15.0) < 1e-6, f"{spec['name']} no suma 15,0 cm"

    for txt in (
        NEW_E1_R1C0,
        NEW_E1_R2C1_MD,
        NEW_441_SEG_MD,
        NEW_T11_SEG_MD,
        NEW_432_CAC,
    ):
        assert "$" not in txt
        plain = txt.replace("*", "")
        assert not re.findall(r"[,\s]*,\s+[ye]\b", plain), f"Coma de Oxford en: {txt}"
        assert "—" not in plain
        assert not re.findall(r"(?<!`)\[\d+(?:,\s*\d+)*\](?!`)", plain)

    print("[PREFLIGHT OK] Reglas APA 7, SHA-256 (64 hex) y anchos de 15,0 cm validados.")


def _check_anchors(doc: docx.Document, md_text: str) -> tuple[object, object, object]:
    """Verifica que todos los objetivos existan una sola vez antes de editar."""
    t_e1 = doc.tables[25]
    assert t_e1.rows[1].cells[0].text.strip() == OLD_E1_R1C0, repr(t_e1.rows[1].cells[0].text)
    assert t_e1.rows[2].cells[1].text.strip() == OLD_E1_R2C1, repr(t_e1.rows[2].cells[1].text)
    assert "https://huggingface.co/datasets/jhangmez/sipangpt-V2" in t_e1.rows[1].cells[1].text

    p_441_matches = [p for p in doc.paragraphs if OLD_441_SEG in p.text]
    assert len(p_441_matches) == 1, f"4.4.1 matches={len(p_441_matches)}"

    t_11 = doc.tables[10]
    assert OLD_T11_SEG in t_11.rows[1].cells[2].text, repr(t_11.rows[1].cells[2].text)

    p_432_matches = [p for p in doc.paragraphs if OLD_432_CAC in p.text]
    assert len(p_432_matches) == 1, f"4.3.2 matches={len(p_432_matches)}"

    for spec in TABLE_WIDTH_SPECS:
        t = doc.tables[spec["index"]]
        assert len(t.rows) == spec["expected_rows"], f"{spec['name']} filas={len(t.rows)}"
        cols = len(t._tbl.tblGrid.findall(qn("w:gridCol")))
        assert cols == len(spec["widths_cm"]), f"{spec['name']} cols={cols}"
        tbl_flat = "\n".join(c.text for r in t.rows for c in r.cells)
        assert spec["anchor_text"] in tbl_flat, f"Falta ancla {spec['anchor_text']!r} en {spec['name']}"

    for needle in (OLD_E1_R1C0, OLD_E1_R2C1, OLD_441_SEG, OLD_T11_SEG, OLD_432_CAC):
        cnt = md_text.count(needle)
        assert cnt == 1, f"MD count({needle!r}) = {cnt} != 1"

    return p_441_matches[0], t_11.rows[1].cells[2].paragraphs[0], p_432_matches[0]


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    p_441, p_t11, p_432 = _check_anchors(doc, md_text)

    if dry_run:
        print("[DRY-RUN OK] Todas las anclas DOCX y TESIS.md encontradas exactamente 1x.")
        return

    create_backup(ws_docx)

    # 1. Tabla E1 (R1C0 y R2C1 — sin tocar R1C1 ni R7C1 con hyperlinks nativos)
    t_e1 = doc.tables[25]
    p_r1c0 = t_e1.rows[1].cells[0].paragraphs[0]
    assert len(p_r1c0.runs) == 1
    p_r1c0.runs[0].text = NEW_E1_R1C0

    p_r2c1 = t_e1.rows[2].cells[1].paragraphs[0]
    assert len(p_r2c1.runs) == 1
    orig_r = p_r2c1.runs[0]._r
    tpl_rpr = orig_r.find(qn("w:rPr"))
    p_r2c1._p.remove(orig_r)
    p_r2c1._p.append(_make_run_element(NEW_E1_R2C1_PREFIX, tpl_rpr))
    p_r2c1._p.append(_make_run_element(SHA256_L1, tpl_rpr, br_before=True))
    p_r2c1._p.append(_make_run_element(SHA256_L2, tpl_rpr, br_before=True))

    # 2. Picos de latencia held-out en 4.4.1 y Tabla 11
    _replace_with_italic_split_in_para(p_441, OLD_441_SEG, NEW_441_PARTS)
    _replace_with_italic_split_in_para(p_t11, OLD_T11_SEG, NEW_T11_PARTS)

    # 3. Anchos de columna en tablas B1, C2, D1, F1 y F2 (DOCX)
    for spec in TABLE_WIDTH_SPECS:
        dxa = _set_table_widths_cm(doc.tables[spec["index"]], spec["widths_cm"])
        print(f"[ANCHOS DOCX] {spec['name']} (tables[{spec['index']}]): {spec['widths_cm']} cm -> {dxa} dxa (sum={sum(dxa)})")

    # 4. Cacofonía en 4.3.2
    replaced_432 = False
    for r in p_432.runs:
        if OLD_432_CAC in r.text:
            r.text = r.text.replace(OLD_432_CAC, NEW_432_CAC, 1)
            replaced_432 = True
            break
    assert replaced_432, "No se pudo reemplazar cacofonía en 4.3.2"

    # 5. Sincronización sobre TESIS.md
    md_text = md_text.replace(OLD_E1_R1C0, NEW_E1_R1C0, 1)
    md_text = md_text.replace(OLD_E1_R2C1, NEW_E1_R2C1_MD, 1)
    md_text = md_text.replace(OLD_441_SEG, NEW_441_SEG_MD, 1)
    md_text = md_text.replace(OLD_T11_SEG, NEW_T11_SEG_MD, 1)
    md_text = md_text.replace(OLD_432_CAC, NEW_432_CAC, 1)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    ws_md.write_text(md_text, encoding="utf-8")
    print(f"[OK MD] Guardado sincronizado: {ws_md}")


def _count_external_hyperlinks(doc: docx.Document) -> int:
    """Cuenta elementos <w:hyperlink r:id='...'> en el cuerpo y tablas."""
    rels = doc.part.rels
    total = 0
    for p in hl_mod._iter_target_paragraphs(doc):
        for hl in p._p.findall(qn("w:hyperlink")):
            rid = hl.get(qn("r:id"))
            if rid and rid in rels and rels[rid].reltype == RT.HYPERLINK:
                total += 1
    return total


def _count_pageref(doc: docx.Document) -> tuple[int, int]:
    """Cuenta campos PAGEREF _RefFig y _RefTab en el cuerpo del documento."""
    fig_cnt = 0
    tab_cnt = 0
    for p in doc.paragraphs:
        for instr in p._p.findall(f".//{{{W_NS}}}instrText"):
            txt = (instr.text or "").strip()
            if "PAGEREF _RefFig" in txt:
                fig_cnt += 1
            elif "PAGEREF _RefTab" in txt:
                tab_cnt += 1
    return fig_cnt, tab_cnt


def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    assert len(doc.tables) == 28, f"Tablas={len(doc.tables)} != 28"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"

    hl_ext = _count_external_hyperlinks(doc)
    assert hl_ext == 111, f"HyperlinksExternos={hl_ext} != 111"
    plain_urls = hl_mod._collect_plain_urls(doc)
    assert len(plain_urls) == 0, f"PlainURLs={len(plain_urls)} != 0: {plain_urls}"

    fig_ref, tab_ref = _count_pageref(doc)
    assert fig_ref == 12 and tab_ref == 20, f"PAGEREF=(Fig:{fig_ref}, Tab:{tab_ref})"

    dollar_hits = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollar_hits == 0, f"Dollars={dollar_hits} != 0"

    # Cero negritas en prosa corrida desde Cap. 3 hasta Anexo G
    i_cap3 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "3. DISEÑO METODOLÓGICO")
    i_anxg = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("Anexo G."))
    bold_prosa = []
    for i in range(i_cap3 + 1, i_anxg):
        p = doc.paragraphs[i]
        t = p.text.strip()
        if p.style.name == "Normal" and t and not (
            re.match(r"^(Tabla|Figura)\s+(?:[A-F]?\d+)$", t)
            or t.startswith(("Fuente:", "Nota."))
            or (i > 0 and re.match(r"^(Tabla|Figura)\s+(?:[A-F]?\d+)$", doc.paragraphs[i - 1].text.strip()))
        ):
            for r in p.runs:
                if r.bold and r.text.strip():
                    bold_prosa.append((i, r.text[:40]))
    assert not bold_prosa, f"BoldProsaCap34={bold_prosa[:5]}"

    # Verificar los 4 ajustes aplicados
    t_e1 = doc.tables[25]
    assert t_e1.rows[1].cells[0].text.strip() == NEW_E1_R1C0
    assert "(Opción anonimizada)" not in t_e1.rows[1].cells[0].text
    r2c1_p = t_e1.rows[2].cells[1].paragraphs[0]
    assert len(r2c1_p._p.findall(f".//{{{W_NS}}}br")) == 2
    r2c1_joined = r2c1_p.text.replace("\n", "")
    assert SHA256_FULL in r2c1_joined, f"Falta SHA256 completo en R2C1: {r2c1_p.text!r}"
    assert "..." not in r2c1_p.text

    p_441_ok = [p for p in doc.paragraphs if "picos puntuales de hasta 43,07 s en held-out" in p.text and "mediana de 9,78 s" in p.text]
    assert len(p_441_ok) == 1, "Falta actualización de latencia en 4.4.1"
    assert "picos puntuales de hasta 43,07 s en held-out" in doc.tables[10].rows[1].cells[2].text

    full_docx_text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    assert OLD_432_CAC not in full_docx_text
    assert NEW_432_CAC in full_docx_text

    # Verificar anchos de las 5 tablas de Anexos
    for spec in TABLE_WIDTH_SPECS:
        t = doc.tables[spec["index"]]
        exp_dxa = [str(int(round(cm * 567))) for cm in spec["widths_cm"]]
        got_dxa = [c.get(qn("w:w")) for c in t._tbl.tblGrid.findall(qn("w:gridCol"))]
        assert got_dxa == exp_dxa, f"{spec['name']} grid={got_dxa} != {exp_dxa}"

    # Verificar TESIS.md sincronizado
    assert OLD_E1_R1C0 not in md_text and NEW_E1_R1C0 in md_text
    assert OLD_E1_R2C1 not in md_text and NEW_E1_R2C1_MD in md_text
    assert OLD_441_SEG not in md_text and NEW_441_SEG_MD in md_text
    assert OLD_T11_SEG not in md_text and NEW_T11_SEG_MD in md_text
    assert OLD_432_CAC not in md_text and NEW_432_CAC in md_text

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} "
        f"HyperlinksExternos={hl_ext} PlainURLs={len(plain_urls)} "
        f"PAGEREF=(Fig:{fig_ref}, Tab:{tab_ref}) Dollars={dollar_hits} BoldProsaCap34={len(bold_prosa)}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Pulido de Tabla E1, anchos B1-F2, picos latencia 4.4.1 y 4.3.2.")
    parser.add_argument("--dry-run", action="store_true", help="Valida anclas sin modificar archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo la verificación posterior.")
    args = parser.parse_args()

    preflight()
    if args.verify_only:
        verify()
        return

    apply_all(dry_run=args.dry_run)
    if not args.dry_run:
        verify()


if __name__ == "__main__":
    main()
