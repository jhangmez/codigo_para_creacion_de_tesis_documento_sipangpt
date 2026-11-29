"""
Script idempotente para convertir todas las URLs en texto plano del manuscrito Word (.docx)
en hipervínculos nativos OpenXML (<w:hyperlink r:id="..." w:history="1">).

Resuelve el truncamiento automático que ocurre al exportar a PDF cuando una URL larga
(por ejemplo en Tabla A1, Tabla E1, Anexos B/E o 8. Referencias) se parte en varias líneas
dentro de una celda o párrafo sin anotación URI explícita.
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
    create_backup,
    dual_save,
    get_workspace_path,
)
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
URL_RE = re.compile(r'https?://[^\s\)\],;<>\"»]+')
HYPERLINK_COLOR = "0563C1"


def _is_plain_text_run(el) -> bool:
    """Devuelve True si `el` es un <w:r> directo puramente textual (sin campos ni dibujos)."""
    if el.tag != qn("w:r"):
        return False
    for tag_name in ("w:fldChar", "w:instrText", "w:drawing", "w:pict", "w:br", "w:tab"):
        if el.find(qn(tag_name)) is not None:
            return False
    return True


def _run_text(r_el) -> str:
    return "".join(t.text or "" for t in r_el.findall(qn("w:t")))


def _make_text_run(text: str, tpl_rpr, as_hyperlink: bool = False) -> OxmlElement:
    """Construye un elemento <w:r> preservando tipografía base (opcionalmente estilizado como enlace)."""
    r_el = OxmlElement("w:r")
    rpr_el = copy.deepcopy(tpl_rpr) if tpl_rpr is not None else OxmlElement("w:rPr")
    if as_hyperlink:
        for tag in ("w:color", "w:u", "w:b", "w:bCs"):
            for existing in list(rpr_el.findall(qn(tag))):
                rpr_el.remove(existing)
        color_el = OxmlElement("w:color")
        color_el.set(qn("w:val"), HYPERLINK_COLOR)
        rpr_el.append(color_el)
        u_el = OxmlElement("w:u")
        u_el.set(qn("w:val"), "single")
        rpr_el.append(u_el)
    if len(rpr_el) > 0:
        r_el.append(rpr_el)
    t_el = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    r_el.append(t_el)
    return r_el


def _make_hyperlink_el(r_id: str, url: str, tpl_rpr) -> OxmlElement:
    """Construye un elemento nativo <w:hyperlink r:id='...' w:history='1'>."""
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    hl.set(qn("w:history"), "1")
    hl.append(_make_text_run(url, tpl_rpr, as_hyperlink=True))
    return hl


def _extract_clean_url_spans(text: str) -> list[tuple[int, int, str]]:
    """Extrae rangos (inicio, fin, url) recortando signos de puntuación finales."""
    spans: list[tuple[int, int, str]] = []
    for m in URL_RE.finditer(text):
        raw = m.group(0)
        clean = raw.rstrip(".,;:")
        if clean:
            end = m.start() + len(clean)
            spans.append((m.start(), end, clean))
    return spans


def _iter_target_paragraphs(doc: docx.Document):
    """Itera sobre todos los párrafos del cuerpo y celdas únicas de tabla fuera de <w:sdt>."""
    for p in doc.paragraphs:
        yield p
    seen_tc: list = []
    seen_tc_ids: set[int] = set()
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id not in seen_tc_ids:
                    seen_tc_ids.add(tc_id)
                    seen_tc.append(cell._tc)
                    for p in cell.paragraphs:
                        yield p


def _collect_plain_urls(doc: docx.Document) -> list[str]:
    """Recopila todas las URLs aún presentes en runs planos fuera de <w:hyperlink>."""
    found: list[str] = []
    for p in _iter_target_paragraphs(doc):
        # Agrupar runs contiguos tal como hace el conversor
        children = list(p._p)
        idx = 0
        while idx < len(children):
            if _is_plain_text_run(children[idx]):
                group = [children[idx]]
                idx += 1
                while idx < len(children) and _is_plain_text_run(children[idx]):
                    group.append(children[idx])
                    idx += 1
                joined = "".join(_run_text(r) for r in group)
                for _, _, url in _extract_clean_url_spans(joined):
                    found.append(url)
            else:
                idx += 1
    return found


def _convert_paragraph_urls(doc: docx.Document, p) -> int:
    """Convierte URLs en runs directos de `p` a <w:hyperlink r:id='...'> y retorna cuántos enlaces creó."""
    converted = 0
    children = list(p._p)
    idx = 0
    while idx < len(children):
        if not _is_plain_text_run(children[idx]):
            idx += 1
            continue
        group = [children[idx]]
        idx += 1
        while idx < len(children) and _is_plain_text_run(children[idx]):
            group.append(children[idx])
            idx += 1

        joined = "".join(_run_text(r) for r in group)
        url_spans = _extract_clean_url_spans(joined)
        if not url_spans:
            continue

        # Mapa de cada rango de caracteres de run en `group` -> rPr correspondiente
        run_ranges: list[tuple[int, int, object]] = []
        cursor = 0
        for r_el in group:
            txt = _run_text(r_el)
            run_ranges.append((cursor, cursor + len(txt), r_el.find(qn("w:rPr"))))
            cursor += len(txt)

        def rpr_at(pos: int):
            for rs, re_pos, rpr in run_ranges:
                if rs <= pos < re_pos:
                    return rpr
            return run_ranges[0][2] if run_ranges else None

        # Emitir secuencia de runs planos respetando fronteras de formato e hipervínculos nativos
        new_nodes: list[OxmlElement] = []
        cur = 0
        for us, ue, url in url_spans:
            if cur < us:
                # Preservar cortes entre runs originales si hubiera cursiva/estilo distinto en prosa
                for rs, re_pos, rpr in run_ranges:
                    ov_s = max(cur, rs)
                    ov_e = min(us, re_pos)
                    if ov_s < ov_e:
                        new_nodes.append(_make_text_run(joined[ov_s:ov_e], rpr, as_hyperlink=False))
            r_id = doc.part.relate_to(url, RT.HYPERLINK, is_external=True)
            new_nodes.append(_make_hyperlink_el(r_id, url, rpr_at(us)))
            converted += 1
            cur = ue

        if cur < len(joined):
            for rs, re_pos, rpr in run_ranges:
                ov_s = max(cur, rs)
                ov_e = min(len(joined), re_pos)
                if ov_s < ov_e:
                    new_nodes.append(_make_text_run(joined[ov_s:ov_e], rpr, as_hyperlink=False))

        anchor = group[0]
        for node in new_nodes:
            anchor.addprevious(node)
        for old_r in group:
            p._p.remove(old_r)

    return converted


def _check_dry_run(doc: docx.Document) -> None:
    plain_urls = _collect_plain_urls(doc)
    assert len(plain_urls) == 111, f"DRY-RUN esperaba 111 URLs planas, halladas={len(plain_urls)}"
    print(f"[DRY-RUN OK] Detectadas {len(plain_urls)} URLs en texto plano listas para convertir en hipervínculos nativos.")


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe {ws_docx}"
    doc = docx.Document(str(ws_docx))

    if dry_run:
        _check_dry_run(doc)
        return

    create_backup(ws_docx)
    total_converted = 0
    for p in _iter_target_paragraphs(doc):
        total_converted += _convert_paragraph_urls(doc, p)

    assert total_converted == 111, f"Se esperaban 111 enlaces convertidos, convertidos={total_converted}"
    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    print(f"[OK DOCX] Convertidos {total_converted} hipervínculos OpenXML nativos externos (sin truncamiento en PDF).")


def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))

    # 1. Cero URLs en texto plano fuera de <w:hyperlink>
    remaining_plain = _collect_plain_urls(doc)
    assert len(remaining_plain) == 0, f"Quedan URLs sin convertir: {remaining_plain[:5]}"

    # 2. Contar todos los <w:hyperlink r:id="..."> válidos y verificar texto visible == target URL
    ext_targets: list[str] = []
    for p in _iter_target_paragraphs(doc):
        for hl in p._p.findall(qn("w:hyperlink")):
            rid = hl.get(qn("r:id"))
            if rid:
                rel = doc.part.rels[rid]
                assert rel.reltype == RT.HYPERLINK and rel.is_external
                visible = "".join(t.text or "" for t in hl.findall(f".//{{{W_NS}}}t"))
                assert visible == rel.target_ref, f"Mismatch visible={visible!r} vs target={rel.target_ref!r}"
                assert not rel.target_ref.endswith((".", ",", ";", ":")), f"Puntuación final espuria en {rel.target_ref!r}"
                ext_targets.append(rel.target_ref)

    assert len(ext_targets) == 111, f"Hipervínculos externos={len(ext_targets)} != 111"

    # 3. Verificación explícita de Tabla A1 (T21) y Tabla E1 (T26)
    expected_a1 = [
        "https://github.com/jhangmez/codigo_para_generar_dataset_finetuning",
        "https://github.com/jhangmez/codigo_para_sintesis_dataset_sharegpt",
        "https://github.com/jhangmez/sipangpt/tree/feature/V2",
        "https://github.com/jhangmez/codigo_para_evaluar_sipangpt_benchmark",
    ]
    tbl_a1 = doc.tables[20]
    for ridx, exp_url in enumerate(expected_a1, start=1):
        cell_p = tbl_a1.rows[ridx].cells[1].paragraphs[0]
        hls = cell_p._p.findall(qn("w:hyperlink"))
        assert len(hls) == 1, f"Tabla A1 fila {ridx} debe tener 1 w:hyperlink"
        target = doc.part.rels[hls[0].get(qn("r:id"))].target_ref
        assert target == exp_url, f"Tabla A1 fila {ridx}: {target!r} != {exp_url!r}"

    tbl_e1 = doc.tables[25]
    for ridx, exp_url in (
        (1, "https://huggingface.co/datasets/jhangmez/sipangpt-V2"),
        (7, "https://huggingface.co/jhangmez/sipangpt-gemma-4-e2b-it-gguf"),
    ):
        cell_p = tbl_e1.rows[ridx].cells[1].paragraphs[0]
        hls = cell_p._p.findall(qn("w:hyperlink"))
        assert len(hls) == 1 and doc.part.rels[hls[0].get(qn("r:id"))].target_ref == exp_url

    # 4. Conteos estructurales intactos
    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    assert len(doc.tables) == 28, f"Tablas={len(doc.tables)} != 28"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"
    dollars = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollars == 0, f"Dollars={dollars} != 0"

    print(
        "[VERIFY PASS] "
        f"HyperlinksExternos={len(ext_targets)} PlainURLs=0 "
        f"TablaA1=4/4 TablaE1=2/2 Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings}"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Convierte URLs en texto plano del DOCX en hipervínculos OpenXML nativos.")
    parser.add_argument("--dry-run", action="store_true", help="Inspecciona URLs detectables sin editar archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Verifica el estado de los hipervínculos sin editar.")
    args = parser.parse_args()

    if args.verify_only:
        verify()
        return

    apply_all(dry_run=args.dry_run)
    if not args.dry_run:
        verify()


if __name__ == "__main__":
    main()
