"""
Conversor y verificador agnóstico de hipervínculos nativos OpenXML (<w:hyperlink r:id="...">)
para cualquier proyecto registrado en `projects/<slug>/`.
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

from core.platform_utils import create_backup, dual_save_project
from core.project_config import ProjectConfig, load_project

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
URL_RE = re.compile(r'https?://[^\s\)\],;<>\"»]+')
HYPERLINK_COLOR = "0563C1"


def _is_plain_text_run(el) -> bool:
    """Devuelve True si `el` es un `<w:r>` directo puramente textual (sin campos ni dibujos)."""
    if el.tag != qn("w:r"):
        return False
    for tag_name in ("w:fldChar", "w:instrText", "w:drawing", "w:pict", "w:br", "w:tab"):
        if el.find(qn(tag_name)) is not None:
            return False
    return True


def _run_text(r_el) -> str:
    return "".join(t.text or "" for t in r_el.findall(qn("w:t")))


def _make_text_run(text: str, tpl_rpr, as_hyperlink: bool = False) -> OxmlElement:
    """Construye un elemento `<w:r>` preservando tipografía base (opcionalmente estilizado como enlace)."""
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
    """Construye un elemento nativo `<w:hyperlink r:id='...' w:history='1'>`."""
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    hl.set(qn("w:history"), "1")
    hl.append(_make_text_run(url, tpl_rpr, as_hyperlink=True))
    return hl


def _extract_clean_url_spans(text: str) -> list[tuple[int, int, str]]:
    """Extrae rangos `(inicio, fin, url)` recortando signos de puntuación finales."""
    spans: list[tuple[int, int, str]] = []
    for m in URL_RE.finditer(text):
        raw = m.group(0)
        clean = raw.rstrip(".,;:")
        if clean:
            spans.append((m.start(), m.start() + len(clean), clean))
    return spans


def _iter_target_paragraphs(doc: docx.Document):
    """Itera sobre todos los párrafos del cuerpo y celdas únicas de tabla fuera de `<w:sdt>`."""
    for p in doc.paragraphs:
        yield p
    seen_tc_ids: set[int] = set()
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id not in seen_tc_ids:
                    seen_tc_ids.add(tc_id)
                    for p in cell.paragraphs:
                        yield p


def collect_plain_urls(doc: docx.Document) -> list[str]:
    """Recopila todas las URLs aún presentes en runs planos fuera de `<w:hyperlink>`."""
    found: list[str] = []
    for p in _iter_target_paragraphs(doc):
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
    """Convierte URLs en runs directos de `p` a `<w:hyperlink r:id='...'>` y retorna cuántos enlaces creó."""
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

        new_nodes: list[OxmlElement] = []
        cur = 0
        for us, ue, url in url_spans:
            if cur < us:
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


def convert_all_urls_to_hyperlinks(doc: docx.Document) -> int:
    """Convierte todas las URLs planas del documento en hipervínculos nativos OpenXML."""
    total = 0
    for p in _iter_target_paragraphs(doc):
        total += _convert_paragraph_urls(doc, p)
    return total


def verify_hyperlinks(doc: docx.Document) -> dict:
    """Verifica consistencia de enlaces externos y ausencia de URLs planas residuales."""
    plain_urls = collect_plain_urls(doc)
    ext_targets: list[str] = []
    errors: list[str] = []

    if plain_urls:
        errors.append(f"Quedan {len(plain_urls)} URLs en texto plano: {plain_urls[:5]}")

    for p in _iter_target_paragraphs(doc):
        for hl in p._p.findall(qn("w:hyperlink")):
            rid = hl.get(qn("r:id"))
            if not rid:
                continue
            rel = doc.part.rels.get(rid)
            if rel is None:
                errors.append(f"Relación faltante para r:id={rid}")
                continue
            if rel.reltype != RT.HYPERLINK or not rel.is_external:
                errors.append(f"Relación inválida r:id={rid} (reltype={rel.reltype})")
                continue
            visible = "".join(t.text or "" for t in hl.findall(f".//{{{W_NS}}}t"))
            if visible != rel.target_ref:
                errors.append(f"Texto visible {visible!r} != target {rel.target_ref!r}")
            if rel.target_ref.endswith((".", ",", ";", ":")):
                errors.append(f"Puntuación final espuria en {rel.target_ref!r}")
            ext_targets.append(rel.target_ref)

    return {
        "plain_urls": len(plain_urls),
        "external_hyperlinks": len(ext_targets),
        "errors": errors,
    }


def run_hyperlinks_for_project(
    project: ProjectConfig,
    dry_run: bool = False,
    verify_only: bool = False,
) -> int:
    """Ejecuta inspección, conversión o verificación de hipervínculos para un proyecto dado."""
    docx_path = project.docx_path
    if not docx_path.exists():
        print(f"[HYPERLINKS] No existe el archivo Word del proyecto '{project.id}': {docx_path}")
        return 1

    doc = docx.Document(str(docx_path))

    if dry_run:
        plain = collect_plain_urls(doc)
        print(f"[DRY-RUN] Proyecto '{project.id}': {len(plain)} URLs en texto plano detectadas.")
        return 0

    if not verify_only:
        create_backup(docx_path, backup_dir=project.root_dir)
        converted = convert_all_urls_to_hyperlinks(doc)
        dual_save_project(doc, project)
        print(f"[OK DOCX] Proyecto '{project.id}': convertidos {converted} hipervínculos OpenXML nativos.")
        doc = docx.Document(str(docx_path))

    report = verify_hyperlinks(doc)
    if report["errors"]:
        print(f"[VERIFY FAIL] Proyecto '{project.id}':")
        for err in report["errors"]:
            print(f"  - {err}")
        return 1

    print(
        f"[VERIFY PASS] Proyecto '{project.id}': "
        f"HyperlinksExternos={report['external_hyperlinks']} PlainURLs={report['plain_urls']}"
    )
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Conversión y verificación de hipervínculos OpenXML por proyecto.")
    parser.add_argument("--project", required=True, help="Slug del proyecto bajo projects/.")
    parser.add_argument("--dry-run", action="store_true", help="Inspecciona URLs planas sin modificar el archivo.")
    parser.add_argument("--verify-only", action="store_true", help="Verifica los hipervínculos existentes.")
    args = parser.parse_args(argv)

    project = load_project(args.project)
    return run_hyperlinks_for_project(project, dry_run=args.dry_run, verify_only=args.verify_only)


if __name__ == "__main__":
    sys.exit(main())
