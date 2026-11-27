"""Depuración de referencias obsoletas en Capítulo 8 (117 -> 114) y auditoría de anonimización.

Elimina de 8. REFERENCIAS las tres fuentes cuyo uso metodológico fue reemplazado
en la migración completa a tanda_10:
- Li, Y., Miao, Y., Krishnan, R., & Padman, R. (2026). (JEV-as-a-Judge)
- TypeSafe AI. (2026).
- Vercel. (2026). (Vercel AI Gateway, preservando intacta Vercel. (2024).)

Verifica además que permanezcan vigentes Cormack et al. (2009), Robertson y Zaragoza (2009),
Microsoft (2026) y OpenAI (2026), con 114 entradas en orden alfabético estricto, paridad
exacta entre .docx y TESIS.md y cero menciones residuales de Jev/Vercel AI Gateway/USS.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

import docx

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

PREFIXES_TO_REMOVE: tuple[str, ...] = (
    "Li, Y., Miao, Y., Krishnan, R., & Padman, R. (2026).",
    "TypeSafe AI. (2026).",
    "Vercel. (2026).",
)


def _sort_key(text: str) -> str:
    """Normaliza Unicode sin diacríticos en minúsculas para ordenar alfabéticamente según APA 7."""
    norm = unicodedata.normalize("NFD", text.strip())
    stripped = "".join(ch for ch in norm if unicodedata.category(ch) != "Mn")
    return stripped.lower()


def _ref_paragraphs_docx(doc: docx.Document) -> list:
    """Devuelve los párrafos no vacíos dentro de 8. REFERENCIAS."""
    out, inside = [], False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            inside = True
            continue
        if inside:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                out.append(p)
    return out


def apply_docx() -> tuple[Path, list[str]]:
    """Elimina las 3 referencias obsoletas en .docx manteniendo intactas las 114 restantes."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    create_backup(ws_docx)
    doc = docx.Document(str(ws_docx))

    refs = _ref_paragraphs_docx(doc)
    assert len(refs) == 117, f"Se esperaban 117 referencias iniciales, hay {len(refs)}"

    kept_expected: list[str] = []
    removed_count = 0
    for pref in PREFIXES_TO_REMOVE:
        matches = [p for p in refs if p.text.strip().startswith(pref)]
        assert len(matches) == 1, f"Prefijo '{pref}' en DOCX: esperados 1, hallados={len(matches)}"

    for p in refs:
        t = p.text.strip()
        if any(t.startswith(pref) for pref in PREFIXES_TO_REMOVE):
            p._p.getparent().remove(p._p)
            removed_count += 1
            print(f"[REF DOCX] - {t[:72]}...")
        else:
            kept_expected.append(t)

    assert removed_count == 3 and len(kept_expected) == 114
    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, kept_expected


def apply_md(expected_plain_refs: list[str]) -> Path:
    """Elimina exactamente las 3 referencias obsoletas en TESIS.md y verifica paridad 1:1."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    m = re.search(
        r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)",
        text,
        flags=re.DOTALL,
    )
    assert m is not None, "No se encontró bloque # 8. REFERENCIAS en TESIS.md"
    entries = [e.strip() for e in m.group(2).strip().split("\n\n") if e.strip()]
    assert len(entries) == 117, f"Se esperaban 117 refs MD, hay {len(entries)}"

    kept_md: list[str] = []
    removed_count = 0
    for e in entries:
        plain = e.replace("*", "")
        if any(plain.startswith(pref) for pref in PREFIXES_TO_REMOVE):
            removed_count += 1
            print(f"[REF MD]   - {plain[:72]}...")
        else:
            kept_md.append(e)

    assert removed_count == 3 and len(kept_md) == 114
    assert [e.replace("*", "") for e in kept_md] == expected_plain_refs, "Desajuste DOCX vs MD en referencias"

    new_block = "\n\n".join(kept_md)
    updated = text[: m.start(2)] + new_block + text[m.end(2) :]
    ws_md.write_text(updated, encoding="utf-8", newline="\n")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, expected_plain_refs: list[str]) -> None:
    """Verifica 114 refs, orden alfabético, cero residuales globales e invariantes estructurales."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8")

    refs = _ref_paragraphs_docx(d)
    actual_refs = [p.text.strip() for p in refs]
    assert len(actual_refs) == 114, f"Refs DOCX={len(actual_refs)}"
    assert actual_refs == expected_plain_refs, "Alteración inesperada en referencias conservadas"

    keys = [_sort_key(t) for t in actual_refs]
    assert keys == sorted(keys), "Desorden alfabético en 8. REFERENCIAS"

    refs_blob = "\n".join(actual_refs)
    for req in ("Cormack, G. V.", "Robertson, S.", "Microsoft. (2026)", "OpenAI. (2026)", "Vercel. (2024)"):
        assert req in refs_blob, f"Falta referencia requerida: {req}"

    # Verificar cero menciones residuales o de marca en TODO el documento (incluyendo 8. REFERENCIAS)
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )
    for bad in ("JEV-as-a-Judge", "TypeSafe AI", "System One", "Vercel AI Gateway", "USS", "uss.edu.pe"):
        assert bad not in full_docx, f"Término residual en DOCX: {bad!r}"
        assert bad not in md, f"Término residual en MD: {bad!r}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    assert drawings == 10 and tables == 14
    assert fig_refs == 10 and tab_refs == 14
    assert dollars == 0

    print(
        f"[VERIFICACION OK] Refs={len(actual_refs)} (OrdenAlf=OK), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}."
    )


def main() -> None:
    ws_docx, kept = apply_docx()
    ws_md = apply_md(kept)
    verify(ws_docx, ws_md, kept)


if __name__ == "__main__":
    main()
