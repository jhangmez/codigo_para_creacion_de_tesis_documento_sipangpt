"""
Script quirúrgico para corregir el renderizado de etiquetas semánticas en 2.2.4.7 del DOCX
('etiquetas de versión semántica (v' + italic '.' + '.*)' -> '(v*.*.*)')
y verificar que todas las menciones de Jurafsky & Martin (2025) carezcan de tilde en TESIS.md y DOCX.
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
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)

    try:
        backup = create_backup(ws_docx)
        print(f"[BACKUP] Respaldo previo creado en: {backup}")
    except PermissionError as exc:
        print(f"[BLOQUEO] El archivo {ws_docx} está abierto ({exc}). Cierra Microsoft Word.")
        sys.exit(2)

    doc = docx.Document(str(ws_docx))
    p_target = next(
        (p for p in doc.paragraphs if "etiquetas de versión semántica (v" in p.text),
        None,
    )
    assert p_target is not None, "No se encontró 'etiquetas de versión semántica (v' en 2.2.4.7 del DOCX"

    fixed = False
    runs = p_target.runs
    for i in range(len(runs) - 2):
        r0, r1, r2 = runs[i], runs[i + 1], runs[i + 2]
        if (
            r0.text.endswith("etiquetas de versión semántica (v")
            and not r0.italic
            and r1.text == "."
            and r1.italic is True
            and r2.text.startswith(".*) o activación manual")
        ):
            r0.text = r0.text + "*.*.*)"
            r1._r.getparent().remove(r1._r)
            r2.text = r2.text[len(".*)"):]
            fixed = True
            break

    assert fixed, f"Estructura de runs inesperada en 2.2.4.7: {[(r.text, r.italic) for r in p_target.runs]}"

    try:
        dual_save(doc, DOCUMENT_DEFAULT_NAME)
    except PermissionError as exc:
        print(f"[BLOQUEO] No se pudo guardar {ws_docx} ({exc}). Cierra Microsoft Word.")
        sys.exit(2)

    # Verificación tras recarga
    vdoc = docx.Document(str(ws_docx))
    docx_text = "\n".join(p.text for p in vdoc.paragraphs)
    assert docx_text.count("etiquetas de versión semántica (v*.*.*)") == 1
    assert "(v..*)" not in docx_text
    p_check = next(p for p in vdoc.paragraphs if "etiquetas de versión semántica" in p.text)
    assert not any(r.text == "." and r.italic for r in p_check.runs)

    # Verificar Jurafsky & Martin (2025) sin tilde en ambos documentos
    assert "Jurafsky & Martín" not in docx_text
    assert docx_text.count("Jurafsky & Martin, 2025") == 4
    assert any(p.text.startswith("Jurafsky, D., & Martin, J. H. (2025).") for p in vdoc.paragraphs)

    vmd = ws_md.read_text(encoding="utf-8")
    assert "etiquetas de versión semántica (`v*.*.*`)" in vmd
    assert "Jurafsky & Martín" not in vmd
    assert vmd.count("Jurafsky & Martin, 2025") == 4
    assert "Jurafsky, D., & Martin, J. H. (2025)." in vmd

    print(
        "[OK] Corrección y verificación completadas:\n"
        "     - Punto 1: '(v..*)' corregido a '(v*.*.*)' en 2.2.4.7 del DOCX (TESIS.md ya usaba `v*.*.*`).\n"
        "     - Punto 2: 0 ocurrencias de 'Jurafsky & Martín'; 5 menciones correctas sin tilde en DOCX y TESIS.md."
    )


if __name__ == "__main__":
    main()
