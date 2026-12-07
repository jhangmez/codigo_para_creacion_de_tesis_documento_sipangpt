"""
Auditoría integral de estilo académico, normas APA 7ma edición y reglas gramaticales
en español para cualquier proyecto registrado bajo `projects/<slug>/`.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from core.project_config import ProjectConfig, list_projects, load_project

try:
    import docx
except ImportError:
    docx = None  # Se valida en tiempo de ejecución para permitir inspecciones Markdown si faltara.


def audit_text_content(
    title: str,
    text: str,
    allow_drafts: bool = False,
    check_dollars: bool = False,
) -> list[str]:
    """Audita una cadena de texto según los estándares académicos configurados."""
    issues: list[str] = []

    # 1. Coma de Oxford en español (coma antes de conjunción copulativa 'y' o 'e')
    oxford = re.findall(r"[,\s]*,\s+[ye]\b", text)
    if oxford:
        issues.append(f"Comas de Oxford detectadas ({len(oxford)}): {oxford[:5]}")

    # 2. Guiones largos o em-dashes (—)
    emdashes = re.findall(r"—", text)
    if emdashes:
        issues.append(f"Guiones largos em-dash (—) detectados ({len(emdashes)})")

    # 3. Citas numéricas entre corchetes ([1], [2], [1, 5], etc.)
    brackets = re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", text)
    if brackets:
        issues.append(f"Citas numéricas entre corchetes detectadas ({len(brackets)}): {brackets[:5]}")

    # 4. Marcadores residuales de borrador
    if not allow_drafts:
        draft_markers = re.findall(r"\b(?:PENDIENTE|BORRADOR)\b", text)
        if draft_markers:
            issues.append(f"Marcadores de borrador detectados ({len(draft_markers)}): {draft_markers[:5]}")

    # 5. Residuos de sintaxis LaTeX ($) en Word
    if check_dollars:
        dollar_count = text.count("$")
        if dollar_count:
            issues.append(f"Signos '$' residuales detectados en {title} ({dollar_count})")

    return issues


def audit_docx(docx_path: Path, allow_drafts: bool = False) -> bool:
    """Audita párrafos y celdas de tabla de un archivo `.docx`."""
    print(f"\n[AUDIT DOCX] Analizando {docx_path}...")
    if not docx_path.exists():
        print(f"  Aviso: No existe el archivo {docx_path}")
        return False
    if docx is None:
        print("  Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
        return False

    doc = docx.Document(str(docx_path))
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    full_text = "\n".join(parts)

    issues = audit_text_content("DOCX", full_text, allow_drafts=allow_drafts, check_dollars=True)
    if issues:
        print("  FALLOS DETECTADOS EN DOCX:")
        for issue in issues:
            print(f"    - {issue}")
        return False

    print("  CORRECTO: Documento DOCX 100% limpio (0 comas Oxford, 0 em-dashes, 0 citas numéricas, 0 '$').")
    return True


def audit_markdown(md_path: Path, allow_drafts: bool = False) -> bool:
    """Audita el espejo Markdown de un proyecto."""
    print(f"\n[AUDIT MARKDOWN] Analizando {md_path}...")
    if not md_path.exists():
        print(f"  Aviso: No existe el archivo {md_path}")
        return False

    md_text = md_path.read_text(encoding="utf-8")
    issues = audit_text_content("MARKDOWN", md_text, allow_drafts=allow_drafts, check_dollars=False)
    if issues:
        print("  FALLOS DETECTADOS EN MARKDOWN:")
        for issue in issues:
            print(f"    - {issue}")
        return False

    print("  CORRECTO: Documento Markdown 100% limpio (0 comas Oxford, 0 em-dashes, 0 citas numéricas).")
    return True


def audit_project(project: ProjectConfig, allow_drafts: bool = False) -> bool:
    """Audita los archivos `.docx` y `.md` configurados para un proyecto."""
    print(f"\n=== AUDITORÍA DEL PROYECTO '{project.id}' ({project.status}) ===")
    has_docx = project.docx_path.exists()
    has_md = project.markdown_path.exists()

    if not has_docx and not has_md:
        if project.status == "planning":
            print(
                f"  [PLANNING] Aún no se han generado {project.docx_filename} ni {project.markdown_filename}. "
                "Proyecto en fase inicial."
            )
            return True
        print(
            f"  [AVISO] No se encontraron archivos en {project.docx_path} ni {project.markdown_path}."
        )
        return False

    ok = True
    if has_docx:
        ok = audit_docx(project.docx_path, allow_drafts=allow_drafts) and ok
    else:
        print(f"  [AVISO] Falta DOCX esperado: {project.docx_path}")
        ok = False if project.status != "planning" else ok

    if has_md:
        ok = audit_markdown(project.markdown_path, allow_drafts=allow_drafts) and ok
    else:
        print(f"  [AVISO] Falta Markdown esperado: {project.markdown_path}")
        ok = False if project.status != "planning" else ok

    if ok:
        print(f"\n[AUDITORIA EXITOSA] El proyecto '{project.id}' cumple con todas las directivas.")
    else:
        print(f"\n[AUDITORIA CON OBSERVACIONES] Corrija los hallazgos del proyecto '{project.id}'.")
    return ok


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Auditoría académica APA 7 y estilo en español por proyecto.")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--project", help="Slug del proyecto bajo projects/.")
    group.add_argument("--all", action="store_true", help="Audita todos los proyectos registrados.")
    parser.add_argument(
        "--allow-drafts",
        action="store_true",
        help="Permite marcadores de borrador PENDIENTE/BORRADOR durante redacción inicial.",
    )
    args = parser.parse_args(argv)

    targets = list_projects() if args.all else [load_project(args.project)]
    if not targets:
        print("No se encontraron proyectos registrados bajo projects/.")
        return 1

    all_ok = True
    for proj in targets:
        all_ok = audit_project(proj, allow_drafts=args.allow_drafts) and all_ok

    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
