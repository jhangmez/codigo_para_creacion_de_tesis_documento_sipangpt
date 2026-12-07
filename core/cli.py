"""
Interfaz CLI unificada multi-proyecto para listar, auditar, reparar enlaces/paginación
e inicializar nuevos proyectos de tesis o anteproyectos bajo `projects/`.
"""

from __future__ import annotations

import argparse
import sys

import docx

from core.audit import audit_project
from core.docx_builder import apply_page_numbering_to_doc
from core.hyperlinks import run_hyperlinks_for_project
from core.platform_utils import create_backup, dual_save_project
from core.project_config import list_projects, load_project, scaffold_project


def _cmd_list() -> int:
    projects = list_projects()
    if not projects:
        print("No hay proyectos registrados bajo projects/.")
        return 0

    print(f"{'ID':<22} {'ESTADO':<10} {'TIPO':<14} {'CÓDIGO':<14} {'DOCX':<6} {'MD':<6} TÍTULO")
    print("-" * 105)
    for p in projects:
        has_docx = "OK" if p.docx_path.exists() else "-"
        has_md = "OK" if p.markdown_path.exists() else "-"
        title_short = (p.title[:42] + "...") if len(p.title) > 45 else p.title
        print(f"{p.id:<22} {p.status:<10} {p.type:<14} {p.code:<14} {has_docx:<6} {has_md:<6} {title_short}")
    return 0


def _cmd_audit(args: argparse.Namespace) -> int:
    targets = list_projects() if args.all else [load_project(args.project)]
    if not targets:
        print("No se encontraron proyectos registrados.")
        return 1
    ok = True
    for proj in targets:
        ok = audit_project(proj, allow_drafts=args.allow_drafts) and ok
    return 0 if ok else 1


def _cmd_hyperlinks(args: argparse.Namespace) -> int:
    project = load_project(args.project)
    return run_hyperlinks_for_project(project, dry_run=args.dry_run, verify_only=args.verify_only)


def _cmd_page_numbers(args: argparse.Namespace) -> int:
    project = load_project(args.project)
    if not project.docx_path.exists():
        print(f"[PAGINACIÓN] No existe {project.docx_path}")
        return 1
    create_backup(project.docx_path, backup_dir=project.root_dir)
    doc = docx.Document(str(project.docx_path))
    apply_page_numbering_to_doc(doc, start_section_idx=args.section, start_num=args.start)
    dual_save_project(doc, project)
    print(f"[PAGINACIÓN] Aplicada correctamente en '{project.id}' (sección {args.section}, inicio={args.start}).")
    return 0


def _cmd_init_project(args: argparse.Namespace) -> int:
    proj = scaffold_project(
        slug=args.slug,
        title=args.title,
        project_type=args.type,
        code=args.code,
        name=args.name,
    )
    print(f"[INIT] Proyecto '{proj.id}' creado en: {proj.root_dir}")
    print(f"       DOCX objetivo: {proj.docx_path}")
    print(f"       MD objetivo:   {proj.markdown_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="manage.py",
        description="Gestor multi-proyecto de ingeniería documental académica (UNPRG / APA 7).",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list", help="Lista todos los proyectos registrados en projects/.")

    p_audit = sub.add_parser("audit", help="Ejecuta auditoría de estilo y normas APA 7.")
    grp = p_audit.add_mutually_exclusive_group(required=True)
    grp.add_argument("--project", help="Slug del proyecto.")
    grp.add_argument("--all", action="store_true", help="Audita todos los proyectos.")
    p_audit.add_argument("--allow-drafts", action="store_true", help="Permite marcadores PENDIENTE/BORRADOR.")

    p_hl = sub.add_parser("hyperlinks", help="Convierte o verifica hipervínculos nativos OpenXML.")
    p_hl.add_argument("--project", required=True, help="Slug del proyecto.")
    p_hl.add_argument("--dry-run", action="store_true", help="Inspecciona URLs planas sin modificar.")
    p_hl.add_argument("--verify-only", action="store_true", help="Solo verifica integridad de enlaces.")

    p_pg = sub.add_parser("page-numbers", help="Configura foliación automática OpenXML en el DOCX.")
    p_pg.add_argument("--project", required=True, help="Slug del proyecto.")
    p_pg.add_argument("--section", type=int, default=1, help="Índice de sección donde inicia la foliación (default: 1).")
    p_pg.add_argument("--start", type=int, default=1, help="Número inicial de página (default: 1).")

    p_init = sub.add_parser("init-project", help="Crea la estructura base para un nuevo proyecto.")
    p_init.add_argument("slug", help="Identificador/código de carpeta (ej. ISV26001 o provisional).")
    p_init.add_argument("--title", required=True, help="Título tentativo o oficial del proyecto.")
    p_init.add_argument(
        "--type",
        choices=["anteproyecto", "informe_final"],
        default="anteproyecto",
        help="Tipo de documento (default: anteproyecto).",
    )
    p_init.add_argument("--code", default="POR_ASIGNAR", help="Código asignado por la Unidad de Investigación.")
    p_init.add_argument("--name", default=None, help="Nombre descriptivo legible del proyecto.")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "list":
        return _cmd_list()
    if args.command == "audit":
        return _cmd_audit(args)
    if args.command == "hyperlinks":
        return _cmd_hyperlinks(args)
    if args.command == "page-numbers":
        return _cmd_page_numbers(args)
    if args.command == "init-project":
        return _cmd_init_project(args)
    return 1


if __name__ == "__main__":
    sys.exit(main())
