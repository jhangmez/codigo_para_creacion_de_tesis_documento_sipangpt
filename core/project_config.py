"""
Gestión de configuración multi-proyecto (`projects/<slug>/project.json`).
Permite descubrir, cargar y crear estructuras limpias para N proyectos de tesis o anteproyectos.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Optional

REPO_ROOT = Path(__file__).resolve().parent.parent
PROJECTS_DIR = REPO_ROOT / "projects"

DEFAULT_FORMATTING: dict[str, Any] = {
    "page_size": "A4",
    "margins_cm": {
        "left": 3.5,
        "right": 2.5,
        "top": 2.5,
        "bottom": 2.5,
    },
    "printable_width_dxa": 8504,
    "font_family": "Times New Roman",
    "font_size_pt": 12,
    "line_spacing": 1.5,
    "citation_style": "APA 7",
}


@dataclass
class ProjectConfig:
    """Representa la configuración cargada desde `projects/<slug>/project.json`."""

    id: str
    name: str
    status: str
    type: str
    university: str
    faculty: str
    school: str
    code: str
    title: str
    authors: list[str]
    advisor: str
    root_dir: Path
    docx_filename: str
    markdown_filename: str
    figures_dir_name: str = "figures"
    onedrive_sync_enabled: bool = False
    onedrive_filename: Optional[str] = None
    onedrive_subfolders: list[str] = field(default_factory=lambda: ["Documentos", "Documents", ""])
    formatting: dict[str, Any] = field(default_factory=lambda: dict(DEFAULT_FORMATTING))
    raw: dict[str, Any] = field(default_factory=dict)

    @property
    def docx_path(self) -> Path:
        return self.root_dir / self.docx_filename

    @property
    def markdown_path(self) -> Path:
        return self.root_dir / self.markdown_filename

    @property
    def figures_dir(self) -> Path:
        return self.root_dir / self.figures_dir_name

    @property
    def scripts_dir(self) -> Path:
        return self.root_dir / "scripts"


def _project_from_dict(data: dict[str, Any], project_dir: Path) -> ProjectConfig:
    docs = data.get("documents", {})
    onedrive = data.get("onedrive", {})
    docx_name = docs.get("docx", "PROYECTO.docx")
    md_name = docs.get("markdown", "PROYECTO.md")
    od_filename = onedrive.get("filename") or Path(docx_name).name

    return ProjectConfig(
        id=data.get("id", project_dir.name),
        name=data.get("name", project_dir.name),
        status=data.get("status", "planning"),
        type=data.get("type", "anteproyecto"),
        university=data.get("university", "Universidad Nacional Pedro Ruiz Gallo (UNPRG)"),
        faculty=data.get("faculty", "Facultad de Ingeniería Civil, de Sistemas y Arquitectura (FICSA)"),
        school=data.get("school", "Ingeniería de Sistemas"),
        code=data.get("code", "POR_ASIGNAR"),
        title=data.get("title", "[Sin título]"),
        authors=list(data.get("authors", [])),
        advisor=data.get("advisor", "[Por confirmar]"),
        root_dir=project_dir,
        docx_filename=docx_name,
        markdown_filename=md_name,
        figures_dir_name=docs.get("figures_dir", "figures"),
        onedrive_sync_enabled=bool(onedrive.get("sync_enabled", False)),
        onedrive_filename=od_filename,
        onedrive_subfolders=list(onedrive.get("subfolders", ["Documentos", "Documents", ""])),
        formatting=dict(data.get("formatting", DEFAULT_FORMATTING)),
        raw=data,
    )


def load_project(slug: str) -> ProjectConfig:
    """Carga la configuración de un proyecto ubicado en `projects/<slug>/project.json`."""
    project_dir = PROJECTS_DIR / slug
    config_file = project_dir / "project.json"
    if not config_file.exists():
        available = [p.id for p in list_projects()]
        raise FileNotFoundError(
            f"No existe el proyecto '{slug}' en {config_file}. Proyectos disponibles: {available}"
        )
    with open(config_file, "r", encoding="utf-8") as f:
        data = json.load(f)
    return _project_from_dict(data, project_dir)


def list_projects() -> list[ProjectConfig]:
    """Descubre y retorna todos los proyectos válidos en `projects/`, ordenados alfabéticamente."""
    if not PROJECTS_DIR.exists():
        return []
    projects: list[ProjectConfig] = []
    for entry in sorted(PROJECTS_DIR.iterdir(), key=lambda p: p.name.lower()):
        if entry.is_dir() and (entry / "project.json").exists():
            with open(entry / "project.json", "r", encoding="utf-8") as f:
                data = json.load(f)
            projects.append(_project_from_dict(data, entry))
    return projects


def scaffold_project(
    slug: str,
    title: str,
    project_type: str = "anteproyecto",
    code: str = "POR_ASIGNAR",
    name: Optional[str] = None,
) -> ProjectConfig:
    """
    Crea la estructura estándar de un nuevo proyecto bajo `projects/<slug>/`.
    Rechaza sobrescribir si el directorio ya existe.
    """
    clean_slug = slug.strip()
    if not clean_slug or "/" in clean_slug or "\\" in clean_slug:
        raise ValueError(f"Slug de proyecto inválido: {slug!r}")
    if project_type not in {"anteproyecto", "informe_final"}:
        raise ValueError(f"Tipo inválido: {project_type!r}. Use 'anteproyecto' o 'informe_final'.")

    project_dir = PROJECTS_DIR / clean_slug
    if project_dir.exists():
        raise FileExistsError(f"El directorio del proyecto ya existe: {project_dir}")

    project_dir.mkdir(parents=True, exist_ok=False)
    (project_dir / "docs").mkdir(parents=True, exist_ok=True)
    (project_dir / "figures").mkdir(parents=True, exist_ok=True)
    (project_dir / "scripts").mkdir(parents=True, exist_ok=True)
    (project_dir / "docs" / ".gitkeep").write_text("", encoding="utf-8")
    (project_dir / "figures" / ".gitkeep").write_text("", encoding="utf-8")
    (project_dir / "scripts" / "__init__.py").write_text(
        f'"""Scripts específicos del proyecto {clean_slug}."""\n',
        encoding="utf-8",
    )

    upper_slug = clean_slug.upper()
    if project_type == "anteproyecto":
        (project_dir / "anteproyecto").mkdir(parents=True, exist_ok=True)
        (project_dir / "anteproyecto" / ".gitkeep").write_text("", encoding="utf-8")
        docx_rel = f"anteproyecto/PROYECTO_{upper_slug}.docx"
        md_rel = f"anteproyecto/PROYECTO_{upper_slug}.md"
    else:
        docx_rel = f"TESIS_{upper_slug}.docx"
        md_rel = f"TESIS_{upper_slug}.md"

    display_name = name or f"Proyecto {clean_slug}"
    payload = {
        "id": clean_slug,
        "name": display_name,
        "status": "planning",
        "type": project_type,
        "university": "Universidad Nacional Pedro Ruiz Gallo (UNPRG)",
        "faculty": "Facultad de Ingeniería Civil, de Sistemas y Arquitectura (FICSA)",
        "school": "Ingeniería de Sistemas",
        "code": code,
        "title": title,
        "authors": [],
        "advisor": "[Por confirmar]",
        "documents": {
            "docx": docx_rel,
            "markdown": md_rel,
            "figures_dir": "figures",
        },
        "onedrive": {
            "sync_enabled": False,
            "filename": Path(docx_rel).name,
            "subfolders": ["Documentos", "Documents", ""],
        },
        "formatting": dict(DEFAULT_FORMATTING),
    }

    with open(project_dir / "project.json", "w", encoding="utf-8", newline="\n") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.write("\n")

    readme_content = (
        f"# {display_name}\n\n"
        f"- **ID:** `{clean_slug}`\n"
        f"- **Tipo:** `{project_type}`\n"
        f"- **Estado:** `planning`\n"
        f"- **Código:** `{code}`\n"
        f"- **Título:** {title}\n\n"
        "## Comandos rápidos\n\n"
        "```bash\n"
        f"python3 manage.py audit --project {clean_slug} --allow-drafts\n"
        f"python3 manage.py hyperlinks --project {clean_slug} --verify-only\n"
        "```\n"
    )
    (project_dir / "README.md").write_text(readme_content, encoding="utf-8", newline="\n")

    return load_project(clean_slug)
