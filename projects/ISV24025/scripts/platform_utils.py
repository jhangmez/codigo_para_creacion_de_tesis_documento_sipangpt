"""
Adaptador retrocompatible para los scripts históricos del proyecto legacy (`IS_V_2024_025`).
Delega la lógica multiplataforma hacia `core.platform_utils` manteniendo los nombres y firmas
esperados por los scripts bajo `projects/ISV24025/scripts/`.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Optional

PROJECT_ROOT = Path(__file__).resolve().parent.parent
REPO_ROOT = PROJECT_ROOT.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from core.platform_utils import (  # noqa: E402
    create_backup as _core_create_backup,
    dual_save as _core_dual_save,
    evaluate_sync,
    find_onedrive_path,
    get_platform_name,
)

DOCUMENT_DEFAULT_NAME = "TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx"
MARKDOWN_DEFAULT_NAME = "TESIS.md"

__all__ = [
    "DOCUMENT_DEFAULT_NAME",
    "MARKDOWN_DEFAULT_NAME",
    "PROJECT_ROOT",
    "get_platform_name",
    "get_repo_root",
    "get_workspace_path",
    "find_onedrive_path",
    "create_backup",
    "dual_save",
    "evaluate_sync",
]


def get_repo_root() -> Path:
    """Retorna la raíz del proyecto legacy (`projects/ISV24025/`) para mantener compatibilidad."""
    return PROJECT_ROOT


def get_workspace_path(filename: str = DOCUMENT_DEFAULT_NAME) -> Path:
    """Retorna la ruta absoluta del archivo dentro de `projects/ISV24025/`."""
    return PROJECT_ROOT / filename


def create_backup(source_path: Path) -> Path:
    """Crea una copia `.backup.docx` en el directorio del proyecto legacy."""
    return _core_create_backup(source_path, backup_dir=PROJECT_ROOT)


def dual_save(doc, filename: str = DOCUMENT_DEFAULT_NAME) -> tuple[Path, Optional[Path]]:
    """Guarda en `projects/ISV24025/` y replica en OneDrive si está disponible."""
    return _core_dual_save(
        doc=doc,
        project_dir=PROJECT_ROOT,
        filename=filename,
        onedrive_filename=Path(filename).name,
        sync_onedrive=True,
    )
