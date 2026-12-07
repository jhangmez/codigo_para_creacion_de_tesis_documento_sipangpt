"""
Utilidades multiplataforma (macOS y Windows) para la resolución de rutas,
detección de OneDrive, creación de copias de seguridad y guardado dual de documentos Word.
"""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
from pathlib import Path
from typing import Optional

from core.project_config import ProjectConfig, REPO_ROOT


def get_platform_name() -> str:
    """Retorna el nombre del sistema operativo ('Darwin' = macOS, 'Windows' = Windows, 'Linux' = Linux)."""
    return platform.system()


def get_repo_root() -> Path:
    """Retorna la ruta absoluta de la raíz del repositorio."""
    return REPO_ROOT


def get_project_file(project_dir: Path, filename: str) -> Path:
    """Retorna la ruta absoluta de un archivo relativo al directorio de un proyecto."""
    return Path(project_dir) / filename


def find_onedrive_path(filename: str, subfolders: Optional[list[str]] = None) -> Optional[Path]:
    """
    Localiza de forma automática la ruta física del archivo en OneDrive
    tanto en macOS (Apple File Provider en CloudStorage) como en Windows (%OneDrive%).
    Retorna None si no se encuentra sincronizado en la máquina actual.
    """
    sys_name = get_platform_name()
    home = Path.home()
    folder_candidates = subfolders if subfolders is not None else ["Documentos", "Documents", ""]

    def _check_base(base: Path) -> Optional[Path]:
        for sub in folder_candidates:
            cand = (base / sub / filename) if sub else (base / filename)
            if cand.exists():
                return cand
        return None

    if sys_name == "Darwin":
        roots = [
            home / "Library/CloudStorage/OneDrive-Personal",
            home / "OneDrive",
        ]
        for root in roots:
            found = _check_base(root)
            if found:
                return found

        cloud_storage = home / "Library/CloudStorage"
        if cloud_storage.exists():
            for entry in cloud_storage.glob("OneDrive*"):
                if entry.is_dir():
                    found = _check_base(entry)
                    if found:
                        return found

    elif sys_name == "Windows":
        env_vars = ["OneDriveConsumer", "OneDrive", "OneDriveCommercial", "USERPROFILE"]
        for var in env_vars:
            val = os.environ.get(var)
            if val:
                base = Path(val)
                for root in (base, base / "OneDrive"):
                    found = _check_base(root)
                    if found:
                        return found

        try:
            import winreg

            key_path = r"Software\Microsoft\OneDrive\Accounts\Personal"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                user_folder, _ = winreg.QueryValueEx(key, "UserFolder")
                if user_folder:
                    found = _check_base(Path(user_folder))
                    if found:
                        return found
        except Exception:
            pass

    return None


def create_backup(source_path: Path, backup_dir: Optional[Path] = None) -> Path:
    """
    Crea una copia de seguridad inmediata con sufijo `.backup.docx`.
    Si no se especifica `backup_dir`, se guarda junto al archivo origen.
    """
    source_path = Path(source_path)
    target_dir = Path(backup_dir) if backup_dir else source_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    backup_path = target_dir / f"{source_path.stem}.backup.docx"
    shutil.copy2(source_path, backup_path)
    print(f"[BACKUP] Copia de respaldo generada: {backup_path}")
    return backup_path


def dual_save(
    doc,
    project_dir: Path,
    filename: str,
    onedrive_filename: Optional[str] = None,
    sync_onedrive: bool = True,
    subfolders: Optional[list[str]] = None,
) -> tuple[Path, Optional[Path]]:
    """
    Guarda el objeto `docx.Document` en el directorio del proyecto y,
    si `sync_onedrive` es True y existe destino activo en OneDrive, replica allí.
    """
    ws_path = get_project_file(project_dir, filename)
    ws_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ws_path))
    print(f"[DUAL-SAVE] Guardado en espacio de trabajo local: {ws_path}")

    od_path: Optional[Path] = None
    if sync_onedrive:
        target_od_name = onedrive_filename or Path(filename).name
        od_path = find_onedrive_path(target_od_name, subfolders=subfolders)
        if od_path:
            try:
                od_path.parent.mkdir(parents=True, exist_ok=True)
                doc.save(str(od_path))
                print(f"[DUAL-SAVE] Guardado en OneDrive sincronizado: {od_path}")
            except (PermissionError, OSError) as e:
                print(
                    f"[DUAL-SAVE] Aviso de permisos: No se pudo escribir en OneDrive ({e}). "
                    "Requiere BypassSandbox o ejecución fuera del sandbox."
                )
        else:
            print(
                f"[DUAL-SAVE] Aviso: No se detectó ruta activa de OneDrive en {get_platform_name()}. "
                "Solo se guardó en local."
            )

    return ws_path, od_path


def dual_save_project(doc, project: ProjectConfig) -> tuple[Path, Optional[Path]]:
    """Atajo de guardado dual usando directamente un `ProjectConfig`."""
    return dual_save(
        doc=doc,
        project_dir=project.root_dir,
        filename=project.docx_filename,
        onedrive_filename=project.onedrive_filename,
        sync_onedrive=project.onedrive_sync_enabled,
        subfolders=project.onedrive_subfolders,
    )


def evaluate_sync(file_path: Optional[Path]) -> None:
    """
    Evalúa el estado de sincronización con la nube según el sistema operativo.
    En macOS ejecuta `fileproviderctl evaluate`; en Windows inspecciona atributos NTFS.
    """
    if not file_path or not Path(file_path).exists():
        print("[SYNC] Archivo no especificado o inexistente para evaluar.")
        return

    sys_name = get_platform_name()
    if sys_name == "Darwin":
        try:
            res = subprocess.run(
                ["fileproviderctl", "evaluate", str(file_path)],
                capture_output=True,
                text=True,
                timeout=10,
            )
            if "isUploaded = 1" in res.stdout:
                print("[SYNC macOS] Sincronización verificada: el archivo está subido a la nube (isUploaded = 1).")
            elif "Syncing" in res.stdout or "isUploading = 1" in res.stdout:
                print("[SYNC macOS] El archivo se encuentra en proceso de subida (Syncing).")
            else:
                print(f"[SYNC macOS] fileproviderctl evaluado con código {res.returncode}.")
        except Exception as e:
            print(f"[SYNC macOS] No se pudo ejecutar fileproviderctl: {e}")
    elif sys_name == "Windows":
        try:
            import ctypes

            attrs = ctypes.windll.kernel32.GetFileAttributesW(str(file_path))
            print(f"[SYNC Windows] Atributos NTFS del archivo en disco: {hex(attrs)}")
        except Exception as e:
            print(f"[SYNC Windows] Estado de archivo: presente en disco ({e})")
