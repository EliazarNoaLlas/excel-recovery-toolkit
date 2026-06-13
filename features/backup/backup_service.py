from __future__ import annotations
import shutil
from datetime import datetime
from pathlib import Path

from core.exceptions.exceptions import BackupError


def create(source: Path, backup_dir: Path | None = None) -> Path:
    """
    Copia el archivo original a un directorio de respaldo.
    Si backup_dir es None, crea la carpeta '_backups' junto al archivo.
    Retorna la ruta del archivo de respaldo creado.
    """
    if backup_dir is None:
        backup_dir = source.parent / "_backups"

    backup_dir.mkdir(parents=True, exist_ok=True)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"{source.stem}_backup_{ts}{source.suffix}"

    try:
        shutil.copy2(source, dest)
    except OSError as exc:
        raise BackupError(f"No se pudo crear el respaldo: {exc}") from exc

    return dest
