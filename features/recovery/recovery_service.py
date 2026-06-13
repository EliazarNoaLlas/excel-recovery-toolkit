from __future__ import annotations
import zipfile
from pathlib import Path

from core.entities.recovery_result import RecoveryResult
from core.exceptions.exceptions import InvalidFileError
from features.backup import backup_service
from features.recovery.sheet_unlocker import remove_sheet_protection, remove_workbook_protection
from features.recovery.vba_unlocker import unlock_vba_project


def recover(
    path: Path,
    *,
    unlock_sheets: bool = True,
    unlock_workbook: bool = True,
    unlock_vba: bool = True,
    create_backup: bool = True,
    output_path: Path | None = None,
) -> RecoveryResult:
    """
    Orquesta el proceso completo de recuperación:
    1. Crea backup del original.
    2. Abre el ZIP, procesa cada componente según las opciones.
    3. Escribe el archivo de salida con el sufijo _DESBLOQUEADO.
    """
    result = RecoveryResult(original_path=path)

    # 1) Backup
    if create_backup:
        try:
            result.backup_path = backup_service.create(path)
        except Exception as exc:
            result.errors.append(f"Backup: {exc}")

    # 2) Destino
    if output_path is None:
        output_path = path.parent / f"{path.stem}_DESBLOQUEADO{path.suffix}"
    result.output_path = output_path

    # 3) Procesar ZIP
    try:
        with zipfile.ZipFile(path, "r") as zin:
            with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    fname = item.filename
                    data = zin.read(fname)

                    if unlock_sheets and fname.startswith("xl/worksheets/") and fname.endswith(".xml"):
                        if b"sheetProtection" in data:
                            data, n = remove_sheet_protection(data)
                            result.sheets_unlocked += n

                    elif unlock_workbook and fname == "xl/workbook.xml":
                        data, changed = remove_workbook_protection(data)
                        result.workbook_unlocked = changed

                    elif unlock_vba and fname == "xl/vbaProject.bin":
                        data, changed = unlock_vba_project(data)
                        result.vba_unlocked = changed

                    zout.writestr(item, data)

    except zipfile.BadZipFile:
        result.errors.append("Archivo no válido (BadZipFile).")
        raise InvalidFileError(path.name)
    except Exception as exc:
        result.errors.append(str(exc))

    return result
