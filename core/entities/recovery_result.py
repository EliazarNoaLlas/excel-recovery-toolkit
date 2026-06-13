from __future__ import annotations
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class RecoveryResult:
    original_path: Path
    backup_path: Path | None = None
    output_path: Path | None = None
    sheets_unlocked: int = 0
    workbook_unlocked: bool = False
    vba_unlocked: bool = False
    errors: list[str] = field(default_factory=list)

    @property
    def success(self) -> bool:
        return not self.errors and self.output_path is not None

    @property
    def summary(self) -> str:
        parts = []
        if self.sheets_unlocked:
            parts.append(f"{self.sheets_unlocked} hoja(s) desbloqueada(s)")
        if self.workbook_unlocked:
            parts.append("libro desbloqueado")
        if self.vba_unlocked:
            parts.append("VBA desbloqueado")
        return ", ".join(parts) if parts else "Sin cambios aplicados"
