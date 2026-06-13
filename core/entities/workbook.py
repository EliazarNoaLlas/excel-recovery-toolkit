from __future__ import annotations
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class SheetInfo:
    name: str
    sheet_id: str
    xml_file: str
    state: str = "visible"          # visible | hidden | veryHidden
    is_protected: bool = False
    algorithm: str = ""             # SHA-512, MD5, …
    hash_value: str = ""


@dataclass
class WorkbookInfo:
    path: Path
    file_size_kb: float = 0.0
    is_valid: bool = True
    has_vba: bool = False
    vba_protected: bool = False
    workbook_protected: bool = False
    sheets: list[SheetInfo] = field(default_factory=list)

    @property
    def protected_sheets(self) -> list[SheetInfo]:
        return [s for s in self.sheets if s.is_protected]

    @property
    def hidden_sheets(self) -> list[SheetInfo]:
        return [s for s in self.sheets if s.state != "visible"]

    @property
    def has_any_protection(self) -> bool:
        return self.vba_protected or self.workbook_protected or bool(self.protected_sheets)
