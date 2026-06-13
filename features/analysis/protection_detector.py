from __future__ import annotations
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from core.entities.workbook import WorkbookInfo, SheetInfo
from core.exceptions.exceptions import InvalidFileError, AnalysisError

_SS_NS  = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_WB_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"


def _parse_relationships(data: bytes) -> dict[str, str]:
    """rId → Target (ej. 'worksheets/sheet1.xml')"""
    root = ET.fromstring(data)
    return {
        rel.get("Id", ""): rel.get("Target", "")
        for rel in root.findall(f"{{{_REL_NS}}}Relationship")
        if rel.get("Type", "").endswith("/worksheet")
    }


def _parse_sheets(wb_data: bytes, rel_map: dict[str, str]) -> list[SheetInfo]:
    root = ET.fromstring(wb_data)
    sheets: list[SheetInfo] = []
    for s in root.findall(f".//{{{_SS_NS}}}sheet"):
        rid = s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", "")
        target = rel_map.get(rid, "")
        xml_file = f"xl/{target}" if target else ""
        sheets.append(SheetInfo(
            name=s.get("name", ""),
            sheet_id=s.get("sheetId", ""),
            xml_file=xml_file,
            state=s.get("state", "visible"),
        ))
    return sheets


def _check_sheet_protection(data: bytes, sheet: SheetInfo) -> None:
    m = re.search(rb'<sheetProtection([^/]*)/>', data)
    if not m:
        return
    sheet.is_protected = True
    algo = re.search(rb'algorithmName="([^"]*)"', m.group(0))
    hval = re.search(rb'hashValue="([^"]*)"', m.group(0))
    sheet.algorithm = algo.group(1).decode() if algo else "legacy"
    sheet.hash_value = (hval.group(1).decode()[:32] + "…") if hval else ""


def _check_vba_protection(data: bytes) -> bool:
    ascii_view = data.decode("ascii", errors="replace")
    return 'CMG="' in ascii_view and 'DPB="' in ascii_view


def detect(path: Path) -> WorkbookInfo:
    info = WorkbookInfo(
        path=path,
        file_size_kb=round(path.stat().st_size / 1024, 1),
    )

    try:
        zf = zipfile.ZipFile(path, "r")
    except zipfile.BadZipFile:
        info.is_valid = False
        raise InvalidFileError(f"'{path.name}' no es un archivo ZIP/Excel válido.")

    try:
        names = zf.namelist()

        # Relaciones del libro
        rel_map: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rel_map = _parse_relationships(zf.read("xl/_rels/workbook.xml.rels"))

        # Hojas desde workbook.xml
        if "xl/workbook.xml" in names:
            wb_data = zf.read("xl/workbook.xml")
            info.sheets = _parse_sheets(wb_data, rel_map)

            # Protección del libro
            if re.search(rb'<workbookProtection', wb_data):
                info.workbook_protected = True

        # Protección individual de cada hoja
        for sheet in info.sheets:
            if sheet.xml_file and sheet.xml_file in names:
                _check_sheet_protection(zf.read(sheet.xml_file), sheet)

        # VBA
        if "xl/vbaProject.bin" in names:
            info.has_vba = True
            info.vba_protected = _check_vba_protection(zf.read("xl/vbaProject.bin"))

    except (KeyError, ET.ParseError) as exc:
        raise AnalysisError(str(exc)) from exc
    finally:
        zf.close()

    return info
