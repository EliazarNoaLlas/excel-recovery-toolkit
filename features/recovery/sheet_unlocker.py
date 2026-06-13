from __future__ import annotations
import re


def remove_sheet_protection(data: bytes) -> tuple[bytes, int]:
    """Elimina todos los elementos <sheetProtection .../> de un XML de hoja."""
    text = data.decode("utf-8")
    count = len(re.findall(r"<sheetProtection", text))
    text = re.sub(r"<sheetProtection[^/]*/?>", "", text)
    return text.encode("utf-8"), count


def remove_workbook_protection(data: bytes) -> tuple[bytes, bool]:
    """Elimina <workbookProtection .../> de workbook.xml."""
    text = data.decode("utf-8")
    if "workbookProtection" not in text:
        return data, False
    text = re.sub(r"<workbookProtection[^/]*/?>", "", text)
    text = re.sub(
        r"<workbookProtection[^>]*>.*?</workbookProtection>", "", text, flags=re.DOTALL
    )
    return text.encode("utf-8"), True
