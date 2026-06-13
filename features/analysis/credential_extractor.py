from __future__ import annotations
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from core.entities.credential import CredentialRecord

_SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

# Encabezados de columna que sugieren credenciales
_USER_HDR = re.compile(r"^(usuario|username|user|login|operador|nombre de usuario)$", re.I)
_PASS_HDR = re.compile(r"^(contraseña|password|contrasena|pass|clave|pwd|pin)$", re.I)
_CRED_HDR = re.compile(r"(usuario|contraseña|password|user|login|clave|acceso|pass)", re.I)

# Patrones en texto plano (VBA / strings)
_CRED_CTX = re.compile(
    r"(?i)(password|passwd|pass|user|usuario|login|contrase|clave|"
    r"token|secret|key|auth|smtp|ftp|sql|dsn|odbc|connect|server|database)",
)
_EMAIL_PAT = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
_QUOTED_VAL = re.compile(r'"([A-Za-z0-9@._\-!#$%^&*()]{3,40})"')
_VBA_KEYWORD = re.compile(
    r"^(true|false|nothing|empty|null|error|sheet|hoja|venta|compra|"
    r"gasto|invent|config|proveedor|cotiz|inicio|login|exit|sub|end|"
    r"dim|set|if|then|else|for|next|do|loop|while|with|msgbox|module)$",
    re.I,
)


# ─── Shared strings ──────────────────────────────────────────────────────────

def _load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    result: list[str] = []
    for si in root.findall(f"{{{_SS_NS}}}si"):
        t = si.find(f"{{{_SS_NS}}}t")
        if t is not None and t.text:
            result.append(t.text.strip())
            continue
        # Formatted string (multiple runs)
        parts = [
            r.text or ""
            for r in si.findall(f".//{{{_SS_NS}}}t")
            if r.text
        ]
        result.append("".join(parts).strip())
    return result


# ─── Sheet parsing ────────────────────────────────────────────────────────────

def _col_letter(ref: str) -> str:
    return re.sub(r"\d", "", ref)


def _parse_sheet_grid(data: bytes, shared: list[str]) -> dict[int, dict[str, str]]:
    """Retorna {row_num: {col_letter: value}}."""
    root = ET.fromstring(data)
    grid: dict[int, dict[str, str]] = {}
    for row in root.findall(f".//{{{_SS_NS}}}row"):
        rn = int(row.get("r", 0))
        grid[rn] = {}
        for cell in row.findall(f"{{{_SS_NS}}}c"):
            col = _col_letter(cell.get("r", ""))
            v = cell.find(f"{{{_SS_NS}}}v")
            if v is None or v.text is None:
                continue
            if cell.get("t") == "s":
                idx = int(v.text)
                grid[rn][col] = shared[idx] if idx < len(shared) else ""
            else:
                grid[rn][col] = v.text
    return grid


def _extract_from_sheet(
    data: bytes, shared: list[str], sheet_name: str
) -> list[CredentialRecord]:
    grid = _parse_sheet_grid(data, shared)
    records: list[CredentialRecord] = []

    for row_num in sorted(grid):
        row = grid[row_num]
        user_cols = [c for c, v in row.items() if _USER_HDR.match(v)]
        pass_cols = [c for c, v in row.items() if _PASS_HDR.match(v)]

        if not (user_cols or pass_cols):
            continue

        # Filas de datos debajo del encabezado
        for dr in range(row_num + 1, row_num + 50):
            if dr not in grid:
                continue
            drow = grid[dr]
            username = next((drow[c] for c in user_cols if drow.get(c)), "")
            password = next((drow[c] for c in pass_cols if drow.get(c)), "")
            if username or password:
                records.append(CredentialRecord(
                    source=f"hoja:{sheet_name}",
                    username=str(username),
                    password=str(password),
                    context=f"Fila {dr}",
                    confidence="high",
                    row=dr,
                ))

    return records


# ─── VBA binary ──────────────────────────────────────────────────────────────

def _extract_from_vba(data: bytes) -> list[CredentialRecord]:
    text = data.decode("ascii", errors="replace")
    records: list[CredentialRecord] = []
    seen: set[str] = set()

    # 1) Emails
    for email in set(_EMAIL_PAT.findall(text)):
        key = f"email:{email}"
        if key not in seen:
            seen.add(key)
            records.append(CredentialRecord(
                source="vba_binario",
                username=email,
                context=f"Email encontrado en código VBA",
                confidence="high",
            ))

    # 2) Líneas con contexto de credencial
    for line in text.splitlines():
        clean = re.sub(r"[^\x20-\x7E]", "", line).strip()
        if len(clean) < 6:
            continue
        if _CRED_CTX.search(clean):
            key = f"ctx:{clean[:80]}"
            if key not in seen:
                seen.add(key)
                records.append(CredentialRecord(
                    source="vba_binario",
                    context=clean[:200],
                    confidence="medium",
                ))

    # 3) Cadenas entre comillas que parecen contraseñas/tokens
    for val in set(_QUOTED_VAL.findall(text)):
        if _VBA_KEYWORD.match(val):
            continue
        if re.match(r"^[A-Za-z ]+$", val):
            continue
        key = f"quoted:{val}"
        if key not in seen:
            seen.add(key)
            records.append(CredentialRecord(
                source="vba_binario",
                password=val,
                context=f'Valor literal en código: "{val}"',
                confidence="low",
            ))

    return records


# ─── Public API ──────────────────────────────────────────────────────────────

def extract(path: Path, workbook_info=None) -> list[CredentialRecord]:
    """
    Extrae credenciales de hojas ocultas, sharedStrings y VBA binario.
    workbook_info: WorkbookInfo opcional para usar la lista de hojas ya detectadas.
    """
    records: list[CredentialRecord] = []

    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = zf.namelist()
            shared = _load_shared_strings(zf)

            # Analizar cada hoja de cálculo
            sheets_to_check = (
                workbook_info.sheets if workbook_info else []
            )
            checked: set[str] = set()

            for sheet in sheets_to_check:
                if sheet.xml_file and sheet.xml_file in names:
                    checked.add(sheet.xml_file)
                    data = zf.read(sheet.xml_file)
                    records.extend(_extract_from_sheet(data, shared, sheet.name))

            # Hojas que no quedaron cubiertas por workbook_info
            for name in names:
                if name.startswith("xl/worksheets/") and name.endswith(".xml") and name not in checked:
                    data = zf.read(name)
                    records.extend(_extract_from_sheet(data, shared, name.split("/")[-1]))

            # VBA binario
            if "xl/vbaProject.bin" in names:
                records.extend(_extract_from_vba(zf.read("xl/vbaProject.bin")))

    except Exception:
        pass

    return records
