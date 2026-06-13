from __future__ import annotations
from dataclasses import dataclass


@dataclass
class CredentialRecord:
    source: str                     # "hoja:Configuraciones", "vba_binario", "shared_strings"
    username: str = ""
    password: str = ""
    context: str = ""               # línea/celda donde se encontró
    confidence: str = "high"        # high | medium | low
    row: int = 0
    col: str = ""
