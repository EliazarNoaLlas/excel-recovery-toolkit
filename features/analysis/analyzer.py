from __future__ import annotations
from dataclasses import dataclass, field
from pathlib import Path

from core.entities.workbook import WorkbookInfo
from core.entities.credential import CredentialRecord
from features.analysis import protection_detector, credential_extractor


@dataclass
class AnalysisReport:
    workbook: WorkbookInfo
    credentials: list[CredentialRecord] = field(default_factory=list)

    @property
    def has_credentials(self) -> bool:
        return bool(self.credentials)

    @property
    def high_confidence_creds(self) -> list[CredentialRecord]:
        return [c for c in self.credentials if c.confidence == "high"]


def analyze(path: Path) -> AnalysisReport:
    """Ejecuta análisis completo: detección de protecciones + extracción de credenciales."""
    workbook = protection_detector.detect(path)
    creds = credential_extractor.extract(path, workbook_info=workbook)
    return AnalysisReport(workbook=workbook, credentials=creds)
