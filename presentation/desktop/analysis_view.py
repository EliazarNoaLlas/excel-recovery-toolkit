from __future__ import annotations
from PySide6.QtCore import Qt, Signal, QThread
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QTableWidget, QTableWidgetItem, QHeaderView,
    QPushButton, QFrame, QSizePolicy,
)
from pathlib import Path

from features.analysis.analyzer import AnalysisReport, analyze
from core.exceptions.exceptions import RecoveryError

_STYLE_TABLE = """
QTableWidget {
    background:#11111b; color:#cdd6f4; border:1px solid #313244;
    border-radius:6px; gridline-color:#313244; font-size:12px;
}
QTableWidget::item { padding:4px 8px; }
QTableWidget::item:selected { background:#313244; }
QHeaderView::section {
    background:#1e1e2e; color:#a6adc8; border:none;
    border-right:1px solid #313244; padding:6px 8px; font-weight:600;
}
"""


def _badge_item(text: str, color: str) -> QTableWidgetItem:
    item = QTableWidgetItem(f"  {text}  ")
    item.setForeground(QColor(color))
    item.setTextAlignment(Qt.AlignCenter)
    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
    return item


def _plain_item(text: str) -> QTableWidgetItem:
    item = QTableWidgetItem(text)
    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
    return item


class _AnalysisWorker(QThread):
    done = Signal(object)
    error = Signal(str)

    def __init__(self, path: Path):
        super().__init__()
        self.path = path

    def run(self):
        try:
            self.done.emit(analyze(self.path))
        except RecoveryError as exc:
            self.error.emit(str(exc))
        except Exception as exc:
            self.error.emit(str(exc))


class AnalysisView(QWidget):
    analysis_ready = Signal(object)   # AnalysisReport

    def __init__(self):
        super().__init__()
        self._report: AnalysisReport | None = None
        self._worker: _AnalysisWorker | None = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(16)

        # Status label
        self.status_lbl = QLabel("Carga un archivo para iniciar el análisis.")
        self.status_lbl.setStyleSheet("color:#6c7086; font-size:12px;")
        root.addWidget(self.status_lbl)

        # ── Protecciones ──────────────────────────────────────────
        root.addWidget(self._section_label("🛡️  Protecciones detectadas"))
        self.tbl_prot = QTableWidget(0, 4)
        self.tbl_prot.setHorizontalHeaderLabels(["Componente", "Estado", "Algoritmo", "Detalle"])
        self.tbl_prot.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_prot.setMaximumHeight(160)
        self.tbl_prot.setStyleSheet(_STYLE_TABLE)
        root.addWidget(self.tbl_prot)

        # ── Hojas ─────────────────────────────────────────────────
        root.addWidget(self._section_label("📋  Hojas de cálculo"))
        self.tbl_sheets = QTableWidget(0, 4)
        self.tbl_sheets.setHorizontalHeaderLabels(["Nombre", "Visibilidad", "Protección", "Archivo XML"])
        self.tbl_sheets.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tbl_sheets.setMaximumHeight(200)
        self.tbl_sheets.setStyleSheet(_STYLE_TABLE)
        root.addWidget(self.tbl_sheets)

        # ── Credenciales ──────────────────────────────────────────
        root.addWidget(self._section_label("🔑  Credenciales extraídas"))
        self.tbl_creds = QTableWidget(0, 5)
        self.tbl_creds.setHorizontalHeaderLabels(["Fuente", "Usuario", "Contraseña", "Contexto", "Confianza"])
        self.tbl_creds.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.tbl_creds.setStyleSheet(_STYLE_TABLE)
        root.addWidget(self.tbl_creds)

    @staticmethod
    def _section_label(text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setStyleSheet("color:#89b4fa; font-size:13px; font-weight:600; margin-top:4px;")
        return lbl

    # ── Public ────────────────────────────────────────────────────

    def run_analysis(self, path: Path):
        self.status_lbl.setText(f"Analizando {path.name}…")
        self._clear_tables()
        self._worker = _AnalysisWorker(path)
        self._worker.done.connect(self._on_done)
        self._worker.error.connect(self._on_error)
        self._worker.start()

    def _on_done(self, report: AnalysisReport):
        self._report = report
        self._fill_protections(report)
        self._fill_sheets(report)
        self._fill_credentials(report)
        n_creds = len(report.credentials)
        n_prot = len(report.workbook.protected_sheets) + int(report.workbook.vba_protected)
        self.status_lbl.setText(
            f"✓  Análisis completado — {n_prot} protección(es) detectada(s), "
            f"{n_creds} credencial(es) encontrada(s)."
        )
        self.status_lbl.setStyleSheet("color:#a6e3a1; font-size:12px;")
        self.analysis_ready.emit(report)

    def _on_error(self, msg: str):
        self.status_lbl.setText(f"✗  {msg}")
        self.status_lbl.setStyleSheet("color:#f38ba8; font-size:12px;")

    # ── Relleno de tablas ─────────────────────────────────────────

    def _clear_tables(self):
        for t in (self.tbl_prot, self.tbl_sheets, self.tbl_creds):
            t.setRowCount(0)
        self.status_lbl.setStyleSheet("color:#6c7086; font-size:12px;")

    def _fill_protections(self, r: AnalysisReport):
        wb = r.workbook
        rows = [
            ("Libro (workbook.xml)",
             ("Protegido", "#f38ba8") if wb.workbook_protected else ("Libre", "#a6e3a1"),
             "", "workbookProtection"),
            ("Proyecto VBA (vbaProject.bin)",
             ("Protegido", "#f38ba8") if wb.vba_protected else
             ("Sin contraseña", "#a6e3a1") if wb.has_vba else ("Sin VBA", "#6c7086"),
             "", "CMG / DPB / GC"),
        ]
        self.tbl_prot.setRowCount(len(rows))
        for i, (comp, (st, col), algo, detail) in enumerate(rows):
            self.tbl_prot.setItem(i, 0, _plain_item(comp))
            self.tbl_prot.setItem(i, 1, _badge_item(st, col))
            self.tbl_prot.setItem(i, 2, _plain_item(algo))
            self.tbl_prot.setItem(i, 3, _plain_item(detail))

    def _fill_sheets(self, r: AnalysisReport):
        self.tbl_sheets.setRowCount(len(r.workbook.sheets))
        state_map = {"visible": ("visible", "#6c7086"), "hidden": ("oculta", "#f9e2af"), "veryHidden": ("muy oculta", "#f38ba8")}
        for i, s in enumerate(r.workbook.sheets):
            st, col = state_map.get(s.state, (s.state, "#6c7086"))
            prot_text, prot_col = (s.algorithm or "SHA", "#f38ba8") if s.is_protected else ("libre", "#a6e3a1")
            self.tbl_sheets.setItem(i, 0, _plain_item(s.name))
            self.tbl_sheets.setItem(i, 1, _badge_item(st, col))
            self.tbl_sheets.setItem(i, 2, _badge_item(prot_text, prot_col))
            self.tbl_sheets.setItem(i, 3, _plain_item(s.xml_file))

    def _fill_credentials(self, r: AnalysisReport):
        self.tbl_creds.setRowCount(len(r.credentials))
        conf_colors = {"high": "#a6e3a1", "medium": "#f9e2af", "low": "#6c7086"}
        for i, c in enumerate(r.credentials):
            self.tbl_creds.setItem(i, 0, _badge_item(c.source, "#89b4fa"))
            self.tbl_creds.setItem(i, 1, _plain_item(c.username))
            self.tbl_creds.setItem(i, 2, _plain_item(c.password))
            self.tbl_creds.setItem(i, 3, _plain_item(c.context[:100]))
            col = conf_colors.get(c.confidence, "#6c7086")
            self.tbl_creds.setItem(i, 4, _badge_item(c.confidence, col))

    @property
    def report(self) -> AnalysisReport | None:
        return self._report
