from __future__ import annotations
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QFont
from PySide6.QtWidgets import (
    QFileDialog, QFrame, QHBoxLayout, QLabel,
    QMainWindow, QPushButton, QTabWidget,
    QVBoxLayout, QWidget,
)

from presentation.desktop.analysis_view import AnalysisView
from presentation.desktop.recovery_view import RecoveryView
from features.reports import report_generator

STYLE = """
QMainWindow, QWidget#root { background:#1e1e2e; color:#cdd6f4; }
QTabWidget::pane { border:1px solid #313244; border-radius:6px; background:#1e1e2e; }
QTabBar::tab {
    background:#181825; color:#a6adc8; padding:8px 20px;
    border:1px solid #313244; border-bottom:none; border-radius:4px 4px 0 0;
    font-size:13px; margin-right:2px;
}
QTabBar::tab:selected { background:#1e1e2e; color:#89b4fa; font-weight:600; }
QTabBar::tab:hover { background:#1e1e2e; }
QLabel { color:#cdd6f4; }
QCheckBox { color:#cdd6f4; }
"""


class DropZone(QFrame):
    def __init__(self, on_files):
        super().__init__()
        self._on_files = on_files
        self.setObjectName("dropzone")
        self.setAcceptDrops(True)
        self.setMinimumHeight(90)
        self.setCursor(Qt.PointingHandCursor)
        self.setStyleSheet("""
            QFrame#dropzone { border:2px dashed #45475a; border-radius:8px; background:#181825; }
            QFrame#dropzone:hover { border-color:#89b4fa; }
        """)
        lay = QVBoxLayout(self)
        lay.setAlignment(Qt.AlignCenter)
        icon = QLabel("📂  Arrastra archivos .xlsm / .xlsx aquí  —  o haz clic para seleccionar")
        icon.setAlignment(Qt.AlignCenter)
        icon.setStyleSheet("color:#6c7086; font-size:12px; border:none;")
        lay.addWidget(icon)

    def mousePressEvent(self, _):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Seleccionar archivo Excel", "",
            "Excel con macros (*.xlsm);;Excel (*.xlsx);;Todos (*.xlsm *.xlsx)",
        )
        if paths:
            self._on_files(paths)

    def dragEnterEvent(self, e: QDragEnterEvent):
        if e.mimeData().hasUrls():
            if any(u.toLocalFile().lower().endswith((".xlsm", ".xlsx")) for u in e.mimeData().urls()):
                e.acceptProposedAction()
                self.setStyleSheet("QFrame#dropzone{border:2px dashed #89b4fa;border-radius:8px;background:#1e1e2e;}")

    def dragLeaveEvent(self, _):
        self.setStyleSheet("")

    def dropEvent(self, e: QDropEvent):
        self.setStyleSheet("")
        paths = [u.toLocalFile() for u in e.mimeData().urls()
                 if u.toLocalFile().lower().endswith((".xlsm", ".xlsx"))]
        if paths:
            self._on_files(paths)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Recovery Toolkit")
        self.setMinimumSize(860, 680)
        self.setStyleSheet(STYLE)
        self._current_path: Path | None = None
        self._report = None
        self._recovery = None
        self._build_ui()

    def _build_ui(self):
        root_w = QWidget()
        root_w.setObjectName("root")
        self.setCentralWidget(root_w)

        main = QVBoxLayout(root_w)
        main.setContentsMargins(20, 16, 20, 16)
        main.setSpacing(12)

        # Header
        title = QLabel("Excel Recovery Toolkit")
        title.setStyleSheet("font-size:22px; font-weight:bold; color:#89b4fa;")
        sub = QLabel("Análisis de protecciones · Extracción de credenciales · Recuperación de acceso")
        sub.setStyleSheet("color:#6c7086; font-size:12px;")
        main.addWidget(title)
        main.addWidget(sub)

        # Drop zone + file info
        self.drop_zone = DropZone(self._load_files)
        main.addWidget(self.drop_zone)

        self.file_lbl = QLabel("Sin archivo cargado.")
        self.file_lbl.setStyleSheet("color:#6c7086; font-size:12px;")
        main.addWidget(self.file_lbl)

        # Tabs
        self.tabs = QTabWidget()
        self.tab_analysis = AnalysisView()
        self.tab_recovery = RecoveryView()

        self.tabs.addTab(self.tab_analysis, "📋  Análisis")
        self.tabs.addTab(self.tab_recovery, "🔓  Recuperación")
        main.addWidget(self.tabs)

        # Botón informe
        btn_row = QHBoxLayout()
        self.btn_report = QPushButton("📄  Generar Informe HTML")
        self.btn_report.setEnabled(False)
        self.btn_report.setStyleSheet("""
            QPushButton { background:#313244; color:#cdd6f4; border:1px solid #45475a;
                          border-radius:6px; padding:8px 20px; font-size:12px; }
            QPushButton:hover { background:#45475a; }
            QPushButton:disabled { color:#45475a; }
        """)
        self.btn_report.clicked.connect(self._generate_report)
        btn_row.addStretch()
        btn_row.addWidget(self.btn_report)
        main.addLayout(btn_row)

        # Conexiones entre vistas
        self.tab_analysis.analysis_ready.connect(self._on_analysis_ready)
        self.tab_recovery.recovery_done.connect(self._on_recovery_done)

    # ── Handlers ──────────────────────────────────────────────────

    def _load_files(self, paths: list[str]):
        path = Path(paths[0])
        self._current_path = path
        self.file_lbl.setText(
            f"📄  {path.name}  ·  {round(path.stat().st_size / 1024, 1)} KB  ·  {str(path.parent)}"
        )
        self.file_lbl.setStyleSheet("color:#cdd6f4; font-size:12px;")
        self.tab_recovery.set_file(path)
        self.tabs.setCurrentIndex(0)
        self.tab_analysis.run_analysis(path)

    def _on_analysis_ready(self, report):
        self._report = report
        self.btn_report.setEnabled(True)

    def _on_recovery_done(self, result):
        self._recovery = result
        self.btn_report.setEnabled(True)

    def _generate_report(self):
        if self._report is None:
            return
        out = report_generator.generate(self._report, recovery=self._recovery)
        report_generator.open_in_browser(out)
        self.file_lbl.setText(f"✓  Informe generado: {out.name}")
        self.file_lbl.setStyleSheet("color:#a6e3a1; font-size:12px;")
