from __future__ import annotations
from pathlib import Path
from PySide6.QtCore import Qt, Signal, QThread
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QCheckBox, QTextEdit, QGroupBox,
)

from features.recovery.recovery_service import recover
from core.entities.recovery_result import RecoveryResult


class _RecoveryWorker(QThread):
    log = Signal(str)
    finished = Signal(object)

    def __init__(self, path: Path, opts: dict):
        super().__init__()
        self.path = path
        self.opts = opts

    def run(self):
        self.log.emit(f"▶ Creando respaldo de <b>{self.path.name}</b>…")
        result = recover(
            self.path,
            unlock_sheets=self.opts["sheets"],
            unlock_workbook=self.opts["workbook"],
            unlock_vba=self.opts["vba"],
            create_backup=self.opts["backup"],
        )
        if result.backup_path:
            self.log.emit(f'  💾 Respaldo: <span style="color:#89b4fa">{result.backup_path.name}</span>')

        if result.sheets_unlocked:
            self.log.emit(f'  <span style="color:#a6e3a1">✓ {result.sheets_unlocked} hoja(s) desbloqueada(s)</span>')
        else:
            self.log.emit('  <span style="color:#6c7086">— Sin protección de hojas</span>')

        if result.workbook_unlocked:
            self.log.emit('  <span style="color:#a6e3a1">✓ Protección del libro eliminada</span>')

        if result.vba_unlocked:
            self.log.emit('  <span style="color:#a6e3a1">✓ Proyecto VBA desbloqueado (CMG/DPB/GC → XMG/XPB/XC)</span>')
        else:
            self.log.emit('  <span style="color:#6c7086">— Sin proyecto VBA protegido</span>')

        for err in result.errors:
            self.log.emit(f'  <span style="color:#f38ba8">✗ {err}</span>')

        if result.output_path:
            self.log.emit(f'<br>  📄 Archivo guardado: <span style="color:#89b4fa"><b>{result.output_path.name}</b></span>')

        self.finished.emit(result)


class RecoveryView(QWidget):
    recovery_done = Signal(object)   # RecoveryResult

    def __init__(self):
        super().__init__()
        self._path: Path | None = None
        self._worker: _RecoveryWorker | None = None
        self._result: RecoveryResult | None = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(16)

        # Opciones
        grp = QGroupBox("Opciones de recuperación")
        grp.setStyleSheet("""
            QGroupBox { color:#89b4fa; font-weight:600; border:1px solid #313244;
                        border-radius:6px; margin-top:8px; padding-top:8px; }
            QGroupBox::title { subcontrol-origin:margin; left:12px; padding:0 4px; }
        """)
        grp_lay = QVBoxLayout(grp)
        grp_lay.setSpacing(10)

        self.chk_backup = QCheckBox("Crear respaldo automático antes de modificar")
        self.chk_sheets = QCheckBox("Desbloquear hojas protegidas (eliminar sheetProtection)")
        self.chk_wb     = QCheckBox("Desbloquear libro (eliminar workbookProtection)")
        self.chk_vba    = QCheckBox("Desbloquear proyecto VBA (CMG / DPB / GC → XMG / XPB / XC)")

        chk_style = "color:#cdd6f4; font-size:13px;"
        for chk in (self.chk_backup, self.chk_sheets, self.chk_wb, self.chk_vba):
            chk.setStyleSheet(chk_style)
            chk.setChecked(True)
            grp_lay.addWidget(chk)

        root.addWidget(grp)

        # Nota técnica
        note = QLabel(
            "Técnica VBA: renombrar CMG/DPB/GC invalida las claves de protección sin alterar el "
            "conteo de bytes del OLE Compound File — el archivo no se corrompe."
        )
        note.setWordWrap(True)
        note.setStyleSheet("color:#6c7086; font-size:11px; font-style:italic;")
        root.addWidget(note)

        # Botón
        btn_row = QHBoxLayout()
        self.btn_run = QPushButton("🔓  Aplicar recuperación")
        self.btn_run.setEnabled(False)
        self.btn_run.setStyleSheet("""
            QPushButton { background:#89b4fa; color:#1e1e2e; border:none; border-radius:6px;
                          font-size:13px; font-weight:bold; padding:10px 28px; }
            QPushButton:hover { background:#b4befe; }
            QPushButton:disabled { background:#313244; color:#6c7086; }
        """)
        self.btn_run.clicked.connect(self._run)
        btn_row.addWidget(self.btn_run)
        btn_row.addStretch()
        root.addLayout(btn_row)

        # Log
        log_lbl = QLabel("Log:")
        log_lbl.setStyleSheet("color:#89b4fa; font-size:13px; font-weight:600;")
        root.addWidget(log_lbl)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setStyleSheet("""
            QTextEdit { background:#11111b; border:1px solid #313244; border-radius:6px;
                        color:#a6e3a1; font-family:Consolas,monospace; font-size:11px; padding:8px; }
        """)
        root.addWidget(self.log)

    def set_file(self, path: Path):
        self._path = path
        self.btn_run.setEnabled(True)
        self.log.clear()
        self.log.append(f"<span style='color:#89b4fa'>Archivo listo: {path.name}</span>")

    def _run(self):
        if not self._path:
            return
        self.btn_run.setEnabled(False)
        self.log.clear()

        opts = {
            "backup":  self.chk_backup.isChecked(),
            "sheets":  self.chk_sheets.isChecked(),
            "workbook": self.chk_wb.isChecked(),
            "vba":     self.chk_vba.isChecked(),
        }
        self._worker = _RecoveryWorker(self._path, opts)
        self._worker.log.connect(self.log.append)
        self._worker.finished.connect(self._on_done)
        self._worker.start()

    def _on_done(self, result: RecoveryResult):
        self._result = result
        self.btn_run.setEnabled(True)
        self.recovery_done.emit(result)

    @property
    def result(self) -> RecoveryResult | None:
        return self._result
