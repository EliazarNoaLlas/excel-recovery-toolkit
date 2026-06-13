from __future__ import annotations
import html
import webbrowser
from datetime import datetime
from pathlib import Path

from features.analysis.analyzer import AnalysisReport
from core.entities.recovery_result import RecoveryResult


_CSS = """
body{font-family:Segoe UI,sans-serif;background:#0f0f1a;color:#cdd6f4;margin:0;padding:0}
.wrap{max-width:900px;margin:40px auto;padding:0 24px 60px}
h1{color:#89b4fa;font-size:28px;margin-bottom:4px}
.sub{color:#6c7086;font-size:13px;margin-bottom:32px}
h2{color:#89b4fa;font-size:17px;border-bottom:1px solid #313244;padding-bottom:6px;margin-top:36px}
table{width:100%;border-collapse:collapse;font-size:13px;margin-top:12px}
th{background:#181825;color:#a6adc8;text-align:left;padding:8px 12px;font-weight:600}
td{padding:8px 12px;border-top:1px solid #313244}
tr:hover td{background:#1e1e2e}
.badge{display:inline-block;border-radius:4px;padding:2px 8px;font-size:11px;font-weight:700}
.b-red{background:#f38ba820;color:#f38ba8}
.b-green{background:#a6e3a120;color:#a6e3a1}
.b-yellow{background:#f9e2af20;color:#f9e2af}
.b-blue{background:#89b4fa20;color:#89b4fa}
.b-gray{background:#45475a40;color:#a6adc8}
.summary-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;margin:16px 0}
.card{background:#181825;border:1px solid #313244;border-radius:8px;padding:16px 20px}
.card .num{font-size:30px;font-weight:700;color:#89b4fa}
.card .lbl{font-size:12px;color:#6c7086;margin-top:4px}
.disclaimer{background:#f38ba815;border:1px solid #f38ba840;border-radius:6px;padding:12px 16px;
            font-size:12px;color:#f38ba8;margin-top:12px}
.footer{margin-top:48px;font-size:11px;color:#45475a;text-align:center}
"""


def _badge(text: str, kind: str) -> str:
    return f'<span class="badge b-{kind}">{html.escape(text)}</span>'


def _sheet_rows(report: AnalysisReport) -> str:
    rows = []
    for s in report.workbook.sheets:
        state_b = (
            _badge("oculta", "yellow") if s.state == "hidden"
            else _badge("muy oculta", "red") if s.state == "veryHidden"
            else _badge("visible", "gray")
        )
        prot_b = _badge(f"SHA-512" if "512" in s.algorithm else s.algorithm or "—", "red") if s.is_protected else _badge("libre", "green")
        rows.append(
            f"<tr><td>{html.escape(s.name)}</td><td>{state_b}</td>"
            f"<td>{prot_b}</td><td><code style='font-size:11px'>{html.escape(s.xml_file)}</code></td></tr>"
        )
    return "".join(rows)


def _cred_rows(report: AnalysisReport) -> str:
    rows = []
    for c in report.credentials:
        conf_b = _badge(c.confidence, "green" if c.confidence == "high" else "yellow" if c.confidence == "medium" else "gray")
        rows.append(
            f"<tr><td>{_badge(c.source, 'blue')}</td>"
            f"<td>{html.escape(c.username)}</td>"
            f"<td><code>{html.escape(c.password)}</code></td>"
            f"<td style='font-size:11px;color:#6c7086'>{html.escape(c.context[:120])}</td>"
            f"<td>{conf_b}</td></tr>"
        )
    return "".join(rows) if rows else "<tr><td colspan='5' style='color:#6c7086'>No se encontraron credenciales.</td></tr>"


def _recovery_section(result: RecoveryResult | None) -> str:
    if result is None:
        return ""
    items = []
    if result.sheets_unlocked:
        items.append(f"<li>{_badge('✓', 'green')} {result.sheets_unlocked} hoja(s) desbloqueadas (sheetProtection eliminado)</li>")
    if result.workbook_unlocked:
        items.append(f"<li>{_badge('✓', 'green')} Protección del libro eliminada (workbookProtection)</li>")
    if result.vba_unlocked:
        items.append(f"<li>{_badge('✓', 'green')} Proyecto VBA desbloqueado (CMG/DPB/GC → XMG/XPB/XC)</li>")
    if result.errors:
        for e in result.errors:
            items.append(f"<li>{_badge('✗', 'red')} {html.escape(e)}</li>")
    if result.backup_path:
        items.append(f"<li>{_badge('💾', 'blue')} Respaldo: <code>{html.escape(str(result.backup_path))}</code></li>")
    if result.output_path:
        items.append(f"<li>{_badge('📄', 'blue')} Archivo generado: <code>{html.escape(str(result.output_path))}</code></li>")

    return f"""
<h2>🔓 Acciones de Recuperación Aplicadas</h2>
<ul style="line-height:2">{''.join(items) or '<li>Ninguna.</li>'}</ul>
"""


def generate(
    report: AnalysisReport,
    recovery: RecoveryResult | None = None,
    output_dir: Path | None = None,
) -> Path:
    wb = report.workbook
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    if output_dir is None:
        output_dir = wb.path.parent
    out = output_dir / f"informe_{wb.path.stem}_{ts}.html"

    # Stats para tarjetas
    prot_sheets = len(wb.protected_sheets)
    hidden_count = len(wb.hidden_sheets)
    cred_count = len(report.credentials)
    high_count = len(report.high_confidence_creds)

    vba_b = _badge("Protegido", "red") if wb.vba_protected else (_badge("Sin contraseña", "green") if wb.has_vba else _badge("Sin VBA", "gray"))
    wb_b = _badge("Protegido", "red") if wb.workbook_protected else _badge("Libre", "green")

    html_content = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Informe Excel Recovery — {html.escape(wb.path.name)}</title>
<style>{_CSS}</style>
</head>
<body>
<div class="wrap">
  <h1>📊 Informe de Análisis Excel</h1>
  <p class="sub">
    Archivo: <strong>{html.escape(wb.path.name)}</strong> &nbsp;·&nbsp;
    Tamaño: {wb.file_size_kb} KB &nbsp;·&nbsp;
    Generado: {datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
  </p>

  <div class="summary-grid">
    <div class="card"><div class="num">{len(wb.sheets)}</div><div class="lbl">Hojas totales</div></div>
    <div class="card"><div class="num" style="color:#f38ba8">{prot_sheets}</div><div class="lbl">Hojas protegidas</div></div>
    <div class="card"><div class="num" style="color:#f9e2af">{hidden_count}</div><div class="lbl">Hojas ocultas</div></div>
    <div class="card"><div class="num" style="color:#a6e3a1">{cred_count}</div><div class="lbl">Credenciales halladas</div></div>
  </div>

  <h2>🛡️ Estado de Protecciones</h2>
  <table>
    <tr><th>Componente</th><th>Estado</th><th>Detalle</th></tr>
    <tr><td>Libro (workbook.xml)</td><td>{wb_b}</td><td>workbookProtection</td></tr>
    <tr><td>Proyecto VBA</td><td>{vba_b}</td><td>CMG / DPB / GC en vbaProject.bin</td></tr>
  </table>

  <h2>📋 Hojas de Cálculo</h2>
  <table>
    <tr><th>Nombre</th><th>Visibilidad</th><th>Protección</th><th>Archivo XML</th></tr>
    {_sheet_rows(report)}
  </table>

  <h2>🔑 Credenciales Extraídas</h2>
  <div class="disclaimer">
    ⚠️ Esta información se muestra únicamente para fines de recuperación de tu propio archivo.
    No compartas ni uses estas credenciales sin autorización.
  </div>
  <table>
    <tr><th>Fuente</th><th>Usuario</th><th>Contraseña</th><th>Contexto</th><th>Confianza</th></tr>
    {_cred_rows(report)}
  </table>

  {_recovery_section(recovery)}

  <div class="footer">Generado por Excel Recovery Toolkit · {datetime.now().year}</div>
</div>
</body>
</html>"""

    out.write_text(html_content, encoding="utf-8")
    return out


def open_in_browser(report_path: Path) -> None:
    webbrowser.open(report_path.as_uri())
