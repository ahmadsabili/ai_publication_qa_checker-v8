from __future__ import annotations

from pathlib import Path
from typing import Dict, List
import html

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

from .models import Finding, TextBlock
from .checkers import summarize_findings

SEVERITY_FILL = {
    "HIGH": "FFC7CE",
    "MEDIUM": "FFEB9C",
    "LOW": "D9EAD3",
    "PASS": "D9EAD3",
}


def publication_status(score: int, high: int) -> str:
    if high > 0 or score < 75:
        return "Belum layak publikasi - perlu revisi mayor"
    if score < 90:
        return "Perlu revisi terbatas sebelum publikasi"
    return "Layak publikasi dengan minor edit"


def export_xlsx(findings: List[Finding], blocks: Dict[str, List[TextBlock]], out_path: str | Path) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    summary = summarize_findings(findings)
    status = publication_status(summary["score"], summary["HIGH"])

    ws["A1"] = "AI-Assisted Publication QA Report"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A3"] = "Publication Readiness Score"
    ws["B3"] = summary["score"]
    ws["A4"] = "Status"
    ws["B4"] = status
    ws["A5"] = "High Findings"
    ws["B5"] = summary["HIGH"]
    ws["A6"] = "Medium Findings"
    ws["B6"] = summary["MEDIUM"]
    ws["A7"] = "Low Findings"
    ws["B7"] = summary["LOW"]
    ws["A9"] = "Catatan"
    ws["B9"] = "Output ini adalah alat bantu QA. Keputusan final kelayakan publikasi tetap perlu reviewer manusia."
    ws["B9"].alignment = Alignment(wrap_text=True)

    for cell in ["A3", "A4", "A5", "A6", "A7", "A9"]:
        ws[cell].font = Font(bold=True)
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 70

    # Findings sheet.
    wf = wb.create_sheet("Findings")
    headers = ["No", "Severity", "Status", "Category", "File", "Location", "Text Excerpt", "Issue", "Suggestion", "Evidence"]
    wf.append(headers)
    for i, f in enumerate(findings, start=1):
        wf.append([i, f.severity, f.status, f.category, f.file_name, f.location, f.text_excerpt, f.issue, f.suggestion, f.evidence])
    _style_table(wf, headers)
    wf.freeze_panes = "A2"
    wf.auto_filter.ref = wf.dimensions
    for row in range(2, wf.max_row + 1):
        sev = wf.cell(row=row, column=2).value
        fill = PatternFill("solid", fgColor=SEVERITY_FILL.get(str(sev), "FFFFFF"))
        for col in range(1, wf.max_column + 1):
            wf.cell(row=row, column=col).fill = fill

    # Extracted text sheet for audit trail.
    wt = wb.create_sheet("Extracted_Text")
    text_headers = ["Source", "File", "Type", "Language", "Location", "Text"]
    wt.append(text_headers)
    for source_name, source_blocks in blocks.items():
        for b in source_blocks:
            wt.append([source_name, b.file_name, b.file_type, b.language, b.location, b.text])
    _style_table(wt, text_headers)
    wt.freeze_panes = "A2"
    wt.auto_filter.ref = wt.dimensions

    wb.save(out_path)
    return out_path


def _style_table(ws, headers):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    widths = {
        1: 8,
        2: 13,
        3: 12,
        4: 28,
        5: 32,
        6: 28,
        7: 55,
        8: 55,
        9: 55,
        10: 35,
    }
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = widths.get(col, 25)
    for row in range(1, ws.max_row + 1):
        ws.row_dimensions[row].height = 24 if row == 1 else 55


def export_html(findings: List[Finding], out_path: str | Path) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    summary = summarize_findings(findings)
    status = publication_status(summary["score"], summary["HIGH"])
    rows = []
    for i, f in enumerate(findings, start=1):
        rows.append(
            f"<tr class='{html.escape(f.severity.lower())}'><td>{i}</td><td>{html.escape(f.severity)}</td><td>{html.escape(f.category)}</td>"
            f"<td>{html.escape(f.file_name)}</td><td>{html.escape(f.location)}</td><td>{html.escape(f.text_excerpt)}</td>"
            f"<td>{html.escape(f.issue)}</td><td>{html.escape(f.suggestion)}</td></tr>"
        )
    doc = f"""
<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8" />
<title>AI Publication QA Report</title>
<style>
body {{ font-family: Arial, sans-serif; margin: 32px; color: #222; }}
h1 {{ color: #1F4E78; }}
.card {{ border: 1px solid #ddd; border-radius: 10px; padding: 16px; margin-bottom: 20px; }}
.score {{ font-size: 42px; font-weight: bold; color: #1F4E78; }}
table {{ border-collapse: collapse; width: 100%; font-size: 13px; }}
th {{ background: #1F4E78; color: white; padding: 8px; position: sticky; top: 0; }}
td {{ border: 1px solid #ddd; padding: 8px; vertical-align: top; }}
tr.high {{ background: #ffe6e6; }}
tr.medium {{ background: #fff3cd; }}
tr.low {{ background: #edf7ed; }}
</style>
</head>
<body>
<h1>AI-Assisted Publication QA Report</h1>
<div class="card">
<div>Publication Readiness Score</div>
<div class="score">{summary['score']}/100</div>
<p><b>Status:</b> {html.escape(status)}</p>
<p>High: {summary['HIGH']} | Medium: {summary['MEDIUM']} | Low: {summary['LOW']}</p>
</div>
<table>
<thead><tr><th>No</th><th>Severity</th><th>Category</th><th>File</th><th>Location</th><th>Text</th><th>Issue</th><th>Suggestion</th></tr></thead>
<tbody>{''.join(rows) if rows else '<tr><td colspan="8">Tidak ada temuan.</td></tr>'}</tbody>
</table>
</body>
</html>
"""
    out_path.write_text(doc, encoding="utf-8")
    return out_path
