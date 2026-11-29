"""
Excel Databook Export — companion to the PPTX deck.

Exports all extracted data into a multi-sheet Excel workbook
with page references, so the analyst can audit every figure.
"""

from __future__ import annotations
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from app.extract.schemas import DRHPExtraction


HEADER_FILL = PatternFill(start_color="13233F", end_color="13233F", fill_type="solid")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
DATA_FONT = Font(name="Calibri", size=10)
FLAG_FILL = PatternFill(start_color="FFEAEA", end_color="FFEAEA", fill_type="solid")
THIN_BORDER = Border(
    bottom=Side(style="thin", color="DCE2E6"),
)


def _add_header(ws, row: int, headers: list[str]):
    """Write a styled header row."""
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)


def _auto_width(ws):
    """Auto-size column widths."""
    for col_cells in ws.columns:
        max_len = 0
        col_letter = col_cells[0].column_letter
        for cell in col_cells:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)


def export_databook(extraction: DRHPExtraction, output_path: Path) -> Path:
    """Export a DRHPExtraction to an Excel databook."""
    wb = Workbook()

    # --- Sheet 1: Financials ---
    ws = wb.active
    ws.title = "Financials"
    sorted_years = sorted(extraction.financials.years, key=lambda y: str(y.period or ""))
    headers = ["Metric", "Unit"] + [fy.period for fy in sorted_years] + ["Source Page"]
    _add_header(ws, 1, headers)

    metrics_map = [
        ("Revenue", "revenue", "₹ Cr"),
        ("EBITDA", "ebitda", "₹ Cr"),
        ("EBITDA Margin", "ebitda_margin_pct", "%"),
        ("PAT", "pat", "₹ Cr"),
        ("PAT Margin", "pat_margin_pct", "%"),
        ("Total Assets", "total_assets", "₹ Cr"),
        ("Net Worth", "net_worth", "₹ Cr"),
        ("RoE", "roe_pct", "%"),
        ("EPS", "eps", "₹"),
    ]

    for row_idx, (label, attr, unit) in enumerate(metrics_map, 2):
        ws.cell(row=row_idx, column=1, value=label).font = DATA_FONT
        ws.cell(row=row_idx, column=2, value=unit).font = DATA_FONT
        for col_idx, fy in enumerate(sorted_years, 3):
            cited = getattr(fy, attr, None)
            if cited and cited.value is not None:
                cell = ws.cell(row=row_idx, column=col_idx, value=cited.value)
                cell.font = DATA_FONT
                cell.number_format = '#,##0.00' if unit == "₹ Cr" else '0.00'
                if cited.flag:
                    cell.fill = FLAG_FILL
                    cell.comment = None  # could add openpyxl Comment
                # Source page in last column
                ws.cell(row=row_idx, column=len(headers), value=cited.source_page).font = DATA_FONT

    _auto_width(ws)

    # --- Sheet 2: Industry ---
    ws2 = wb.create_sheet("Industry")
    _add_header(ws2, 1, ["Segment", "Size (₹ Cr)", "Share (%)", "Source Page"])
    for i, seg in enumerate(extraction.industry.segments, 2):
        ws2.cell(row=i, column=1, value=seg.name).font = DATA_FONT
        if seg.size:
            ws2.cell(row=i, column=2, value=seg.size.value).font = DATA_FONT
        if seg.share_pct:
            ws2.cell(row=i, column=3, value=seg.share_pct.value).font = DATA_FONT
        if seg.size:
            ws2.cell(row=i, column=4, value=seg.size.source_page).font = DATA_FONT
    _auto_width(ws2)

    # --- Sheet 3: Plants ---
    ws3 = wb.create_sheet("Manufacturing")
    _add_header(ws3, 1, ["Location", "State", "Capacity (MT/yr)", "Utilisation (%)", "Source Page"])
    row_cursor = 2
    for plant in extraction.business.plants:
        ws3.cell(row=row_cursor, column=1, value=plant.location).font = DATA_FONT
        ws3.cell(row=row_cursor, column=2, value=plant.state).font = DATA_FONT
        if plant.capacity:
            ws3.cell(row=row_cursor, column=3, value=plant.capacity.value).font = DATA_FONT
        if plant.utilisation_pct:
            ws3.cell(row=row_cursor, column=4, value=plant.utilisation_pct.value).font = DATA_FONT
        if plant.capacity:
            ws3.cell(row=row_cursor, column=5, value=plant.capacity.source_page).font = DATA_FONT
        row_cursor += 1
    if extraction.business.capacity_by_category:
        row_cursor += 1
        _add_header(ws3, row_cursor, ["Product Category", "Installed Capacity (MT/yr)", "Utilisation (%)", "Source Page"])
        row_cursor += 1
        for cc in extraction.business.capacity_by_category:
            ws3.cell(row=row_cursor, column=1, value=cc.category).font = DATA_FONT
            if cc.capacity:
                ws3.cell(row=row_cursor, column=2, value=cc.capacity.value).font = DATA_FONT
            if cc.utilisation_pct:
                ws3.cell(row=row_cursor, column=3, value=cc.utilisation_pct.value).font = DATA_FONT
            sp = (cc.capacity.source_page if cc.capacity else 0) or (cc.utilisation_pct.source_page if cc.utilisation_pct else 0)
            ws3.cell(row=row_cursor, column=4, value=sp).font = DATA_FONT
            row_cursor += 1
    _auto_width(ws3)

    # --- Sheet 4: Peers ---
    ws4 = wb.create_sheet("Peers")
    _add_header(ws4, 1, ["Company", "Revenue (₹ Cr)", "PAT (₹ Cr)", "RoE (%)", "P/E (x)", "Source Page"])
    for i, peer in enumerate(extraction.peers.peers, 2):
        ws4.cell(row=i, column=1, value=peer.name).font = DATA_FONT
        if peer.revenue:
            ws4.cell(row=i, column=2, value=peer.revenue.value).font = DATA_FONT
        if peer.pat:
            ws4.cell(row=i, column=3, value=peer.pat.value).font = DATA_FONT
        if peer.roe_pct:
            ws4.cell(row=i, column=4, value=peer.roe_pct.value).font = DATA_FONT
        if peer.pe_ratio:
            ws4.cell(row=i, column=5, value=peer.pe_ratio.value).font = DATA_FONT
        ws4.cell(row=i, column=6, value=extraction.peers.source_page).font = DATA_FONT
    _auto_width(ws4)

    # --- Sheet 5: Risk Flags ---
    ws5 = wb.create_sheet("Risk Flags")
    _add_header(ws5, 1, ["Category", "Description", "Severity", "Source Page"])
    for i, risk in enumerate(extraction.risks.items, 2):
        ws5.cell(row=i, column=1, value=risk.category).font = DATA_FONT
        ws5.cell(row=i, column=2, value=risk.description).font = DATA_FONT
        ws5.cell(row=i, column=3, value=risk.severity).font = DATA_FONT
        ws5.cell(row=i, column=4, value=risk.source_page).font = DATA_FONT
        if risk.severity == "high":
            for col in range(1, 5):
                ws5.cell(row=i, column=col).fill = FLAG_FILL
    _auto_width(ws5)

    # Save
    wb.save(str(output_path))
    return output_path
