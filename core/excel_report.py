from __future__ import annotations

from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import ReportData, fmt_ve, money


HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9E2F3")
HEADER_FONT_COLOR = "1F3864"
ZEBRA_FILL = PatternFill(fill_type="solid", fgColor="F5F8FC")
TOTAL_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="9AA7B5")
MEDIUM = Side(style="medium", color="4A5A6A")
HEADER_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=MEDIUM)


def _natural_local_key(local: str):
    # sort A, B, L-101, 1-A etc. in a friendly way
    import re
    s = (local or "").strip().upper()
    parts = re.split(r"(\d+)", s)
    key = []
    for p in parts:
        if p.isdigit():
            key.append((0, int(p), p))
        elif p:
            key.append((1, 0, p))
    return key


def generate_cartelera_xlsx(data: ReportData, output_path: str | Path, *, sort_by_local: bool = True) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "ListadoCobros"

    # Columns layout to match sample:
    # A empty, B empty, C Código, D Nombre, E Acumulado, F.. months..., then Saldo a favor, Total
    month_keys = data.month_keys
    headers = ["", "", "Código", "Nombre", "Acumulado", *month_keys, "Saldo a favor", "Total"]
    # write title rows (2-4 in sample)
    ws["C2"] = "Cartelera de morosos horizontal en dólares"
    ws["C3"] = data.company_name
    ws["C4"] = data.company_rif
    ws["C2"].font = Font(name="Calibri", size=18, bold=True, color=HEADER_FONT_COLOR)
    ws["C3"].font = Font(name="Calibri", size=13, bold=True, color="334155")
    ws["C4"].font = Font(name="Calibri", size=12, bold=False, color="475569")
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 18

    # header row at 8
    header_row = 8
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(name="Calibri", size=12, bold=True, color=HEADER_FONT_COLOR)
        cell.fill = HEADER_FILL
        cell.border = HEADER_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 28

    rows = list(data.rows)
    if sort_by_local:
        rows.sort(key=lambda r: (_natural_local_key(r.local), r.nombre))

    # data rows
    for i, r in enumerate(rows, start=header_row + 1):
        ws.cell(row=i, column=1, value=None)
        ws.cell(row=i, column=2, value=None)
        ws.cell(row=i, column=3, value=r.local).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=i, column=4, value=r.nombre).alignment = Alignment(horizontal="left", vertical="center")
        col = 5
        ws.cell(row=i, column=col, value=fmt_ve(money(r.acumulado), empty_as_zero=True)).alignment = Alignment(horizontal="right", vertical="center")
        col += 1
        for mk in month_keys:
            ws.cell(row=i, column=col, value=fmt_ve(money(r.months.get(mk)), empty_as_zero=True)).alignment = Alignment(horizontal="right", vertical="center")
            col += 1
        ws.cell(row=i, column=col, value=fmt_ve(money(r.saldo_a_favor), empty_as_zero=True)).alignment = Alignment(horizontal="right", vertical="center")
        col += 1
        ws.cell(row=i, column=col, value=fmt_ve(money(r.total), empty_as_zero=True)).alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[i].height = 22
        # style
        for c in range(1, col + 1):
            cell = ws.cell(row=i, column=c)
            cell.font = Font(name="Calibri", size=12)
            if c >= 3:
                cell.border = Border(left=THIN, right=THIN, top=Side(style="hair", color="C8D3DF"), bottom=Side(style="hair", color="C8D3DF"))
        # zebra subtle
        if (i - header_row) % 2 == 0:
            for c in range(3, col + 1):
                ws.cell(row=i, column=c).fill = ZEBRA_FILL
        # emphasize total column
        ws.cell(row=i, column=col).font = Font(name="Calibri", size=12, bold=True)

    # totals row
    total_row = header_row + len(rows) + 1
    ws.cell(row=total_row, column=4, value="TOTALES").font = Font(name="Calibri", size=12, bold=True, color=HEADER_FONT_COLOR)
    ws.cell(row=total_row, column=4).alignment = Alignment(horizontal="right", vertical="center")
    # month totals
    col = 5
    # acumulado total not shown in sample (sample leaves E empty) but months totals shown
    ws.cell(row=total_row, column=col, value=None)
    col += 1
    month_totals = data.month_totals()
    for mk in month_keys:
        cell = ws.cell(row=total_row, column=col, value=money(month_totals.get(mk, Decimal("0"))))
        cell.number_format = '#,##0.00'
        cell.font = Font(name="Calibri", size=12, bold=True)
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.fill = TOTAL_FILL
        cell.border = Border(top=MEDIUM, bottom=Side(style="double", color="4A5A6A"), left=THIN, right=THIN)
        col += 1
    # saldo label + total
    ws.cell(row=total_row, column=col, value="Total").font = Font(name="Calibri", size=12, bold=True)
    ws.cell(row=total_row, column=col).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=total_row, column=col).fill = TOTAL_FILL
    ws.cell(row=total_row, column=col).border = Border(top=MEDIUM, bottom=Side(style="double", color="4A5A6A"), left=THIN, right=THIN)
    col += 1
    total_cell = ws.cell(row=total_row, column=col, value=fmt_ve(data.grand_total(), empty_as_zero=True))
    total_cell.font = Font(name="Calibri", size=13, bold=True)
    total_cell.alignment = Alignment(horizontal="right", vertical="center")
    total_cell.fill = TOTAL_FILL
    total_cell.border = Border(top=MEDIUM, bottom=Side(style="double", color="4A5A6A"), left=THIN, right=THIN)
    ws.row_dimensions[total_row].height = 24

    # Column widths (tuned for readability/mobile)
    widths = {
        1: 2.0, 2: 2.0, 3: 13, 4: 48, 5: 16,
    }
    # month cols
    mcol = 6
    for _ in month_keys:
        widths[mcol] = 14
        mcol += 1
    widths[mcol] = 16  # saldo
    widths[mcol + 1] = 18  # total
    for idx, w in widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.freeze_panes = ws.cell(row=header_row + 1, column=5)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.sheet_view.showGridLines = False

    wb.save(output_path)
    return output_path
