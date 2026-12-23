from __future__ import annotations

from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import ReportData, fmt_ve, money


HEADER_FILL = PatternFill(fill_type="solid", fgColor="D9D9D9")
THIN = Side(style="thin", color="999999")
HEADER_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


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
    ws["F2"] = "Cartelera de morosos horizontal en dólares"
    ws["G2"] = ": "
    ws["F3"] = data.company_name
    ws["F4"] = data.company_rif
    for cell_ref in ["F2", "F3", "F4"]:
        ws[cell_ref].font = Font(name="Calibri", size=12, bold=True)

    # header row at 8
    header_row = 8
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(name="Calibri", size=10, bold=True)
        cell.fill = HEADER_FILL
        cell.border = HEADER_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    rows = list(data.rows)
    if sort_by_local:
        rows.sort(key=lambda r: (_natural_local_key(r.local), r.nombre))

    # data rows
    for i, r in enumerate(rows, start=header_row + 1):
        ws.cell(row=i, column=1, value=None)
        ws.cell(row=i, column=2, value=None)
        ws.cell(row=i, column=3, value=r.local).alignment = Alignment(horizontal="left")
        ws.cell(row=i, column=4, value=r.nombre).alignment = Alignment(horizontal="left")
        col = 5
        ws.cell(row=i, column=col, value=fmt_ve(money(r.acumulado), empty_as_zero=True)).alignment = Alignment(horizontal="right")
        col += 1
        for mk in month_keys:
            ws.cell(row=i, column=col, value=fmt_ve(money(r.months.get(mk)), empty_as_zero=True)).alignment = Alignment(horizontal="right")
            col += 1
        ws.cell(row=i, column=col, value=fmt_ve(money(r.saldo_a_favor), empty_as_zero=True)).alignment = Alignment(horizontal="right")
        col += 1
        ws.cell(row=i, column=col, value=fmt_ve(money(r.total), empty_as_zero=True)).alignment = Alignment(horizontal="right")
        # style
        for c in range(1, col + 1):
            cell = ws.cell(row=i, column=c)
            cell.font = Font(name="Calibri", size=10)
            if c >= 3:
                cell.fill = PatternFill(fill_type="solid", fgColor="FFFFFF")
        # zebra subtle
        if (i - header_row) % 2 == 0:
            fill = PatternFill(fill_type="solid", fgColor="F7F7F7")
            for c in range(3, col + 1):
                ws.cell(row=i, column=c).fill = fill

    # totals row
    total_row = header_row + len(rows) + 1
    ws.cell(row=total_row, column=4, value=None)
    # month totals
    col = 5
    # acumulado total not shown in sample (sample leaves E empty) but months totals shown
    ws.cell(row=total_row, column=col, value=None)
    col += 1
    month_totals = data.month_totals()
    for mk in month_keys:
        cell = ws.cell(row=total_row, column=col, value=money(month_totals.get(mk, Decimal("0"))))
        cell.number_format = '#,##0.00'
        cell.font = Font(name="Calibri", size=10, bold=True)
        cell.alignment = Alignment(horizontal="right")
        col += 1
    # saldo label + total
    ws.cell(row=total_row, column=col, value="Total").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(row=total_row, column=col).alignment = Alignment(horizontal="right")
    col += 1
    total_cell = ws.cell(row=total_row, column=col, value=fmt_ve(data.grand_total(), empty_as_zero=True))
    total_cell.font = Font(name="Calibri", size=11, bold=True)
    total_cell.alignment = Alignment(horizontal="right")
    total_cell.fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    total_cell.border = Border(top=Side(style="medium", color="000000"), bottom=Side(style="double", color="000000"))

    # Column widths (tuned for readability/mobile)
    widths = {
        1: 2.5, 2: 3, 3: 11, 4: 42, 5: 14,
    }
    # month cols
    mcol = 6
    for _ in month_keys:
        widths[mcol] = 12
        mcol += 1
    widths[mcol] = 14  # saldo
    widths[mcol + 1] = 16  # total
    for idx, w in widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.freeze_panes = ws.cell(row=header_row + 1, column=5)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LEGAL
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    ws.print_title_rows = f"{header_row}:{header_row}"

    wb.save(output_path)
    return output_path
