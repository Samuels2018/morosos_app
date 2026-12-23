from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl
from openpyxl import Workbook

from core.models import fmt_ve, money, to_decimal
from core.parser import parse_source
from core.service import generate_reports


def _make_source_xlsx(path: Path) -> Path:
    """Create a minimal source workbook that matches the expected structure."""
    wb = Workbook()
    ws = wb.active
    ws.title = "ListadoCobros"
    # Header row at 8 (like real files)
    headers = [None, None, "# Local", "Nombre", "Acumulado", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre", "Saldo a favor", "Total"]
    for col, val in enumerate(headers, start=1):
        ws.cell(row=8, column=col, value=val)

    rows = [
        # razon_social, local, nombre, acumulado, jul, ago, sep, oct, nov, dic, saldo, total
        ("BINGO", "A", "THORIN SOL DORADO INMUEBLES, C.A. (B)", 80629.58, 1786.10, 1873.89, 2417.46, 2291.54, 2445.79, 2308.50, None, 93752.86),
        ("BINGO", "B", "INMUEBLES CASTALEJO RESORT, C.A.", 81729.80, 1809.98, 1899.00, 2450.25, 2322.62, 2478.97, 2339.82, None, 95030.44),
        ("BOTANA´S", "L-107", "INVERSIONES ROBERT 91,  C. A", None, None, None, None, None, None, 151.76, None, 151.76),
        ("PARKING CONTROL SHOPPING", "L-103", "PARKING CONTROL SHOPPING, C.A.", None, None, None, None, None, None, None, 0.02, -0.02),
        ("LOCAL VACIO", "L-102", "INVERSIONES TAMBO, C.A.", 265.18, 141.18, 144.40, 158.19, 149.95, 160.04, 151.06, None, 1170.00),
    ]
    for i, r in enumerate(rows, start=9):
        ws.cell(row=i, column=2, value=r[0])  # razon social / category
        ws.cell(row=i, column=3, value=r[1])
        ws.cell(row=i, column=4, value=r[2])
        ws.cell(row=i, column=5, value=r[3])
        ws.cell(row=i, column=6, value=r[4])
        ws.cell(row=i, column=7, value=r[5])
        ws.cell(row=i, column=8, value=r[6])
        ws.cell(row=i, column=9, value=r[7])
        ws.cell(row=i, column=10, value=r[8])
        ws.cell(row=i, column=11, value=r[9])
        ws.cell(row=i, column=12, value=r[10])
        ws.cell(row=i, column=13, value=r[11])

    # total row (should be ignored by parser)
    ws.cell(row=14, column=6, value=3737.26)
    ws.cell(row=14, column=13, value=190105.04)

    wb.save(path)
    return path


def _make_grouped_xlsx(path: Path) -> Path:
    """Create a grouped-format workbook (like 'jpta enviar')."""
    wb = Workbook()
    ws = wb.active
    ws.title = "jpta enviar"
    ws["E2"] = "ESTADO DE EFECTOS POR COBRAR"
    ws["J6"] = "expresado en usd"
    headers = ["GRUPO", "RAZON SOCIAL O COMERCIAL", "# Local", "Nombre", "Acumulado", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre", "Saldo a favor", "Total", "Total por grupo"]
    for col, val in enumerate(headers, start=1):
        ws.cell(row=8, column=col, value=val)
    data = [
        [1, "BINGO", "A", "THORIN SOL DORADO INMUEBLES, C.A. (B)", 80629.58, 1786.10, 1873.89, 2417.46, 2291.54, 2445.79, 2308.50, None, 93752.86, 188783.30],
        [None, "BINGO", "B", "INMUEBLES CASTALEJO RESORT, C.A.", 81729.80, 1809.98, 1899.00, 2450.25, 2322.62, 2478.97, 2339.82, None, 95030.44, None],
        [2, "BOTANA´S", "L-107", "INVERSIONES ROBERT 91,  C. A", None, None, None, None, None, None, 151.76, None, 151.76, 151.76],
    ]
    for i, row in enumerate(data, start=10):
        for col, val in enumerate(row, start=1):
            ws.cell(row=i, column=col, value=val)
    wb.save(path)
    return path


def test_to_decimal_formats():
    assert to_decimal("1.234,56") == Decimal("1234.56")
    assert to_decimal("0,00") == Decimal("0.00")
    assert to_decimal(123.4) == Decimal("123.4")
    assert to_decimal(None) is None
    assert to_decimal("") is None


def test_fmt_ve():
    assert fmt_ve(Decimal("1234.56")) == "1.234,56"
    assert fmt_ve(Decimal("-0.02")) == "-0,02"
    assert fmt_ve(None) == "0,00"


def test_parse_source_reads_rows_and_months(tmp_path: Path):
    source = _make_source_xlsx(tmp_path / "efectos por cobrar al 07072026.xlsx")
    data = parse_source(source)
    assert len(data.rows) == 5
    assert data.month_keys == ["Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    assert data.source_date_label == "AL 07/07/2026"
    bingo_a = next(r for r in data.rows if r.local == "A")
    assert bingo_a.razon_social == "BINGO"
    assert money(bingo_a.total) == Decimal("93752.86")
    assert money(bingo_a.acumulado) == Decimal("80629.58")


def test_parse_grouped_sheet(tmp_path: Path):
    source = _make_grouped_xlsx(tmp_path / "efectos agrupado.xlsx")
    data = parse_source(source)
    assert len(data.rows) == 3
    # group continuation should inherit razon_social
    assert data.rows[1].razon_social == "BINGO"
    assert data.rows[1].grupo == 1
    assert data.grand_total() == Decimal("188935.06")


def test_generate_reports_creates_outputs(tmp_path: Path):
    source = _make_source_xlsx(tmp_path / "efectos por cobrar al 07072026.xlsx")
    out = tmp_path / "salidas"
    res = generate_reports(source, out)
    assert res.output_dir.exists()
    assert res.cartelera_xlsx.exists()
    assert res.estado_pdf.exists()
    assert res.rows_count == 5

    wb = openpyxl.load_workbook(res.cartelera_xlsx)
    ws = wb.active
    # Title moved to C2 for better readability in the redesigned layout
    assert ws["C2"].value == "Cartelera de morosos horizontal en dólares"
    assert ws["C8"].value == "Código"
    assert ws["D8"].value == "Nombre"
    headers = [ws.cell(row=8, column=c).value for c in range(1, 20)]
    assert "Julio" in headers
    assert "Diciembre" in headers
    assert "Total" in headers
    # Readability checks
    assert ws["C2"].font.size >= 16
    assert ws.row_dimensions[8].height >= 24

    total_label_found = False
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.value == "Total":
                total_label_found = True
    assert total_label_found
    assert res.estado_pdf.stat().st_size > 1000


def test_generate_reports_unique_folders(tmp_path: Path):
    source = _make_source_xlsx(tmp_path / "efectos por cobrar al 07072026.xlsx")
    out = tmp_path / "salidas"
    r1 = generate_reports(source, out)
    r2 = generate_reports(source, out)
    assert r1.output_dir != r2.output_dir
    assert r1.output_dir.exists()
    assert r2.output_dir.exists()
