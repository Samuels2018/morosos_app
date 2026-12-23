from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import openpyxl

from core.models import fmt_ve, money, to_decimal
from core.parser import parse_source
from core.service import generate_reports


ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / "efectos por cobrar al 07072026.xlsx"
CARTELERA_SAMPLE = ROOT / "Cartelera de morosos horizontal en dólares_6766.xlsx"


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


def test_parse_source_reads_rows_and_months():
    data = parse_source(SOURCE)
    assert len(data.rows) == 242
    assert data.month_keys == ["Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    assert data.source_date_label == "AL 07/07/2026"
    # known row
    bingo_a = next(r for r in data.rows if r.local == "A")
    assert bingo_a.razon_social == "BINGO"
    assert money(bingo_a.total) == Decimal("93752.86")
    assert money(bingo_a.acumulado) == Decimal("80629.58")


def test_parse_cartelera_sample():
    data = parse_source(CARTELERA_SAMPLE)
    assert len(data.rows) == 242
    assert data.month_keys[0] == "Julio"
    # totals should be numeric/parsable
    assert data.grand_total() > Decimal("600000")


def test_generate_reports_creates_outputs(tmp_path: Path):
    res = generate_reports(SOURCE, tmp_path)
    assert res.output_dir.exists()
    assert res.cartelera_xlsx.exists()
    assert res.estado_pdf.exists()
    assert res.rows_count == 242

    # validate xlsx structure
    wb = openpyxl.load_workbook(res.cartelera_xlsx)
    ws = wb.active
    assert ws["F2"].value == "Cartelera de morosos horizontal en dólares"
    assert ws["C8"].value == "Código"
    assert ws["D8"].value == "Nombre"
    # header months present
    headers = [ws.cell(row=8, column=c).value for c in range(1, 20)]
    assert "Julio" in headers
    assert "Diciembre" in headers
    assert "Total" in headers

    # data rows + header + total row
    # find last non-empty row in column C/D area
    last = ws.max_row
    assert last >= 250

    # total cell should be formatted VE
    # locate total row by scanning for "Total" label
    total_label_found = False
    for row in ws.iter_rows(min_row=200, max_row=ws.max_row):
        for cell in row:
            if cell.value == "Total":
                total_label_found = True
    assert total_label_found

    # pdf is non-empty
    assert res.estado_pdf.stat().st_size > 1000


def test_generate_reports_unique_folders(tmp_path: Path):
    r1 = generate_reports(SOURCE, tmp_path)
    r2 = generate_reports(SOURCE, tmp_path)
    assert r1.output_dir != r2.output_dir
    assert r1.output_dir.exists()
    assert r2.output_dir.exists()
