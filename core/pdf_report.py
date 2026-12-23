from __future__ import annotations

from pathlib import Path

from fpdf import FPDF

from .grouper import compute_group_totals
from .models import ReportData, fmt_ve, money


class MorososPDF(FPDF):
    def __init__(self, title: str, date_label: str, currency_label: str):
        super().__init__(orientation="L", unit="mm", format="Legal")
        self.title_text = title
        self.date_label = date_label
        self.currency_label = currency_label
        self.set_auto_page_break(auto=True, margin=12)
        self.set_margins(left=8, top=10, right=8)

    def header(self):
        self.set_font("Helvetica", "B", 11)
        title = self.title_text
        if self.date_label:
            # keep title clean; date is in filename/context but sample shows just title
            pass
        self.cell(0, 7, title, align="C", new_x="LMARGIN", new_y="NEXT")
        self.set_font("Helvetica", "", 8)
        self.cell(0, 5, self.currency_label, align="R", new_x="LMARGIN", new_y="NEXT")
        self.ln(1)
        self._table_header()

    def _table_header(self):
        headers = self._columns()
        self.set_font("Helvetica", "B", 6.5)
        self.set_fill_color(230, 230, 230)
        self.set_draw_color(120, 120, 120)
        for label, w, align in headers:
            self.cell(w, 6, label, border=1, align=align, fill=True)
        self.ln()

    def _columns(self):
        # Total width available ~ Legal landscape (355.6mm) - margins 16 = 339.6
        # We'll compute dynamically based on month count
        # Fixed: GRUPO(10) RAZON(38) LOCAL(12) NOMBRE(55) ACUM(18) ... SALDO(14) TOTAL(18) TOTAL_GRUPO(20)
        return []  # placeholder, built per report

    def footer(self):
        self.set_y(-10)
        self.set_font("Helvetica", "", 7)
        self.cell(0, 8, f"Página {self.page_no()}/{{nb}}", align="C")


def _build_columns(month_keys: list[str]) -> list[tuple[str, float, str]]:
    # Available width: 355.6 - 16 = 339.6mm
    fixed = {
        "GRUPO": 10,
        "RAZON SOCIAL": 42,
        "# Local": 12,
        "Nombre": 56,
        "Acumulado": 18,
        "Saldo a favor": 16,
        "Total": 18,
        "Total por grupo": 20,
    }
    fixed_total = sum(fixed.values())
    remaining = 339.6 - fixed_total
    month_w = max(12.0, remaining / max(1, len(month_keys)))
    # if months overflow, shrink name/razon
    if month_w < 12:
        month_w = 12
    cols = [
        ("GRUPO", fixed["GRUPO"], "C"),
        ("RAZON SOCIAL O COMERCIAL", fixed["RAZON SOCIAL"], "L"),
        ("# Local", fixed["# Local"], "C"),
        ("Nombre", fixed["Nombre"], "L"),
        ("Acumulado", fixed["Acumulado"], "R"),
    ]
    for mk in month_keys:
        cols.append((mk, month_w, "R"))
    cols.append(("Saldo a favor", fixed["Saldo a favor"], "R"))
    cols.append(("Total", fixed["Total"], "R"))
    cols.append(("Total por grupo", fixed["Total por grupo"], "R"))
    # scale to fit page width
    total_w = sum(w for _, w, _ in cols)
    max_w = 339.6
    if total_w > max_w:
        scale = max_w / total_w
        cols = [(l, w * scale, a) for l, w, a in cols]
    return cols


def _safe(text: object) -> str:
    if text is None:
        return ""
    s = str(text)
    # fpdf latin-1 core fonts; replace unsupported chars
    replacements = {
        "\u2019": "'", "\u2018": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\xa0": " ",
    }
    for k, v in replacements.items():
        s = s.replace(k, v)
    try:
        s.encode("latin-1")
    except UnicodeEncodeError:
        s = s.encode("latin-1", errors="replace").decode("latin-1")
    return s


def generate_estado_pdf(data: ReportData, output_path: str | Path) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    groups = compute_group_totals(data)
    month_keys = data.month_keys
    cols = _build_columns(month_keys)

    pdf = MorososPDF(
        title=data.source_title,
        date_label=data.source_date_label,
        currency_label=data.currency_label,
    )
    # monkey-patch columns for header
    pdf._columns = lambda: cols  # type: ignore[method-assign]
    pdf.alias_nb_pages()
    pdf.add_page()

    row_h = 4.2
    for g in groups:
        group_total = g.total()
        for idx, r in enumerate(g.rows):
            # page break safety
            if pdf.get_y() > pdf.h - 20:
                pdf.add_page()
            pdf.set_font("Helvetica", "", 6)
            pdf.set_draw_color(180, 180, 180)

            values = []
            values.append(str(g.grupo_num) if idx == 0 else "")
            values.append(_safe(r.razon_social))
            values.append(_safe(r.local))
            values.append(_safe(r.nombre))
            values.append(fmt_ve(money(r.acumulado)))
            for mk in month_keys:
                values.append(fmt_ve(money(r.months.get(mk))))
            values.append(fmt_ve(money(r.saldo_a_favor)))
            values.append(fmt_ve(money(r.total)))
            values.append(fmt_ve(group_total) if idx == 0 else "")

            # compute max height needed for this row (name/razon may wrap)
            # Use simple approach: single line, truncate long names
            x_start = pdf.get_x()
            y_start = pdf.get_y()
            for (label, w, align), val in zip(cols, values):
                # highlight total por grupo on first row
                if label == "Total por grupo" and idx == 0:
                    pdf.set_font("Helvetica", "B", 6)
                elif label == "Total":
                    pdf.set_font("Helvetica", "B", 6)
                else:
                    pdf.set_font("Helvetica", "", 6)
                # truncate to fit
                text = val
                max_chars = max(3, int(w / 1.8))
                if len(text) > max_chars:
                    text = text[: max_chars - 1] + "~"
                pdf.cell(w, row_h, text, border="LR", align=align)
            pdf.ln(row_h)
            # draw a light bottom line after last row of group
            if idx == len(g.rows) - 1:
                pdf.set_draw_color(100, 100, 100)
                y = pdf.get_y()
                pdf.line(pdf.l_margin, y, pdf.w - pdf.r_margin, y)
                pdf.set_draw_color(180, 180, 180)

    # Grand total row
    if pdf.get_y() > pdf.h - 20:
        pdf.add_page()
    pdf.set_font("Helvetica", "B", 7)
    pdf.set_fill_color(255, 242, 204)
    # empty cells until total
    for label, w, align in cols:
        if label == "Total":
            pdf.cell(w, 6, fmt_ve(data.grand_total()), border=1, align="R", fill=True)
        elif label == "Saldo a favor":
            pdf.cell(w, 6, "TOTAL", border=1, align="R", fill=True)
        else:
            pdf.cell(w, 6, "", border=1, align=align, fill=True)
    pdf.ln()

    pdf.output(str(output_path))
    return output_path
