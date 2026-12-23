from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from typing import Optional


def to_decimal(value: object) -> Optional[Decimal]:
    """Parse a numeric value that may come as float, int, str (VE format) or None."""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (value != value):  # NaN
            return None
        return Decimal(str(value))
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        # Venezuelan format: 1.234,56 or plain 1234.56
        # Heuristic: if it contains both '.' and ',' -> '.' thousands, ',' decimal
        if "." in s and "," in s:
            s = s.replace(".", "").replace(",", ".")
        elif "," in s and "." not in s:
            # could be decimal comma
            s = s.replace(",", ".")
        # else plain dot decimal or integer
        s = s.replace(" ", "")
        try:
            return Decimal(s)
        except Exception:
            return None
    return None


def money(value: Optional[Decimal]) -> Decimal:
    if value is None:
        return Decimal("0")
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_ve(value: Optional[Decimal], *, empty_as_zero: bool = True) -> str:
    """Format as Venezuelan-style number: 1.234,56."""
    if value is None:
        return "0,00" if empty_as_zero else ""
    v = money(value)
    sign = "-" if v < 0 else ""
    v = abs(v)
    whole = int(v)
    frac = int((v - whole) * 100)
    # thousands separator
    whole_str = f"{whole:,}".replace(",", ".")
    return f"{sign}{whole_str},{frac:02d}"


@dataclass
class DebtRow:
    grupo: Optional[int]
    razon_social: str
    local: str
    nombre: str
    acumulado: Optional[Decimal]
    months: dict[str, Optional[Decimal]] = field(default_factory=dict)
    saldo_a_favor: Optional[Decimal] = None
    total: Optional[Decimal] = None
    total_por_grupo: Optional[Decimal] = None

    def compute_total(self, month_keys: list[str]) -> Decimal:
        total = Decimal("0")
        total += money(self.acumulado)
        for k in month_keys:
            total += money(self.months.get(k))
        # saldo a favor is subtracted? In data: saldo_a_favor is positive number but total is reduced.
        # Example: L-103 saldo_a_favor=0.02 total = -0.02. L-106 saldo 2.62 total -2.62.
        # So total = acumulado + sum(months) - saldo_a_favor
        total -= money(self.saldo_a_favor)
        return money(total)


@dataclass
class ReportData:
    rows: list[DebtRow]
    month_keys: list[str]  # ordered month column names as in source
    source_title: str = "ESTADO DE EFECTOS POR COBRAR"
    company_name: str = "Shopping Center"
    company_rif: str = "RIF: J075761065"
    currency_label: str = "expresado en usd"
    source_date_label: str = ""  # e.g. "AL 07/07/2026"

    def grand_total(self) -> Decimal:
        return money(sum((money(r.total) for r in self.rows), Decimal("0")))

    def month_totals(self) -> dict[str, Decimal]:
        out: dict[str, Decimal] = {}
        for k in self.month_keys:
            out[k] = money(sum((money(r.months.get(k)) for r in self.rows), Decimal("0")))
        return out

    def acumulado_total(self) -> Decimal:
        return money(sum((money(r.acumulado) for r in self.rows), Decimal("0")))

    def saldo_total(self) -> Decimal:
        return money(sum((money(r.saldo_a_favor) for r in self.rows), Decimal("0")))
