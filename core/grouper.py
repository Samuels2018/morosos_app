from __future__ import annotations

from collections import OrderedDict
from dataclasses import dataclass, field
from decimal import Decimal

from .models import DebtRow, ReportData, money


@dataclass
class Group:
    key: str
    razon_social: str
    grupo_num: int
    rows: list[DebtRow] = field(default_factory=list)

    def total(self) -> Decimal:
        return money(sum((money(r.total) for r in self.rows), Decimal("0")))


def build_groups(data: ReportData) -> list[Group]:
    """Group rows by razon_social (or existing grupo) preserving order."""
    groups: "OrderedDict[str, Group]" = OrderedDict()
    next_num = 1
    for row in data.rows:
        key = (row.razon_social or "").strip() or "(SIN GRUPO)"
        if key not in groups:
            gnum = row.grupo if row.grupo is not None else next_num
            groups[key] = Group(key=key, razon_social=key, grupo_num=gnum)
            next_num = max(next_num, gnum + 1) if row.grupo is not None else next_num + 1
        groups[key].rows.append(row)
    # assign sequential numbers if missing/confusing? keep as-is but ensure sequential for display
    # Re-number sequentially in order of appearance for the PDF report (like sample)
    result = list(groups.values())
    for i, g in enumerate(result, 1):
        g.grupo_num = i
    return result


def compute_group_totals(data: ReportData) -> list[Group]:
    groups = build_groups(data)
    # also set total_por_grupo on first row of each group for convenience
    for g in groups:
        total = g.total()
        for idx, r in enumerate(g.rows):
            r.total_por_grupo = total if idx == 0 else None
    return groups
