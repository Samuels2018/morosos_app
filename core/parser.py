from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Optional

import openpyxl

from .models import DebtRow, ReportData, money, to_decimal


HEADER_ALIASES = {
    "grupo": {"grupo"},
    "razon_social": {"razon social o comercial", "razon social", "razón social o comercial", "razón social"},
    "local": {"# local", "#local", "codigo", "código", "local"},
    "nombre": {"nombre"},
    "acumulado": {"acumulado"},
    "saldo_a_favor": {"saldo a favor", "saldo"},
    "total": {"total"},
    "total_por_grupo": {"total por grupo"},
}

MONTH_NAMES = {
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "setiembre", "octubre", "noviembre", "diciembre",
}


def _norm(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().lower()


def _find_header_row(ws) -> tuple[int, dict[str, int], list[str]]:
    """Return (header_row_index_1based, column_map, month_keys_in_order)."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=30), 1):
        values = [_norm(c.value) for c in row]
        if not any(v in HEADER_ALIASES["local"] for v in values):
            continue
        # this is header row
        col_map: dict[str, int] = {}
        month_keys: list[str] = []
        for idx, v in enumerate(values):
            if not v:
                continue
            matched = False
            for key, aliases in HEADER_ALIASES.items():
                if v in aliases:
                    # don't overwrite first match except allow total/total_por_grupo distinction
                    if key not in col_map:
                        col_map[key] = idx
                    matched = True
                    break
            if matched:
                continue
            # month column?
            if v in MONTH_NAMES:
                month_keys.append(row[idx].value.strip() if isinstance(row[idx].value, str) else str(row[idx].value))
                # store month index by its display name
                col_map[f"month::{month_keys[-1]}"] = idx
        # Heuristic: some sheets (ListadoCobros) have an unnamed category column before local
        # which holds values like 'BINGO', 'BOTANA´S' etc. Detect it.
        if "razon_social" not in col_map and "local" in col_map:
            local_idx = col_map["local"]
            # look at previous non-empty column that isn't grupo
            for idx in range(local_idx - 1, -1, -1):
                # skip if it's grupo
                if col_map.get("grupo") == idx:
                    continue
                # check if this column has data below
                has_data = False
                for probe in ws.iter_rows(min_row=i+1, max_row=min(i+8, ws.max_row), min_col=idx+1, max_col=idx+1):
                    val = probe[0].value
                    if isinstance(val, str) and val.strip() and _norm(val) not in MONTH_NAMES:
                        has_data = True
                        break
                if has_data:
                    col_map["razon_social"] = idx
                    break
        if "local" in col_map and ("nombre" in col_map or "razon_social" in col_map):
            return i, col_map, month_keys
    raise ValueError("No se encontró la fila de encabezados (se esperaba columna '# Local'/'Código').")


def _detect_date_label(path: Path, ws) -> str:
    # try from filename: efectos por cobrar al 07072026.xlsx
    m = re.search(r"(\d{2})(\d{2})(\d{4})", path.stem)
    if m:
        d, mo, y = m.groups()
        try:
            datetime(int(y), int(mo), int(d))
            return f"AL {d}/{mo}/{y}"
        except ValueError:
            pass
    # try from sheet title cells
    for row in ws.iter_rows(min_row=1, max_row=6, max_col=10):
        for cell in row:
            v = cell.value
            if isinstance(v, str):
                m2 = re.search(r"(\d{2}/\d{2}/\d{4})", v)
                if m2:
                    return f"AL {m2.group(1)}"
    return ""


def _is_empty_row(values: list[object]) -> bool:
    for v in values:
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        return False
    return True


def _is_total_row(local_val: object, nombre_val: object, razon_val: object, row_values: list[object]) -> bool:
    # total row in samples: local/nombre empty but has totals in month/total columns
    for v in (local_val, nombre_val, razon_val):
        if isinstance(v, str) and v.strip().lower() == "total":
            return True
    # heuristic: no local, no nombre, but has numeric values at end
    local_empty = local_val is None or (isinstance(local_val, str) and not local_val.strip())
    nombre_empty = nombre_val is None or (isinstance(nombre_val, str) and not nombre_val.strip())
    razon_empty = razon_val is None or (isinstance(razon_val, str) and not razon_val.strip())
    if local_empty and nombre_empty and razon_empty:
        # but maybe it's just an empty spacer row
        nums = [v for v in row_values if isinstance(v, (int, float)) and not isinstance(v, bool)]
        return len(nums) > 0
    return False


def parse_source(path: str | Path, sheet_name: Optional[str] = None) -> ReportData:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"No existe el archivo: {path}")
    wb = openpyxl.load_workbook(path, data_only=True)
    # pick sheet
    ws = None
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Hoja '{sheet_name}' no existe. Disponibles: {wb.sheetnames}")
        ws = wb[sheet_name]
    else:
        # prefer 'ListadoCobros' (canonical flat data) then 'jpta enviar' then first
        for candidate in ["ListadoCobros", "Listado Cobros", "jpta enviar"]:
            if candidate in wb.sheetnames:
                ws = wb[candidate]
                break
        if ws is None:
            ws = wb[wb.sheetnames[0]]

    header_row, col_map, month_keys = _find_header_row(ws)
    date_label = _detect_date_label(path, ws)

    rows: list[DebtRow] = []
    last_grupo: Optional[int] = None
    last_razon: str = ""

    def get(row, key):
        idx = col_map.get(key)
        if idx is None:
            return None
        return row[idx].value

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row):
        values = [c.value for c in row]
        if _is_empty_row(values):
            continue
        local_val = get(row, "local")
        nombre_val = get(row, "nombre")
        razon_val = get(row, "razon_social")

        if _is_total_row(local_val, nombre_val, razon_val, values):
            # skip grand total row
            continue

        local = str(local_val).strip() if local_val is not None else ""
        nombre = str(nombre_val).strip() if nombre_val is not None else ""
        razon = str(razon_val).strip() if razon_val is not None else ""

        if not local and not nombre and not razon:
            continue

        # group handling: in grouped sheets, grupo/razon may be blank for continuation rows
        grupo_raw = get(row, "grupo")
        grupo = None
        if grupo_raw is not None and str(grupo_raw).strip() != "":
            try:
                grupo = int(float(grupo_raw))
                last_grupo = grupo
            except Exception:
                grupo = last_grupo
        else:
            grupo = last_grupo

        if razon:
            last_razon = razon
        else:
            razon = last_razon

        months: dict[str, Optional[Decimal]] = {}
        for mk in month_keys:
            months[mk] = to_decimal(get(row, f"month::{mk}"))

        acumulado = to_decimal(get(row, "acumulado"))
        saldo = to_decimal(get(row, "saldo_a_favor"))
        total = to_decimal(get(row, "total"))
        total_grupo = to_decimal(get(row, "total_por_grupo"))

        # compute total if missing
        if total is None:
            total = DebtRow(
                grupo=grupo, razon_social=razon, local=local, nombre=nombre,
                acumulado=acumulado, months=months, saldo_a_favor=saldo,
            ).compute_total(month_keys)

        rows.append(DebtRow(
            grupo=grupo,
            razon_social=razon,
            local=local,
            nombre=nombre,
            acumulado=acumulado,
            months=months,
            saldo_a_favor=saldo,
            total=money(total),
            total_por_grupo=money(total_grupo) if total_grupo is not None else None,
        ))

    if not rows:
        raise ValueError("No se encontraron filas de datos en el reporte.")

    # Ensure razon_social is filled (for flat sheets it comes from col B which is razon_social/local group name)
    # In ListadoCobros sample, col B is 'BINGO' etc (a category) and col D is nombre - that's actually razon_social.
    # Our header detection maps '# Local'->local, 'Nombre'->nombre; 'BINGO' column header is absent in ListadoCobros?
    # Wait - ListadoCobros header: [None, None, '# Local', 'Nombre', ...] so col B has no header. That means razon_social missing.
    # But data has col B as category. We need to handle this.
    return ReportData(rows=rows, month_keys=month_keys, source_date_label=date_label)
