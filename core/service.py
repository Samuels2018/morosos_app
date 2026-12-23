from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .excel_report import generate_cartelera_xlsx
from .parser import parse_source
from .pdf_report import generate_estado_pdf


@dataclass
class GenerationResult:
    output_dir: Path
    cartelera_xlsx: Path
    estado_pdf: Path
    rows_count: int
    grand_total: str


def _safe_name(name: str) -> str:
    name = name.strip()
    name = re.sub(r'[<>:"/\\|?*]+', "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name or "reporte"


def _extract_date_token(source_path: Path, date_label: str) -> str:
    # prefer date from label like "AL 07/07/2026"
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", date_label or "")
    if m:
        return f"{m.group(1)}{m.group(2)}{m.group(3)}"
    m = re.search(r"(\d{2})(\d{2})(\d{4})", source_path.stem)
    if m:
        return "".join(m.groups())
    return datetime.now().strftime("%d%m%Y")


def generate_reports(source_path: str | Path, output_base: str | Path | None = None) -> GenerationResult:
    source_path = Path(source_path)
    data = parse_source(source_path)

    date_token = _extract_date_token(source_path, data.source_date_label)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = f"Reportes_Morosos_{date_token}"

    if output_base is None:
        output_base = source_path.parent / "salidas_morosos"
    output_base = Path(output_base)
    output_base.mkdir(parents=True, exist_ok=True)

    # unique folder per run
    run_dir = output_base / f"{base_name}_{timestamp}"
    # if somehow exists, add suffix
    n = 1
    while run_dir.exists():
        n += 1
        run_dir = output_base / f"{base_name}_{timestamp}_{n}"
    run_dir.mkdir(parents=True, exist_ok=False)

    cartelera_name = f"Cartelera de morosos horizontal en dólares_{date_token}.xlsx"
    pdf_name = f"EFECTOS POR COBRAR AL {date_token}.pdf"

    cartelera_path = generate_cartelera_xlsx(data, run_dir / cartelera_name, sort_by_local=True)
    pdf_path = generate_estado_pdf(data, run_dir / pdf_name)

    from .models import fmt_ve

    return GenerationResult(
        output_dir=run_dir,
        cartelera_xlsx=cartelera_path,
        estado_pdf=pdf_path,
        rows_count=len(data.rows),
        grand_total=fmt_ve(data.grand_total()),
    )
