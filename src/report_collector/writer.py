"""Escritura del Excel de salida con las ventas normalizadas."""

from dataclasses import astuple, fields
from pathlib import Path

from openpyxl import Workbook

from report_collector.models import Sale


def write_output(sales: list[Sale], output_folder: Path, launchtime: str) -> Path:
    """Guarda las ventas en output_folder/<launchtime>.xlsx y devuelve la ruta."""
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Normalized sales"

    ws.append([f.name.upper() for f in fields(Sale)])
    for sale in sales:
        ws.append(astuple(sale))

    out_file = output_folder / f"{launchtime}.xlsx"
    wb.save(out_file)
    return out_file
