"""Writing of the output Excel file with the normalized sales."""

from dataclasses import astuple, fields
from pathlib import Path

from openpyxl import Workbook

from report_collector.models import Sale


def write_output(sales: list[Sale], output_folder: Path, launchtime: str) -> Path:
    """Save the sales to output_folder/<launchtime>.xlsx and return the path."""
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Normalized sales"

    ws.append([f.name.upper() for f in fields(Sale)])
    for sale in sales:
        ws.append(astuple(sale))

    out_file = output_folder / f"{launchtime}.xlsx"
    wb.save(out_file)
    return out_file
