"""Lectura de los Excel de ventas de origen."""

import logging
import zipfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from report_collector.errors import NoValidHeaderError
from report_collector.headers import HEADER_ALIASES, OPTIONAL_FIELDS, find_header
from report_collector.models import Sale
from report_collector.parsers import PARSERS

logger = logging.getLogger(__name__)


def collect_sales(data_folder: Path) -> tuple[list[Sale], list[str]]:
    """Lee todos los archivos de ventas de data_folder.
    Devuelve (ventas, nombres de archivos que fallaron)."""
    all_sales: list[Sale] = []
    failed_files: list[str] = []
    n_successful_files = 0

    for file in sorted(data_folder.iterdir()):
        if file.is_dir():
            logger.info("Dir skipped on file processing: %s", file.name)
            continue
        if "~$" in file.name or ".~lock" in file.name:
            logger.info("Excel temp file skipped on processing: %s", file.name)
            continue
        if "ventas" not in file.name.lower() or file.suffix.lower() != ".xlsx":
            logger.info("File: %s found in folder and skipped", file.name)
            continue

        logger.info("=" * 60)
        logger.info("Working on file: %s", file.name)
        try:
            file_sales = read_file(file)
        except (zipfile.BadZipFile, InvalidFileException, OSError) as e:
            logger.error("Can't open file {%s}: %s", file.name, e)
            failed_files.append(file.name)
        except NoValidHeaderError as e:
            logger.error("%s", e)
            failed_files.append(file.name)
        except Exception:
            logger.exception("Unexpected error while processing file: {%s}", file.name)
            failed_files.append(file.name)
        else:
            all_sales.extend(file_sales)
            n_successful_files += 1

    logger.info("=" * 60)
    logger.info("Amount of successfully read files: {%d}", n_successful_files)
    logger.info("Amount of failed files: {%d}", len(failed_files))
    logger.info("Total sales collected: %d", len(all_sales))
    return all_sales, failed_files


def read_file(file: Path) -> list[Sale]:
    wb = load_workbook(file, data_only=True)
    try:
        return read_workbook(wb, file.name)
    finally:
        wb.close()


def read_workbook(wb: Workbook, source_name: str) -> list[Sale]:
    if len(wb.sheetnames) > 1:
        logger.debug("Multiple sheets in %s, using active sheet", source_name)

    ws = wb.active
    if not isinstance(ws, Worksheet):
        raise NoValidHeaderError(f"No worksheet to read in {source_name}")

    header_row, col_map = find_header(ws)
    if header_row is None or col_map is None:
        raise NoValidHeaderError(f"No valid header found in {source_name}")

    missing_optional = OPTIONAL_FIELDS - col_map.keys()
    if missing_optional:
        logger.warning(
            "Sheet {%s} in {%s} is missing optional columns: %s",
            ws.title,
            source_name,
            ", ".join(sorted(missing_optional)),
        )

    sales: list[Sale] = []
    first_data_row = header_row + 1
    rows = ws.iter_rows(min_row=first_data_row, values_only=True)
    for row_num, row in enumerate(rows, start=first_data_row):
        empty_cells = sum(1 for cell in row if cell is None)
        if empty_cells >= 3:
            logger.info("Skipped row {%d} in {%s}; Empty cells", row_num, source_name)
            continue

        # Todos los campos, no solo los encontrados: los opcionales sin columna
        # quedan vacíos y normalize_field los convierte en None.
        data = {field: cell_value(row, col_map.get(field)) for field in HEADER_ALIASES}
        try:
            sales.append(Sale(**normalize_row(data)))
        except ValueError as e:
            logger.error("Invalid row {%d} in {%s}; {%s}", row_num, source_name, e)

    return sales


def normalize_row(row_data: dict[str, Any]) -> dict[str, Any]:
    return {field: normalize_field(field, v) for field, v in row_data.items()}


def normalize_field(field: str, value: Any) -> Any:
    if is_empty(value):
        if field in OPTIONAL_FIELDS:
            return None
        raise ValueError(f"Mandatory field is empty: {field}")
    return PARSERS[field](value)


def is_empty(v: Any) -> bool:
    return v is None or str(v).strip() == ""


def cell_value(row: tuple[Any, ...], idx: int | None) -> Any:
    """Valor de la columna idx en la fila, o None si la columna no existe."""
    if idx is None or idx >= len(row):
        return None
    return row[idx]
