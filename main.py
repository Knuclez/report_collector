from dataclasses import dataclass, astuple, fields
from pathlib import Path
from openpyxl import load_workbook, Workbook
import parsing_functions as pf
import error_classes as ec
import logging
import datetime
import sys
import auxs

OPTIONAL_FIELDS = {"total", "category", "customer", "seller", "region"}
HEADER_ALIASES = {
    "order_id":   {"n pedido", "id pedido", "pedido"},
    "date":       {"fecha", "fecha venta"},
    "customer":   {"cliente"},
    "product":    {"producto"},
    "category":   {"categoria"},
    "quantity":   {"cantidad", "cant", "unidades"},
    "unit_price": {"precio unitario", "precio unit", "precio"},
    "discount":   {"descuento", "dscto", "desc"},
    "total":      {"total", "importe"},
    "seller":     {"vendedor"},
    "region":     {"region", "zona"},
}

@dataclass
class Sale:
    order_id : str
    date : str
    customer : str
    product : str
    category : str
    quantity : int
    unit_price : float
    discount : float
    total : float
    seller: str
    region : str


logger = logging.getLogger(__name__)
data_folder = Path("C:/Users/maria/Desktop/reports/crude_data")
output_folder = Path("C:/Users/maria/Desktop/reports/normalized_data")

def main():
    #get launchtime, drop microseconds and make string
    launchtime = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    log_dir = Path("./logs")
    log_dir.mkdir(exist_ok=True)
    log_file = log_dir / f"{launchtime}.log"
    logging.basicConfig(
        filename=log_file,
        encoding="utf-8",
        level=logging.DEBUG,
        format="%(asctime)s | %(levelname)-8s | %(funcName)-18s | %(message)s",
        datefmt="%H:%M:%S",
    )

    try:
        check_local_enviroment()
    except ec.EnvironmentCheckError as e:
        logger.critical("%s", e)
        print(f"ERROR: {e}")
        sys.exit(1)

    all_sales: list[Sale] = []
    failed_files: list[str] = []
    n_succesfull_files = 0
    for file in sorted(data_folder.iterdir()):
        if file.is_dir():
            logger.info("Dir skipped on file procesing: %s", file.name)
            continue
        if "~$" in file.name or ".~lock" in file.name:
            logger.info("Excel temp file skipped on procesing: %s", file.name)
            continue
        if "ventas" in file.name.lower() and ".xlsx" == file.suffix.lower():
            logger.info("=" * 60)
            logger.info("Working on file: %s", file.name)

            wb : Workbook
            wb = load_workbook(file, data_only=True)
            wb.name = file.name
            try:
                file_sales = process_xsl_sales(wb)
            except Exception as e:
                logger.error("Error {%s} while procesing file: {%s}", e, file.name)
                failed_files.append(file.name)
                continue

            finally:
                wb.close()
                n_succesfull_files += 1

            for sale in file_sales:
                all_sales.append(sale)

        else:
            logger.info("File: %s found in folder and skipped", file.name)

    logger.info("=" * 60)
    logger.info("Amount of succesfully read files: {%d}", n_succesfull_files)
    logger.info("Amount of failed files: {%d}", len(failed_files))
    logger.info("Total sales collected: %d", len(all_sales))

    try:
        out_file = create_output_xsl(all_sales, launchtime)
    except PermissionError as e:
        msg = f"Can't save output to {e.filename}: file is open or there is no write permission"
        logger.critical(msg)
        print(f"ERROR: {msg}")
        sys.exit(1)
    except OSError as e:
        msg = f"Can't save output: {e}"
        logger.critical(msg)
        print(f"ERROR: {msg}")
        sys.exit(1)

    logger.info("Output saved to %s", out_file)
    print(f"Output saved to {out_file}")

def check_local_enviroment():
    """Verifica que las carpetas de entrada y salida sean usables.
    Lanza EnvironmentCheckError si algo impide ejecutar el proceso."""
    if not data_folder.exists():
        raise ec.EnvironmentCheckError(f"Input data folder doesn't exist: {data_folder}")

    if not data_folder.is_dir():
        raise ec.EnvironmentCheckError(f"Input data folder is not a valid dir: {data_folder}")

    if not output_folder.is_dir():
        logger.info("Creating output folder: %s", output_folder)
    try:
        # parents: crea carpetas intermedias; exist_ok: no falla si ya existe.
        # Si la ruta existe pero es un archivo, lanza FileExistsError (un OSError).
        output_folder.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise ec.EnvironmentCheckError(f"Can't create output folder {output_folder}: {e}") from e


def process_xsl_sales(wb : Workbook) -> list[Sale]:
    buffer_sales_list : list[Sale] = []
    sales_proccesed_amt : int = 0

    if len(wb.sheetnames) > 1:
        logger.debug("Multiple sheets in %s, using active sheet", wb.name)

    ws = wb.active

    header_row, col_map = find_header(ws)
    if col_map is None:
        logger.error("No valid header found in %s", wb.name)
        raise ValueError

    for row_num, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1):
        empty_cells:int = 0
        for cell in row:
            if cell is None:
                empty_cells += 1

        if empty_cells >= 3:
            logger.info("Skipped row {%d} in {%s}; Empty cells", row_num, wb.name)
            continue  # fila vacía

        data = {field: row[idx] for field, idx in col_map.items()}
        try:

            buffer_sales_list.append(Sale(**normalize_row(data)))
            sales_proccesed_amt += 1
        except ValueError as e:
            logger.error("Invalid row {%d} in {%s}; {%s}", row_num, wb.name, e)

    return buffer_sales_list 


def create_output_xsl(sales : list[Sale], launchtime : str) -> Path:
    new_wb = Workbook()

    ws = new_wb.active
    ws.title = "Normalized sales"

    #header row
    ws.append([f.name.upper() for f in fields(Sale)]) 

    for sale in sales:
        ws.append(astuple(sale)) 

    out_file = output_folder / f"{launchtime}.xlsx"
    new_wb.save(out_file)
    return out_file


def normalize_row(row_data : dict) -> dict:
    normalized_data : dict = {}
    for field, v in row_data.items():
        normalized_data[field] = normalize_field(field, v)
    return normalized_data

def normalize_field(field: str, value):
    if is_empty(value):
        if field in OPTIONAL_FIELDS:
            return None
        raise ValueError(f"Mandatory field is empty:  {field}")
    return pf.PARSERS[field](value)

def is_empty(v) -> bool:
    return v is None or str(v).strip() == ""

def find_header(ws, max_scan: int = 15):
    """Busca en las primeras filas la que tenga todos los encabezados.
    Devuelve (nro_de_fila, {campo: indice_columna}) o (None, None)."""
    for row_num, row in enumerate(ws.iter_rows(max_row=max_scan, values_only=True), start=1):
        col_map = {}
        for idx, cell in enumerate(row):
            if cell is None:
                continue
            name = auxs.normalize_header(cell)
            for field, aliases in HEADER_ALIASES.items():
                if name in aliases and field not in col_map:
                    col_map[field] = idx
        if len(col_map) == len(fields(Sale)):
            return row_num, col_map
    return None, None

if __name__ == "__main__":
    main()
