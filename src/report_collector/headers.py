"""Detection of the header row in a sales sheet."""

import re
import unicodedata

from openpyxl.worksheet.worksheet import Worksheet

# Aliases are compared after normalize_header: lowercase, no accents
# or symbols. They are in Spanish because the source spreadsheets are.
HEADER_ALIASES: dict[str, set[str]] = {
    "order_id": {"n pedido", "id pedido", "pedido"},
    "date": {"fecha", "fecha venta"},
    "customer": {"cliente"},
    "product": {"producto"},
    "category": {"categoria"},
    "quantity": {"cantidad", "cant", "unidades"},
    "unit_price": {"precio unitario", "precio unit", "precio"},
    "discount": {"descuento", "dscto", "desc"},
    "total": {"total", "importe"},
    "seller": {"vendedor"},
    "region": {"region", "zona"},
}
OPTIONAL_FIELDS = {"total", "category", "customer", "seller", "region"}
REQUIRED_FIELDS = set(HEADER_ALIASES) - OPTIONAL_FIELDS


def normalize_header(value: object) -> str:
    """'N° Pedido' -> 'n pedido', 'Región' -> 'region', 'precio_unit' -> 'precio unit'."""
    text = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode()
    text = re.sub(r"[^a-z0-9]+", " ", text.lower())
    return text.strip()


def find_header(
    ws: Worksheet, max_scan: int = 15
) -> tuple[int, dict[str, int]] | tuple[None, None]:
    """Search the first rows for one that has all the required headers.
    Optional columns that exist are mapped too, but they may be missing.
    Return (row_number, {field: column_index}) or (None, None)."""
    for row_num, row in enumerate(ws.iter_rows(max_row=max_scan, values_only=True), start=1):
        col_map: dict[str, int] = {}
        for idx, cell in enumerate(row):
            if cell is None:
                continue
            name = normalize_header(cell)
            for field, aliases in HEADER_ALIASES.items():
                if name in aliases and field not in col_map:
                    col_map[field] = idx
        if REQUIRED_FIELDS.issubset(col_map):
            return row_num, col_map
    return None, None
