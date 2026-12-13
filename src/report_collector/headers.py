"""Reconocimiento de la fila de encabezado de una hoja de ventas."""

import re
import unicodedata

from openpyxl.worksheet.worksheet import Worksheet

# Los alias se comparan después de normalize_header: minúsculas, sin acentos
# ni símbolos.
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
    """Busca en las primeras filas la que tenga todos los encabezados obligatorios.
    Las columnas opcionales que existan también se mapean, pero pueden faltar.
    Devuelve (nro_de_fila, {campo: indice_columna}) o (None, None)."""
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
