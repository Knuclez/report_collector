import pytest
from openpyxl import Workbook

from report_collector.headers import find_header, normalize_header

FULL_HEADER = [
    "N° Pedido",
    "Fecha",
    "Cliente",
    "Producto",
    "Categoría",
    "Cantidad",
    "Precio Unitario",
    "Descuento",
    "Total",
    "Vendedor",
    "Región",
]
REQUIRED_ONLY = ["Pedido", "Fecha", "Producto", "Cant", "Precio", "Dscto"]


def make_sheet(*rows):
    ws = Workbook().worksheets[0]
    for row in rows:
        ws.append(row)
    return ws


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        ("N° Pedido", "n pedido"),
        ("Región", "region"),
        ("precio_unit", "precio unit"),
        ("  PRECIO   UNITARIO ", "precio unitario"),
        ("Dscto.", "dscto"),
    ],
)
def test_normalize_header(value, expected):
    assert normalize_header(value) == expected


@pytest.mark.xfail(reason="Sección 1, paso 7: 'Nº' se convierte en 'no'", strict=True)
def test_normalize_header_ordinal_indicator():
    assert normalize_header("Nº Pedido") == "n pedido"


def test_find_header_first_row():
    ws = make_sheet(FULL_HEADER, ["A-1"])
    row_num, col_map = find_header(ws)
    assert row_num == 1
    assert col_map is not None
    assert col_map["order_id"] == 0
    assert col_map["region"] == 10


def test_find_header_below_title():
    ws = make_sheet(["Reporte de ventas"], [], FULL_HEADER)
    row_num, _ = find_header(ws)
    assert row_num == 3


def test_find_header_with_only_required_columns():
    ws = make_sheet(REQUIRED_ONLY)
    row_num, col_map = find_header(ws)
    assert row_num == 1
    assert col_map == {
        "order_id": 0,
        "date": 1,
        "product": 2,
        "quantity": 3,
        "unit_price": 4,
        "discount": 5,
    }


def test_find_header_missing_required_column():
    ws = make_sheet(["Pedido", "Fecha", "Producto", "Cant", "Precio"])  # sin descuento
    assert find_header(ws) == (None, None)


def test_find_header_beyond_scan_limit():
    ws = make_sheet(*([["relleno"]] * 15), FULL_HEADER)
    assert find_header(ws) == (None, None)
    assert find_header(ws, max_scan=16)[0] == 16
