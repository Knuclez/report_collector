"""Flujo completo: carpeta de entrada -> Excel de salida, con datos inventados."""

from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from report_collector import main as main_module
from report_collector.errors import EnvironmentCheckError
from report_collector.main import run

LAUNCHTIME = "2026-01-01_00-00-00"
HEADER = [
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
FULL_ROW = [
    "A-1",
    datetime(2026, 1, 15),
    "ana gómez",
    "MOUSE",
    "Periféricos",
    2,
    10.5,
    "10%",
    18.9,
    "juan pérez",
    "norte",
]


def write_xlsx(path: Path, *rows, sheets: dict[str, list] | None = None) -> None:
    wb = Workbook()
    ws = wb.worksheets[0]
    for row in rows:
        ws.append(row)
    for title, sheet_rows in (sheets or {}).items():
        extra = wb.create_sheet(title)
        for row in sheet_rows:
            extra.append(row)
    wb.save(path)


def read_output(path: Path) -> list[tuple]:
    wb = load_workbook(path)
    try:
        return list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()


@pytest.fixture
def folders(tmp_path):
    data = tmp_path / "input"
    data.mkdir()
    return data, tmp_path / "output"


def test_full_run(folders):
    data, output = folders
    write_xlsx(
        data / "ventas_enero.xlsx",
        ["Reporte de ventas enero"],
        HEADER,
        FULL_ROW,
        ["A-2", "2026-01-16", "luis", "teclado", "Periféricos", 1, 20, 0, 20, "juan", "sur"],
        ["A-3", "16/01/2026", "eva", "cable", "Cables", 2.5, 3, 0, 7.5, "juan", "sur"],
    )
    write_xlsx(
        data / "Ventas_marzo.xlsx",
        ["Pedido", "Fecha", "Producto", "Cant", "Precio", "Dscto"],
        ["M-1", datetime(2026, 3, 1), "monitor", 1, 150, 0],
    )
    (data / "ventas_rota.xlsx").write_text("esto no es un excel")
    write_xlsx(data / "ventas_sinheader.xlsx", ["x", "y", "z"], [1, 2, 3])
    (data / "~$ventas_enero.xlsx").write_text("temporal")
    write_xlsx(data / "compras.xlsx", HEADER, FULL_ROW)
    (data / "ventas_dir.xlsx").mkdir()

    out_file = run(data, output, LAUNCHTIME)

    assert out_file == output / f"{LAUNCHTIME}.xlsx"
    rows = read_output(out_file)
    assert rows[0][0] == "ORDER_ID"
    sales = {r[0]: r for r in rows[1:]}
    assert set(sales) == {"A-1", "A-2", "M-1"}  # A-3 se rechaza por cantidad 2,5

    marzo = sales["M-1"]
    assert marzo[2] is None  # customer: columna ausente
    assert marzo[10] is None  # region: columna ausente

    enero = sales["A-1"]
    assert enero[1] == datetime(2026, 1, 15)
    assert enero[2] == "Ana Gómez"
    assert enero[3] == "Mouse"
    assert enero[7] == pytest.approx(0.10)


def test_failed_files_are_reported(folders, capsys):
    data, output = folders
    (data / "ventas_rota.xlsx").write_text("esto no es un excel")
    write_xlsx(data / "ventas_sinheader.xlsx", ["x", "y", "z"])

    out_file = run(data, output, LAUNCHTIME)

    printed = capsys.readouterr().out
    assert "Failed files (2)" in printed
    assert "ventas_rota.xlsx" in printed
    assert "ventas_sinheader.xlsx" in printed
    assert read_output(out_file) == [tuple(f.upper() for f in _sale_fields())]


def test_output_folder_is_created(folders):
    data, _ = folders
    output = data.parent / "no" / "existe"
    run(data, output, LAUNCHTIME)
    assert (output / f"{LAUNCHTIME}.xlsx").is_file()


def test_missing_input_folder_raises(tmp_path):
    with pytest.raises(EnvironmentCheckError, match="doesn't exist"):
        run(tmp_path / "missing", tmp_path / "output", LAUNCHTIME)


def test_main_exits_with_code_1_on_missing_input(tmp_path, monkeypatch):
    monkeypatch.setattr(main_module, "DATA_FOLDER", tmp_path / "missing")
    monkeypatch.setattr(main_module, "OUTPUT_FOLDER", tmp_path / "output")
    monkeypatch.setattr(main_module, "LOG_DIR", tmp_path / "logs")
    with pytest.raises(SystemExit) as exc:
        main_module.main()
    assert exc.value.code == 1


@pytest.mark.xfail(reason="Sección 1, paso 5: se descartan filas con 3+ celdas vacías", strict=True)
def test_row_without_optional_values_is_kept(folders):
    data, output = folders
    row = ["A-1", date(2026, 1, 15), None, "mouse", None, 2, 10.5, 0, None, None, None]
    write_xlsx(data / "ventas.xlsx", HEADER, row)
    rows = read_output(run(data, output, LAUNCHTIME))
    assert len(rows) == 2


@pytest.mark.xfail(reason="Sección 1, paso 6: solo se lee la hoja activa", strict=True)
def test_all_sheets_are_read(folders):
    data, output = folders
    write_xlsx(
        data / "ventas.xlsx",
        HEADER,
        FULL_ROW,
        sheets={"Feb": [HEADER, ["F-1", *FULL_ROW[1:]]], "Notas": [["sin encabezado"]]},
    )
    rows = read_output(run(data, output, LAUNCHTIME))
    assert [r[0] for r in rows[1:]] == ["A-1", "F-1"]


def _sale_fields() -> list[str]:
    from dataclasses import fields

    from report_collector.models import Sale

    return [f.name for f in fields(Sale)]
