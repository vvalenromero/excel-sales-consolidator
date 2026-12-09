import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from consolidate import consolidate, main, normalize_column, parse_amount

SCRIPT = Path(__file__).resolve().parent.parent / "consolidate.py"


def write_xlsx(path: Path, rows) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


@pytest.fixture
def sales_folder(tmp_path):
    folder = tmp_path / "sales"
    folder.mkdir()
    write_xlsx(folder / "Centro.xlsx", [
        ["Ventas Sucursal Centro - Marzo"],                              # 1: title
        [],                                                              # 2: blank
        ["Fecha", "Producto", "Cantidad", "Precio Unitario"],            # 3: header
        [datetime(2024, 3, 1), "coca cola 500ml", 2, "$ 1.250,00"],      # 4: valid
        [datetime(2024, 3, 1), "  Alfajor ", "dos", 900],                # 5: bad quantity
        [None, None, None, None],                                        # 6: blank
        [datetime(2024, 3, 1), "coca cola 500ml", 2, "$ 1.250,00"],      # 7: duplicate of 4
        ["02/03/2024", "Coca Cola  500ml", 1, 1250],                     # 8: valid
    ])
    write_xlsx(folder / "Norte.xlsx", [
        ["FECHA ", "Artículo", "Cant.", "Precio"],                       # 1: header
        ["2024-04-05", "Alfajor", 10, "900"],                            # 2: valid
        ["31/02/2024", "Alfajor", 1, 900],                               # 3: bad date
        [datetime(2024, 4, 6), "", 3, "abc"],                            # 4: two problems
    ])
    return folder


@pytest.mark.parametrize("raw, expected", [
    ("$ 1.250,50", 1250.5),
    ("1.234", 1234.0),
    ("12.5", 12.5),
    ("12,5", 12.5),
    ("1,234,567", 1234567.0),
    (7, 7.0),
    ("dos", None),
    ("", None),
    (None, None),
])
def test_parse_amount_understands_local_number_formats(raw, expected):
    assert parse_amount(raw) == expected


@pytest.mark.parametrize("raw, expected", [
    ("  Precio Unitario ", "unit_price"),
    ("FECHA", "date"),
    ("Artículo", "product"),
    ("Cant.", "quantity"),
    ("Notes", "notes"),
])
def test_normalize_column_maps_spanish_and_english_headers(raw, expected):
    assert normalize_column(raw) == expected


def test_consolidate_cleans_rows_and_lists_every_rejected_row(sales_folder):
    clean, rejected = consolidate(sorted(sales_folder.glob("*.xlsx")))

    assert clean[["branch", "product", "quantity", "unit_price", "total"]].values.tolist() == [
        ["Centro", "Coca cola 500ml", 2.0, 1250.0, 2500.0],
        ["Centro", "Coca cola 500ml", 1.0, 1250.0, 1250.0],
        ["Norte", "Alfajor", 10.0, 900.0, 9000.0],
    ]
    assert clean["date"].dt.strftime("%Y-%m-%d").tolist() == ["2024-03-01", "2024-03-02", "2024-04-05"]
    assert rejected.values.tolist() == [
        ["Centro.xlsx", 5, "cantidad inválida"],
        ["Centro.xlsx", 7, "duplicada de la fila 4"],
        ["Norte.xlsx", 3, "fecha inválida"],
        ["Norte.xlsx", 4, "falta el producto; precio inválido"],
    ]


def test_file_without_required_columns_is_reported_and_others_still_load(sales_folder):
    write_xlsx(sales_folder / "Sur.xlsx", [["Nombre", "Edad"], ["Ana", 30]])

    clean, rejected = consolidate(sorted(sales_folder.glob("*.xlsx")))

    assert len(clean) == 3
    sur = rejected[rejected["file"] == "Sur.xlsx"]
    assert sur["reason"].tolist() == [
        "no se encontraron las columnas requeridas (fecha, producto, cantidad, precio unitario)"
    ]


def test_cli_writes_report_with_summaries(sales_folder, tmp_path, capsys):
    output = tmp_path / "reporte.xlsx"

    exit_code = main([str(sales_folder), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 0
    assert captured.out == f"3 filas consolidadas de 2 archivos, 4 descartadas -> {output}\n"
    assert captured.err == ""
    report = load_workbook(output)
    assert report.sheetnames == ["Por sucursal", "Por producto", "Por mes", "Datos", "Filas descartadas"]
    assert list(report["Por sucursal"].values) == [
        ("Sucursal", "Cantidad", "Total"),
        ("Norte", 10, 9000),
        ("Centro", 3, 3750),
    ]
    assert list(report["Por mes"].values) == [
        ("Mes", "Total"),
        ("2024-03", 3750),
        ("2024-04", 9000),
    ]
    assert next(report["Datos"].values) == ("Fecha", "Sucursal", "Producto", "Cantidad", "Precio unitario", "Total")
    assert list(report["Filas descartadas"].values)[:2] == [
        ("Archivo", "Fila de Excel", "Motivo"),
        ("Centro.xlsx", 5, "cantidad inválida"),
    ]


def test_cli_fails_cleanly_when_folder_has_no_spreadsheets(tmp_path, capsys):
    empty = tmp_path / "empty"
    empty.mkdir()
    output = tmp_path / "reporte.xlsx"

    exit_code = main([str(empty), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 1
    assert captured.out == ""
    assert captured.err == f"error: no se encontraron archivos .xlsx en {empty}\n"
    assert not output.exists()


def test_cli_fails_cleanly_when_input_is_not_a_folder(tmp_path, capsys):
    missing = tmp_path / "missing"
    output = tmp_path / "reporte.xlsx"

    exit_code = main([str(missing), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 1
    assert captured.out == ""
    assert captured.err == f"error: {missing} no es una carpeta\n"
    assert not output.exists()


def test_cli_lists_reasons_when_no_row_is_valid(tmp_path, capsys):
    folder = tmp_path / "sales"
    folder.mkdir()
    write_xlsx(folder / "Centro.xlsx", [
        ["Fecha", "Producto", "Cantidad", "Precio"],
        ["31/02/2024", "Alfajor", 1, 900],
    ])
    write_xlsx(folder / "Sur.xlsx", [["Nombre", "Edad"]])
    output = tmp_path / "reporte.xlsx"

    exit_code = main([str(folder), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 1
    assert captured.out == ""
    assert captured.err == (
        "error: no hay filas válidas; 2 filas descartadas\n"
        "  Centro.xlsx fila 2: fecha inválida\n"
        "  Sur.xlsx: no se encontraron las columnas requeridas "
        "(fecha, producto, cantidad, precio unitario)\n"
    )
    assert not output.exists()


def test_script_prints_accents_as_utf8_even_when_output_is_piped(tmp_path):
    folder = tmp_path / "sales"
    folder.mkdir()
    write_xlsx(folder / "Centro.xlsx", [
        ["Fecha", "Producto", "Cantidad", "Precio"],
        ["31/02/2024", "Alfajor", 1, 900],
    ])
    env = {k: v for k, v in os.environ.items() if k not in ("PYTHONIOENCODING", "PYTHONUTF8")}

    result = subprocess.run(
        [sys.executable, str(SCRIPT), str(folder), "-o", str(tmp_path / "reporte.xlsx")],
        capture_output=True, env=env,
        stdin=subprocess.DEVNULL,  # inheriting some Windows console handles fails (WinError 50)
    )

    assert result.returncode == 1
    assert result.stdout == b""
    assert result.stderr.decode("utf-8").replace("\r\n", "\n") == (
        "error: no hay filas válidas; 1 filas descartadas\n"
        "  Centro.xlsx fila 2: fecha inválida\n"
    )
