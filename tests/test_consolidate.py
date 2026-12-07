from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from consolidate import consolidate, main, normalize_column, parse_amount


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
        ["Centro.xlsx", 5, "invalid quantity"],
        ["Centro.xlsx", 7, "duplicate of row 4"],
        ["Norte.xlsx", 3, "invalid date"],
        ["Norte.xlsx", 4, "missing product; invalid unit price"],
    ]


def test_file_without_required_columns_is_reported_and_others_still_load(sales_folder):
    write_xlsx(sales_folder / "Sur.xlsx", [["Nombre", "Edad"], ["Ana", 30]])

    clean, rejected = consolidate(sorted(sales_folder.glob("*.xlsx")))

    assert len(clean) == 3
    sur = rejected[rejected["file"] == "Sur.xlsx"]
    assert sur["reason"].tolist() == [
        "required columns not found (date, product, quantity, unit_price)"
    ]


def test_cli_writes_report_with_summaries(sales_folder, tmp_path, capsys):
    output = tmp_path / "report.xlsx"

    exit_code = main([str(sales_folder), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 0
    assert captured.out == f"3 rows consolidated from 2 files, 4 rejected -> {output}\n"
    assert captured.err == ""
    report = load_workbook(output)
    assert report.sheetnames == ["By branch", "By product", "By month", "Data", "Rejected rows"]
    assert list(report["By branch"].values) == [
        ("Branch", "Quantity", "Revenue"),
        ("Norte", 10, 9000),
        ("Centro", 3, 3750),
    ]
    assert list(report["By month"].values) == [
        ("Month", "Revenue"),
        ("2024-03", 3750),
        ("2024-04", 9000),
    ]
    assert list(report["Rejected rows"].values)[1] == ("Centro.xlsx", 5, "invalid quantity")


def test_cli_fails_cleanly_when_folder_has_no_spreadsheets(tmp_path, capsys):
    empty = tmp_path / "empty"
    empty.mkdir()
    output = tmp_path / "report.xlsx"

    exit_code = main([str(empty), "-o", str(output)])

    captured = capsys.readouterr()
    assert exit_code == 1
    assert captured.out == ""
    assert captured.err == f"error: no .xlsx files found in {empty}\n"
    assert not output.exists()
