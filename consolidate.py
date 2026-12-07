"""Consolidate messy sales spreadsheets into one clean Excel report.

Usage:
    python consolidate.py INPUT_FOLDER [-o OUTPUT.xlsx]

Each .xlsx file in INPUT_FOLDER is one branch; the file name is the branch name.
Invalid rows are never dropped silently: the report lists each one with its
file, Excel row number and reason in the "Filas descartadas" sheet.

Everything the end user reads (report, reasons, console messages) is in Spanish.
"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.utils.exceptions import InvalidFileException

REQUIRED = ["date", "product", "quantity", "unit_price"]
HEADER_SEARCH_ROWS = 10
DATE_FORMATS = ["%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%Y-%m-%d"]

COLUMN_ALIASES = {
    "date": "date", "fecha": "date", "dia": "date",
    "product": "product", "item": "product", "producto": "product",
    "articulo": "product", "descripcion": "product",
    "quantity": "quantity", "qty": "quantity", "cantidad": "quantity",
    "cant": "quantity", "unidades": "quantity",
    "unit price": "unit_price", "price": "unit_price", "precio": "unit_price",
    "precio unitario": "unit_price", "precio unit": "unit_price",
    "p unitario": "unit_price",
}

# Column titles shown in the report
HEADERS = {
    "date": "Fecha", "branch": "Sucursal", "product": "Producto",
    "quantity": "Cantidad", "unit_price": "Precio unitario", "total": "Total",
    "month": "Mes", "file": "Archivo", "excel_row": "Fila de Excel", "reason": "Motivo",
}
REQUIRED_LABELS = ", ".join(HEADERS[name].lower() for name in REQUIRED)


def normalize_column(name) -> str:
    """Map a raw header such as ' Precio Unit. ' to its canonical name."""
    text = unicodedata.normalize("NFKD", str(name))
    text = "".join(ch for ch in text if not unicodedata.combining(ch)).lower()
    text = " ".join(re.sub(r"[^a-z0-9]+", " ", text).split())
    return COLUMN_ALIASES.get(text, text)


def parse_amount(value) -> float | None:
    """Parse numbers written as 7, '12,5', '1.234' or '$ 1.250,50'.

    Text follows the Argentine convention: a lone comma is the decimal
    separator and dots in groups of three digits are thousands separators.
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return None if pd.isna(value) else float(value)
    text = re.sub(r"[^\d,.\-]", "", str(value))
    if not re.search(r"\d", text):
        return None
    if "," in text and "." in text:
        decimal = "," if text.rfind(",") > text.rfind(".") else "."
        thousands = "." if decimal == "," else ","
        text = text.replace(thousands, "").replace(decimal, ".")
    elif text.count(",") > 1:
        text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    elif text.count(".") > 1 or re.fullmatch(r"-?\d{1,3}\.\d{3}", text):
        text = text.replace(".", "")
    try:
        return float(text)
    except ValueError:
        return None


def parse_date(value) -> datetime | None:
    if isinstance(value, datetime):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    if isinstance(value, str):
        for fmt in DATE_FORMATS:
            try:
                return datetime.strptime(value.strip(), fmt)
            except ValueError:
                continue
    return None


def parse_product(value) -> str | None:
    if value is None:
        return None
    text = " ".join(str(value).split())
    return text[:1].upper() + text[1:].lower() if text else None


def _find_header(rows: list[tuple]) -> int | None:
    for index, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        names = {normalize_column(cell) for cell in row if cell is not None}
        if set(REQUIRED) <= names:
            return index
    return None


def load_branch(path: Path) -> tuple[list[dict], list[dict]]:
    """Read one branch file and split its rows into clean and rejected."""
    try:
        workbook = load_workbook(path, data_only=True)
    except (OSError, zipfile.BadZipFile, InvalidFileException) as exc:
        return [], [{"file": path.name, "excel_row": None, "reason": f"no se pudo abrir el archivo: {exc}"}]
    rows = list(workbook.worksheets[0].iter_rows(values_only=True))
    workbook.close()

    header = _find_header(rows)
    if header is None:
        reason = f"no se encontraron las columnas requeridas ({REQUIRED_LABELS})"
        return [], [{"file": path.name, "excel_row": None, "reason": reason}]
    names = [normalize_column(cell) if cell is not None else "" for cell in rows[header]]
    position = {name: names.index(name) for name in REQUIRED}

    clean, rejected, seen = [], [], {}
    for excel_row, row in enumerate(rows[header + 1:], start=header + 2):
        values = {name: row[pos] if pos < len(row) else None for name, pos in position.items()}
        if all(v is None or str(v).strip() == "" for v in values.values()):
            continue
        record = {
            "date": parse_date(values["date"]),
            "branch": path.stem,
            "product": parse_product(values["product"]),
            "quantity": parse_amount(values["quantity"]),
            "unit_price": parse_amount(values["unit_price"]),
        }
        problems = []
        if record["date"] is None:
            problems.append("fecha inválida")
        if record["product"] is None:
            problems.append("falta el producto")
        if record["quantity"] is None or record["quantity"] <= 0:
            problems.append("cantidad inválida")
        if record["unit_price"] is None or record["unit_price"] < 0:
            problems.append("precio inválido")
        key = tuple(record.values())
        if not problems and key in seen:
            problems.append(f"duplicada de la fila {seen[key]}")
        if problems:
            rejected.append({"file": path.name, "excel_row": excel_row, "reason": "; ".join(problems)})
            continue
        seen[key] = excel_row
        record["total"] = record["quantity"] * record["unit_price"]
        clean.append(record)
    return clean, rejected


def consolidate(paths: Iterable[Path]) -> tuple[pd.DataFrame, pd.DataFrame]:
    clean, rejected = [], []
    for path in paths:
        branch_clean, branch_rejected = load_branch(path)
        clean.extend(branch_clean)
        rejected.extend(branch_rejected)
    clean_df = pd.DataFrame(clean, columns=["date", "branch", "product", "quantity", "unit_price", "total"])
    clean_df["date"] = pd.to_datetime(clean_df["date"])
    rejected_df = pd.DataFrame(rejected, columns=["file", "excel_row", "reason"])
    rejected_df["excel_row"] = rejected_df["excel_row"].astype("Int64")
    return clean_df, rejected_df


def build_report(clean: pd.DataFrame, rejected: pd.DataFrame, output: Path) -> None:
    def totals_by(column: str) -> pd.DataFrame:
        return (clean.groupby(column, as_index=False)[["quantity", "total"]].sum()
                .sort_values("total", ascending=False))

    by_month = (clean.assign(month=clean["date"].dt.strftime("%Y-%m"))
                .groupby("month", as_index=False)["total"].sum())
    sheets = {
        "Por sucursal": totals_by("branch"),
        "Por producto": totals_by("product"),
        "Por mes": by_month,
        "Datos": clean,
        "Filas descartadas": rejected,
    }
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.rename(columns=HEADERS).to_excel(writer, sheet_name=name, index=False)
        _format(writer.book)


def _format(book) -> None:
    for sheet in book.worksheets:
        for column in sheet.columns:
            width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(width + 2, 50)
            header = column[0].value
            for cell in column[1:]:
                if header in (HEADERS["unit_price"], HEADERS["total"]):
                    cell.number_format = "#,##0.00"
                elif header == HEADERS["date"]:
                    cell.number_format = "dd/mm/yyyy"

    sheet = book["Por sucursal"]
    chart = BarChart()
    chart.title = "Ventas por sucursal"
    chart.y_axis.title = "Total"
    chart.add_data(Reference(sheet, min_col=3, min_row=1, max_row=sheet.max_row), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=sheet.max_row))
    sheet.add_chart(chart, "E2")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Consolida las planillas de ventas de una carpeta en un solo reporte de Excel.")
    parser.add_argument("input_folder", type=Path, help="carpeta con un archivo .xlsx por sucursal")
    parser.add_argument("-o", "--output", type=Path, default=Path("reporte.xlsx"),
                        help="reporte a generar (por defecto: reporte.xlsx)")
    args = parser.parse_args(argv)

    if not args.input_folder.is_dir():
        print(f"error: {args.input_folder} no es una carpeta", file=sys.stderr)
        return 1
    paths = sorted(
        path for path in args.input_folder.glob("*.xlsx")
        if not path.name.startswith("~$") and path.resolve() != args.output.resolve()
    )
    if not paths:
        print(f"error: no se encontraron archivos .xlsx en {args.input_folder}", file=sys.stderr)
        return 1

    clean, rejected = consolidate(paths)
    if clean.empty:
        print(f"error: no hay filas válidas; {len(rejected)} filas descartadas", file=sys.stderr)
        for item in rejected.itertuples():
            where = item.file if pd.isna(item.excel_row) else f"{item.file} fila {item.excel_row}"
            print(f"  {where}: {item.reason}", file=sys.stderr)
        return 1

    build_report(clean, rejected, args.output)
    print(f"{len(clean)} filas consolidadas de {len(paths)} archivos, "
          f"{len(rejected)} descartadas -> {args.output}")
    return 0


if __name__ == "__main__":
    # On Windows, piped output defaults to the ANSI code page (cp1252) and
    # garbles accents in the Spanish messages; always write UTF-8.
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    sys.exit(main())
