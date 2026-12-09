"""Render the portfolio gallery images (Fiverr/Workana) from freshly generated data.

Usage:
    python tools/make_gallery.py [-o OUTPUT_DIR]

Sample data and the report are generated in a temporary folder with the real
generate_sample and consolidate code, so the images always show what the tool
actually produces. Images are 1280x769 px, Fiverr's recommended gig size.
"""
from __future__ import annotations

import argparse
import contextlib
import io
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from matplotlib.patches import Rectangle  # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import generate_sample  # noqa: E402
from consolidate import build_report, consolidate, normalize_column  # noqa: E402

WIDTH, HEIGHT, DPI = 1280, 769, 100
BLUE, TEXT, MUTED = "#1f4e79", "#1f2328", "#57606a"
GRID, HEADER_BG, MESSY_BG, ROW_LABEL_BG = "#c9d1d9", "#e8eef5", "#fff1c2", "#f3f4f6"
RAW_ROWS = 15
MONTHS = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
          "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]


def money(value: float) -> str:
    """402650 -> '$ 402.650'"""
    return "$ " + f"{value:,.0f}".replace(",", ".")


def new_figure(headline: str, subtitle: str):
    figure = plt.figure(figsize=(WIDTH / DPI, HEIGHT / DPI), dpi=DPI, facecolor="white")
    figure.text(0.04, 0.9, headline, fontsize=30, weight="bold", color=BLUE)
    figure.text(0.04, 0.845, subtitle, fontsize=15, color=MUTED)
    return figure


def draw_table(figure, rect, rows, widths, align, fills=None, bold_rows=(0,)):
    """Draw rows (first one is the header) as a grid inside rect (figure coords)."""
    axes = figure.add_axes(rect)
    axes.set_axis_off()
    axes.set_xlim(0, 1)
    axes.set_ylim(0, 1)
    height = 1 / len(rows)
    lefts = [sum(widths[:i]) for i in range(len(widths))]
    for r, row in enumerate(rows):
        bottom = 1 - (r + 1) * height
        for c, value in enumerate(row):
            fill = fills[r][c] if fills else (HEADER_BG if r == 0 else "white")
            axes.add_patch(Rectangle((lefts[c], bottom), widths[c], height, clip_on=False,
                                     facecolor=fill, edgecolor=GRID, linewidth=1))
        for c, value in enumerate(row):  # text after cells, so long text can overflow
            if value == "":
                continue
            x = {"left": lefts[c] + 0.012, "center": lefts[c] + widths[c] / 2,
                 "right": lefts[c] + widths[c] - 0.012}[align[r][c]]
            axes.text(x, bottom + height / 2, value, ha=align[r][c], va="center",
                      fontsize=13, color=TEXT, weight="bold" if r in bold_rows else "normal")


def excel_display(value) -> tuple[str, str]:
    """Text and alignment the way Excel shows a cell: numbers right, text left."""
    if value is None:
        return "", "left"
    if isinstance(value, datetime):
        return f"{value.day}/{value.month}/{value.year}", "right"
    if isinstance(value, (int, float)):
        return f"{value:g}", "right"
    return str(value).replace(" ", "\u00a0"), "left"  # keep padding visible


def render_before(path: Path, centro: Path) -> None:
    workbook = load_workbook(centro)
    raw = [row[:4] for row in workbook.active.iter_rows(max_row=RAW_ROWS, values_only=True)]
    workbook.close()
    header = next(i for i, row in enumerate(raw) if row[0] and normalize_column(row[0]) == "date")

    rows = [["", "A", "B", "C", "D"]]
    align = [["center"] * 5]
    fills = [[ROW_LABEL_BG] * 5]
    for number, row in enumerate(raw, start=1):
        cells = [excel_display(value) for value in row] + [("", "left")] * (4 - len(row))
        messy = [number - 1 > header and isinstance(value, str)
                 and (c != 1 or value != value.strip() or value.isupper() or value.islower())
                 for c, value in enumerate(row)]
        rows.append([str(number)] + [text for text, _ in cells])
        align.append(["center"] + [side for _, side in cells])
        fills.append([ROW_LABEL_BG] + [MESSY_BG if m else "white" for m in messy])

    figure = new_figure("Antes: planillas desordenadas",
                        "En amarillo: fechas y números guardados como texto, mayúsculas y espacios de más")
    draw_table(figure, [0.04, 0.05, 0.92, 0.75], rows, [0.05, 0.22, 0.33, 0.15, 0.25],
               align, fills, bold_rows=())
    figure.savefig(path, dpi=DPI)
    plt.close(figure)


def render_after(path: Path, by_branch: pd.DataFrame, by_month: pd.DataFrame,
                 valid_rows: int, files: int) -> None:
    rows = [["Sucursal", "Cantidad", "Total"]]
    rows += [[b, f"{q:g}", money(t)] for b, q, t in by_branch.itertuples(index=False)]
    rows.append(["Total", f"{by_branch['Cantidad'].sum():g}", money(by_branch["Total"].sum())])
    align = [["left", "right", "right"]] * len(rows)
    fills = [[HEADER_BG] * 3] + [["white"] * 3] * (len(rows) - 2) + [[HEADER_BG] * 3]

    figure = new_figure("Después: un reporte limpio",
                        f"{valid_rows} ventas de {files} planillas, unificadas en un solo Excel")
    draw_table(figure, [0.04, 0.42, 0.38, 0.32], rows, [0.4, 0.25, 0.35], align, fills,
               bold_rows=(0, len(rows) - 1))

    months = [["Mes", "Total"]]
    for month, total in by_month.itertuples(index=False):
        year, number = month.split("-")
        months.append([f"{MONTHS[int(number) - 1]} {year}", money(total)])
    draw_table(figure, [0.04, 0.42 - 0.08 - 0.064 * len(months), 0.38, 0.064 * len(months)],
               months, [0.65, 0.35], [["left", "right"]] * len(months))

    chart = figure.add_axes([0.57, 0.1, 0.39, 0.64])
    bars = chart.bar(by_branch["Sucursal"], by_branch["Total"], color=BLUE, width=0.6)
    chart.bar_label(bars, labels=[money(t) for t in by_branch["Total"]], padding=4, fontsize=12)
    chart.set_title("Ventas por sucursal", fontsize=16, weight="bold", color=TEXT, pad=14)
    chart.yaxis.set_major_formatter(FuncFormatter(lambda value, _: money(value)))
    chart.set_ylim(0, by_branch["Total"].max() * 1.15)
    chart.tick_params(labelsize=12)
    for side in ("top", "right"):
        chart.spines[side].set_visible(False)
    figure.savefig(path, dpi=DPI)
    plt.close(figure)


def render_rejected(path: Path, rejected: pd.DataFrame) -> None:
    rows = [["Archivo", "Fila de Excel", "Motivo"]]
    rows += [[f, "" if pd.isna(r) else str(r), m] for f, r, m in rejected.itertuples(index=False)]
    align = [["left", "right", "left"]] * len(rows)

    figure = new_figure("Nada se pierde sin aviso",
                        f"{len(rejected)} filas quedaron afuera de los totales, cada una con su motivo")
    top = 0.8
    height = min(0.75, 0.065 * len(rows))
    draw_table(figure, [0.04, top - height, 0.92, height], rows, [0.25, 0.2, 0.55], align)
    figure.savefig(path, dpi=DPI)
    plt.close(figure)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Genera las imágenes de la galería del portfolio.")
    parser.add_argument("-o", "--output", type=Path, default=ROOT / "docs" / "images",
                        help="carpeta de salida (por defecto: docs/images)")
    args = parser.parse_args(argv)
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    paths = [output / "01-antes.png", output / "02-despues.png", output / "03-descartadas.png"]

    with tempfile.TemporaryDirectory() as temp, contextlib.chdir(temp):
        with contextlib.redirect_stdout(io.StringIO()):
            generate_sample.main()
        files = sorted(Path("sample_data").glob("*.xlsx"))
        clean, rejected = consolidate(files)
        build_report(clean, rejected, Path("reporte.xlsx"))
        by_branch = pd.read_excel("reporte.xlsx", sheet_name="Por sucursal")
        by_month = pd.read_excel("reporte.xlsx", sheet_name="Por mes")
        rejected_sheet = pd.read_excel("reporte.xlsx", sheet_name="Filas descartadas")

        render_before(paths[0], Path("sample_data") / "Centro.xlsx")
        render_after(paths[1], by_branch, by_month, len(clean), len(files))
        render_rejected(paths[2], rejected_sheet)

    for path in paths:
        print(path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
