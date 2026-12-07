"""Create messy sample spreadsheets in sample_data/ to demo the consolidator.

The files imitate what clients usually send: a title row above the header,
different header names per branch, prices typed as text, blank rows,
duplicated rows and a few invalid values.
"""
import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

PRODUCTS = {"Coca Cola 500ml": 1250, "Alfajor triple": 900, "Agua mineral 1.5L": 1100,
            "Papas fritas 150g": 2300, "Cerveza lata 473ml": 1800}

# branch name -> (header as that branch writes it, has a title row above the header)
BRANCHES = {
    "Centro": (["Fecha", "Producto", "Cantidad", "Precio Unitario"], True),
    "Norte": (["FECHA ", "Artículo", "Cant.", "Precio"], False),
    "Puerto": (["Date", "Item", "Qty", "Unit price"], False),
}
START = datetime(2024, 3, 1)
ROWS_PER_BRANCH = 40


def argentine_money(amount: float) -> str:
    """1250 -> '$ 1.250,00'"""
    us_style = f"{amount:,.2f}"
    return "$ " + us_style.translate(str.maketrans(",.", ".,"))


def messy_row(rng: random.Random) -> list:
    product, price = rng.choice(list(PRODUCTS.items()))
    day = START + timedelta(days=rng.randrange(90))
    quantity = rng.randint(1, 12)
    style = rng.random()
    if style < 0.3:   # date and price typed as text
        return [day.strftime("%d/%m/%Y"), product.lower(), quantity, argentine_money(price)]
    if style < 0.5:   # extra spaces, upper case, numbers as text
        return [day, f"  {product.upper()} ", str(quantity), str(price)]
    return [day, product, quantity, price]


def main() -> None:
    rng = random.Random(42)  # fixed seed: same files on every run
    folder = Path("sample_data")
    folder.mkdir(exist_ok=True)
    for branch, (header, has_title) in BRANCHES.items():
        rows = [messy_row(rng) for _ in range(ROWS_PER_BRANCH)]
        workbook = Workbook()
        sheet = workbook.active
        if has_title:
            sheet.append([f"Ventas sucursal {branch} - 1er trimestre"])
            sheet.append([])
        sheet.append(header)
        for row in rows:
            sheet.append(row)
        sheet.append([])                                     # blank row
        sheet.append([START, "Alfajor triple", "dos", 900])  # invalid quantity
        sheet.append(["31/02/2024", "Coca Cola 500ml", 3, 1250])  # invalid date
        sheet.append(rows[-3])                               # duplicated row
        workbook.save(folder / f"{branch}.xlsx")
    print(f"Archivos de ejemplo generados en {folder}/")


if __name__ == "__main__":
    main()
