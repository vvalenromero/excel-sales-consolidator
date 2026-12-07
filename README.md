# Excel Sales Consolidator

Turns a folder of messy sales spreadsheets (one per branch) into a single,
clean Excel report with summaries and a chart — in one command.

## The problem

Each branch sends its own spreadsheet, and none of them look alike:

- a title row above the header, or no title at all
- different header names: `Fecha` / `FECHA ` / `Date`, `Producto` / `Artículo` / `Item`
- prices typed as text: `$ 1.250,00`, `1250`, `1.250`
- blank rows, duplicated rows, invalid values (`dos` as a quantity, `31/02/2024` as a date)

Merging them by hand takes hours and is easy to get wrong.

## The result

`report.xlsx` with five sheets:

| Sheet | Content |
| --- | --- |
| By branch | Quantity and revenue per branch, with a bar chart |
| By product | Quantity and revenue per product |
| By month | Revenue per month |
| Data | Every valid row, cleaned and consolidated |
| Rejected rows | Every row that was left out: file, Excel row number and reason |

Nothing is dropped silently: if a row is not in the totals, the report says why.

## Usage

```bash
pip install -r requirements.txt
python generate_sample.py                      # creates sample_data/ with 3 messy files
python consolidate.py sample_data -o report.xlsx
```

Output:

```
120 rows consolidated from 3 files, 9 rejected -> report.xlsx
```

## Cleaning rules

- **Headers** are matched ignoring case, accents, spaces and punctuation, in
  Spanish or English. The header may be anywhere in the first 10 rows.
- **Numbers** in text follow the Argentine format: `1.250,50` → 1250.5,
  `12,5` → 12.5, `1.234` → 1234.
- **Dates** may be real Excel dates or text as `dd/mm/yyyy`, `dd-mm-yyyy`,
  `dd/mm/yy` or `yyyy-mm-dd`.
- **Products** are trimmed and capitalized so `  COCA COLA 500ML ` and
  `coca cola 500ml` count as the same product.
- **Duplicates**: a row identical to an earlier one in the same file is
  rejected as `duplicate of row N`.
- Each file name is its branch name (`Centro.xlsx` → `Centro`).

## Tests

```bash
python -m pytest
```
