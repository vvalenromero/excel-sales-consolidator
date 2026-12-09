# Excel Sales Consolidator

**Español** · [English](#english)

Convierte una carpeta de planillas de ventas desordenadas (una por sucursal) en
un solo reporte de Excel limpio, con resúmenes y gráficos, en un comando.

## El problema

Cada sucursal manda su planilla y ninguna se parece a otra:

- una fila de título arriba del encabezado, o ninguna
- columnas con distinto nombre: `Fecha` / `FECHA ` / `Date`, `Producto` / `Artículo` / `Item`
- precios escritos como texto: `$ 1.250,00`, `1250`, `1.250`
- filas vacías, filas duplicadas, valores inválidos (`dos` como cantidad, `31/02/2024` como fecha)

Unirlas a mano lleva horas y es fácil equivocarse.

## El resultado

`reporte.xlsx` con cinco hojas:

| Hoja | Contenido |
| --- | --- |
| Por sucursal | Cantidad y total por sucursal, con gráfico de barras |
| Por producto | Cantidad y total por producto |
| Por mes | Total por mes |
| Datos | Todas las filas válidas, limpias y unificadas |
| Filas descartadas | Cada fila que quedó afuera: archivo, número de fila y motivo |

No se pierde nada sin aviso: si una fila no está en los totales, el reporte dice por qué.

## Vista previa

![Antes: planillas desordenadas](docs/images/01-antes.png)
![Después: un reporte limpio](docs/images/02-despues.png)
![Nada se pierde sin aviso](docs/images/03-descartadas.png)

Las imágenes se generan con datos reales de ejemplo: `python tools/make_gallery.py`.

## Uso

```bash
pip install -r requirements.txt
python generate_sample.py                      # crea sample_data/ con 3 planillas desordenadas
python consolidate.py sample_data -o reporte.xlsx
```

Salida:

```
120 filas consolidadas de 3 archivos, 9 descartadas -> reporte.xlsx
```

## Reglas de limpieza

- **Columnas**: se reconocen sin importar mayúsculas, tildes, espacios ni
  puntuación, en español o inglés. El encabezado puede estar en cualquiera de
  las primeras 10 filas.
- **Números** escritos como texto siguen el formato argentino: `1.250,50` → 1250,5;
  `12,5` → 12,5; `1.234` → 1234.
- **Fechas**: fechas reales de Excel o texto como `dd/mm/aaaa`, `dd-mm-aaaa`,
  `dd/mm/aa` o `aaaa-mm-dd`.
- **Productos**: se quitan espacios de más y se unifican mayúsculas, así
  `  COCA COLA 500ML ` y `coca cola 500ml` cuentan como el mismo producto.
- **Duplicados**: una fila idéntica a una anterior del mismo archivo se descarta
  como `duplicada de la fila N`.
- El nombre de cada archivo es el nombre de la sucursal (`Centro.xlsx` → `Centro`).

## Tests

```bash
python -m pytest
```

---

## English

Turns a folder of messy sales spreadsheets (one per branch) into a single,
clean Excel report with summaries and a chart, in one command. The report and
messages are in Spanish; the code is in English.

**The problem.** Each branch sends its own spreadsheet and none look alike: title
rows above the header, different header names (`Fecha` / `FECHA ` / `Date`),
prices typed as text (`$ 1.250,00`), blank rows, duplicates and invalid values.

**The result.** `reporte.xlsx` with five sheets: totals per branch (with a bar
chart), per product and per month, all valid rows cleaned and merged, and a
*Filas descartadas* (rejected rows) sheet listing every row left out with its
file, Excel row number and reason. Nothing is dropped silently. See the preview
images above (regenerate them with `python tools/make_gallery.py`).

**Usage.**

```bash
pip install -r requirements.txt
python generate_sample.py
python consolidate.py sample_data -o reporte.xlsx
```

**Cleaning rules.** Headers are matched ignoring case, accents, spaces and
punctuation, in Spanish or English, anywhere in the first 10 rows. Text numbers
follow the Argentine format (`1.250,50` → 1250.5). Dates may be real Excel dates
or `dd/mm/yyyy`, `dd-mm-yyyy`, `dd/mm/yy` or `yyyy-mm-dd` text. Products are
trimmed and capitalized. A row identical to an earlier one in the same file is
rejected as a duplicate. Each file name is its branch name.

**Tests.** `python -m pytest`
