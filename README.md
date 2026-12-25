# openpyxl_rust

[![CI](https://github.com/derens99/openpyxl-rust/actions/workflows/ci.yml/badge.svg)](https://github.com/derens99/openpyxl-rust/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Write Excel workbooks from Python using a Rust engine and an openpyxl-style
API. See [feature support](#features) before migrating an existing workbook.

## Installation

Build a wheel from the checkout with Rust 1.83 or later and uv.

```sh
git clone https://github.com/derens99/openpyxl-rust.git
cd openpyxl-rust
uv build --wheel --python 3.12
uv venv --python 3.12
uv pip install dist/*.whl
```

## Quick Start

```python
from openpyxl_rust import Workbook
from openpyxl_rust.styles import Font, Alignment, Border, Side, PatternFill

wb = Workbook()
ws = wb.active
ws.title = "Sales"

# Write data
ws["A1"] = "Product"
ws["B1"] = "Revenue"
ws["A1"].font = Font(bold=True, size=14)

for i in range(2, 1002):
    ws.cell(row=i, column=1, value=f"Item {i}")
    ws.cell(row=i, column=2, value=i * 99.5)
    ws.cell(row=i, column=2).number_format = "$#,##0.00"

# Batch append for best performance
ws2 = wb.create_sheet("Batch")
rows = [[r * c for c in range(1, 11)] for r in range(1, 10001)]
ws2.append_rows(rows)

wb.save("report.xlsx")
```

## Features

| Feature | Status |
|---------|--------|
| Strings, numbers, booleans, formulas | Supported |
| Dates and datetimes | Supported |
| Font styling (bold, italic, underline, strikethrough, color, size) | Supported |
| Alignment (horizontal, vertical, wrap, rotation) | Supported |
| Borders (all sides + diagonal) | Supported |
| Pattern fills (solid, gray variants) | Supported |
| Number formats | Supported |
| Multiple worksheets | Supported |
| Column widths and row heights | Supported |
| Freeze panes | Supported |
| Merged cells | Supported |
| Hyperlinks | Supported |
| Comments/Notes | Supported |
| Images (PNG, JPEG) | Supported |
| Data validation | Supported |
| Conditional formatting | Supported |
| Auto-filter | Supported |
| Sheet protection | Supported |
| Page setup and print options | Supported |
| Named ranges | Supported |
| Row/column insert and delete | Supported |
| iter_rows / iter_cols / dimensions | Supported |
| Batch row append (append_rows) | Supported |
| Save to file or BytesIO | Supported |
| Load workbook (data only) | Supported |
| Tables / ListObjects | Supported |
| Charts (Bar, Line, Pie, Area, Scatter, etc.) | Supported |
| Gradient fills | Not supported |
| Named styles | Not supported |
| VBA macros | Not supported |
| Load with formatting | Not supported |

## Performance

One run of the [benchmark](benchmarks/bench_vs_openpyxl.py) on Apple Silicon
with Python 3.12, openpyxl 3.1.5 and a local 1.1.0 release wheel produced
the following results. The numbers include saving the workbook. The Rust
writer produced larger files in all four cases. Timings vary by machine,
library version and workbook structure.

| Workload | openpyxl | Rust writer | Speedup |
| --- | ---: | ---: | ---: |
| 100,000 rows × 10 columns | 7.68 s | 3.20 s | 2.4× |
| Batch append, 100,000 rows × 10 columns | 7.27 s | 2.09 s | 3.5× |
| 10,000 formatted rows | 0.38 s | 0.15 s | 2.5× |
| Five sheets of 20,000 rows | 2.27 s | 0.53 s | 4.3× |

Reproduce the comparison from a fresh checkout after building the wheel.

```sh
uv run --isolated --no-project --python 3.12 --with dist/*.whl --with openpyxl==3.1.5 python benchmarks/bench_vs_openpyxl.py
```

## How It Works

Python classes (`Workbook`, `Worksheet`, `Cell`) mirror openpyxl's API. Rust is the sole data store — Python `Cell` is a thin proxy that reads/writes through PyO3 FFI. At save time, the Rust engine (`rust_xlsxwriter`) writes the .xlsx file directly. Reading uses `calamine` for fast parsing.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for development setup and guidelines.

## License

MIT
