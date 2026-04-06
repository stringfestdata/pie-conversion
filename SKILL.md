---
name: py-cell-converter
description: "Convert Excel workbooks containing Python-in-Excel PY() cells into standalone Jupyter Notebooks and CSV data files. Use this skill whenever the user has an .xlsx file with PY() formulas and wants to extract the Python code, pull out the data inputs, or convert the workbook into a runnable notebook. Trigger on mentions of 'PY() cells', 'Python in Excel', 'convert workbook to notebook', 'extract Python from Excel', or any request involving .xlsx files that contain embedded Python code — even if the user just says 'turn this spreadsheet into a notebook' or 'get the Python out of this Excel file'."
---

# PY() Cell Converter

This skill extracts Python code and data from Excel workbooks that use Microsoft's Python-in-Excel feature (PY() cells) and converts them into standalone Jupyter Notebooks with accompanying CSV data files.

## Why this matters

Python-in-Excel stores code inside the workbook XML in a proprietary format that references Excel tables via `xl()` calls. These notebooks can't run outside Excel without conversion. This skill bridges that gap — producing a standard `.ipynb` that works anywhere Python runs.

## High-level workflow

1. **Inspect** the workbook structure (sheets, tables, PY() cells)
2. **Extract** the raw Python code from the workbook's XML
3. **Identify and export** all data inputs as CSV files
4. **Build** a Jupyter Notebook that replaces Excel-specific references with `pd.read_csv()` calls
5. **Execute** the notebook end-to-end to verify correctness
6. **Deliver** the `.ipynb` and `.csv` files to the user

## Step 1: Inspect the workbook

Use openpyxl to get an overview of the workbook:

```python
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

wb = openpyxl.load_workbook('workbook.xlsx', data_only=False)
print("Sheets:", wb.sheetnames)

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if isinstance(cell.value, ArrayFormula):
                print(f"  {sheet_name}!{cell.coordinate}: {cell.value.text}")
```

PY() cells appear as `ArrayFormula` objects. The formula text will look like `_xlfn._xlws.PY(index, flags, optional_ref)`. The index maps to the code block in `xl/python.xml`.

Also note which sheets contain raw data tables (headers + rows of values) versus sheets that are purely PY() output. Data sheets are your CSV candidates.

## Step 2: Extract Python code from the workbook XML

The actual Python source lives in `xl/python.xml` inside the `.xlsx` ZIP archive. Extract it:

```python
import zipfile
import xml.etree.ElementTree as ET

with zipfile.ZipFile('workbook.xlsx', 'r') as z:
    with z.open('xl/python.xml') as f:
        tree = ET.parse(f)

root = tree.getroot()
ns = {'py': 'http://schemas.microsoft.com/office/spreadsheetml/2023/python'}

# Initialization code (imports, setup)
init_code = root.find('.//py:initialization/py:code', ns)
if init_code is not None:
    print("=== Initialization ===")
    print(init_code.text)

# PY() cell code blocks, in order
scripts = root.findall('.//py:pythonScript/py:code', ns)
for i, script in enumerate(scripts):
    print(f"\n=== PY Cell {i} ===")
    print(script.text)
```

Key things to capture:
- The **initialization block** contains imports and environment setup. Some of it is Excel-specific (like `import excel` and `excel.set_xl_*` calls) and should be dropped.
- Each **pythonScript** element holds one PY() cell's code, in workbook order.
- XML entities like `&amp;` and `&gt;` are decoded automatically by the XML parser.

## Step 3: Identify and export data inputs

Data inputs are the Excel tables or ranges that PY() cells reference via `xl()` calls. Look for patterns like `xl(%P2%, headers=True)` in the extracted code — each `%P2%` is a parameter placeholder referring to a table or range passed in the formula (visible in the `ArrayFormula.text` from Step 1).

Cross-reference each PY() formula's `ArrayFormula.text` with the sheet data to figure out which table feeds each `xl()` call. For example, `=_xlfn._xlws.PY(1,1,sales[#All])` means PY cell index 1 receives the `sales` table.

Export each data table as a CSV using pandas:

```python
import pandas as pd

# Read the data sheet (only the columns that are part of the table)
df = pd.read_excel('workbook.xlsx', sheet_name='sheet_name')
df = df.dropna(how='all')  # Remove empty trailing rows
df.to_csv('table_name.csv', index=False)
```

Use clear, descriptive filenames that match the table or sheet name. If multiple tables exist on the same sheet, read specific column ranges.

## Step 4: Build the Jupyter Notebook

Construct the notebook as a Python dictionary following nbformat v4:

```python
import json

notebook = {
    "nbformat": 4,
    "nbformat_minor": 5,
    "metadata": {
        "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
        "language_info": {"name": "python", "version": "3.10.0"}
    },
    "cells": []
}
```

Build cells in this order:

1. **Markdown cell** — a title and brief description noting this was converted from an Excel PY() workbook
2. **Imports cell** — take the initialization block, keep standard library imports (pandas, numpy, matplotlib, seaborn, etc.), drop Excel-specific lines (`import excel`, `excel.set_xl_*`)
3. **One code cell per PY() cell** — in the exact order they appear in `xl/python.xml`. Add a comment at the top of each cell noting the original sheet and cell reference (e.g., `# PY Cell 3 — Sheet: sales_analysis, Cell: A10`).

For each cell, apply these transformations:
- Replace `xl(%P2%, headers=True)` with `pd.read_csv('filename.csv')` using the CSV you exported
- Replace `xl(%P2%)` (no headers) with `pd.read_csv('filename.csv', header=None)`
- Decode any remaining XML entities (`&amp;` → `&`, `&gt;` → `>`, `&lt;` → `<`) — the XML parser handles this, but double-check if you're doing string manipulation

Save the notebook:

```python
with open('output.ipynb', 'w') as f:
    json.dump(notebook, f, indent=1)
```

## Step 5: Execute and verify

Run the notebook to confirm every cell executes without errors:

```bash
pip install nbconvert nbclient ipykernel --break-system-packages -q
python3 -m nbconvert --to notebook --execute output.ipynb \
  --output output_executed.ipynb \
  --ExecutePreprocessor.kernel_name=python3
```

After execution, check for errors programmatically:

```python
with open('output_executed.ipynb') as f:
    nb = json.load(f)

errors = []
for i, cell in enumerate(nb['cells']):
    if cell['cell_type'] == 'code':
        for out in cell.get('outputs', []):
            if out.get('output_type') == 'error':
                errors.append((i, out['ename'], out['evalue']))

if errors:
    print("Errors found — fix before delivering:")
    for i, name, val in errors:
        print(f"  Cell {i}: {name}: {val}")
else:
    print("All cells executed successfully.")
```

If errors occur, diagnose and fix (common issues: missing imports, wrong CSV filename, column name mismatches). Then re-execute until clean.

Replace the draft notebook with the executed version so the user gets one with populated outputs.

## Step 6: Deliver

Save the final `.ipynb` and all `.csv` files to the user's workspace folder. Provide a brief summary covering:
- How many PY() cells were converted
- Which data tables were extracted and their dimensions
- Any assumptions made (dropped Excel-only imports, decoded entities, etc.)

## Edge cases to watch for

- **Multiple `xl()` calls in one cell**: A single PY() cell might load multiple tables. Each needs its own CSV and `read_csv()` call.
- **Cells that don't reference data**: Many PY() cells just transform an existing DataFrame (e.g., `sales_df.head()`). These don't need CSV substitution — leave them as-is.
- **Chained dependencies**: PY() cells often build on variables defined in earlier cells. Preserving the original order (from `xl/python.xml`) is critical.
- **Named ranges vs. table references**: The `ArrayFormula.text` might reference `Table1[#All]` (a named table) or `Sheet1!A1:D100` (a range). Both should be exported to CSV.
- **Empty or NaN-padded data**: Excel tables sometimes have trailing empty rows. Always `dropna(how='all')` before saving CSVs.
- **The `xl/python.xml` file might not exist**: If the workbook has no PY() cells, this file won't be in the ZIP. Check for its existence and tell the user the workbook doesn't contain Python-in-Excel code.
