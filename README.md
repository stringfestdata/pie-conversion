# Python in Excel conversion via AI 

You are analyzing an Excel workbook that contains Python code in PY() cells and supporting data inputs.

Your tasks:

1. Identify all data inputs used by the Python code:
   - Tables, ranges, or named ranges referenced by PY() cells
   - Any hardcoded datasets or intermediate data used as inputs

2. Extract these data inputs and combine them into one or more CSV files:
   - Preserve column names and data types where possible
   - Use clear, descriptive filenames

3. Identify all PY() cells in the workbook:
   - Extract the Python code from each PY() cell
   - Maintain the exact order in which they appear in the workbook

4. Convert the extracted Python code into a Jupyter Notebook:
   - Each PY() cell becomes a separate notebook cell
   - Preserve execution order
   - Do not merge cells unless necessary

5. Ensure the notebook runs correctly:
   - Add necessary imports at the top if missing
   - Replace Excel references with the corresponding CSV file loads (e.g., pandas.read_csv)

6. Output:
   - A Jupyter Notebook (.ipynb)
   - CSV file(s) containing the extracted input data
   - A brief explanation of any assumptions or transformations made

Be precise and do not omit any data dependencies.
