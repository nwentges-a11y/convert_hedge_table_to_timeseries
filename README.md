# Convert Hedge Table To Timeseries

Notebook-first utility for Databricks to convert a hedge Excel table into an output file.

## Current Behavior

- No CLI entrypoint is used. Run through the Python function `run_conversion(...)`.
- Input must be an Excel file (`.xlsx`, `.xlsm`, `.xls`).
- Required input columns are fixed:
  - `instrument`
  - `hedge_volume_mw`
- Coverage parquet files are loaded strictly by year from `start_date` to `end_date`.
- Metadata parquet is loaded and passed through the pipeline.
- Output is currently a cleaned pass-through of `hedge_volume_mw` into the output series name.
- Output can be written as CSV, Excel, or both.
- Optional instrument mapping CSV can be written.

## Important Notes

- `input_table` is required.
- `input_dir` currently exists only for compatibility and is not used by the current flow.
- Dates must be parseable (`YYYY-MM-DD`) and `end_date >= start_date`.

## Databricks Notebook Usage

### 1) Python magic (optional)

```python
%python
```

### 2) Import and run

```python
from pathlib import Path
from convert_hedge_table_to_timeseries import run_conversion

result = run_conversion(
	input_table=Path("/Volumes/catalog/schema/volume/input/your_input_file.xlsx")
)

print(result["output_paths"])
print(result["rows_written"])
print(result["all_products_matched"])
print(result["unmatched_products"])
```

### 3) Example with explicit paths and options

```python
from pathlib import Path
from convert_hedge_table_to_timeseries import run_conversion

result = run_conversion(
	input_table=Path("/Volumes/catalog/schema/volume/input/your_input_file.xlsx"),
	output_file=Path("output_hedge_timeseries.csv"),
	output_dir=Path("/Volumes/catalog/schema/volume/output"),
	coverage_data_dir=Path("/Volumes/catalog/schema/volume/coverage"),
	metadata_parquet=Path("/Volumes/catalog/schema/volume/coverage/hedge_instruments_metadata.parquet"),
	start_date="2021-01-01",
	end_date="2021-12-31",
	series_name="hege_mw",
	write_instrument_mapping=True,
	write_both_formats=False,
)

print(result["output_paths"])
print(result["mapping_path"])
```

## Output Naming

If `output_file` is not provided, a name is auto-generated like:

- `output_hedge_timeseries_h_20210101_to_20211231_YYYYMMDD_HHMMSS.csv`

If start/end dates are missing or invalid, `full_period` is used in that token.

## Function Signature

```python
run_conversion(
	input_table: Path | None = None,
	output_file: Path | None = None,
	input_dir: Path = HARD_INPUT_DIR,
	output_dir: Path = HARD_OUTPUT_DIR,
	sheet: str = DEFAULT_SHEET_NAME,
	coverage_data_dir: Path = HARD_COVERAGE_DATA_DIR,
	metadata_parquet: Path = HARD_METADATA_PATH,
	start_date: str | None = DEFAULT_OUTPUT_START_DATE,
	end_date: str | None = DEFAULT_OUTPUT_END_DATE,
	series_name: str = DEFAULT_SERIES_NAME,
	output_sheet: str = DEFAULT_OUTPUT_SHEET_NAME,
	write_instrument_mapping: bool = False,
	mapping_file: Path | None = None,
	write_both_formats: bool = False,
) -> dict[str, object]
```

## Returned Result Keys

- `input_table`
- `output_paths`
- `mapping_path`
- `instrument_col`
- `value_col`
- `series_name`
- `output_frequency`
- `rows_written`
- `timeseries`
- `instrument_mapping`
- `all_products_matched`
- `unmatched_products`

## Databricks Step-By-Step (Current Script)

Use this section for the current code version where settings are hardcoded at the top of `convert_hedge_table_to_timeseries.py` and `run_conversion()` is called without arguments.

### 1) Put the script in Databricks workspace or Repo

- Option A: store `convert_hedge_table_to_timeseries.py` inside a Databricks Repo.
- Option B: upload the file into Workspace files.

### 2) Open a Databricks notebook and use Python

Cell 1:

```python
%python
```

### 3) Install dependencies in notebook cluster (if needed)

Cell 2:

```python
%pip install pandas openpyxl pyarrow
```

If you installed packages in the same session, restart Python:

Cell 3:

```python
dbutils.library.restartPython()
```

### 4) Load the script with Databricks magic

Use one of these forms depending on location:

Cell 4 (Workspace path example):

```python
%run /Workspace/Users/<your-user>/path/to/convert_hedge_table_to_timeseries
```

Cell 4 (Repo path example):

```python
%run /Repos/<your-user>/<repo-name>/convert_hedge_table_to_timeseries
```

Notes:

- Use the path without `.py` in `%run`.
- If path resolution fails, open the file in Databricks and copy its full workspace path.

### 5) Set/verify top constants in the Python file

In `convert_hedge_table_to_timeseries.py`, verify at least these constants:

- `HARD_INPUT_DIR`
- `HARD_OUTPUT_DIR`
- `HARD_COVERAGE_DATA_DIR`
- `HARD_METADATA_PATH`
- `HARD_INPUT_TABLE`
- `DEFAULT_OUTPUT_START_DATE`
- `DEFAULT_OUTPUT_END_DATE`
- `HARD_WRITE_CSV`
- `HARD_WRITE_EXCEL`

Typical Databricks Volume style values:

```python
HARD_INPUT_DIR = Path("/Volumes/catalog/schema/volume/input")
HARD_OUTPUT_DIR = Path("/Volumes/catalog/schema/volume/output")
HARD_COVERAGE_DATA_DIR = Path("/Volumes/catalog/schema/volume/hedging")
HARD_METADATA_PATH = Path("/Volumes/catalog/schema/volume/hedging/hedge_instruments_metadata.parquet")
```

### 6) Run conversion from notebook

Cell 5:

```python
result = run_conversion()
print("Output paths:", result["output_paths"])
print("Rows written:", result["rows_written"])
print("Unmatched products:", result["unmatched_products"])
```

### 7) Preview output data

Cell 6:

```python
display(result["timeseries"].head(20))
```

### 8) Useful Databricks magics and commands

- Force Python cell:

```python
%python
```

- Run another notebook or Python workspace file:

```python
%run /Workspace/.../file_or_notebook
```

- Install packages:

```python
%pip install <package-name>
```

- List files in a Volume folder:

```python
display(dbutils.fs.ls("/Volumes/catalog/schema/volume/output"))
```

### 9) Common errors and fixes

- `Worksheet named ... not found`
	- Fix `DEFAULT_SHEET_NAME` to match the exact Excel tab name.
- `Missing hardcoded instrument/value column`
	- Verify `HARD_INSTRUMENT_COLUMN` and `HARD_VALUE_COLUMN` against input file columns.
- `Missing yearly coverage parquet file(s)`
	- Ensure one file exists per year in selected date range, named `hedge_instruments_coverage_YYYY.parquet`.
- `No mapped hedge instruments were found in coverage columns`
	- Check that input instrument labels can be matched to metadata `name` and remapped coverage IDs.