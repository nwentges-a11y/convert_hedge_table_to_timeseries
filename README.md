# Convert Hedge Table To Timeseries

Notebook-first utility for Databricks to convert a hedge Excel table into an output file.

## Current Behavior

- No CLI argument parser is used. The script runs from the top-level configuration constants in `convert_hedge_table_to_timeseries.py`.
- `run_conversion()` takes no runtime arguments. Change the `HARD_*` and `DEFAULT_*` constants in the script before running.
- Input must be an Excel file (`.xlsx`, `.xlsm`, `.xls`).
- The `Data` folder must contain exactly one input Excel file when running the script locally.
- Required input columns are fixed:
	- `instrument`
	- `hedge_volume_mw`
- Coverage parquet files are loaded strictly by year from `start_date` to `end_date`.
- Metadata parquet is used to map input labels to source instruments and then remap those instruments into the target period.
- Day, weekend, and holiday products use special remap logic.
- Remaining zero days can be filled by the late fallback logic after the main mapping finishes.
- Output can be written as CSV, Excel, or both.
- Optional instrument mapping CSV can be written.
- German holiday calendar CSV (nationwide + regional, 2021-2031) is written by default.

## Important Notes

- Dates must be parseable (`YYYY-MM-DD`) and `end_date >= start_date`.
- Local execution expects the hard-coded paths in `convert_hedge_table_to_timeseries.py` to be valid.
- The script writes output files into `HARD_OUTPUT_DIR` and writes the mapping file when `HARD_WRITE_INSTRUMENT_MAPPING = True`.

## Local Setup

### Virtual Environment

Use the project-local virtual environment.

PowerShell from the project root:

```powershell
.\.venv\Scripts\Activate.ps1
```

If `pip.exe` is broken because the venv was moved, use `python -m pip` instead of `pip`:

```powershell
.\.venv\Scripts\python.exe -m pip install --upgrade pip
```

### Requirements

Install the required packages:

```powershell
.\.venv\Scripts\python.exe -m pip install pandas openpyxl pyarrow holidays
```

The repository also contains a minimal requirements file:

```text
requirements.txt
```

Install from that file if preferred:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Local Run Commands

Run the converter from the project root:

```powershell
python convert_hedge_table_to_timeseries.py
```

If `python` is not on `PATH`, use the project venv explicitly:

```powershell
.\.venv\Scripts\python.exe convert_hedge_table_to_timeseries.py
```

Important local rule:

- `Data` must contain exactly one Excel input file when the converter runs.
- Existing output `.xlsx` files in `Data` can cause the one-file input guard to fail if they are left there.
- If needed, move old output workbooks into `Data\archiv` before running again.

## Local Test Commands

Run all tests from the project root:

```powershell
python -m unittest discover -s tests -v
```

If `python` is not on `PATH`:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Run only the regression file:

```powershell
python -m unittest tests.test_convert_hedge_table_to_timeseries -v
```

Or with the venv path:

```powershell
.\.venv\Scripts\python.exe -m unittest tests.test_convert_hedge_table_to_timeseries -v
```

## Holiday Calendar

Holiday logic is implemented in:

```text
build_holiday_calendar.py
```

### Holiday Source

Holiday dates can come from three sources:

- `csv`: loaded from an existing local CSV file
- `library`: generated from the installed Python `holidays` package
- `rules`: generated from the built-in fallback rules in `build_holiday_calendar.py`

The active source is returned by `run_conversion()` as:

- `holiday_calendar_source`

The selected holiday country is returned as:

- `holiday_calendar_country`

### Current Country Support

The holiday interface is country-aware, but only Germany is supported right now:

- `HARD_HOLIDAY_COUNTRY = "DE"`

Any other country code currently raises a clear error.

### CSV-First Behavior

The converter supports two holiday input modes:

- `HARD_USE_HOLIDAY_CSV_FIRST = True`
	- read the local holiday CSV first
	- if the file is missing or invalid, rebuild from code/package
- `HARD_USE_HOLIDAY_CSV_FIRST = False`
	- ignore the CSV as input
	- always build holidays from the package or fallback rules

Even when CSV-first is disabled, the converter can still write the holiday CSV as an output artifact if `HARD_WRITE_HOLIDAY_CALENDAR = True`.

### Holiday CSV Path

The holiday CSV path is built from:

- `HARD_HOLIDAY_CALENDAR_DIR`
- `HARD_HOLIDAY_CALENDAR_FILE`

In the current local setup, this resolves to a path like:

```text
C:\Users\nwent\OneDrive\Arbeit\Projects\Convert_hedge_table_to_timeseries\utils\data\german_public_holidays_2021_2031.csv
```

### Build The Holiday CSV Separately

Short version:

```powershell
.\.venv\Scripts\python.exe build_holiday_calendar.py
```

This writes the default holiday file for:

- country: `DE`
- years: `2021` to `2031`
- `include_regional=True`
- output folder: `utils\data`

Explicit version:

To create or refresh the holiday CSV without running the full conversion, use:

```powershell
.\.venv\Scripts\python.exe -c "from pathlib import Path; from build_holiday_calendar import write_holiday_calendar_csv; p=write_holiday_calendar_csv(output_dir=Path(r'C:\Users\nwent\OneDrive\Arbeit\Projects\Convert_hedge_table_to_timeseries\utils\data'), file_name=Path('german_public_holidays_2021_2031.csv'), country_code='DE', start_year=2021, end_year=2031, include_regional=True); print(p)"
```

### Overwrite Behavior

Writing the holiday CSV uses the exact file path you pass in. If the file already exists, it is overwritten.

If you want to keep the old file, use another file name, for example:

```text
german_public_holidays_2021_2031_v2.csv
```

### Holiday Package

The preferred source for correct official dates is the Python package:

```text
holidays
```

It is used inside `build_holiday_calendar.py` to build:

- national German holidays
- German subdivision/state holidays

If the package is not available, the script falls back to the internal rule-based implementation.

## Databricks Notebook Usage

### Databricks Constraints

The current code can run in Databricks, but the following conditions matter:

- `convert_hedge_table_to_timeseries.py` and `build_holiday_calendar.py` should stay in the same folder.
- All local Windows paths in the configuration block must be replaced with Databricks paths.
- The cluster should have `pandas`, `openpyxl`, `pyarrow`, and `holidays` installed.
- If `HARD_USE_HOLIDAY_CSV_FIRST = True`, the holiday CSV path must also point to a valid Databricks-accessible location.

If `holidays` is not installed on the cluster, holiday generation still works, but it falls back to the built-in rules and the holiday source becomes `rules`.

### 1) Edit The Configuration Block

Before running in Databricks, update the constants in `convert_hedge_table_to_timeseries.py`.

Typical values to change:

- `HARD_INPUT_DIR`
- `HARD_OUTPUT_DIR`
- `HARD_HOLIDAY_CALENDAR_DIR`
- `HARD_COVERAGE_DATA_DIR`
- `HARD_METADATA_PATH`
- `DEFAULT_OUTPUT_START_DATE`
- `DEFAULT_OUTPUT_END_DATE`
- `HARD_WRITE_CSV`
- `HARD_WRITE_EXCEL`

Example Databricks-style paths:

```python
HARD_INPUT_DIR = Path("/Volumes/catalog/schema/volume/input")
HARD_OUTPUT_DIR = Path("/Volumes/catalog/schema/volume/output")
HARD_HOLIDAY_CALENDAR_DIR = Path("/Volumes/catalog/schema/volume/hedging")
HARD_COVERAGE_DATA_DIR = Path("/Volumes/catalog/schema/volume/hedging")
HARD_METADATA_PATH = Path("/Volumes/catalog/schema/volume/hedging/hedge_instruments_metadata.parquet")
DEFAULT_OUTPUT_START_DATE = "2024-01-01"
DEFAULT_OUTPUT_END_DATE = "2024-12-31"
```

### 2) Python magic (optional)

```python
%python
```

### 3) Import and run

```python
from convert_hedge_table_to_timeseries import run_conversion

result = run_conversion()

print(result["output_paths"])
print(result["rows_written"])
print(result["all_products_matched"])
print(result["unmatched_products"])
print(result["debug_summary"])
```

### 4) Databricks Run Rules

The Databricks run behavior is the same as local behavior:

- the script reads the configured input directory
- it expects exactly one Excel input file in that directory
- it writes output files to the configured output directory
- it optionally writes the instrument mapping CSV and holiday CSV

So in Databricks you do not pass `input_table=...` into `run_conversion()`.
You change the configuration constants first, then call:

```python
from convert_hedge_table_to_timeseries import run_conversion

result = run_conversion()
```

### 5) Holiday Behavior In Databricks

Recommended settings in Databricks:

- set `HARD_HOLIDAY_COUNTRY = "DE"`
- set `HARD_INCLUDE_REGIONAL_HOLIDAYS = True` if regional holidays should be considered
- use `HARD_USE_HOLIDAY_CSV_FIRST = False` unless you intentionally maintain a holiday CSV in a Databricks Volume

Why `False` is simpler:

- the converter builds holidays directly from the installed `holidays` package
- no separate holiday CSV input path is required
- fewer path and file synchronization issues

If you want CSV-first in Databricks, point `HARD_HOLIDAY_CALENDAR_DIR` to a valid Volume path such as:

```python
HARD_HOLIDAY_CALENDAR_DIR = Path("/Volumes/catalog/schema/volume/hedging")
```

### 6) Package Installation In Databricks

Install all required packages in the notebook cluster:

```python
%pip install pandas openpyxl pyarrow holidays
```

Then restart Python:

```python
dbutils.library.restartPython()
```

### 7) Running Tests In Databricks Or A Remote Environment

If the repository is available in the remote environment and the working directory is the project root, run:

```python
%sh python -m unittest discover -s tests -v
```

If you must use the project venv path locally or on a remote Windows host:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

### 8) File Placement In Databricks

For the current implementation, keep these files together:

- `convert_hedge_table_to_timeseries.py`
- `build_holiday_calendar.py`

Best option:

- store both files in the same Databricks Repo folder

This matters because the converter loads the holiday builder from the sibling file.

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
- `holiday_calendar_path`
- `instrument_col`
- `value_col`
- `series_name`
- `output_frequency`
- `rows_written`
- `timeseries`
- `instrument_mapping`
- `all_products_matched`
- `unmatched_products`
- `debug_summary`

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
%pip install pandas openpyxl pyarrow holidays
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
- Keep `build_holiday_calendar.py` in the same folder as `convert_hedge_table_to_timeseries.py`.

### 5) Set/verify top constants in the Python file

In `convert_hedge_table_to_timeseries.py`, verify at least these constants:

- `HARD_INPUT_DIR`
- `HARD_OUTPUT_DIR`
- `HARD_COVERAGE_DATA_DIR`
- `HARD_METADATA_PATH`
- `HARD_HOLIDAY_CALENDAR_DIR`
- `HARD_HOLIDAY_COUNTRY`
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
HARD_HOLIDAY_CALENDAR_DIR = Path("/Volumes/catalog/schema/volume/hedging")
```

### 6) Run conversion from notebook

Cell 5:

```python
result = run_conversion()
print("Output paths:", result["output_paths"])
print("Rows written:", result["rows_written"])
print("Unmatched products:", result["unmatched_products"])
print("Holiday source:", result["holiday_calendar_source"])
print("Holiday country:", result["holiday_calendar_country"])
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
- `Could not load holiday module from ...`
	- Keep `build_holiday_calendar.py` in the same folder as `convert_hedge_table_to_timeseries.py`.
- `Unsupported holiday country code`
	- Only `DE` is supported right now.
- Holiday source unexpectedly `rules`
	- Install the `holidays` package on the cluster so the builder can use the official holiday library.