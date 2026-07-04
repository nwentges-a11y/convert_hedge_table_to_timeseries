"""Create a power hedge time series from a forward product table.

The hedge table can contain products like Jan28Base / Jan28Peak and also
friendly aliases like "Januar Base 2028". Product matching is resolved with
the metadata parquet.
"""

from __future__ import annotations

from pathlib import Path
from datetime import datetime
from io import BytesIO

import pandas as pd

# =============================
# Top-level configuration block
# =============================
# Edit only these constants to control runtime behavior.
# After changing values, run:
#   python convert_hedge_table_to_timeseries.py

# Input and output folders used by this script.
# - HARD_INPUT_DIR: folder containing the hedge input Excel file.
# - HARD_OUTPUT_DIR: folder where output files are written.
HARD_INPUT_DIR = Path("Data")
HARD_OUTPUT_DIR = Path("Data")

# Coverage and metadata source.
# - HARD_COVERAGE_DATA_DIR must contain yearly files named like:
#     hedge_instruments_coverage_2021.parquet
# - HARD_METADATA_PATH must point to:
#     hedge_instruments_metadata.parquet
HARD_COVERAGE_DATA_DIR = Path(r"C:\Users\nwent\OneDrive\Arbeit\Projects\Hedging\utils\data")
HARD_METADATA_PATH = Path(r"C:\Users\nwent\OneDrive\Arbeit\Projects\Hedging\utils\data\hedge_instruments_metadata.parquet")

# Optional Databricks alternatives (keep commented unless switching environment).
#HARD_INPUT_DIR = Path("/Volumes/catalog/schema/volume/input")
#HARD_OUTPUT_DIR = Path("/Volumes/catalog/schema/volume/output")
#HARD_COVERAGE_DATA_DIR = Path("/Volumes/catalog/schema/volume/hedging")
#HARD_METADATA_PATH = Path("/Volumes/catalog/schema/volume/hedging/hedge_instruments_metadata.parquet")

# Input file handling:
# The script auto-selects the single Excel file in HARD_INPUT_DIR.
# If there are 0 or more than 1 Excel files, it raises a clear error.

# Output period used for coverage loading and filename token.
# Required format: YYYY-MM-DD
# Important: both values must be set and parseable.
DEFAULT_OUTPUT_START_DATE: str | None = "2023-01-01"
DEFAULT_OUTPUT_END_DATE: str | None = "2023-12-31"

# Output metadata labels used in output naming and return payload.
HARD_OUTPUT_FREQUENCY_LABEL = "hourly"
HARD_OUTPUT_FILENAME_TOKEN = "h"

# Output format switches.
# - HARD_WRITE_CSV = True: write CSV output
# - HARD_WRITE_EXCEL = True: write XLSX output
# At least one must be True.
HARD_WRITE_CSV = False
HARD_WRITE_EXCEL = True

# Input schema and output sheet/series names.
# These must match your input file structure.
DEFAULT_SHEET_NAME = "hedge_ratios"
DEFAULT_SERIES_NAME = "hege_mw"
DEFAULT_OUTPUT_SHEET_NAME = "hourly profile"
HARD_INSTRUMENT_COLUMN = "instrument"
HARD_VALUE_COLUMN = "hedge_volume_mw"

# Optional output naming and mapping export settings.
# - HARD_OUTPUT_FILE = None: auto-generate filename
#   Set Path("my_output.xlsx") or Path("my_output.csv") for fixed base name.
# - HARD_WRITE_INSTRUMENT_MAPPING = True: writes mapping CSV
# - HARD_MAPPING_FILE = None: auto-name mapping file
#   Set Path("my_mapping.csv") to force a specific mapping filename.
HARD_OUTPUT_FILE: Path | None = None
HARD_WRITE_INSTRUMENT_MAPPING = False
HARD_MAPPING_FILE: Path | None = None



# Databricks notebook quick start:
# 1) In a Python notebook cell (or a cell starting with %python), run:
#    from pathlib import Path
#    from convert_hedge_table_to_timeseries import run_conversion
# 2) Execute conversion:
#    result = run_conversion()
# 3) Inspect result paths:
#    print(result["output_paths"])
#    print(result["mapping_path"])


def _read_hedge_table(path: Path, sheet_name: str | None) -> pd.DataFrame:
    """Read hedge input from Excel, optionally from a specific sheet."""
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        if sheet_name:
            return pd.read_excel(path, sheet_name=sheet_name)
        return pd.read_excel(path)
    raise ValueError(f"Unsupported hedge table format: {path.suffix}. Expected an Excel file.")


def _resolve_single_input_excel(input_dir: Path) -> Path:
    """Return the only Excel file in input_dir, otherwise raise a clear error."""
    excel_files = sorted(
        [p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".xlsm", ".xls"}]
    )
    if not excel_files:
        raise FileNotFoundError(
            f"No Excel file found in input directory: {input_dir}. "
            "Put exactly one .xlsx/.xlsm/.xls file there."
        )
    if len(excel_files) > 1:
        names = ", ".join(p.name for p in excel_files)
        raise ValueError(
            f"Found multiple Excel files in input directory: {input_dir}. "
            f"Keep exactly one file. Found: {names}"
        )
    return excel_files[0]


def _read_coverage_for_period(
    coverage_data_dir: Path,
    start_date: str | None,
    end_date: str | None,
) -> pd.DataFrame:
    """Read required yearly coverage parquet files for the selected date range."""
    if not start_date or not end_date:
        raise ValueError("--start-date and --end-date are required to load yearly coverage files.")

    start, end = pd.to_datetime([start_date, end_date], errors="coerce")
    if pd.isna(start) or pd.isna(end):
        raise ValueError("Could not parse --start-date/--end-date.")
    if end < start:
        raise ValueError("--end-date must be on or after --start-date.")

    year_paths = {
        year: coverage_data_dir / f"hedge_instruments_coverage_{year}.parquet"
        for year in range(start.year, end.year + 1)
    }
    missing_years = [year for year, path in year_paths.items() if not path.exists()]

    if missing_years:
        missing = ", ".join(str(y) for y in missing_years)
        raise FileNotFoundError(
            "Missing yearly coverage parquet file(s): "
            f"{missing}. Expected files named like "
            "'hedge_instruments_coverage_2028.parquet'."
        )

    frames = [pd.read_parquet(path) for path in year_paths.values()]
    coverage = pd.concat(frames, ignore_index=True)
    if "datetime" not in coverage.columns:
        return coverage
    return coverage.drop_duplicates(subset=["datetime"]).sort_values("datetime")


def _remap_instrument_ids_to_target_period(
    instrument_ids: pd.Series,
    metadata: pd.DataFrame,
    start_date: str | None,
    end_date: str | None,
) -> tuple[pd.Series, list[str]]:
    """Map source instrument IDs to equivalent IDs inside the requested date window.

    Returns the mapped IDs and a list of source IDs that could not be matched.
    This helper is currently kept for reference and can be re-enabled if remapping
    is needed again.
    """
    if not start_date or not end_date:
        return instrument_ids, []

    target_start = pd.to_datetime(start_date, errors="coerce")
    target_end = pd.to_datetime(end_date, errors="coerce")
    if pd.isna(target_start) or pd.isna(target_end):
        return instrument_ids, []
    target_start_norm = target_start.normalize()
    target_end_norm = target_end.normalize()

    meta = metadata.copy()
    meta["start_date"] = pd.to_datetime(meta["start_date"], errors="coerce")
    meta["end_date"] = pd.to_datetime(meta["end_date"], errors="coerce")
    meta = meta.dropna(subset=["start_date", "end_date", "instrument_id"])
    meta_start_norm = meta["start_date"].dt.normalize()
    meta_end_norm = meta["end_date"].dt.normalize()
    meta_idx = meta.set_index("instrument_id")

    valid_ids = [iid for iid in instrument_ids.unique() if iid in meta_idx.index]
    unmatched_ids = [str(iid) for iid in instrument_ids.unique() if iid not in meta_idx.index]
    if not valid_ids:
        return instrument_ids, sorted(set(unmatched_ids))

    source_base_year = int(min(meta_idx.loc[iid, "start_date"].year for iid in valid_ids))
    target_base_year = int(target_start.year)

    remap: dict[str, str] = {}
    for source_id in valid_ids:
        src = meta_idx.loc[source_id]
        src_start = pd.to_datetime(src["start_date"], errors="coerce")
        src_end = pd.to_datetime(src["end_date"], errors="coerce")
        if pd.isna(src_start) or pd.isna(src_end):
            remap[source_id] = source_id
            unmatched_ids.append(str(source_id))
            continue

        year_shift = int(src_start.year - source_base_year)
        target_year = target_base_year + year_shift
        start_delta = target_year - int(src_start.year)
        end_delta = target_year - int(src_end.year)
        mapped_start = (src_start + pd.DateOffset(years=start_delta)).normalize()
        mapped_end = (src_end + pd.DateOffset(years=end_delta)).normalize()

        same_product_mask = (
            (meta["product_type"] == src["product_type"])
            & (meta["load_type"] == src["load_type"])
            & (meta["region"] == src["region"])
            & (meta["market"] == src["market"])
            & (meta["currency"] == src["currency"])
            & (meta["underlying"] == src["underlying"])
        )

        candidates = meta[
            same_product_mask
            & (meta_start_norm == mapped_start)
            & (meta_end_norm == mapped_end)
        ]

        if candidates.empty:
            # Fallback: same product characteristics, inside requested target window.
            candidates = meta[
                same_product_mask
                & (meta["start_date"] >= target_start_norm)
                & (meta["end_date"] <= target_end_norm)
                & (meta["start_date"].dt.month == src_start.month)
                & (meta["start_date"].dt.day == src_start.day)
            ]

        remap[source_id] = (
            str(candidates.iloc[0]["instrument_id"])
            if not candidates.empty
            else source_id
        )
        if candidates.empty:
            unmatched_ids.append(str(source_id))

    mapped_ids = instrument_ids.map(lambda x: remap.get(x, x))
    return mapped_ids, sorted(set(unmatched_ids))



def build_timeseries_from_forwards(
    hedge_table: pd.DataFrame,
    coverage: pd.DataFrame,
    metadata: pd.DataFrame,
    instrument_col: str,
    value_col: str,
    start_date: str | None,
    end_date: str | None,
    output_series_name: str,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Build an hourly timeseries by applying hedge volumes to coverage profiles."""
    work = hedge_table[[instrument_col, value_col]].copy()
    work[value_col] = pd.to_numeric(work[value_col], errors="coerce")
    work = work.dropna(subset=[instrument_col, value_col])
    if work.empty:
        raise ValueError("No valid rows in hedge table after cleaning.")

    # Step 1: Map input product labels to source instrument IDs via metadata.
    meta = metadata.copy()
    meta["instrument_id"] = meta["instrument_id"].astype(str)
    meta["name"] = meta["name"].astype(str)

    name_to_ids: dict[str, list[str]] = (
        meta.groupby(meta["name"].str.strip().str.lower())["instrument_id"]
        .apply(list)
        .to_dict()
    )

    input_products = work[instrument_col].astype(str).str.strip()

    def _map_input_to_source_id(raw_product: str) -> str | None:
        product = raw_product.strip()
        product_lower = product.lower()
        if product in set(meta["instrument_id"]):
            return product
        if product_lower in name_to_ids and name_to_ids[product_lower]:
            return str(name_to_ids[product_lower][0])
        return None

    source_ids = input_products.map(_map_input_to_source_id)
    unmatched_products = sorted(
        set(input_products[source_ids.isna()].astype(str).tolist())
    )

    # Keep only rows that could be mapped to metadata IDs.
    work = work.loc[source_ids.notna()].copy()
    source_ids = source_ids.loc[source_ids.notna()].astype(str)
    if work.empty:
        raise ValueError(
            "No hedge products could be mapped to metadata instrument IDs. "
            "Check instrument names in the hedge table against metadata 'name'."
        )

    # Step 2: Remap source IDs (for example 2028 products) to target period IDs.
    mapped_ids, unmatched_source_ids = _remap_instrument_ids_to_target_period(
        instrument_ids=source_ids,
        metadata=metadata,
        start_date=start_date,
        end_date=end_date,
    )
    work = work.assign(
        source_instrument_id=source_ids.values,
        instrument_id=mapped_ids.values,
    )

    mapping_df = (
        work[[instrument_col, "source_instrument_id", "instrument_id"]]
        .drop_duplicates()
        .rename(columns={
            instrument_col: "input_product",
            "instrument_id": "mapped_instrument_id",
        })
        .reset_index(drop=True)
    )

    # Step 3: Build hourly timeseries from coverage columns.
    if "datetime" not in coverage.columns:
        raise ValueError("Coverage data must contain a 'datetime' column.")

    cov = coverage.copy()
    cov["datetime"] = pd.to_datetime(cov["datetime"], errors="coerce")
    cov = cov.dropna(subset=["datetime"]).sort_values("datetime")
    cov = cov.drop_duplicates(subset=["datetime"]).set_index("datetime")

    # Remove timezone to match expected hourly_profile style output.
    if isinstance(cov.index, pd.DatetimeIndex) and cov.index.tz is not None:
        cov.index = cov.index.tz_localize(None)

    hedge_by_instrument = work.groupby("instrument_id", dropna=True)[value_col].sum()
    available_instruments = [iid for iid in hedge_by_instrument.index if iid in cov.columns]

    missing_coverage_ids = sorted(
        set(str(iid) for iid in hedge_by_instrument.index if iid not in cov.columns)
    )

    if not available_instruments:
        raise ValueError(
            "No mapped hedge instruments were found in coverage columns. "
            "Check metadata remapping and coverage files for the selected period."
        )

    weighted = cov[available_instruments].mul(hedge_by_instrument[available_instruments], axis=1)
    out_series = weighted.sum(axis=1)

    # Clip to configured date window, inclusive end day.
    start_ts = pd.to_datetime(start_date, errors="coerce")
    end_ts = pd.to_datetime(end_date, errors="coerce")
    if pd.notna(start_ts) and pd.notna(end_ts):
        end_inclusive = end_ts + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
        out_series = out_series.loc[(out_series.index >= start_ts) & (out_series.index <= end_inclusive)]

    out = out_series.to_frame(name=output_series_name)
    out.index.name = "timestamp"

    unmatched_ids = sorted(set(unmatched_products + unmatched_source_ids + missing_coverage_ids))
    return out, mapping_df, unmatched_ids


def _build_period_token(start_date: str | None, end_date: str | None) -> str:
    """Create the period token for auto-generated output filenames.

    Example token: 20280101_to_20281231. Returns full_period if dates are
    missing or invalid.
    """
    if start_date and end_date:
        start = pd.to_datetime(start_date, errors="coerce")
        end = pd.to_datetime(end_date, errors="coerce")
        if pd.notna(start) and pd.notna(end):
            return f"{start.strftime('%Y%m%d')}_to_{end.strftime('%Y%m%d')}"
    return "full_period"


def _build_default_output_filename(
    start_date: str | None,
    end_date: str | None,
) -> Path:
    """Create the default output file name with period token and timestamp."""
    period_token = _build_period_token(start_date, end_date)
    current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
    # Example: output_hedge_timeseries_h_20280101_to_20281231_20260630_120000.csv
    return Path(f"output_hedge_timeseries_{HARD_OUTPUT_FILENAME_TOKEN}_{period_token}_{current_time}.csv")


def _write_output(path: Path, df: pd.DataFrame, output_sheet: str) -> None:
    """Write output DataFrame to Excel or CSV, based on file extension."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        excel_df = df.copy()
        if isinstance(excel_df.index, pd.DatetimeIndex) and excel_df.index.tz is not None:
            excel_df.index = excel_df.index.tz_localize(None)
        try:
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                excel_df.to_excel(writer, sheet_name=output_sheet, index=True)
        except OSError:
            # Fallback: build workbook in memory and write bytes to destination.
            buffer = BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                excel_df.to_excel(writer, sheet_name=output_sheet, index=True)
            with path.open("wb") as f:
                f.write(buffer.getvalue())
        return
    df.to_csv(path, index=True)


def run_conversion() -> dict[str, object]:
    """Run the full conversion pipeline and write output files.

    This entry point is designed for notebook environments (for example
    Databricks) where terminal argument parsing is inconvenient.
    """
    input_table = _resolve_single_input_excel(HARD_INPUT_DIR)
    output_file = HARD_OUTPUT_FILE
    output_dir = HARD_OUTPUT_DIR
    sheet = DEFAULT_SHEET_NAME
    coverage_data_dir = HARD_COVERAGE_DATA_DIR
    metadata_parquet = HARD_METADATA_PATH
    start_date = DEFAULT_OUTPUT_START_DATE
    end_date = DEFAULT_OUTPUT_END_DATE
    series_name = DEFAULT_SERIES_NAME
    output_sheet = DEFAULT_OUTPUT_SHEET_NAME
    write_instrument_mapping = HARD_WRITE_INSTRUMENT_MAPPING
    mapping_file = HARD_MAPPING_FILE
    write_csv = HARD_WRITE_CSV
    write_excel = HARD_WRITE_EXCEL
    requested_output = (
        output_file
        if output_file is not None
        else _build_default_output_filename(start_date, end_date)
    )
    output_path = output_dir / requested_output.name

    metadata = pd.read_parquet(metadata_parquet)
    hedge_table = _read_hedge_table(input_table, sheet)

    if HARD_INSTRUMENT_COLUMN not in hedge_table.columns:
        raise ValueError(
            f"Missing hardcoded instrument column '{HARD_INSTRUMENT_COLUMN}'. "
            f"Available: {list(hedge_table.columns)}"
        )
    if HARD_VALUE_COLUMN not in hedge_table.columns:
        raise ValueError(
            f"Missing hardcoded value column '{HARD_VALUE_COLUMN}'. "
            f"Available: {list(hedge_table.columns)}"
        )

    instrument_col = HARD_INSTRUMENT_COLUMN
    value_col = HARD_VALUE_COLUMN

    coverage = _read_coverage_for_period(
        coverage_data_dir=coverage_data_dir,
        start_date=start_date,
        end_date=end_date,
    )

    out, mapping_df, unmatched_source_products = build_timeseries_from_forwards(
        hedge_table=hedge_table,
        coverage=coverage,
        metadata=metadata,
        instrument_col=instrument_col,
        value_col=value_col,
        start_date=start_date,
        end_date=end_date,
        output_series_name=series_name,
    )

    frequency_label = HARD_OUTPUT_FREQUENCY_LABEL

    written_paths: list[Path] = []
    if not write_csv and not write_excel:
        raise ValueError("At least one output format must be enabled (HARD_WRITE_CSV or HARD_WRITE_EXCEL).")

    if write_csv:
        csv_path = output_path.with_suffix(".csv")
        _write_output(csv_path, out, output_sheet)
        written_paths.append(csv_path)

    if write_excel:
        xlsx_path = output_path.with_suffix(".xlsx")
        _write_output(xlsx_path, out, output_sheet)
        written_paths.append(xlsx_path)

    mapping_path: Path | None = None
    if write_instrument_mapping:
        mapping_name = mapping_file or Path(f"{output_path.stem}_instrument_mapping.csv")
        mapping_path = output_dir / mapping_name.name
        mapping_path.parent.mkdir(parents=True, exist_ok=True)
        mapping_df.to_csv(mapping_path, index=False)

    return {
        "input_table": input_table,
        "output_paths": written_paths,
        "mapping_path": mapping_path,
        "instrument_col": instrument_col,
        "value_col": value_col,
        "series_name": series_name,
        "output_frequency": frequency_label,
        "rows_written": len(out),
        "timeseries": out,
        "instrument_mapping": mapping_df,
        "all_products_matched": len(unmatched_source_products) == 0,
        "unmatched_products": unmatched_source_products,
    }


if __name__ == "__main__":
    result = run_conversion()
    print("Done")
    print("Output paths:", result["output_paths"])
    print("Rows written:", result["rows_written"])


