"""Create a power hedge time series from a forward product table.

The hedge table can contain products like Jan28Base / Jan28Peak and also
friendly aliases like "Januar Base 2028". Product matching is resolved with
the metadata parquet.
"""

from __future__ import annotations

import importlib.util
import warnings
from pathlib import Path
from datetime import datetime
from io import BytesIO
from typing import Callable

import pandas as pd


def _load_holiday_module_functions() -> tuple[
    Callable[..., tuple[pd.DataFrame, str]],
    Callable[..., Path],
]:
    """Load holiday helpers from sibling module file."""
    # Resolve and import holiday helpers dynamically from a sibling file.
    module_path = Path(__file__).with_name("build_holiday_calendar.py")
    spec = importlib.util.spec_from_file_location("build_holiday_calendar", module_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Could not load holiday module from {module_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.load_or_build_holiday_calendar, module.write_holiday_calendar_csv


load_or_build_holiday_calendar, write_holiday_calendar_csv = _load_holiday_module_functions()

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

# - HARD_HOLIDAY_CALENDAR_DIR: folder for holiday calendar CSV input/output.
HARD_HOLIDAY_CALENDAR_DIR = Path(r"C:\Users\nwent\OneDrive\Arbeit\Projects\Convert_hedge_table_to_timeseries\utils\data")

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
#HARD_HOLIDAY_CALENDAR_DIR = Path("/Volumes/catalog/schema/volume/hedging")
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
# - HARD_OUTPUT_FREQUENCY_LABEL: descriptive label returned in the result payload.
# - HARD_OUTPUT_FILENAME_TOKEN: short token embedded into auto-generated file names.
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
# - DEFAULT_SHEET_NAME: Excel sheet read from the hedge input workbook.
# - DEFAULT_SERIES_NAME: output column name used for the final timeseries.
# - DEFAULT_OUTPUT_SHEET_NAME: worksheet name used when writing Excel output.
# - HARD_INSTRUMENT_COLUMN: hedge-table column containing product labels or IDs.
# - HARD_VALUE_COLUMN: hedge-table column containing hedge volumes.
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
# - HARD_WRITE_HOLIDAY_CALENDAR = True: write the holiday calendar CSV as an artifact.
# - HARD_HOLIDAY_CALENDAR_FILE: file name used for the holiday calendar CSV.
# - HARD_USE_HOLIDAY_CSV_FIRST = True: read an existing holiday CSV before rebuilding holidays.
# - HARD_HOLIDAY_COUNTRY: holiday jurisdiction code passed to the holiday builder.
# - HARD_INCLUDE_REGIONAL_HOLIDAYS = True: include state-level holidays where supported.
# - HARD_USE_HOLIDAY_NAME_MAPPING_FOR_DAY = True: force day products to map by holiday name/rank first.
#   Keep False for strict one-to-one weekday ordinal mapping (recommended to avoid uncovered weekdays).
# - HARD_HOLIDAY_CALENDAR_START_YEAR / END_YEAR: year span used when building holiday calendars.
HARD_OUTPUT_FILE: Path | None = None
HARD_WRITE_INSTRUMENT_MAPPING = True
HARD_MAPPING_FILE: Path | None = None
HARD_WRITE_HOLIDAY_CALENDAR = True
HARD_HOLIDAY_CALENDAR_FILE = Path("german_public_holidays_2021_2031.csv")
HARD_USE_HOLIDAY_CSV_FIRST = True
HARD_HOLIDAY_COUNTRY = "DE"
HARD_INCLUDE_REGIONAL_HOLIDAYS = True
HARD_USE_HOLIDAY_NAME_MAPPING_FOR_DAY = True
HARD_HOLIDAY_CALENDAR_START_YEAR = 2021
HARD_HOLIDAY_CALENDAR_END_YEAR = 2031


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
    # Accept only Excel input formats used by the workflow.
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        if sheet_name:
            return pd.read_excel(path, sheet_name=sheet_name)
        return pd.read_excel(path)
    raise ValueError(f"Unsupported hedge table format: {path.suffix}. Expected an Excel file.")


def _resolve_single_input_excel(input_dir: Path) -> Path:
    """Return the only Excel file in input_dir, otherwise raise a clear error."""
    # Enforce one-file input to avoid accidental processing of wrong files.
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
    # Load and combine all yearly coverage files for the requested date span.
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
    holiday_calendar: pd.DataFrame | None = None,
) -> tuple[pd.Series, list[str], pd.DataFrame]:
    """Map source instrument IDs to equivalent IDs inside the requested date window.

    Returns the mapped IDs and a list of source IDs that could not be matched.
    This helper is currently kept for reference and can be re-enabled if remapping
    is needed again.
    """
    # Remap source instrument IDs into the chosen target year window.
    # Per-instrument remap audit schema used for downstream diagnostics/reporting.
    remap_debug_columns = [
        "source_instrument_id",
        "mapped_instrument_id",
        "mapping_route",
        "source_start_date",
        "source_end_date",
        "target_start_date",
        "target_end_date",
        "source_contains_holiday",
        "target_contains_holiday",
        "source_holiday_dates",
        "target_holiday_dates",
    ]

    if not start_date or not end_date:
        return instrument_ids, [], pd.DataFrame(columns=remap_debug_columns)

    target_start = pd.to_datetime(start_date, errors="coerce")
    target_end = pd.to_datetime(end_date, errors="coerce")
    if pd.isna(target_start) or pd.isna(target_end):
        return instrument_ids, [], pd.DataFrame(columns=remap_debug_columns)
    target_start_norm = target_start.normalize()
    target_end_norm = target_end.normalize()

    if holiday_calendar is None:
        holiday_calendar, _ = load_or_build_holiday_calendar(
            csv_path=HARD_HOLIDAY_CALENDAR_DIR / HARD_HOLIDAY_CALENDAR_FILE.name,
            country_code=HARD_HOLIDAY_COUNTRY,
            start_year=HARD_HOLIDAY_CALENDAR_START_YEAR,
            end_year=HARD_HOLIDAY_CALENDAR_END_YEAR,
            prefer_csv=HARD_USE_HOLIDAY_CSV_FIRST,
            include_regional=HARD_INCLUDE_REGIONAL_HOLIDAYS,
        )
    # Build compact holiday lookups once so day-product remapping can use them cheaply.
    holiday_calendar = holiday_calendar.copy()
    holiday_calendar["date"] = pd.to_datetime(holiday_calendar["date"], errors="coerce")
    holiday_calendar = holiday_calendar.dropna(subset=["date", "holiday_name"])
    holiday_calendar["date_norm"] = holiday_calendar["date"].dt.normalize()
    holiday_calendar["year"] = holiday_calendar["date_norm"].dt.year

    holiday_dates = set(holiday_calendar["date_norm"].tolist())
    holiday_names_by_date: dict[pd.Timestamp, set[str]] = {}
    for date_value, name in zip(holiday_calendar["date_norm"], holiday_calendar["holiday_name"]):
        holiday_names_by_date.setdefault(date_value, set()).add(str(name))

    holiday_dates_by_year: dict[int, list[pd.Timestamp]] = {
        int(year): sorted(group["date_norm"].unique().tolist())
        for year, group in holiday_calendar.groupby("year")
    }

    meta = metadata.copy()
    # Normalize IDs to string so lookups work regardless of parquet dtypes.
    meta["instrument_id"] = meta["instrument_id"].astype(str)
    meta["start_date"] = pd.to_datetime(meta["start_date"], errors="coerce")
    meta["end_date"] = pd.to_datetime(meta["end_date"], errors="coerce")
    meta = meta.dropna(subset=["start_date", "end_date", "instrument_id"])
    meta_start_norm = meta["start_date"].dt.normalize()
    meta_end_norm = meta["end_date"].dt.normalize()
    meta_is_holiday = meta_start_norm.isin(holiday_dates)
    meta_idx = meta.set_index("instrument_id")

    valid_ids = [iid for iid in instrument_ids.unique() if iid in meta_idx.index]
    unmatched_ids = [str(iid) for iid in instrument_ids.unique() if iid not in meta_idx.index]
    if not valid_ids:
        return instrument_ids, sorted(set(unmatched_ids)), pd.DataFrame(columns=remap_debug_columns)

    # Preserve each product's relative year offset when shifting the hedge set.
    source_base_year = int(min(meta_idx.loc[iid, "start_date"].year for iid in valid_ids))
    target_base_year = int(target_start.year)

    remap: dict[str, str] = {}
    weekend_assignment_cache: dict[tuple[object, ...], dict[str, str]] = {}

    def _get_weekend_assignment(src_row: pd.Series) -> dict[str, str]:
        cache_key = (
            str(src_row["product_type"]),
            str(src_row["load_type"]),
            str(src_row["region"]),
            str(src_row["market"]),
            str(src_row["currency"]),
            str(src_row["underlying"]),
            int(pd.to_datetime(src_row["start_date"], errors="coerce").year),
            target_start_norm,
            target_end_norm,
        )
        if cache_key in weekend_assignment_cache:
            return weekend_assignment_cache[cache_key]

        source_mask = (
            (meta["product_type"] == src_row["product_type"])
            & (meta["load_type"] == src_row["load_type"])
            & (meta["region"] == src_row["region"])
            & (meta["market"] == src_row["market"])
            & (meta["currency"] == src_row["currency"])
            & (meta["underlying"] == src_row["underlying"])
        )
        source_year = int(pd.to_datetime(src_row["start_date"], errors="coerce").year)
        source_bucket = meta[
            source_mask
            & (meta["start_date"].dt.year == source_year)
        ].sort_values(["start_date", "end_date", "instrument_id"])
        target_bucket = meta[
            source_mask
            & (meta["start_date"] >= target_start_norm)
            & (meta["end_date"] <= target_end_norm)
        ].sort_values(["start_date", "end_date", "instrument_id"])

        assignment: dict[str, str] = {}
        if source_bucket.empty or target_bucket.empty:
            weekend_assignment_cache[cache_key] = assignment
            return assignment

        source_items: list[tuple[str, pd.Timestamp]] = []
        for _, bucket_row in source_bucket.iterrows():
            bucket_source_id = str(bucket_row["instrument_id"])
            bucket_src_start = pd.to_datetime(bucket_row["start_date"], errors="coerce")
            if pd.isna(bucket_src_start):
                continue

            bucket_target_year = target_base_year + (int(bucket_src_start.year) - source_base_year)
            bucket_mapped_start = (
                bucket_src_start + pd.DateOffset(years=bucket_target_year - int(bucket_src_start.year))
            ).normalize()
            source_items.append((bucket_source_id, bucket_mapped_start))

        target_items = [
            (
                str(row["instrument_id"]),
                pd.to_datetime(row["start_date"], errors="coerce").normalize(),
            )
            for _, row in target_bucket.iterrows()
        ]

        source_count = len(source_items)
        target_count = len(target_items)
        if source_count == 0 or target_count == 0:
            weekend_assignment_cache[cache_key] = assignment
            return assignment

        # Solve weekend matching for the whole sequence at once.
        # This keeps assignments one-to-one while minimizing total calendar drift,
        # instead of letting an early greedy pick force a worse later collision.
        infinity = float("inf")
        dp = [[infinity] * (target_count + 1) for _ in range(source_count + 1)]
        take = [[False] * (target_count + 1) for _ in range(source_count + 1)]

        for target_idx in range(target_count + 1):
            dp[0][target_idx] = 0.0

        for source_idx in range(1, source_count + 1):
            min_target_idx = source_idx
            for target_idx in range(1, target_count + 1):
                skip_cost = dp[source_idx][target_idx - 1]
                assign_cost = infinity
                if target_idx >= min_target_idx and dp[source_idx - 1][target_idx - 1] < infinity:
                    assign_cost = dp[source_idx - 1][target_idx - 1] + abs(
                        (target_items[target_idx - 1][1] - source_items[source_idx - 1][1]).days
                    )

                if assign_cost <= skip_cost:
                    dp[source_idx][target_idx] = assign_cost
                    take[source_idx][target_idx] = True
                else:
                    dp[source_idx][target_idx] = skip_cost

        source_idx = source_count
        target_idx = target_count
        while source_idx > 0 and target_idx > 0:
            if take[source_idx][target_idx]:
                assignment[source_items[source_idx - 1][0]] = target_items[target_idx - 1][0]
                source_idx -= 1
                target_idx -= 1
            else:
                target_idx -= 1

        weekend_assignment_cache[cache_key] = assignment
        return assignment

    # Keep an explicit route tag so users can see which matching rule won.
    remap_debug_rows: list[dict[str, object]] = []
    for source_id in valid_ids:
        src = meta_idx.loc[source_id]
        src_start = pd.to_datetime(src["start_date"], errors="coerce")
        src_end = pd.to_datetime(src["end_date"], errors="coerce")
        mapping_route = "unmatched_identity"
        if pd.isna(src_start) or pd.isna(src_end):
            remap[source_id] = source_id
            unmatched_ids.append(str(source_id))
            remap_debug_rows.append({
                "source_instrument_id": str(source_id),
                "mapped_instrument_id": str(source_id),
                "mapping_route": "invalid_source_dates",
                "source_start_date": None,
                "source_end_date": None,
                "target_start_date": None,
                "target_end_date": None,
                "source_contains_holiday": False,
                "target_contains_holiday": False,
                "source_holiday_dates": "",
                "target_holiday_dates": "",
            })
            continue

        year_shift = int(src_start.year - source_base_year)
        target_year = target_base_year + year_shift
        start_delta = target_year - int(src_start.year)
        end_delta = target_year - int(src_end.year)
        mapped_start = (src_start + pd.DateOffset(years=start_delta)).normalize()
        mapped_end = (src_end + pd.DateOffset(years=end_delta)).normalize()

        # Match only inside the same product family so base/peak and market traits stay aligned.
        same_product_mask = (
            (meta["product_type"] == src["product_type"])
            & (meta["load_type"] == src["load_type"])
            & (meta["region"] == src["region"])
            & (meta["market"] == src["market"])
            & (meta["currency"] == src["currency"])
            & (meta["underlying"] == src["underlying"])
            
        )

        candidates = meta.iloc[0:0]

        if str(src["product_type"]).lower() in {"day", "weekend"}:
            if str(src["product_type"]).lower() == "day" and HARD_USE_HOLIDAY_NAME_MAPPING_FOR_DAY:
                src_date_norm = src_start.normalize()
                if src_date_norm in holiday_dates:
                    target_holiday_date: pd.Timestamp | None = None

                    # Priority 1: map by same holiday name in target year.
                    day_holiday_mapping_mode: str | None = None
                    for source_holiday_name in sorted(holiday_names_by_date.get(src_date_norm, set())):
                        target_holiday = holiday_calendar[
                            (holiday_calendar["year"] == target_start.year)
                            & (holiday_calendar["holiday_name"] == source_holiday_name)
                        ]
                        if not target_holiday.empty:
                            target_holiday_date = pd.to_datetime(target_holiday.iloc[0]["date_norm"]).normalize()
                            day_holiday_mapping_mode = "name"
                            break

                    # Priority 2: map by holiday count/rank in year.
                    if target_holiday_date is None:
                        source_holiday_dates = holiday_dates_by_year.get(int(src_start.year), [])
                        target_holiday_dates = holiday_dates_by_year.get(int(target_start.year), [])
                        if src_date_norm in source_holiday_dates:
                            source_rank = source_holiday_dates.index(src_date_norm)
                            if source_rank < len(target_holiday_dates):
                                target_holiday_date = target_holiday_dates[source_rank]
                                day_holiday_mapping_mode = "rank"

                    if target_holiday_date is not None:
                        # Prefer the target year's actual one-day class for that date.
                        # Example: a holiday falling on Sunday should map to sunday_* if present.
                        target_weekday = int(target_holiday_date.weekday())
                        preferred_single_day_types = ["day", "sunday", "saturday"]
                        if target_weekday == 6:
                            preferred_single_day_types = ["sunday", "day", "saturday"]
                        elif target_weekday == 5:
                            preferred_single_day_types = ["saturday", "day", "sunday"]

                        same_single_day_mask = (
                            meta["product_type"].astype(str).str.lower().isin(preferred_single_day_types)
                            & (meta["load_type"] == src["load_type"])
                            & (meta["region"] == src["region"])
                            & (meta["market"] == src["market"])
                            & (meta["currency"] == src["currency"])
                            & (meta["underlying"] == src["underlying"])
                        )
                        holiday_match = meta[
                            same_single_day_mask
                            & (meta_start_norm == target_holiday_date)
                            & (meta_end_norm == target_holiday_date)
                        ].copy()
                        if not holiday_match.empty:
                            holiday_match["product_type_rank"] = holiday_match["product_type"].astype(str).str.lower().map(
                                {ptype: rank for rank, ptype in enumerate(preferred_single_day_types)}
                            )
                            holiday_match = holiday_match.sort_values(["product_type_rank", "instrument_id"])
                            candidates = holiday_match.iloc[[0]]
                            mapping_route = f"day_holiday_{day_holiday_mapping_mode or 'unknown'}"

            # For short-dated products, map by ordinal position in product buckets
            # to keep weekday/weekend structure stable across years.
            if candidates.empty:
                source_bucket = meta[
                    same_product_mask
                    & (meta["start_date"].dt.year == int(src_start.year))
                ].sort_values(["start_date", "end_date", "instrument_id"])

                target_bucket = meta[
                    same_product_mask
                    & (meta["start_date"] >= target_start_norm)
                    & (meta["end_date"] <= target_end_norm)
                ].sort_values(["start_date", "end_date", "instrument_id"])

                if not source_bucket.empty and not target_bucket.empty:
                    if str(src["product_type"]).lower() == "day":
                        # Keep day contracts in the same holiday class across years:
                        # holiday source days map to holiday target days, regular to regular.
                        source_is_holiday = src_start.normalize() in holiday_dates

                        source_bucket_mask = source_bucket["start_date"].dt.normalize().isin(holiday_dates)
                        target_bucket_mask = target_bucket["start_date"].dt.normalize().isin(holiday_dates)

                        source_partition = source_bucket[source_bucket_mask == source_is_holiday]
                        target_partition = target_bucket[target_bucket_mask == source_is_holiday]

                        if not source_partition.empty and not target_partition.empty:
                            source_partition_ids = source_partition["instrument_id"].astype(str).tolist()
                            if str(source_id) in source_partition_ids:
                                source_rank = source_partition_ids.index(str(source_id))
                                # Clamp rank when year-specific holiday counts differ.
                                target_rank = min(source_rank, len(target_partition) - 1)
                                candidates = target_partition.iloc[[target_rank]]
                                mapping_route = "day_class_partition_ordinal"

                    if candidates.empty and str(src["product_type"]).lower() == "weekend":
                        # Weekend products must map one-to-one. Reusing the same target
                        # weekend for multiple source weekends creates artificial spikes.
                        weekend_assignment = _get_weekend_assignment(src)
                        mapped_weekend_id = weekend_assignment.get(str(source_id))
                        if mapped_weekend_id is not None:
                            candidates = meta[meta["instrument_id"] == mapped_weekend_id]
                            mapping_route = "weekend_unique_nearest_start"

                    if candidates.empty and str(src["product_type"]).lower() != "weekend":
                        # Do not let weekend products fall through to generic ordinal fallback.
                        # When there are more source weekends than target weekends, reusing a
                        # target weekend is worse than leaving the overflow source unmatched.
                        source_bucket_ids = source_bucket["instrument_id"].astype(str).tolist()
                        if str(source_id) in source_bucket_ids:
                            source_rank = source_bucket_ids.index(str(source_id))
                            if source_rank < len(target_bucket):
                                candidates = target_bucket.iloc[[source_rank]]
                                mapping_route = "short_bucket_ordinal"

        if candidates.empty:
            # For longer-dated products, prefer the directly shifted start/end window.
            candidates = meta[
                same_product_mask
                & (meta_start_norm == mapped_start)
                & (meta_end_norm == mapped_end)
            ]
            if not candidates.empty:
                mapping_route = "exact_shift"

        if candidates.empty:
            # Fallback: same product characteristics, inside requested target window.
            candidates = meta[
                same_product_mask
                & (meta["start_date"] >= target_start_norm)
                & (meta["end_date"] <= target_end_norm)
                & (meta["start_date"].dt.month == src_start.month)
                & (meta["start_date"].dt.day == src_start.day)
            ]
            if not candidates.empty:
                mapping_route = "month_day_fallback"

        if candidates.empty:
            # Final fallback: map by ordinal contract position inside the same
            # product bucket. This handles weekday/weekend shifts across years.
            source_bucket = meta[
                same_product_mask
                & (meta["start_date"].dt.year == int(src_start.year))
            ].sort_values(["start_date", "end_date", "instrument_id"])

            target_bucket = meta[
                same_product_mask
                & (meta["start_date"] >= target_start_norm)
                & (meta["end_date"] <= target_end_norm)
            ].sort_values(["start_date", "end_date", "instrument_id"])

            if not source_bucket.empty and not target_bucket.empty:
                if str(src["product_type"]).lower() == "weekend":
                    # Same rule in the final fallback stage: weekend overflow must stay
                    # unmatched rather than duplicating a target weekend that is already used.
                    weekend_assignment = _get_weekend_assignment(src)
                    mapped_weekend_id = weekend_assignment.get(str(source_id))
                    if mapped_weekend_id is not None:
                        candidates = meta[meta["instrument_id"] == mapped_weekend_id]
                        mapping_route = "weekend_unique_nearest_start_fallback"

                if candidates.empty and str(src["product_type"]).lower() != "weekend":
                    source_bucket_ids = source_bucket["instrument_id"].astype(str).tolist()
                    if str(source_id) in source_bucket_ids:
                        source_rank = source_bucket_ids.index(str(source_id))
                        if source_rank < len(target_bucket):
                            candidates = target_bucket.iloc[[source_rank]]
                            mapping_route = "final_bucket_ordinal"

        # Keep a trace of products that never found a target-period equivalent.
        remap[source_id] = (
            str(candidates.iloc[0]["instrument_id"])
            if not candidates.empty
            else source_id
        )
        if candidates.empty:
            unmatched_ids.append(str(source_id))

        # Record source/target holiday day spans for explainable mapping output.
        src_days = pd.date_range(src_start.normalize(), src_end.normalize(), freq="D")
        src_holiday_days = sorted(d for d in src_days if d in holiday_dates)

        if not candidates.empty:
            target_row = candidates.iloc[0]
            tgt_start = pd.to_datetime(target_row["start_date"], errors="coerce")
            tgt_end = pd.to_datetime(target_row["end_date"], errors="coerce")
        else:
            tgt_start = src_start
            tgt_end = src_end

        tgt_days = pd.date_range(tgt_start.normalize(), tgt_end.normalize(), freq="D")
        tgt_holiday_days = sorted(d for d in tgt_days if d in holiday_dates)

        remap_debug_rows.append({
            "source_instrument_id": str(source_id),
            "mapped_instrument_id": str(remap[source_id]),
            "mapping_route": mapping_route,
            "source_start_date": src_start.normalize().strftime("%Y-%m-%d"),
            "source_end_date": src_end.normalize().strftime("%Y-%m-%d"),
            "target_start_date": tgt_start.normalize().strftime("%Y-%m-%d"),
            "target_end_date": tgt_end.normalize().strftime("%Y-%m-%d"),
            "source_contains_holiday": bool(src_holiday_days),
            "target_contains_holiday": bool(tgt_holiday_days),
            "source_holiday_dates": ",".join(d.strftime("%Y-%m-%d") for d in src_holiday_days),
            "target_holiday_dates": ",".join(d.strftime("%Y-%m-%d") for d in tgt_holiday_days),
        })

    mapped_ids = instrument_ids.map(lambda x: remap.get(x, x))
    remap_debug_df = pd.DataFrame(remap_debug_rows, columns=remap_debug_columns)
    return mapped_ids, sorted(set(unmatched_ids)), remap_debug_df



def build_timeseries_from_forwards(
    hedge_table: pd.DataFrame,
    coverage: pd.DataFrame,
    metadata: pd.DataFrame,
    instrument_col: str,
    value_col: str,
    start_date: str | None,
    end_date: str | None,
    output_series_name: str,
    holiday_calendar: pd.DataFrame | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str], dict[str, object], list[dict[str, object]], list[dict[str, object]]]:
    """Build an hourly timeseries by applying hedge volumes to coverage profiles."""
    # Normalize and validate input rows before mapping and aggregation.
    work = hedge_table[[instrument_col, value_col]].copy()
    work[value_col] = pd.to_numeric(work[value_col], errors="coerce")
    work = work.dropna(subset=[instrument_col, value_col])
    if work.empty:
        raise ValueError("No valid rows in hedge table after cleaning.")

    # Resolve user-facing product labels into metadata-backed source instrument IDs.
    # Step 1: Map input product labels to source instrument IDs via metadata.
    meta = metadata.copy()
    meta["instrument_id"] = meta["instrument_id"].astype(str)
    meta["name"] = meta["name"].astype(str)
    meta["start_date"] = pd.to_datetime(meta["start_date"], errors="coerce")
    meta["end_date"] = pd.to_datetime(meta["end_date"], errors="coerce")

    name_to_ids: dict[str, list[str]] = (
        meta.groupby(meta["name"].str.strip().str.lower())["instrument_id"]
        .apply(list)
        .to_dict()
    )

    input_products = work[instrument_col].astype(str).str.strip()

    def _map_input_to_source_id(raw_product: str) -> str | None:
        # Resolve each user-provided product label to a metadata instrument ID.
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

    # Shift source IDs into the requested target period and keep a traceable mapping table.
    # Step 2: Remap source IDs (for example 2028 products) to target period IDs.
    mapped_ids, unmatched_source_ids, remap_debug_df = _remap_instrument_ids_to_target_period(
        instrument_ids=source_ids,
        metadata=metadata,
        start_date=start_date,
        end_date=end_date,
        holiday_calendar=holiday_calendar,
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
    if not remap_debug_df.empty:
        mapping_df = mapping_df.merge(
            remap_debug_df,
            how="left",
            on=["source_instrument_id", "mapped_instrument_id"],
        )

    # Convert coverage columns plus hedge MW into one portfolio-level hourly series.
    # Step 3: Build hourly timeseries from coverage columns.
    if "datetime" not in coverage.columns:
        raise ValueError("Coverage data must contain a 'datetime' column.")

    cov = coverage.copy()
    cov["datetime"] = pd.to_datetime(cov["datetime"], errors="coerce")
    cov = cov.dropna(subset=["datetime"]).sort_values("datetime")
    cov = cov.drop_duplicates(subset=["datetime"]).set_index("datetime")

    # Coverage files can store instrument columns as int/str depending on write path.
    cov.columns = cov.columns.map(str)

    # Remove timezone to match expected hourly_profile style output.
    if isinstance(cov.index, pd.DatetimeIndex) and cov.index.tz is not None:
        cov.index = cov.index.tz_localize(None)

    hedge_by_instrument = work.groupby("instrument_id", dropna=True)[value_col].sum()
    hedge_by_instrument.index = hedge_by_instrument.index.map(str)
    available_instruments = [iid for iid in hedge_by_instrument.index if iid in cov.columns]

    missing_coverage_ids = sorted(
        set(str(iid) for iid in hedge_by_instrument.index if iid not in cov.columns)
    )

    coverage_columns = set(cov.columns)
    mapping_df["coverage_present"] = mapping_df["mapped_instrument_id"].astype(str).isin(coverage_columns)
    mapping_df["mapping_status"] = mapping_df["coverage_present"].map(
        lambda present: "mapped_and_in_coverage" if present else "mapped_but_missing_coverage"
    )

    if not available_instruments:
        raise ValueError(
            "No mapped hedge instruments were found in coverage columns. "
            "Check metadata remapping and coverage files for the selected period."
        )

    weighted = cov[available_instruments].mul(hedge_by_instrument[available_instruments], axis=1)
    out_series = weighted.sum(axis=1)

    # Late zero-day backfill: keep the normal remap untouched, then only if a full target
    # day is still zero, add holiday coverage from matching source products that contain a
    # holiday in the source year. This avoids stealing value from the original weekend map.
    holiday_fill_details: list[dict[str, object]] = []
    nearest_day_fill_details: list[dict[str, object]] = []
    if holiday_calendar is not None:
        target_fill_start = pd.to_datetime(start_date, errors="coerce")
        target_fill_year = int(target_fill_start.year) if pd.notna(target_fill_start) else None

        holiday_calendar = holiday_calendar.copy()
        holiday_calendar["date"] = pd.to_datetime(holiday_calendar["date"], errors="coerce")
        holiday_calendar = holiday_calendar.dropna(subset=["date", "holiday_name"])
        holiday_calendar["date_norm"] = holiday_calendar["date"].dt.normalize()
        holiday_calendar["year"] = holiday_calendar["date_norm"].dt.year

        holiday_dates = set(holiday_calendar["date_norm"].tolist())
        holiday_names_by_date: dict[pd.Timestamp, set[str]] = {}
        for date_value, name in zip(holiday_calendar["date_norm"], holiday_calendar["holiday_name"]):
            holiday_names_by_date.setdefault(date_value, set()).add(str(name))

        holiday_dates_by_year: dict[int, list[pd.Timestamp]] = {
            int(year): sorted(group["date_norm"].unique().tolist())
            for year, group in holiday_calendar.groupby("year")
        }

        meta_idx = meta.set_index("instrument_id")
        source_fill_groups = work.groupby("source_instrument_id", dropna=True)[value_col].sum()
        daily_out_pre_fill = out_series.groupby(out_series.index.floor("D")).sum()
        zero_days_pre_fill = set(daily_out_pre_fill[daily_out_pre_fill == 0].index.tolist())

        def _resolve_target_holiday_date(source_holiday_date: pd.Timestamp) -> pd.Timestamp | None:
            if target_fill_year is None:
                return None

            for source_holiday_name in sorted(holiday_names_by_date.get(source_holiday_date, set())):
                target_holiday = holiday_calendar[
                    (holiday_calendar["year"] == target_fill_year)
                    & (holiday_calendar["holiday_name"] == source_holiday_name)
                ]
                if not target_holiday.empty:
                    return pd.to_datetime(target_holiday.iloc[0]["date_norm"]).normalize()

            source_holiday_dates = holiday_dates_by_year.get(int(source_holiday_date.year), [])
            target_holiday_dates = holiday_dates_by_year.get(target_fill_year, [])
            if source_holiday_date in source_holiday_dates:
                source_rank = source_holiday_dates.index(source_holiday_date)
                if source_rank < len(target_holiday_dates):
                    return target_holiday_dates[source_rank]
            return None

        def _preferred_single_day_types(target_date: pd.Timestamp) -> list[str]:
            weekday = int(target_date.weekday())
            if weekday == 6:
                return ["sunday", "day", "saturday"]
            if weekday == 5:
                return ["saturday", "day", "sunday"]
            return ["day", "sunday", "saturday"]

        for source_id, hedge_value in source_fill_groups.items():
            if str(source_id) not in meta_idx.index:
                continue
            src = meta_idx.loc[str(source_id)]
            src_type = str(src["product_type"]).lower()
            src_start = pd.to_datetime(src["start_date"], errors="coerce")
            src_end = pd.to_datetime(src["end_date"], errors="coerce")
            if pd.isna(src_start) or pd.isna(src_end):
                continue

            src_days = pd.date_range(src_start.normalize(), src_end.normalize(), freq="D")
            src_holiday_days = [day for day in src_days if day in holiday_dates]
            if not src_holiday_days:
                continue

            for src_holiday_day in src_holiday_days:
                target_holiday_date = _resolve_target_holiday_date(src_holiday_day)
                if target_holiday_date is None or target_holiday_date not in zero_days_pre_fill:
                    continue

                preferred_types = _preferred_single_day_types(target_holiday_date)
                candidate_mask = (
                    meta["product_type"].astype(str).str.lower().isin(preferred_types)
                    & (meta["load_type"] == src["load_type"])
                    & (meta["region"] == src["region"])
                    & (meta["market"] == src["market"])
                    & (meta["currency"] == src["currency"])
                    & (meta["underlying"] == src["underlying"])
                    & (meta["start_date"].dt.normalize() == target_holiday_date)
                    & (meta["end_date"].dt.normalize() == target_holiday_date)
                )
                single_day_target = meta.loc[candidate_mask].copy()
                if single_day_target.empty:
                    continue
                single_day_target["product_type_rank"] = single_day_target["product_type"].astype(str).str.lower().map(
                    {ptype: rank for rank, ptype in enumerate(preferred_types)}
                )
                single_day_target = single_day_target.sort_values(["product_type_rank", "instrument_id"])
                target_instrument_id = str(single_day_target.iloc[0]["instrument_id"])
                if target_instrument_id not in cov.columns:
                    continue

                target_day_slice = (cov.index >= target_holiday_date) & (cov.index < target_holiday_date + pd.Timedelta(days=1))
                if not target_day_slice.any():
                    continue

                # Apply the full source hedge value as requested, but only on days that stayed
                # fully zero after the standard mapping logic completed.
                out_series.loc[target_day_slice] = out_series.loc[target_day_slice] + (cov.loc[target_day_slice, target_instrument_id] * hedge_value)
                holiday_fill_details.append({
                    "source_instrument_id": str(source_id),
                    "mapped_instrument_id": target_instrument_id,
                    "source_holiday_dates": src_holiday_day.strftime("%Y-%m-%d"),
                    "target_holiday_dates": target_holiday_date.strftime("%Y-%m-%d"),
                    "hedge_value_used": float(hedge_value),
                    "mapping_route": "post_zero_day_fill",
                })
                zero_days_pre_fill.discard(target_holiday_date)

        # Second pass: for days still fully zero, use the closest source single-day
        # contract and apply it on the target day product.
        # For target holidays, only nearest source holidays are allowed.
        if target_fill_year is not None and zero_days_pre_fill:
            source_meta_ids = [str(iid) for iid in source_fill_groups.index if str(iid) in meta_idx.index]
            source_base_year = None
            if source_meta_ids:
                source_base_year = int(
                    min(pd.to_datetime(meta_idx.loc[iid, "start_date"], errors="coerce").year for iid in source_meta_ids)
                )

            source_candidates: list[dict[str, object]] = []
            if source_base_year is not None:
                for source_id, hedge_value in source_fill_groups.items():
                    source_id_str = str(source_id)
                    if source_id_str not in meta_idx.index:
                        continue
                    src = meta_idx.loc[source_id_str]
                    src_start = pd.to_datetime(src["start_date"], errors="coerce")
                    if pd.isna(src_start):
                        continue

                    shifted_year = target_fill_year + (int(src_start.year) - source_base_year)
                    shifted_anchor = (src_start + pd.DateOffset(years=shifted_year - int(src_start.year))).normalize()
                    source_candidates.append(
                        {
                            "source_instrument_id": source_id_str,
                            "hedge_value": float(hedge_value),
                            "anchor_date": shifted_anchor,
                            "load_type": src["load_type"],
                            "region": src["region"],
                            "market": src["market"],
                            "currency": src["currency"],
                            "underlying": src["underlying"],
                        }
                    )

            for target_zero_day in sorted(zero_days_pre_fill):
                target_is_holiday = target_zero_day in holiday_dates
                target_holiday_names = sorted(holiday_names_by_date.get(target_zero_day, set()))

                preferred_types = _preferred_single_day_types(target_zero_day)
                candidate_target_mask = (
                    meta["product_type"].astype(str).str.lower().isin(preferred_types)
                    & (meta["start_date"].dt.normalize() == target_zero_day)
                    & (meta["end_date"].dt.normalize() == target_zero_day)
                )
                target_day_contracts = meta.loc[candidate_target_mask].copy()
                if target_day_contracts.empty:
                    continue

                target_day_contracts["product_type_rank"] = target_day_contracts["product_type"].astype(str).str.lower().map(
                    {ptype: rank for rank, ptype in enumerate(preferred_types)}
                )

                ranked_sources = sorted(
                    [
                        row
                        for row in source_candidates
                        if (not target_is_holiday) or (pd.to_datetime(row["anchor_date"]).normalize() in holiday_dates)
                    ],
                    key=lambda row: (
                        abs((pd.to_datetime(row["anchor_date"]) - target_zero_day).days),
                        str(row["source_instrument_id"]),
                    ),
                )

                target_day_slice = (
                    (cov.index >= target_zero_day)
                    & (cov.index < target_zero_day + pd.Timedelta(days=1))
                )
                if not target_day_slice.any():
                    continue

                filled = False
                filled_target_ids: set[str] = set()
                all_target_ids = set(target_day_contracts["instrument_id"].astype(str).tolist())
                for src_row in ranked_sources:
                    same_family_contracts = target_day_contracts[
                        (target_day_contracts["load_type"] == src_row["load_type"])
                        & (target_day_contracts["region"] == src_row["region"])
                        & (target_day_contracts["market"] == src_row["market"])
                        & (target_day_contracts["currency"] == src_row["currency"])
                        & (target_day_contracts["underlying"] == src_row["underlying"])
                        & (~target_day_contracts["instrument_id"].astype(str).isin(filled_target_ids))
                    ].sort_values(["product_type_rank", "instrument_id"])

                    if same_family_contracts.empty:
                        continue

                    target_instrument_id = str(same_family_contracts.iloc[0]["instrument_id"])
                    if target_instrument_id not in cov.columns:
                        continue

                    hedge_value = float(src_row["hedge_value"])
                    out_series.loc[target_day_slice] = out_series.loc[target_day_slice] + (
                        cov.loc[target_day_slice, target_instrument_id] * hedge_value
                    )
                    mapping_route = "post_zero_day_nonholiday_nearest"
                    if target_is_holiday:
                        mapping_route = "post_zero_day_holiday_nearest_with_warning"

                    nearest_day_fill_details.append(
                        {
                            "source_instrument_id": str(src_row["source_instrument_id"]),
                            "mapped_instrument_id": target_instrument_id,
                            "source_holiday_dates": pd.to_datetime(src_row["anchor_date"]).strftime("%Y-%m-%d"),
                            "target_holiday_dates": target_zero_day.strftime("%Y-%m-%d"),
                            "hedge_value_used": hedge_value,
                            "mapping_route": mapping_route,
                        }
                    )
                    filled = True
                    filled_target_ids.add(target_instrument_id)
                    if filled_target_ids >= all_target_ids:
                        break

                if filled:
                    if target_is_holiday:
                        holiday_names_text = ", ".join(target_holiday_names) if target_holiday_names else "unknown_holiday"
                        warnings.warn(
                            "Zero target holiday day filled by nearest-holiday fallback: "
                            f"{target_zero_day.strftime('%Y-%m-%d')} ({holiday_names_text})"
                        )
                    zero_days_pre_fill.discard(target_zero_day)

    # Clip to configured date window, inclusive end day.
    start_ts = pd.to_datetime(start_date, errors="coerce")
    end_ts = pd.to_datetime(end_date, errors="coerce")
    if pd.notna(start_ts) and pd.notna(end_ts):
        end_inclusive = end_ts + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)
        out_series = out_series.loc[(out_series.index >= start_ts) & (out_series.index <= end_inclusive)]

    out = out_series.to_frame(name=output_series_name)
    out.index.name = "timestamp"

    # Zero-day diagnostics: identify full calendar days with a zero aggregated profile.
    daily_out = out_series.groupby(out_series.index.floor("D")).sum()
    zero_day_index = daily_out[daily_out == 0].index
    zero_day_dates = [d.strftime("%Y-%m-%d") for d in zero_day_index]

    # Summarize mapping quality and output sparsity for quick run diagnostics.
    non_zero_coverage_cols = int((cov[available_instruments].abs().sum(axis=0) > 0).sum())
    non_zero_output_rows = int((out_series != 0).sum())

    debug_summary = {
        "input_rows": int(len(hedge_table)),
        "mapped_rows": int(len(work)),
        "unique_source_ids": int(source_ids.nunique()),
        "unique_mapped_ids": int(work["instrument_id"].nunique()),
        "available_instruments_in_coverage": int(len(available_instruments)),
        "missing_coverage_ids_count": int(len(missing_coverage_ids)),
        "non_zero_coverage_columns": non_zero_coverage_cols,
        "non_zero_output_rows": non_zero_output_rows,
        "total_output_rows": int(len(out_series)),
        "zero_day_count": int(len(zero_day_dates)),
        "zero_day_dates": zero_day_dates,
    }

    # Holiday mapping report: source holiday exposure that stayed on holiday dates.
    holiday_mapping_df = mapping_df[
        mapping_df.get("source_contains_holiday", False).fillna(False)
        & mapping_df.get("target_contains_holiday", False).fillna(False)
    ]
    holiday_mapping_details = (
        holiday_mapping_df[
            [
                "source_instrument_id",
                "mapped_instrument_id",
                "source_holiday_dates",
                "target_holiday_dates",
                "mapping_route",
            ]
        ]
        .drop_duplicates()
        .to_dict(orient="records")
    )

    # Replacement-else report: source holiday exposure that used non-primary fallback paths
    # or no longer lands on holiday dates in target mapping.
    fallback_routes = {
        "short_bucket_ordinal",
        "final_bucket_ordinal",
        "month_day_fallback",
    }
    replacement_else_df = mapping_df[
        mapping_df.get("source_contains_holiday", False).fillna(False)
        & (
            ~mapping_df.get("target_contains_holiday", False).fillna(False)
            | mapping_df.get("mapping_route", "").isin(fallback_routes)
        )
    ]
    holiday_replacement_details = (
        replacement_else_df[
            [
                "source_instrument_id",
                "mapped_instrument_id",
                "source_holiday_dates",
                "target_holiday_dates",
                "mapping_route",
            ]
        ]
        .drop_duplicates()
        .to_dict(orient="records")
    )

    if holiday_fill_details:
        holiday_replacement_details.extend(holiday_fill_details)
    if nearest_day_fill_details:
        holiday_replacement_details.extend(nearest_day_fill_details)

    debug_summary["holiday_mapping_count"] = int(len(holiday_mapping_details))
    debug_summary["holiday_replaced_else_count"] = int(len(holiday_replacement_details))

    unmatched_ids = sorted(set(unmatched_products + unmatched_source_ids + missing_coverage_ids))
    return out, mapping_df, unmatched_ids, debug_summary, holiday_mapping_details, holiday_replacement_details


def _build_period_token(start_date: str | None, end_date: str | None) -> str:
    """Create the period token for auto-generated output filenames.

    Example token: 20280101_to_20281231. Returns full_period if dates are
    missing or invalid.
    """
    # Build a stable filename token from parsed date bounds.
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
    # Include period and timestamp so each run gets a unique output name.
    period_token = _build_period_token(start_date, end_date)
    current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
    # Example: output_hedge_timeseries_h_20280101_to_20281231_20260630_120000.csv
    return Path(f"output_hedge_timeseries_{HARD_OUTPUT_FILENAME_TOKEN}_{period_token}_{current_time}.csv")


def _write_output(path: Path, df: pd.DataFrame, output_sheet: str) -> None:
    """Write output DataFrame to Excel or CSV, based on file extension."""
    # Write by extension, with an in-memory Excel fallback for file handle issues.
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        excel_df = df.copy()
        if isinstance(excel_df.index, pd.DatetimeIndex) and excel_df.index.tz is not None:
            excel_df.index = excel_df.index.tz_localize(None)
        try:
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                excel_df.to_excel(writer, sheet_name=output_sheet, index=True)
        except OSError:
            # Some file systems reject direct workbook writes but allow writing raw bytes afterward.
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
    # Execute the end-to-end conversion using the configured runtime constants.
    input_table = _resolve_single_input_excel(HARD_INPUT_DIR)
    output_file = HARD_OUTPUT_FILE
    output_dir = HARD_OUTPUT_DIR
    holiday_calendar_dir = HARD_HOLIDAY_CALENDAR_DIR
    holiday_country = HARD_HOLIDAY_COUNTRY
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
    write_holiday_calendar = HARD_WRITE_HOLIDAY_CALENDAR
    holiday_calendar_file = HARD_HOLIDAY_CALENDAR_FILE
    use_holiday_csv_first = HARD_USE_HOLIDAY_CSV_FIRST
    include_regional_holidays = HARD_INCLUDE_REGIONAL_HOLIDAYS
    requested_output = (
        output_file
        if output_file is not None
        else _build_default_output_filename(start_date, end_date)
    )
    output_path = output_dir / requested_output.name

    metadata = pd.read_parquet(metadata_parquet)
    hedge_table = _read_hedge_table(input_table, sheet)

    if HARD_INSTRUMENT_COLUMN not in hedge_table.columns:
        # Collect the configured runtime inputs and output settings for this run.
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

    holiday_calendar, holiday_calendar_source = load_or_build_holiday_calendar(
        csv_path=holiday_calendar_dir / holiday_calendar_file.name,
        country_code=holiday_country,
        start_year=HARD_HOLIDAY_CALENDAR_START_YEAR,
        end_year=HARD_HOLIDAY_CALENDAR_END_YEAR,
        prefer_csv=use_holiday_csv_first,
        include_regional=include_regional_holidays,
    )

    (
        out,
        mapping_df,
        unmatched_source_products,
        debug_summary,
        holiday_mapping_details,
        holiday_replacement_details,
    ) = build_timeseries_from_forwards(
        hedge_table=hedge_table,
        coverage=coverage,
        metadata=metadata,
        instrument_col=instrument_col,
        value_col=value_col,
        start_date=start_date,
        end_date=end_date,
        output_series_name=series_name,
        holiday_calendar=holiday_calendar,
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

    holiday_calendar_path: Path | None = None
    if write_holiday_calendar:
        holiday_calendar_path = write_holiday_calendar_csv(
            output_dir=holiday_calendar_dir,
            file_name=holiday_calendar_file,
            country_code=holiday_country,
            start_year=HARD_HOLIDAY_CALENDAR_START_YEAR,
            end_year=HARD_HOLIDAY_CALENDAR_END_YEAR,
            include_regional=include_regional_holidays,
        )

    return {
        "input_table": input_table,
        "output_paths": written_paths,
        "mapping_path": mapping_path,
        "holiday_calendar_path": holiday_calendar_path,
        "holiday_calendar_source": holiday_calendar_source,
        "holiday_calendar_country": holiday_country,
        "instrument_col": instrument_col,
        "value_col": value_col,
        "series_name": series_name,
        "output_frequency": frequency_label,
        "rows_written": len(out),
        "timeseries": out,
        "instrument_mapping": mapping_df,
        "all_products_matched": len(unmatched_source_products) == 0,
        "unmatched_products": unmatched_source_products,
        "holiday_mapping_details": holiday_mapping_details,
        "holiday_replacement_details": holiday_replacement_details,
        "debug_summary": debug_summary,
    }


if __name__ == "__main__":
    result = run_conversion()
    print("Done")
    print("Output paths:", result["output_paths"])
    print("Rows written:", result["rows_written"])
    print("Debug summary:", result["debug_summary"])

    # Print zero-output day diagnostics explicitly for quick review.
    zero_day_count = result["debug_summary"].get("zero_day_count", 0)
    zero_day_dates = result["debug_summary"].get("zero_day_dates", [])
    print(f"Zero days: {zero_day_count}")
    print("Zero day dates:", zero_day_dates)

    # Print holiday-to-holiday mapping details with route labels.
    print("Holiday source -> target mappings:")
    if result["holiday_mapping_details"]:
        for row in result["holiday_mapping_details"]:
            print(
                f"  {row['source_holiday_dates']} -> {row['target_holiday_dates']} "
                f"[{row['mapping_route']}] "
                f"({row['source_instrument_id']} -> {row['mapped_instrument_id']})"
            )
    else:
        print("  none")

    # Print holiday rows that were replaced by fallback/else routes.
    print("Holiday replaced-else rows (with dates):")
    if result["holiday_replacement_details"]:
        for row in result["holiday_replacement_details"]:
            print(
                f"  {row['source_holiday_dates']} -> {row['target_holiday_dates']} "
                f"[{row['mapping_route']}] "
                f"({row['source_instrument_id']} -> {row['mapped_instrument_id']})"
            )
    else:
        print("  none")


