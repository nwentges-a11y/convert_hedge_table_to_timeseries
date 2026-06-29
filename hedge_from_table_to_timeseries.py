"""Create a power hedge time series from a forward product table.

The hedge table can contain products like Jan28Base / Jan28Peak and also
friendly aliases like "Januar Base 2028". Product matching is resolved with
the metadata parquet.
"""

from __future__ import annotations

import argparse
import difflib
import re
from pathlib import Path

import pandas as pd


DEFAULT_DATA_DIR = Path(r"C:\Users\nwent\OneDrive\Arbeit\Projects\Hedging\utils\data")
DEFAULT_COVERAGE_PATH = DEFAULT_DATA_DIR / "hedge_instruments_coverage.parquet"
DEFAULT_METADATA_PATH = DEFAULT_DATA_DIR / "hedge_instruments_metadata.parquet"

# Optional in-code defaults for output window.
# Set to values like "2028-01-01" / "2028-12-31" or keep None.
DEFAULT_OUTPUT_START_DATE: str | None = None
DEFAULT_OUTPUT_END_DATE: str | None = None

OUTPUT_FREQUENCY_MAP = {
    "1/4-hourly": "15min",
    "hourly": "h",
    "daily": "D",
}

MONTH_ALIASES = {
    "jan": "jan",
    "january": "jan",
    "januar": "jan",
    "feb": "feb",
    "february": "feb",
    "februar": "feb",
    "mar": "mar",
    "march": "mar",
    "maerz": "mar",
    "maerz": "mar",
    "apr": "apr",
    "april": "apr",
    "may": "may",
    "mai": "may",
    "jun": "jun",
    "june": "jun",
    "juni": "jun",
    "jul": "jul",
    "july": "jul",
    "juli": "jul",
    "aug": "aug",
    "august": "aug",
    "sep": "sep",
    "sept": "sep",
    "september": "sep",
    "oct": "oct",
    "okt": "oct",
    "october": "oct",
    "oktober": "oct",
    "nov": "nov",
    "november": "nov",
    "dec": "dec",
    "dez": "dec",
    "december": "dec",
    "dezember": "dec",
}


def _normalize_text(value: str) -> str:
    norm = str(value).strip().lower()
    norm = norm.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue").replace("ß", "ss")
    norm = re.sub(r"[^a-z0-9]+", " ", norm)
    tokens = [MONTH_ALIASES.get(tok, tok) for tok in norm.split()]
    return "".join(tokens)


def _read_hedge_table(path: Path, sheet_name: str | None) -> pd.DataFrame:
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        if sheet_name:
            return pd.read_excel(path, sheet_name=sheet_name)
        return pd.read_excel(path)
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    raise ValueError(f"Unsupported hedge table format: {path.suffix}")


def _resolve_column(columns: list[str], requested: str | None, candidates: tuple[str, ...], label: str) -> str:
    lowered = {c.lower(): c for c in columns}
    if requested:
        if requested in columns:
            return requested
        if requested.lower() in lowered:
            return lowered[requested.lower()]
        raise ValueError(f"Requested {label} column '{requested}' not found. Available: {columns}")
    for candidate in candidates:
        if candidate.lower() in lowered:
            return lowered[candidate.lower()]
    raise ValueError(f"Could not detect {label} column. Available: {columns}")


def _build_product_lookup(metadata: pd.DataFrame) -> dict[str, list[str]]:
    lookup: dict[str, list[str]] = {}

    for _, row in metadata.iterrows():
        instrument_id = str(row["instrument_id"])
        name = str(row["name"])
        product_type = str(row["product_type"])
        load_type = str(row["load_type"])
        start = pd.to_datetime(row["start_date"], errors="coerce")

        aliases = {name}
        if pd.notna(start):
            year4 = start.year
            year2 = year4 % 100
            month_name = start.strftime("%b")
            if product_type == "month":
                aliases.add(f"{month_name}{year2:02d}{load_type.title()}")
                aliases.add(f"{month_name} {year4} {load_type}")
                aliases.add(f"{month_name} {year2:02d} {load_type}")

                month_de = {
                    1: "januar",
                    2: "februar",
                    3: "maerz",
                    4: "april",
                    5: "mai",
                    6: "juni",
                    7: "juli",
                    8: "august",
                    9: "september",
                    10: "oktober",
                    11: "november",
                    12: "dezember",
                }[start.month]
                aliases.add(f"{month_de} {load_type} {year4}")
                aliases.add(f"{month_de} {load_type} {year2:02d}")
                aliases.add(f"{month_de} {load_type}")

            if product_type == "quarter":
                quarter = ((start.month - 1) // 3) + 1
                aliases.add(f"Q{quarter}{year2:02d}{load_type.title()}")
                aliases.add(f"Q{quarter} {year4} {load_type}")

            if product_type == "year":
                aliases.add(f"Cal{year2:02d}{load_type.title()}")
                aliases.add(f"Calendar {year4} {load_type}")

        for alias in aliases:
            key = _normalize_text(alias)
            existing = lookup.setdefault(key, [])
            if instrument_id not in existing:
                existing.append(instrument_id)

    return lookup


def _resolve_instrument_ids(
    hedge_products: pd.Series,
    metadata: pd.DataFrame,
    start_date: str | None,
    end_date: str | None,
) -> pd.Series:
    lookup = _build_product_lookup(metadata)
    meta_indexed = metadata.set_index("instrument_id")
    window_start = pd.to_datetime(start_date, errors="coerce") if start_date else None
    window_end = pd.to_datetime(end_date, errors="coerce") if end_date else None

    def pick_one(product: str) -> str:
        key = _normalize_text(product)
        ids = lookup.get(key, [])
        if not ids:
            names = metadata["name"].astype(str).tolist()
            suggestions = difflib.get_close_matches(str(product), names, n=5, cutoff=0.4)
            suffix = f" Closest names: {suggestions}" if suggestions else ""
            raise ValueError(f"Unknown forward product '{product}'.{suffix}")

        if len(ids) == 1:
            return ids[0]

        if window_start is not None and window_end is not None:
            filtered = []
            for instrument_id in ids:
                row = meta_indexed.loc[instrument_id]
                ins_start = pd.to_datetime(row["start_date"], errors="coerce")
                ins_end = pd.to_datetime(row["end_date"], errors="coerce")
                if pd.isna(ins_start) or pd.isna(ins_end):
                    continue
                if not (ins_end < window_start or ins_start > window_end):
                    filtered.append(instrument_id)
            if len(filtered) == 1:
                return filtered[0]
            if filtered:
                ids = filtered

        details = meta_indexed.loc[ids, ["name", "start_date", "end_date"]]
        raise ValueError(
            "Ambiguous forward product "
            f"'{product}'. Matches: {details.reset_index().to_dict(orient='records')}"
        )

    return hedge_products.apply(pick_one)


def _resample_series(series: pd.Series, output_frequency: str) -> pd.Series:
    freq = OUTPUT_FREQUENCY_MAP[output_frequency]
    if output_frequency == "1/4-hourly":
        return series.resample(freq).ffill()
    return series.resample(freq).mean()


def _align_to_index_timezone(ts: pd.Series, dt_value: str, is_end: bool = False) -> pd.Timestamp:
    dt = pd.to_datetime(dt_value)
    value_text = str(dt_value).strip()
    if is_end and re.fullmatch(r"\d{4}-\d{2}-\d{2}", value_text):
        dt = dt + pd.Timedelta(days=1) - pd.Timedelta(microseconds=1)

    tz = ts.index.tz
    if tz is None:
        if getattr(dt, "tzinfo", None) is not None:
            dt = dt.tz_localize(None)
        return dt
    if getattr(dt, "tzinfo", None) is None:
        return dt.tz_localize(tz)
    return dt.tz_convert(tz)


def build_timeseries_from_forwards(
    hedge_table: pd.DataFrame,
    coverage: pd.DataFrame,
    metadata: pd.DataFrame,
    instrument_col: str,
    value_col: str,
    output_frequency: str,
    start_date: str | None,
    end_date: str | None,
) -> pd.DataFrame:
    if "datetime" not in coverage.columns:
        raise ValueError("Coverage parquet must contain a 'datetime' column.")

    work = hedge_table[[instrument_col, value_col]].copy()
    work[value_col] = pd.to_numeric(work[value_col], errors="coerce")
    work = work.dropna(subset=[instrument_col, value_col])
    if work.empty:
        raise ValueError("No valid rows in hedge table after cleaning.")

    resolved_ids = _resolve_instrument_ids(work[instrument_col], metadata, start_date, end_date)
    work = work.assign(instrument_id=resolved_ids)

    coverage_indexed = coverage.copy()
    coverage_indexed["datetime"] = pd.to_datetime(coverage_indexed["datetime"], errors="coerce")
    coverage_indexed = coverage_indexed.dropna(subset=["datetime"]).set_index("datetime")

    ts = pd.Series(0.0, index=coverage_indexed.index, name="hedged_mw")

    for _, row in work.iterrows():
        instrument_id = row["instrument_id"]
        if instrument_id not in coverage_indexed.columns:
            raise ValueError(f"Instrument '{instrument_id}' not found in coverage parquet columns.")
        ts = ts.add(coverage_indexed[instrument_id].fillna(0.0) * float(row[value_col]), fill_value=0.0)

    ts = ts.sort_index()

    if start_date:
        start_ts = _align_to_index_timezone(ts, start_date, is_end=False)
        ts = ts[ts.index >= start_ts]
    if end_date:
        end_ts = _align_to_index_timezone(ts, end_date, is_end=True)
        ts = ts[ts.index <= end_ts]
    if ts.empty:
        raise ValueError("No rows in requested date range after applying filters.")

    ts = _resample_series(ts, output_frequency)
    out = ts.rename_axis("timestamp").reset_index(name="hedged_mw")
    return out


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Create power hedge time series from forward products.",
    )
    parser.add_argument("input_table", type=Path, help="Path to hedge table (xlsx or csv)")
    parser.add_argument("output_file", type=Path, help="Path to output file (xlsx or csv)")
    parser.add_argument(
        "--sheet",
        default="hedge",
        help="Sheet name when input is Excel (default: hedge)",
    )
    parser.add_argument(
        "--instrument-col",
        default=None,
        help="Forward product column in hedge table (auto-detected if omitted)",
    )
    parser.add_argument(
        "--value-col",
        default="hedge_volume_mw",
        help="Numeric value column used for weighting coverage (default: hedge_volume_mw)",
    )
    parser.add_argument(
        "--coverage-parquet",
        type=Path,
        default=DEFAULT_COVERAGE_PATH,
        help="Path to hedge_instruments_coverage parquet",
    )
    parser.add_argument(
        "--metadata-parquet",
        type=Path,
        default=DEFAULT_METADATA_PATH,
        help="Path to hedge_instruments_metadata parquet",
    )
    parser.add_argument(
        "--output-frequency",
        choices=list(OUTPUT_FREQUENCY_MAP.keys()),
        default="hourly",
        help="Output frequency: 1/4-hourly, hourly, or daily",
    )
    parser.add_argument(
        "--start-date",
        default=DEFAULT_OUTPUT_START_DATE,
        help=(
            "Optional output start date "
            f"(default: {DEFAULT_OUTPUT_START_DATE if DEFAULT_OUTPUT_START_DATE else 'None'})"
        ),
    )
    parser.add_argument(
        "--end-date",
        default=DEFAULT_OUTPUT_END_DATE,
        help=(
            "Optional output end date "
            f"(default: {DEFAULT_OUTPUT_END_DATE if DEFAULT_OUTPUT_END_DATE else 'None'})"
        ),
    )
    parser.add_argument(
        "--list-products",
        action="store_true",
        help="Print available forward products from metadata and exit",
    )
    return parser


def _write_output(path: Path, df: pd.DataFrame) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() in {".xlsx", ".xlsm", ".xls"}:
        df.to_excel(path, index=False)
        return
    df.to_csv(path, index=False)


def main() -> None:
    args = build_parser().parse_args()
    metadata = pd.read_parquet(args.metadata_parquet)

    if args.list_products:
        products = (
            metadata[["name", "product_type", "load_type", "start_date", "end_date"]]
            .sort_values(["start_date", "name"])
            .reset_index(drop=True)
        )
        print(products.to_string(index=False))
        return

    hedge_table = _read_hedge_table(args.input_table, args.sheet)
    instrument_col = _resolve_column(
        list(hedge_table.columns),
        args.instrument_col,
        ("instrument", "forward_product", "product", "instrument_name", "name"),
        "instrument",
    )
    value_col = _resolve_column(list(hedge_table.columns), args.value_col, ("hedge_volume_mw",), "value")

    coverage = pd.read_parquet(args.coverage_parquet)
    out = build_timeseries_from_forwards(
        hedge_table=hedge_table,
        coverage=coverage,
        metadata=metadata,
        instrument_col=instrument_col,
        value_col=value_col,
        output_frequency=args.output_frequency,
        start_date=args.start_date,
        end_date=args.end_date,
    )

    _write_output(args.output_file, out)
    print(f"Instrument column: {instrument_col}")
    print(f"Value column: {value_col}")
    print(f"Output frequency: {args.output_frequency}")
    print(f"Wrote {len(out)} rows to {args.output_file}")


if __name__ == "__main__":
    main()
