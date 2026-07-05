from __future__ import annotations

import importlib
from pathlib import Path

import pandas as pd

try:
    pyholidays = importlib.import_module("holidays")
except ImportError:  # Optional dependency, fallback logic stays available.
    pyholidays = None


GERMAN_STATE_CODES = [
    "BW", "BY", "BE", "BB", "HB", "HH", "HE", "MV",
    "NI", "NW", "RP", "SL", "SN", "ST", "SH", "TH",
]

HOLIDAY_OUTPUT_COLUMNS = [
    "date",
    "year",
    "holiday_name",
    "scope",
    "states",
    "calendar_country",
    "calendar_include_regional",
]


def _normalize_supported_country(country_code: str) -> str:
    """Normalize and validate the currently supported holiday country code."""
    # Keep the public interface extensible while supporting Germany only for now.
    normalized = str(country_code).strip().upper()
    if normalized != "DE":
        raise ValueError(f"Unsupported holiday country code: {country_code}. Only 'DE' is supported right now.")
    return normalized


def _finalize_holiday_frame(
    holidays: pd.DataFrame,
    country_code: str,
    include_regional: bool,
) -> pd.DataFrame:
    """Normalize, annotate, and order the holiday output DataFrame."""
    # Keep all holiday outputs in one stable schema for CSV reuse and validation.
    holidays = holidays.copy()
    holidays["date"] = pd.to_datetime(holidays["date"], errors="coerce")
    holidays = holidays.dropna(subset=["date", "holiday_name"])
    holidays["holiday_name"] = holidays["holiday_name"].astype(str)
    holidays["scope"] = holidays["scope"].astype(str)
    holidays["states"] = holidays["states"].astype(str)
    holidays["year"] = holidays["date"].dt.year
    holidays["calendar_country"] = country_code
    holidays["calendar_include_regional"] = bool(include_regional)
    holidays = holidays.drop_duplicates(subset=["date", "holiday_name", "states"])
    holidays = holidays.sort_values(["date", "holiday_name"]).reset_index(drop=True)
    return holidays[HOLIDAY_OUTPUT_COLUMNS]


def _easter_sunday(year: int) -> pd.Timestamp:
    """Return Easter Sunday for Gregorian year using Anonymous Gregorian algorithm."""
    # Compute movable Easter date, used by multiple holiday formulas.
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = ((h + l - 7 * m + 114) % 31) + 1
    return pd.Timestamp(year=year, month=month, day=day)


def build_holiday_calendar(
    country_code: str,
    start_year: int,
    end_year: int,
    include_regional: bool = True,
) -> pd.DataFrame:
    """Build German holidays (nationwide and optionally regional) for a year range."""
    country_code = _normalize_supported_country(country_code)
    # Prefer the maintained holiday package for correct official dates.
    if pyholidays is not None:
        years = list(range(start_year, end_year + 1))
        national_holidays = pyholidays.country_holidays(country_code, years=years)

        national_rows = [
            {
                "date": pd.Timestamp(date_key),
                "holiday_name": str(name),
                "scope": "national",
                "states": "DE",
            }
            for date_key, name in national_holidays.items()
        ]

        if not include_regional:
            return _finalize_holiday_frame(
                holidays=pd.DataFrame(national_rows),
                country_code=country_code,
                include_regional=include_regional,
            )

        regional_map: dict[tuple[pd.Timestamp, str], set[str]] = {}
        national_keys = {(pd.Timestamp(date_key), str(name)) for date_key, name in national_holidays.items()}

        for state_code in GERMAN_STATE_CODES:
            state_holidays = pyholidays.country_holidays(country_code, years=years, subdiv=state_code)
            for date_key, name in state_holidays.items():
                key = (pd.Timestamp(date_key), str(name))
                if key in national_keys:
                    continue
                regional_map.setdefault(key, set()).add(state_code)

        regional_rows = [
            {
                "date": key[0],
                "holiday_name": key[1],
                "scope": "regional",
                "states": ";".join(sorted(states)),
            }
            for key, states in regional_map.items()
        ]

        return _finalize_holiday_frame(
            holidays=pd.DataFrame(national_rows + regional_rows),
            country_code=country_code,
            include_regional=include_regional,
        )

    # Fallback: deterministic rule-based holiday generation.
    # Build a normalized holiday table with date, name, scope, and state coverage.
    rows: list[dict[str, object]] = []

    for year in range(start_year, end_year + 1):
        easter = _easter_sunday(year)

        rows.extend(
            [
                {"date": pd.Timestamp(year=year, month=1, day=1), "holiday_name": "Neujahr", "scope": "national", "states": "DE"},
                {"date": easter - pd.Timedelta(days=2), "holiday_name": "Karfreitag", "scope": "national", "states": "DE"},
                {"date": easter + pd.Timedelta(days=1), "holiday_name": "Ostermontag", "scope": "national", "states": "DE"},
                {"date": pd.Timestamp(year=year, month=5, day=1), "holiday_name": "Tag der Arbeit", "scope": "national", "states": "DE"},
                {"date": easter + pd.Timedelta(days=39), "holiday_name": "Christi Himmelfahrt", "scope": "national", "states": "DE"},
                {"date": easter + pd.Timedelta(days=50), "holiday_name": "Pfingstmontag", "scope": "national", "states": "DE"},
                {"date": pd.Timestamp(year=year, month=10, day=3), "holiday_name": "Tag der Deutschen Einheit", "scope": "national", "states": "DE"},
                {"date": pd.Timestamp(year=year, month=12, day=25), "holiday_name": "1. Weihnachtstag", "scope": "national", "states": "DE"},
                {"date": pd.Timestamp(year=year, month=12, day=26), "holiday_name": "2. Weihnachtstag", "scope": "national", "states": "DE"},
            ]
        )

        if include_regional:
            nov23 = pd.Timestamp(year=year, month=11, day=23)
            delta_days = (nov23.weekday() - 2) % 7  # Wednesday=2
            buss_und_bettag = nov23 - pd.Timedelta(days=delta_days)

            rows.extend(
                [
                    {"date": pd.Timestamp(year=year, month=1, day=6), "holiday_name": "Heilige Drei Koenige", "scope": "regional", "states": "BW;BY;ST"},
                    {"date": pd.Timestamp(year=year, month=3, day=8), "holiday_name": "Internationaler Frauentag", "scope": "regional", "states": "BE;MV"},
                    {"date": easter, "holiday_name": "Ostersonntag", "scope": "regional", "states": "BB"},
                    {"date": easter + pd.Timedelta(days=49), "holiday_name": "Pfingstsonntag", "scope": "regional", "states": "BB"},
                    {"date": easter + pd.Timedelta(days=60), "holiday_name": "Fronleichnam", "scope": "regional", "states": "BW;BY;HE;NW;RP;SL"},
                    {"date": pd.Timestamp(year=year, month=8, day=15), "holiday_name": "Mariae Himmelfahrt", "scope": "regional", "states": "SL;BY-partial"},
                    {"date": pd.Timestamp(year=year, month=9, day=20), "holiday_name": "Weltkindertag", "scope": "regional", "states": "TH"},
                    {"date": pd.Timestamp(year=year, month=10, day=31), "holiday_name": "Reformationstag", "scope": "regional", "states": "BB;HB;HH;MV;NI;SN;ST;SH;TH"},
                    {"date": pd.Timestamp(year=year, month=11, day=1), "holiday_name": "Allerheiligen", "scope": "regional", "states": "BW;BY;NW;RP;SL"},
                    {"date": buss_und_bettag, "holiday_name": "Buss- und Bettag", "scope": "regional", "states": "SN"},
                ]
            )

    return _finalize_holiday_frame(
        holidays=pd.DataFrame(rows),
        country_code=country_code,
        include_regional=include_regional,
    )


def load_or_build_holiday_calendar(
    csv_path: Path,
    country_code: str,
    start_year: int,
    end_year: int,
    prefer_csv: bool,
    include_regional: bool,
) -> tuple[pd.DataFrame, str]:
    """Load holiday calendar from CSV or generate it when unavailable/invalid."""
    country_code = _normalize_supported_country(country_code)
    # Prefer CSV for reproducibility; otherwise generate from deterministic rules.
    if prefer_csv and csv_path.exists():
        try:
            holidays = pd.read_csv(csv_path)
            required = {"date", "year", "holiday_name"}
            if required.issubset(set(holidays.columns)):
                for optional_col in ["scope", "states"]:
                    if optional_col not in holidays.columns:
                        holidays[optional_col] = ""
                for optional_col, default_value in [
                    ("calendar_country", ""),
                    ("calendar_include_regional", include_regional),
                ]:
                    if optional_col not in holidays.columns:
                        holidays[optional_col] = default_value
                metadata_matches = (
                    holidays["calendar_country"].astype(str).str.upper().eq(country_code).all()
                    and holidays["calendar_include_regional"].astype(str).str.lower().isin(
                        {str(bool(include_regional)).lower()}
                    ).all()
                )
                holidays = _finalize_holiday_frame(
                    holidays=holidays[[
                        "date",
                        "holiday_name",
                        "scope",
                        "states",
                        "calendar_country",
                        "calendar_include_regional",
                    ]],
                    country_code=country_code,
                    include_regional=include_regional,
                )
                if metadata_matches and not holidays.empty:
                    return holidays, "csv"
        except Exception:
            pass

    source = "library" if pyholidays is not None else "rules"
    return build_holiday_calendar(
        country_code=country_code,
        start_year=start_year,
        end_year=end_year,
        include_regional=include_regional,
    ), source


def write_holiday_calendar_csv(
    output_dir: Path,
    file_name: Path,
    country_code: str,
    start_year: int,
    end_year: int,
    include_regional: bool,
) -> Path:
    """Write German holiday calendar CSV and return its path."""
    # Materialize the generated calendar as a CSV artifact for reuse.
    holidays = build_holiday_calendar(
        country_code=country_code,
        start_year=start_year,
        end_year=end_year,
        include_regional=include_regional,
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / file_name.name
    holidays.to_csv(path, index=False, date_format="%Y-%m-%d")
    return path


# Backward-compatible aliases for older call sites and ad hoc commands.
build_german_public_holidays = build_holiday_calendar
load_or_build_german_public_holidays = load_or_build_holiday_calendar


if __name__ == "__main__":
    output_dir = Path(__file__).with_name("utils") / "data"
    file_name = Path("german_public_holidays_2021_2031.csv")
    output_path = write_holiday_calendar_csv(
        output_dir=output_dir,
        file_name=file_name,
        country_code="DE",
        start_year=2021,
        end_year=2031,
        include_regional=True,
    )
    print(output_path)
