# hedge_table_to_timeseries

Utility script to convert a forward hedge table into a power hedge time series.

## Features

- Resolves forward products (for example Jan28Base, Jan28Peak, Januar Base) using metadata.
- Builds weighted hedge profiles using instrument coverage data.
- Supports output frequencies: 1/4-hourly, hourly, daily.
- Supports configurable start and end date filters.

## Usage

```bash
python hedge_from_table_to_timeseries.py input_hedge_table.xlsx output_hedge_timeseries.xlsx --sheet hedge --instrument-col instrument --value-col hedge_volume_mw --output-frequency hourly --start-date 2028-01-01 --end-date 2028-12-31
```