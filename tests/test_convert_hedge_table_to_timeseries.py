import unittest
import warnings

import pandas as pd

import convert_hedge_table_to_timeseries as module


COMMON_FIELDS = {
    "region": "de",
    "market": "EEX",
    "currency": "EUR",
    "underlying": "power",
}


def metadata_row(
    instrument_id: str,
    product_type: str,
    load_type: str,
    start_date: str,
    end_date: str,
    name: str | None = None,
) -> dict[str, object]:
    row = {
        "instrument_id": instrument_id,
        "name": name or instrument_id,
        "product_type": product_type,
        "load_type": load_type,
        "start_date": start_date,
        "end_date": end_date,
    }
    row.update(COMMON_FIELDS)
    return row


def build_coverage(
    start: str,
    end: str,
    profiles: dict[str, callable],
) -> pd.DataFrame:
    index = pd.date_range(start=start, end=f"{end} 23:00:00", freq="h")
    data: dict[str, object] = {"datetime": index}
    for instrument_id, profile_fn in profiles.items():
        data[instrument_id] = [profile_fn(ts) for ts in index]
    return pd.DataFrame(data)


def flat_profile(value: float) -> callable:
    return lambda ts: value


def peak_profile(day_value: float, night_value: float = 0.0) -> callable:
    return lambda ts: day_value if 8 <= ts.hour < 20 else night_value


def scoped_profile(start_date: str, end_date: str, inner_profile: callable) -> callable:
    start_ts = pd.Timestamp(start_date)
    end_ts = pd.Timestamp(end_date)
    return lambda ts: inner_profile(ts) if start_ts <= ts.normalize() <= end_ts else 0.0


def holiday_calendar_df(rows: list[tuple[str, str]]) -> pd.DataFrame:
    return pd.DataFrame(rows, columns=["date", "holiday_name"])


class ConvertHedgeTableToTimeseriesTests(unittest.TestCase):
    def test_holiday_day_maps_to_matching_target_single_day_type(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row(
                    "day_base_src_holiday",
                    "day",
                    "base",
                    "2028-01-06",
                    "2028-01-06",
                ),
                metadata_row(
                    "saturday_base_target_holiday",
                    "saturday",
                    "base",
                    "2024-01-06",
                    "2024-01-06",
                ),
            ]
        )
        holidays = holiday_calendar_df(
            [
                ("2028-01-06", "Epiphany"),
                ("2024-01-06", "Epiphany"),
            ]
        )

        mapped_ids, unmatched_ids, debug_df = module._remap_instrument_ids_to_target_period(
            instrument_ids=pd.Series(["day_base_src_holiday"]),
            metadata=metadata,
            start_date="2024-01-01",
            end_date="2024-12-31",
            holiday_calendar=holidays,
        )

        self.assertEqual(["saturday_base_target_holiday"], mapped_ids.tolist())
        self.assertEqual([], unmatched_ids)
        self.assertEqual("day_holiday_name", debug_df.iloc[0]["mapping_route"])

    def test_weekend_mapping_is_one_to_one(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row("weekend_src_1", "weekend", "base", "2028-01-01", "2028-01-02"),
                metadata_row("weekend_src_2", "weekend", "base", "2028-01-08", "2028-01-09"),
                metadata_row("weekend_target_1", "weekend", "base", "2024-01-06", "2024-01-07"),
                metadata_row("weekend_target_2", "weekend", "base", "2024-01-13", "2024-01-14"),
            ]
        )
        holidays = holiday_calendar_df([])

        mapped_ids, unmatched_ids, debug_df = module._remap_instrument_ids_to_target_period(
            instrument_ids=pd.Series(["weekend_src_1", "weekend_src_2"]),
            metadata=metadata,
            start_date="2024-01-01",
            end_date="2024-12-31",
            holiday_calendar=holidays,
        )

        self.assertEqual([], unmatched_ids)
        self.assertEqual(2, len(set(mapped_ids.tolist())))
        self.assertEqual(
            {"weekend_target_1", "weekend_target_2"},
            set(mapped_ids.tolist()),
        )
        self.assertTrue(
            set(debug_df["mapping_route"]).issubset(
                {"weekend_unique_nearest_start", "weekend_unique_nearest_start_fallback"}
            )
        )

    def test_weekend_mapping_uses_best_overall_sequence_not_greedy_first_pick(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row("weekend_src_1", "weekend", "base", "2028-01-10", "2028-01-11"),
                metadata_row("weekend_src_2", "weekend", "base", "2028-01-11", "2028-01-12"),
                metadata_row("weekend_target_1", "weekend", "base", "2024-01-01", "2024-01-02"),
                metadata_row("weekend_target_2", "weekend", "base", "2024-01-12", "2024-01-13"),
            ]
        )
        holidays = holiday_calendar_df([])

        mapped_ids, unmatched_ids, _ = module._remap_instrument_ids_to_target_period(
            instrument_ids=pd.Series(["weekend_src_1", "weekend_src_2"]),
            metadata=metadata,
            start_date="2024-01-01",
            end_date="2024-12-31",
            holiday_calendar=holidays,
        )

        self.assertEqual([], unmatched_ids)
        self.assertEqual(["weekend_target_1", "weekend_target_2"], mapped_ids.tolist())

    def test_extra_weekend_does_not_reuse_an_existing_target_weekend(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row("weekend_src_1", "weekend", "base", "2028-01-01", "2028-01-02"),
                metadata_row("weekend_src_2", "weekend", "base", "2028-01-08", "2028-01-09"),
                metadata_row("weekend_src_3", "weekend", "base", "2028-01-15", "2028-01-16"),
                metadata_row("weekend_target_1", "weekend", "base", "2024-01-06", "2024-01-07"),
                metadata_row("weekend_target_2", "weekend", "base", "2024-01-13", "2024-01-14"),
            ]
        )
        holidays = holiday_calendar_df([])

        mapped_ids, unmatched_ids, debug_df = module._remap_instrument_ids_to_target_period(
            instrument_ids=pd.Series(["weekend_src_1", "weekend_src_2", "weekend_src_3"]),
            metadata=metadata,
            start_date="2024-01-01",
            end_date="2024-12-31",
            holiday_calendar=holidays,
        )

        mapped_list = mapped_ids.tolist()
        matched_target_ids = [mapped for mapped in mapped_list if mapped.startswith("weekend_target_")]
        self.assertEqual(2, len(matched_target_ids))
        self.assertEqual(2, len(set(matched_target_ids)))
        self.assertEqual(1, len(unmatched_ids))
        overflow_row = debug_df.loc[debug_df["source_instrument_id"] == unmatched_ids[0]].iloc[0]
        self.assertEqual("unmatched_identity", overflow_row["mapping_route"])

    def test_nonholiday_zero_day_fallback_fills_all_target_day_families(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row("src_day_base_1", "day", "base", "2028-01-01", "2028-01-01"),
                metadata_row("src_day_peak_1", "day", "peak", "2028-01-01", "2028-01-01"),
                metadata_row("src_day_base_2", "day", "base", "2028-01-02", "2028-01-02"),
                metadata_row("src_day_peak_2", "day", "peak", "2028-01-02", "2028-01-02"),
                metadata_row("target_day_base_live_1", "day", "base", "2024-01-01", "2024-01-01"),
                metadata_row("target_day_peak_live_1", "day", "peak", "2024-01-01", "2024-01-01"),
                metadata_row("target_day_base_live_2", "day", "base", "2024-01-02", "2024-01-02"),
                metadata_row("target_day_peak_live_2", "day", "peak", "2024-01-02", "2024-01-02"),
                metadata_row("target_day_base_zero", "day", "base", "2024-01-03", "2024-01-03"),
                metadata_row("target_day_peak_zero", "day", "peak", "2024-01-03", "2024-01-03"),
            ]
        )
        coverage = build_coverage(
            "2024-01-01",
            "2024-01-03",
            {
                "target_day_base_live_1": scoped_profile("2024-01-01", "2024-01-01", flat_profile(1.0)),
                "target_day_peak_live_1": scoped_profile("2024-01-01", "2024-01-01", peak_profile(1.0)),
                "target_day_base_live_2": scoped_profile("2024-01-02", "2024-01-02", flat_profile(1.0)),
                "target_day_peak_live_2": scoped_profile("2024-01-02", "2024-01-02", peak_profile(1.0)),
                "target_day_base_zero": scoped_profile("2024-01-03", "2024-01-03", flat_profile(1.0)),
                "target_day_peak_zero": scoped_profile("2024-01-03", "2024-01-03", peak_profile(1.0)),
            },
        )
        holidays = holiday_calendar_df([])
        hedge_table = pd.DataFrame(
            {
                module.HARD_INSTRUMENT_COLUMN: ["src_day_base_1", "src_day_peak_1", "src_day_base_2", "src_day_peak_2"],
                module.HARD_VALUE_COLUMN: [10.0, 5.0, 10.0, 5.0],
            }
        )

        out, _, _, debug_summary, _, holiday_replacement_details = module.build_timeseries_from_forwards(
            hedge_table=hedge_table,
            coverage=coverage,
            metadata=metadata,
            instrument_col=module.HARD_INSTRUMENT_COLUMN,
            value_col=module.HARD_VALUE_COLUMN,
            start_date="2024-01-01",
            end_date="2024-01-03",
            output_series_name=module.DEFAULT_SERIES_NAME,
            holiday_calendar=holidays,
        )

        fill_rows = [
            row
            for row in holiday_replacement_details
            if row.get("target_holiday_dates") == "2024-01-03"
            and row.get("mapping_route") == "post_zero_day_nonholiday_nearest"
        ]
        self.assertEqual(2, len(fill_rows))
        self.assertEqual(
            {"target_day_base_zero", "target_day_peak_zero"},
            {row["mapped_instrument_id"] for row in fill_rows},
        )
        self.assertEqual(0, debug_summary["zero_day_count"])

        filled_day = out.loc[
            (out.index >= pd.Timestamp("2024-01-03"))
            & (out.index < pd.Timestamp("2024-01-04")),
            module.DEFAULT_SERIES_NAME,
        ]
        self.assertGreater(float(filled_day.max()), float(filled_day.min()))

    def test_holiday_zero_day_nearest_holiday_fallback_warns(self) -> None:
        metadata = pd.DataFrame(
            [
                metadata_row("src_holiday_base", "day", "base", "2028-01-01", "2028-01-01"),
                metadata_row("src_holiday_peak", "day", "peak", "2028-01-01", "2028-01-01"),
                metadata_row("target_newyear_base", "day", "base", "2025-01-01", "2025-01-01"),
                metadata_row("target_newyear_peak", "day", "peak", "2025-01-01", "2025-01-01"),
                metadata_row("target_victory_base", "day", "base", "2025-05-08", "2025-05-08"),
                metadata_row("target_victory_peak", "day", "peak", "2025-05-08", "2025-05-08"),
            ]
        )
        coverage = build_coverage(
            "2025-05-08",
            "2025-05-08",
            {
                "target_newyear_base": scoped_profile("2025-01-01", "2025-01-01", flat_profile(1.0)),
                "target_newyear_peak": scoped_profile("2025-01-01", "2025-01-01", peak_profile(1.0)),
                "target_victory_base": scoped_profile("2025-05-08", "2025-05-08", flat_profile(1.0)),
                "target_victory_peak": scoped_profile("2025-05-08", "2025-05-08", peak_profile(1.0)),
            },
        )
        holidays = holiday_calendar_df(
            [
                ("2028-01-01", "New Year"),
                ("2025-01-01", "New Year"),
                ("2025-05-08", "Victory Day"),
            ]
        )
        hedge_table = pd.DataFrame(
            {
                module.HARD_INSTRUMENT_COLUMN: ["src_holiday_base", "src_holiday_peak"],
                module.HARD_VALUE_COLUMN: [8.0, 4.0],
            }
        )

        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            _, _, _, debug_summary, _, holiday_replacement_details = module.build_timeseries_from_forwards(
                hedge_table=hedge_table,
                coverage=coverage,
                metadata=metadata,
                instrument_col=module.HARD_INSTRUMENT_COLUMN,
                value_col=module.HARD_VALUE_COLUMN,
                start_date="2025-05-08",
                end_date="2025-05-08",
                output_series_name=module.DEFAULT_SERIES_NAME,
                holiday_calendar=holidays,
            )

        warning_messages = [str(item.message) for item in caught]
        self.assertTrue(any("2025-05-08" in message and "Victory Day" in message for message in warning_messages))

        fill_rows = [
            row
            for row in holiday_replacement_details
            if row.get("target_holiday_dates") == "2025-05-08"
            and row.get("mapping_route") == "post_zero_day_holiday_nearest_with_warning"
        ]
        self.assertEqual(2, len(fill_rows))
        self.assertEqual(
            {"target_victory_base", "target_victory_peak"},
            {row["mapped_instrument_id"] for row in fill_rows},
        )
        self.assertEqual(0, debug_summary["zero_day_count"])

    @unittest.skip("Backfill policy for month/quarter/year source products is not decided yet.")
    def test_large_products_are_not_used_as_single_day_backfill_sources(self) -> None:
        self.fail("Implement after the backfill policy is defined.")


if __name__ == "__main__":
    unittest.main()