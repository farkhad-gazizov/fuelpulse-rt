#!/usr/bin/env python3
"""Build the processed monthly FuelPulse RT dataset.

Default project layout::

    data/interim/rosstat_fuel_prices_tatarstan.csv
    data/interim/rosstat_cpi_tatarstan.csv
    data/processed/fuelpulse_monthly.csv

The output grain is one row per month, region and fuel type. The script uses
the internal region identifier ``RU-TA`` and preserves source region codes in
separate columns because the price and CPI files use different classifiers.

Dependency: pandas.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import pandas as pd


REGION_ID = "RU-TA"
REGION_NAME = "Республика Татарстан"

FUEL_ORDER = {
    "diesel": 1,
    "gasoline_total": 2,
    "gasoline_ai92": 3,
    "gasoline_ai95": 4,
    "gasoline_ai98_plus": 5,
}

EXPECTED_PRODUCT_CODES = {
    "diesel": "7804",
    "gasoline_total": "7800",
    "gasoline_ai92": "7802",
    "gasoline_ai95": "7803",
    "gasoline_ai98_plus": "7806",
}

PRICE_REQUIRED_COLUMNS = {
    "period",
    "region_code",
    "region",
    "fuel_type",
    "fuel_name",
    "product_code",
    "price_rub_liter",
    "source_file",
    "source_sheet",
}

CPI_REQUIRED_COLUMNS = {
    "period",
    "region_code",
    "region",
    "cpi_all",
    "cpi_food",
    "cpi_nonfood",
    "cpi_services",
    "source_file",
    "source_sheet",
}

OUTPUT_COLUMNS = [
    "period",
    "year",
    "month",
    "region_id",
    "region_name",
    "price_region_code_source",
    "cpi_region_code_source",
    "fuel_type",
    "fuel_name",
    "is_aggregate_fuel",
    "product_code",
    "price_rub_liter",
    "cpi_all",
    "cpi_food",
    "cpi_nonfood",
    "cpi_services",
    "cpi_available",
    "price_source_file",
    "price_source_sheet",
    "cpi_source_file",
    "cpi_source_sheet",
]


def require_columns(frame: pd.DataFrame, required: set[str], file_path: Path) -> None:
    """Raise a clear error when an input schema is incomplete."""
    missing = sorted(required - set(frame.columns))
    if missing:
        raise ValueError(
            f"В файле '{file_path}' отсутствуют обязательные столбцы: {missing}"
        )


def read_sources(prices_path: Path, cpi_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Read source CSV files while preserving identifier columns as strings."""
    if not prices_path.exists():
        raise FileNotFoundError(f"Не найден файл цен: '{prices_path}'")
    if not cpi_path.exists():
        raise FileNotFoundError(f"Не найден файл ИПЦ: '{cpi_path}'")

    prices = pd.read_csv(
        prices_path,
        encoding="utf-8-sig",
        dtype={
            "region_code": "string",
            "product_code": "string",
            "source_sheet": "string",
        },
    )
    cpi = pd.read_csv(
        cpi_path,
        encoding="utf-8-sig",
        dtype={"region_code": "string", "source_sheet": "string"},
    )
    require_columns(prices, PRICE_REQUIRED_COLUMNS, prices_path)
    require_columns(cpi, CPI_REQUIRED_COLUMNS, cpi_path)
    return prices, cpi


def normalize_period(frame: pd.DataFrame, source_name: str) -> pd.DataFrame:
    """Convert period values to month-end timestamps and validate them."""
    result = frame.copy()
    result["period"] = pd.to_datetime(result["period"], errors="coerce")
    if result["period"].isna().any():
        bad_rows = result.index[result["period"].isna()].tolist()[:10]
        raise ValueError(
            f"В таблице '{source_name}' найдены некорректные даты, строки: {bad_rows}"
        )

    not_month_end = result["period"] != result["period"] + pd.offsets.MonthEnd(0)
    if not_month_end.any():
        bad_dates = result.loc[not_month_end, "period"].dt.strftime("%Y-%m-%d").tolist()[:10]
        raise ValueError(
            f"В таблице '{source_name}' есть даты не на конец месяца: {bad_dates}"
        )
    return result


def validate_prices(prices: pd.DataFrame) -> None:
    """Validate the monthly price-table grain and stable fuel mapping."""
    if prices.empty:
        raise ValueError("Таблица цен пуста.")
    if prices["price_rub_liter"].isna().any():
        raise ValueError("В таблице цен обнаружены пропуски price_rub_liter.")
    if (prices["price_rub_liter"] <= 0).any():
        raise ValueError("В таблице цен обнаружены неположительные значения.")

    key = ["period", "region_code", "fuel_type"]
    duplicates = prices.duplicated(key, keep=False)
    if duplicates.any():
        sample = prices.loc[duplicates, key].head(10).to_dict("records")
        raise ValueError(f"Обнаружены дубликаты ключа цен: {sample}")

    regions = prices[["region_code", "region"]].drop_duplicates()
    if len(regions) != 1:
        raise ValueError(
            "Ожидался один регион в таблице цен, получено: "
            f"{regions.to_dict('records')}"
        )

    unknown_fuels = sorted(set(prices["fuel_type"]) - set(EXPECTED_PRODUCT_CODES))
    if unknown_fuels:
        raise ValueError(f"Обнаружены неизвестные типы топлива: {unknown_fuels}")

    product_pairs = prices[["fuel_type", "product_code"]].drop_duplicates()
    invalid_pairs = product_pairs[
        product_pairs.apply(
            lambda row: EXPECTED_PRODUCT_CODES[row["fuel_type"]] != row["product_code"],
            axis=1,
        )
    ]
    if not invalid_pairs.empty:
        raise ValueError(
            "Нарушено соответствие fuel_type и product_code: "
            f"{invalid_pairs.to_dict('records')}"
        )

    # Проверяем, что внутри истории нет целиком пропущенных месяцев.
    available_months = pd.PeriodIndex(prices["period"], freq="M").unique()
    expected_months = pd.period_range(
        available_months.min(), available_months.max(), freq="M"
    )
    missing_months = expected_months.difference(available_months)
    if len(missing_months):
        raise ValueError(
            f"В истории цен пропущены месяцы: {missing_months.astype(str).tolist()}"
        )

    expected_fuels = set(EXPECTED_PRODUCT_CODES)
    fuels_by_period = prices.groupby("period")["fuel_type"].agg(set)
    incomplete_periods = fuels_by_period[fuels_by_period != expected_fuels]
    if not incomplete_periods.empty:
        sample = {
            str(period.date()): sorted(fuels)
            for period, fuels in incomplete_periods.head(10).items()
        }
        raise ValueError(f"Неполный набор видов топлива по месяцам: {sample}")


def validate_cpi(cpi: pd.DataFrame) -> None:
    """Validate the CPI grain, completeness and region coverage."""
    if cpi.empty:
        raise ValueError("Таблица ИПЦ пуста.")

    cpi_columns = ["cpi_all", "cpi_food", "cpi_nonfood", "cpi_services"]
    if cpi[cpi_columns].isna().any().any():
        raise ValueError("В таблице ИПЦ обнаружены пропуски показателей.")
    if (cpi[cpi_columns] <= 0).any().any():
        raise ValueError("В таблице ИПЦ обнаружены неположительные значения.")

    if cpi.duplicated(["period", "region_code"], keep=False).any():
        raise ValueError("В таблице ИПЦ обнаружены дубликаты периода и региона.")
    if cpi["period"].duplicated(keep=False).any():
        raise ValueError("В таблице ИПЦ обнаружено несколько строк на один месяц.")

    regions = cpi[["region_code", "region"]].drop_duplicates()
    if len(regions) != 1:
        raise ValueError(
            "Ожидался один регион в таблице ИПЦ, получено: "
            f"{regions.to_dict('records')}"
        )


def build_monthly_dataset(prices: pd.DataFrame, cpi: pd.DataFrame) -> pd.DataFrame:
    """Join monthly prices to CPI and create the canonical processed schema."""
    prices = normalize_period(prices, "prices")
    cpi = normalize_period(cpi, "cpi")
    validate_prices(prices)
    validate_cpi(cpi)

    price_columns = [
        "period",
        "region_code",
        "fuel_type",
        "fuel_name",
        "product_code",
        "price_rub_liter",
        "source_file",
        "source_sheet",
    ]
    cpi_columns = [
        "period",
        "region_code",
        "cpi_all",
        "cpi_food",
        "cpi_nonfood",
        "cpi_services",
        "source_file",
        "source_sheet",
    ]

    monthly = prices[price_columns].merge(
        cpi[cpi_columns],
        on="period",
        how="left",
        validate="many_to_one",
        suffixes=("_price", "_cpi"),
    )

    cpi_value_columns = ["cpi_all", "cpi_food", "cpi_nonfood", "cpi_services"]
    monthly["cpi_available"] = monthly[cpi_value_columns].notna().all(axis=1)
    partial_cpi = monthly[cpi_value_columns].notna().any(axis=1) & ~monthly["cpi_available"]
    if partial_cpi.any():
        raise ValueError("Обнаружены частично заполненные показатели ИПЦ.")

    cpi_min_period = cpi["period"].min()
    missing_after_cpi_start = (~monthly["cpi_available"]) & (
        monthly["period"] >= cpi_min_period
    )
    if missing_after_cpi_start.any():
        missing_periods = (
            monthly.loc[missing_after_cpi_start, "period"]
            .dt.strftime("%Y-%m-%d")
            .drop_duplicates()
            .tolist()
        )
        raise ValueError(
            "После начала ряда ИПЦ обнаружены пропущенные месяцы: "
            f"{missing_periods}"
        )

    monthly["year"] = monthly["period"].dt.year
    monthly["month"] = monthly["period"].dt.month
    monthly["region_id"] = REGION_ID
    monthly["region_name"] = REGION_NAME
    monthly["is_aggregate_fuel"] = monthly["fuel_type"].eq("gasoline_total")

    monthly = monthly.rename(
        columns={
            "region_code_price": "price_region_code_source",
            "region_code_cpi": "cpi_region_code_source",
            "source_file_price": "price_source_file",
            "source_sheet_price": "price_source_sheet",
            "source_file_cpi": "cpi_source_file",
            "source_sheet_cpi": "cpi_source_sheet",
        }
    )

    monthly["fuel_order"] = monthly["fuel_type"].map(FUEL_ORDER)
    monthly = monthly.sort_values(["period", "fuel_order"]).drop(columns="fuel_order")
    monthly["period"] = monthly["period"].dt.strftime("%Y-%m-%d")

    # Lowercase boolean text keeps output stable across platforms and matches
    # the first processed FuelPulse RT dataset.
    monthly["is_aggregate_fuel"] = monthly["is_aggregate_fuel"].map(
        {True: "true", False: "false"}
    )
    monthly["cpi_available"] = monthly["cpi_available"].map(
        {True: "true", False: "false"}
    )

    result = monthly[OUTPUT_COLUMNS].reset_index(drop=True)
    if result.duplicated(["period", "region_id", "fuel_type"]).any():
        raise ValueError("После объединения появились дубликаты итогового ключа.")
    return result


def save_dataset(frame: pd.DataFrame, output_path: Path) -> None:
    """Write the dataset atomically so a failed run cannot corrupt the output."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_suffix(output_path.suffix + ".tmp")
    frame.to_csv(
        temporary_path,
        index=False,
        encoding="utf-8",
        float_format="%.2f",
        na_rep="",
        lineterminator="\n",
    )
    temporary_path.replace(output_path)


def build_summary(frame: pd.DataFrame, cpi: pd.DataFrame, output_path: Path) -> dict:
    """Create a compact run summary for logs and manual verification."""
    cpi_periods = set(pd.to_datetime(cpi["period"]).dt.strftime("%Y-%m-%d"))
    price_periods = set(frame["period"])
    return {
        "output_file": str(output_path),
        "rows": int(len(frame)),
        "columns": int(len(frame.columns)),
        "period_min": frame["period"].min(),
        "period_max": frame["period"].max(),
        "months": int(frame["period"].nunique()),
        "fuel_types": sorted(frame["fuel_type"].unique().tolist()),
        "duplicate_keys": int(
            frame.duplicated(["period", "region_id", "fuel_type"], keep=False).sum()
        ),
        "missing_prices": int(frame["price_rub_liter"].isna().sum()),
        "rows_with_cpi": int((frame["cpi_available"] == "true").sum()),
        "rows_without_cpi": int((frame["cpi_available"] == "false").sum()),
        "cpi_periods_without_prices": sorted(cpi_periods - price_periods),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=Path("data/interim"),
        help="Каталог с нормализованными таблицами Росстата.",
    )
    parser.add_argument(
        "--output-file",
        type=Path,
        default=Path("data/processed/fuelpulse_monthly.csv"),
        help="Путь к итоговой месячной таблице.",
    )
    args = parser.parse_args()

    prices_path = args.input_dir / "rosstat_fuel_prices_tatarstan.csv"
    cpi_path = args.input_dir / "rosstat_cpi_tatarstan.csv"
    prices, cpi = read_sources(prices_path, cpi_path)
    monthly = build_monthly_dataset(prices, cpi)
    save_dataset(monthly, args.output_file)
    print(json.dumps(build_summary(monthly, cpi, args.output_file), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
