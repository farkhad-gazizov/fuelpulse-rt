#!/usr/bin/env python3
"""Extract FuelPulse RT source data from Rosstat XLSX and Tatstat PDF files.

Expected project layout::

    data/raw/rosstat/**/*.xlsx
    data/raw/tatstat/consumer_price_indices/*.pdf
    data/raw/tatstat/fuel_prices/*.pdf

The script creates normalized CSV files and a JSON quality summary. It uses
stable Rosstat product codes, so changes in column positions between years do
not break extraction.

Dependencies: pandas, openpyxl, pypdf.
"""

from __future__ import annotations

import argparse
import calendar
import json
import re
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import load_workbook
from pypdf import PdfReader


PRICE_PRODUCT_CODES = {
    "7804": "diesel",
    "7800": "gasoline_total",
    "7802": "gasoline_ai92",
    "7803": "gasoline_ai95",
    "7806": "gasoline_ai98_plus",
}

PRODUCT_LABELS_RU = {
    "diesel": "Дизельное топливо",
    "gasoline_total": "Бензин автомобильный",
    "gasoline_ai92": "Бензин АИ-92",
    "gasoline_ai95": "Бензин АИ-95",
    "gasoline_ai98_plus": "Бензин АИ-98 и выше",
}

MONTHS_RU = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}


@dataclass(frozen=True)
class SourceFile:
    file_name: str
    document_type: str
    period_start: str | None
    period_end: str | None
    sheet_count: int
    tatarstan_present: bool
    extracted_rows: int
    layout_type: str
    notes: str


def month_end(year: int, month: int) -> date:
    return date(year, month, calendar.monthrange(year, month)[1])


def sheet_period(sheet_name: str, file_name: str) -> tuple[int, int] | None:
    match = re.fullmatch(r"(\d{2})(?:\((\d{4})\))?", sheet_name.strip())
    if not match:
        return None
    month = int(match.group(1))
    if match.group(2):
        return int(match.group(2)), month
    year_match = re.search(r"(20\d{2})", file_name)
    return (int(year_match.group(1)), month) if year_match else None


def normalize_code(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_number(value: object) -> float | None:
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    if isinstance(value, str):
        cleaned = value.replace("\xa0", "").replace(" ", "").replace(",", ".")
        if re.fullmatch(r"-?\d+(?:\.\d+)?", cleaned):
            return float(cleaned)
    return None


def extract_rosstat_prices(source_dir: Path) -> tuple[pd.DataFrame, list[SourceFile]]:
    records: list[dict] = []
    source_files: list[SourceFile] = []
    paths = sorted(
        path for path in source_dir.rglob("*.xlsx")
        if "ipc_" not in path.name.lower() and not path.name.startswith("~$")
    )

    for path in paths:
        workbook = load_workbook(path, read_only=True, data_only=True)
        file_rows_before = len(records)
        periods: list[date] = []
        tatarstan_present = False

        for worksheet in workbook.worksheets:
            period = sheet_period(worksheet.title, path.name)
            if not period:
                continue
            year, month = period
            periods.append(month_end(year, month))

            product_columns: dict[int, tuple[str, str, str]] = {}
            tatarstan_row: tuple | None = None
            region_column: int | None = None

            for row in worksheet.iter_rows(values_only=True):
                if not product_columns:
                    for column_index, cell_value in enumerate(row):
                        product_code = normalize_code(cell_value)
                        if product_code in PRICE_PRODUCT_CODES:
                            product_columns[column_index] = (
                                product_code,
                                PRICE_PRODUCT_CODES[product_code],
                                "",
                            )
                    continue

                if product_columns and all(not item[2] for item in product_columns.values()):
                    updated = {}
                    for column_index, (product_code, fuel_type, _) in product_columns.items():
                        label = row[column_index] if column_index < len(row) else ""
                        updated[column_index] = (product_code, fuel_type, str(label or "").strip())
                    product_columns = updated
                    continue

                for candidate_column in (1, 0):
                    if candidate_column < len(row) and "Республика Татарстан" in str(row[candidate_column] or ""):
                        tatarstan_row = row
                        region_column = candidate_column
                        break
                if tatarstan_row is not None:
                    break

            if tatarstan_row is None:
                continue
            tatarstan_present = True

            for column_index, (product_code, fuel_type, product_name) in product_columns.items():
                raw_value = tatarstan_row[column_index] if column_index < len(tatarstan_row) else None
                records.append(
                    {
                        "period": month_end(year, month),
                        "region_code": normalize_code(tatarstan_row[0]) if region_column == 1 else "92000000000",
                        "region": str(tatarstan_row[region_column]).strip(),
                        "fuel_type": fuel_type,
                        "fuel_name": PRODUCT_LABELS_RU[fuel_type],
                        "product_code": product_code,
                        "source_product_name": product_name,
                        "price_rub_liter": parse_number(raw_value),
                        "source_file": path.name,
                        "source_sheet": worksheet.title,
                        "source": "rosstat",
                        "period_definition": "end_of_month",
                    }
                )

        workbook.close()
        file_rows = len(records) - file_rows_before
        source_files.append(
            SourceFile(
                file_name=path.name,
                document_type="average_consumer_prices",
                period_start=min(periods).isoformat() if periods else None,
                period_end=max(periods).isoformat() if periods else None,
                sheet_count=len(workbook.sheetnames),
                tatarstan_present=tatarstan_present,
                extracted_rows=file_rows,
                layout_type="rosstat_prices_xlsx",
                notes="Цены на конец месяца; извлечение по стабильным кодам товаров.",
            )
        )

    return pd.DataFrame(records), source_files


def extract_rosstat_cpi(source_dir: Path) -> tuple[pd.DataFrame, list[SourceFile]]:
    records: list[dict] = []
    source_files: list[SourceFile] = []
    for path in sorted(
        path for path in source_dir.rglob("*.xlsx")
        if "ipc" in path.name.lower() and not path.name.startswith("~$")
    ):
        workbook = load_workbook(path, read_only=True, data_only=True)
        file_rows_before = len(records)
        periods: list[date] = []
        tatarstan_present = False

        for worksheet in workbook.worksheets:
            period = sheet_period(worksheet.title, path.name)
            if not period:
                continue
            year, month = period
            periods.append(month_end(year, month))
            for row in worksheet.iter_rows(values_only=True):
                if len(row) > 1 and str(row[1] or "").strip() == "Республика Татарстан":
                    tatarstan_present = True
                    records.append(
                        {
                            "period": month_end(year, month),
                            "region_code": normalize_code(row[0]),
                            "region": "Республика Татарстан",
                            "cpi_all": parse_number(row[2] if len(row) > 2 else None),
                            "cpi_food": parse_number(row[3] if len(row) > 3 else None),
                            "cpi_nonfood": parse_number(row[4] if len(row) > 4 else None),
                            "cpi_services": parse_number(row[5] if len(row) > 5 else None),
                            "source_file": path.name,
                            "source_sheet": worksheet.title,
                            "source": "rosstat",
                            "period_definition": "percent_to_previous_month",
                        }
                    )
                    break

        workbook.close()
        file_rows = len(records) - file_rows_before
        source_files.append(
            SourceFile(
                file_name=path.name,
                document_type="consumer_price_indices",
                period_start=min(periods).isoformat() if periods else None,
                period_end=max(periods).isoformat() if periods else None,
                sheet_count=len(workbook.sheetnames),
                tatarstan_present=tatarstan_present,
                extracted_rows=file_rows,
                layout_type="rosstat_cpi_xlsx",
                notes="Индексы в процентах к предыдущему месяцу.",
            )
        )

    return pd.DataFrame(records), source_files


def extract_pdf_text(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)


def decimal_comma_variants(value: float) -> set[str]:
    fixed = f"{value:.2f}"
    variants = {fixed.replace(".", ","), fixed}
    if fixed.endswith("0"):
        variants.add(fixed[:-1].replace(".", ","))
    return variants


def reconcile_monthly_bulletins(
    rosstat_prices: pd.DataFrame,
    tatstat_manifest_path: Path,
    tatstat_cpi_dir: Path,
) -> pd.DataFrame:
    manifest = pd.read_excel(tatstat_manifest_path, sheet_name="tatstat_manifest")
    manifest["period_end"] = pd.to_datetime(manifest["period_end"], errors="coerce")
    rows: list[dict] = []
    comparison_fuels = ["diesel", "gasoline_ai92", "gasoline_ai95", "gasoline_ai98_plus"]

    candidates = manifest[
        (manifest["document_type"] == "consumer_price_indices")
        & (manifest["has_fuel_prices"].astype(str).str.lower() == "yes")
        & manifest["period_end"].notna()
        & (manifest["period_end"] < pd.Timestamp("2026-01-01"))
    ]

    for item in candidates.itertuples(index=False):
        pdf_path = tatstat_cpi_dir / str(item.file_name)
        if not pdf_path.exists():
            continue
        text = extract_pdf_text(pdf_path).replace("\xa0", " ")
        period = pd.Timestamp(item.period_end).date()
        month_rows = rosstat_prices[
            (pd.to_datetime(rosstat_prices["period"]).dt.date == period)
            & rosstat_prices["fuel_type"].isin(comparison_fuels)
        ]
        for price_row in month_rows.itertuples(index=False):
            value = price_row.price_rub_liter
            variants = decimal_comma_variants(float(value)) if pd.notna(value) else set()
            found_token = next((token for token in variants if token in text), None)
            rows.append(
                {
                    "period": period,
                    "fuel_type": price_row.fuel_type,
                    "fuel_name": price_row.fuel_name,
                    "rosstat_value": value,
                    "tatstat_value": float(found_token.replace(",", ".")) if found_token else None,
                    "difference": 0.0 if found_token else None,
                    "comparison_status": "exact_value_found" if found_token else "not_confirmed_in_pdf_text",
                    "date_alignment": "same_month_end",
                    "rosstat_source": price_row.source_file,
                    "tatstat_source": item.file_name,
                }
            )
    return pd.DataFrame(rows)


def dates_from_pdf_text(text: str) -> list[date]:
    found: set[date] = set()
    for day, month_name, year in re.findall(
        r"(\d{1,2})\s+(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)\s+(20\d{2})",
        text.lower(),
    ):
        found.add(date(int(year), MONTHS_RU[month_name], int(day)))
    for day, month, year in re.findall(r"(?<!\d)(\d{2})\.(\d{2})\.(20\d{2})(?!\d)", text):
        found.add(date(int(year), int(month), int(day)))
    return sorted(found)


def extract_two_values(pattern: str, text: str) -> tuple[float, float] | None:
    match = re.search(pattern + r"\s+(\d+[,.]\d+)\s+(\d+[,.]\d+)", text, flags=re.I)
    if not match:
        return None
    return float(match.group(1).replace(",", ".")), float(match.group(2).replace(",", "."))


def extract_tatstat_weekly(tatstat_fuel_dir: Path) -> pd.DataFrame:
    records: list[dict] = []
    row_patterns = {
        "gasoline_ai92": r"марки\s+АИ-92",
        "gasoline_ai95": r"марки\s+АИ-95",
        "gasoline_ai98_plus": r"марки\s+АИ-98\s+и\s+выше",
        "diesel": r"Дизельное\s+топливо",
    }

    for path in sorted(tatstat_fuel_dir.glob("*.pdf")):
        text = re.sub(r"[ \t]+", " ", extract_pdf_text(path))
        dates = dates_from_pdf_text(text)
        if len(dates) < 2:
            continue
        observation_dates = dates[-2:]
        for fuel_type, pattern in row_patterns.items():
            values = extract_two_values(pattern, text)
            if not values:
                continue
            for observation_date, value in zip(observation_dates, values):
                records.append(
                    {
                        "observation_date": observation_date,
                        "fuel_type": fuel_type,
                        "fuel_name": PRODUCT_LABELS_RU[fuel_type],
                        "price_rub_liter": value,
                        "source_file": path.name,
                        "source": "tatstat",
                    }
                )

    frame = pd.DataFrame(records)
    if frame.empty:
        return frame
    frame = frame.sort_values(["observation_date", "fuel_type", "source_file"])
    return frame.drop_duplicates(["observation_date", "fuel_type"], keep="last").reset_index(drop=True)


def compare_weekly_to_monthly(
    rosstat_prices: pd.DataFrame,
    tatstat_weekly: pd.DataFrame,
) -> pd.DataFrame:
    if tatstat_weekly.empty:
        return pd.DataFrame()
    weekly = tatstat_weekly.copy()
    weekly["month"] = pd.to_datetime(weekly["observation_date"]).dt.to_period("M")
    latest = (
        weekly.sort_values("observation_date")
        .groupby(["month", "fuel_type"], as_index=False)
        .tail(1)
    )
    monthly = rosstat_prices[rosstat_prices["fuel_type"] != "gasoline_total"].copy()
    monthly["month"] = pd.to_datetime(monthly["period"]).dt.to_period("M")
    merged = monthly.merge(latest, on=["month", "fuel_type"], how="inner", suffixes=("_rosstat", "_tatstat"))
    merged["difference"] = merged["price_rub_liter_tatstat"] - merged["price_rub_liter_rosstat"]
    merged["abs_difference"] = merged["difference"].abs()
    merged["days_to_calendar_month_end"] = (
        pd.to_datetime(merged["period"]) - pd.to_datetime(merged["observation_date"])
    ).dt.days
    merged["date_alignment"] = merged["days_to_calendar_month_end"].apply(
        lambda days: "near_month_end" if 0 <= days <= 7 else "partial_month_coverage"
    )
    merged["comparison_status"] = merged.apply(
        lambda row: "match" if row["abs_difference"] < 0.005 else (
            "non_aligned_observation_dates"
            if pd.Timestamp(row["observation_date"]).date() != pd.Timestamp(row["period"]).date()
            else "confirmed_difference"
        ),
        axis=1,
    )
    return merged[[
        "period", "observation_date", "fuel_type", "fuel_name_rosstat",
        "price_rub_liter_rosstat", "price_rub_liter_tatstat", "difference",
        "abs_difference", "days_to_calendar_month_end", "date_alignment",
        "comparison_status", "source_file_rosstat", "source_file_tatstat",
    ]].rename(columns={
        "fuel_name_rosstat": "fuel_name",
        "price_rub_liter_rosstat": "rosstat_value",
        "price_rub_liter_tatstat": "tatstat_value",
        "source_file_rosstat": "rosstat_source",
        "source_file_tatstat": "tatstat_source",
    })


def build_quality_summary(
    prices: pd.DataFrame,
    cpi: pd.DataFrame,
    monthly_comparison: pd.DataFrame,
    weekly_comparison: pd.DataFrame,
) -> dict:
    price_key = ["period", "region_code", "fuel_type"]
    cpi_key = ["period", "region_code"]
    return {
        "price_rows": int(len(prices)),
        "price_period_min": str(pd.to_datetime(prices["period"]).min().date()),
        "price_period_max": str(pd.to_datetime(prices["period"]).max().date()),
        "price_months": int(pd.to_datetime(prices["period"]).dt.to_period("M").nunique()),
        "price_fuel_types": sorted(prices["fuel_type"].dropna().unique().tolist()),
        "price_null_values": int(prices["price_rub_liter"].isna().sum()),
        "price_duplicate_keys": int(prices.duplicated(price_key, keep=False).sum()),
        "cpi_rows": int(len(cpi)),
        "cpi_period_min": str(pd.to_datetime(cpi["period"]).min().date()),
        "cpi_period_max": str(pd.to_datetime(cpi["period"]).max().date()),
        "cpi_months": int(pd.to_datetime(cpi["period"]).dt.to_period("M").nunique()),
        "cpi_null_values": int(cpi[["cpi_all", "cpi_food", "cpi_nonfood", "cpi_services"]].isna().sum().sum()),
        "cpi_duplicate_keys": int(cpi.duplicated(cpi_key, keep=False).sum()),
        "monthly_pdf_checks": int(len(monthly_comparison)),
        "monthly_pdf_exact_matches": int((monthly_comparison["comparison_status"] == "exact_value_found").sum()) if not monthly_comparison.empty else 0,
        "weekly_monthly_checks": int(len(weekly_comparison)),
        "weekly_monthly_exact_matches": int((weekly_comparison["comparison_status"] == "match").sum()) if not weekly_comparison.empty else 0,
    }


def save_outputs(
    output_dir: Path,
    prices: pd.DataFrame,
    cpi: pd.DataFrame,
    sources: Iterable[SourceFile],
    tatstat_weekly: pd.DataFrame,
    monthly_comparison: pd.DataFrame,
    weekly_comparison: pd.DataFrame,
    summary: dict,
) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    prices.to_csv(output_dir / "rosstat_fuel_prices_tatarstan.csv", index=False, encoding="utf-8-sig")
    cpi.to_csv(output_dir / "rosstat_cpi_tatarstan.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(asdict(item) for item in sources).to_csv(
        output_dir / "rosstat_file_manifest.csv", index=False, encoding="utf-8-sig"
    )
    tatstat_weekly.to_csv(output_dir / "tatstat_weekly_fuel_prices.csv", index=False, encoding="utf-8-sig")
    monthly_comparison.to_csv(output_dir / "comparison_monthly_bulletins.csv", index=False, encoding="utf-8-sig")
    weekly_comparison.to_csv(output_dir / "comparison_weekly_vs_monthly.csv", index=False, encoding="utf-8-sig")
    (output_dir / "quality_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rosstat-dir", type=Path, required=True)
    parser.add_argument("--tatstat-dir", type=Path, required=True)
    parser.add_argument("--tatstat-manifest", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument(
        "--expected-month",
        help="Последний ожидаемый месяц в формате YYYY-MM; по умолчанию — предыдущий календарный месяц.",
    )
    args = parser.parse_args()

    # Позволяем обновлять данные независимо от задержек публикации.
    if args.expected_month is None:
        expected_month = pd.Period(date.today(), freq="M") - 1
    else:
        if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", args.expected_month):
            parser.error("--expected-month должен иметь формат YYYY-MM, например 2026-10.")
        expected_month = pd.Period(args.expected_month, freq="M")

    prices, price_sources = extract_rosstat_prices(args.rosstat_dir)
    if prices.empty:
        raise FileNotFoundError(
            "Не удалось извлечь цены Росстата. Проверьте, что в каталоге "
            f"'{args.rosstat_dir}' или его вложенных папках находятся годовые "
            "XLSX-файлы средних потребительских цен."
        )
    cpi, cpi_sources = extract_rosstat_cpi(args.rosstat_dir)
    if cpi.empty:
        raise FileNotFoundError(
            "Не удалось извлечь ИПЦ Росстата. Проверьте, что в каталоге "
            f"'{args.rosstat_dir}' или его вложенных папках находится XLSX-файл "
            "ИПЦ, в имени которого есть 'ipc'."
        )
    # Останавливаем обработку до записи CSV, если версии файлов перекрываются.
    for source_name, frame, key in [
        ("Цены Росстата", prices, ["period", "region_code", "fuel_type"]),
        ("ИПЦ Росстата", cpi, ["period", "region_code"]),
    ]:
        duplicates = frame.duplicated(key, keep=False)
        if duplicates.any():
            files = sorted(frame.loc[duplicates, "source_file"].unique().tolist())
            raise ValueError(
                f"{source_name}: обнаружены дубликаты. Файлы: {files}. "
                "Оставьте только актуальные версии; архив перенесите за пределы --rosstat-dir."
            )

    # Проверяем последний месяц цен и ИПЦ.
    for source_name, frame in [
        ("Цены Росстата", prices),
        ("ИПЦ Росстата", cpi),
    ]:
        last_month = pd.Timestamp(frame["period"].max()).to_period("M")

        if last_month != expected_month:
            raise ValueError(
                f"{source_name}: последний месяц — {last_month}, "
                f"ожидался {expected_month}."
            )

    # Проверяем наличие всех видов топлива и цен за последний месяц.
    latest_prices = prices[
        pd.to_datetime(prices["period"]).dt.to_period("M") == expected_month
    ]
    expected_fuels = set(PRICE_PRODUCT_CODES.values())

    if (
        set(latest_prices["fuel_type"]) != expected_fuels
        or latest_prices["price_rub_liter"].isna().any()
    ):
        raise ValueError(
            f"Цены Росстата за {expected_month}: "
            "отсутствуют необходимые виды топлива или их цены."
        )

    # Проверяем заполненность всех четырёх показателей ИПЦ.
    latest_cpi = cpi[
        pd.to_datetime(cpi["period"]).dt.to_period("M") == expected_month
    ]

    if latest_cpi[
        ["cpi_all", "cpi_food", "cpi_nonfood", "cpi_services"]
    ].isna().any().any():
        raise ValueError(
            f"ИПЦ Росстата за {expected_month}: "
            "отсутствуют необходимые значения."
        )
    tatstat_weekly = extract_tatstat_weekly(args.tatstat_dir / "fuel_prices")
    if args.tatstat_manifest is not None:
        monthly_comparison = reconcile_monthly_bulletins(
            prices,
            args.tatstat_manifest,
            args.tatstat_dir / "consumer_price_indices",
        )
    else:
        monthly_comparison = pd.DataFrame(
            columns=[
                "period",
                "fuel_type",
                "fuel_name",
                "rosstat_value",
                "tatstat_value",
                "difference",
                "comparison_status",
                "date_alignment",
                "rosstat_source",
                "tatstat_source",
            ]
        )
        print(
            "Манифест Татарстанстата не указан. "
            "Сверка с месячными бюллетенями пропущена."
        )
    weekly_comparison = compare_weekly_to_monthly(prices, tatstat_weekly)
    summary = build_quality_summary(prices, cpi, monthly_comparison, weekly_comparison)
    save_outputs(
        args.output_dir,
        prices,
        cpi,
        [*price_sources, *cpi_sources],
        tatstat_weekly,
        monthly_comparison,
        weekly_comparison,
        summary,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
