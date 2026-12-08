#!/usr/bin/env python3
"""Формирует месячное сравнение цен на топливо в России, ПФО и Татарстане.

Ожидаемая структура проекта::

    data/raw/rosstat/**/*.xlsx
    data/interim/rosstat_regional_monthly.csv

Скрипт извлекает из годовых файлов Росстата цены по России, ПФО и всем
субъектам ПФО. Затем он рассчитывает отклонение цены Татарстана от среднего
значения по ПФО и место Татарстана среди регионов округа.

Зависимости: pandas, openpyxl.
"""

from __future__ import annotations

import argparse
import calendar
import re
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


# Стабильные коды товаров Росстата позволяют не зависеть от номера столбца.
PRICE_PRODUCT_CODES = {
    '7804': 'diesel',
    '7800': 'gasoline_total',
    '7802': 'gasoline_ai92',
    '7803': 'gasoline_ai95',
    '7806': 'gasoline_ai98_plus',
}

PRODUCT_LABELS_RU = {
    'diesel': 'Дизельное топливо',
    'gasoline_total': 'Бензин автомобильный',
    'gasoline_ai92': 'Бензин АИ-92',
    'gasoline_ai95': 'Бензин АИ-95',
    'gasoline_ai98_plus': 'Бензин АИ-98 и выше',
}

FUEL_ORDER = {
    'diesel': 1,
    'gasoline_total': 2,
    'gasoline_ai92': 3,
    'gasoline_ai95': 4,
    'gasoline_ai98_plus': 5,
}

# Коды России и ПФО используются только как уровни сравнения.
RUSSIA_CODE = '643'
PFO_CODE = '33'
TATARSTAN_CODE = '92000000000'

# Рейтинг строится только среди 14 субъектов ПФО, без строки среднего по округу.
PFO_REGIONS = {
    '80000000000': 'Республика Башкортостан',
    '88000000000': 'Республика Марий Эл',
    '89000000000': 'Республика Мордовия',
    '92000000000': 'Республика Татарстан',
    '94000000000': 'Удмуртская Республика',
    '97000000000': 'Чувашская Республика',
    '57000000000': 'Пермский край',
    '33000000000': 'Кировская область',
    '22000000000': 'Нижегородская область',
    '53000000000': 'Оренбургская область',
    '56000000000': 'Пензенская область',
    '36000000000': 'Самарская область',
    '63000000000': 'Саратовская область',
    '73000000000': 'Ульяновская область',
}

TARGET_TERRITORY_CODES = {
    RUSSIA_CODE,
    PFO_CODE,
    *PFO_REGIONS.keys(),
}

# В отдельных листах 2021 года отсутствует столбец с кодом территории.
# Для них используется точное сопоставление наименований.
TERRITORY_NAME_TO_CODE = {
    'российская федерация': RUSSIA_CODE,
    'приволжский федеральный округ': PFO_CODE,
    'республика башкортостан': '80000000000',
    'республика марий эл': '88000000000',
    'республика мордовия': '89000000000',
    'республика татарстан': TATARSTAN_CODE,
    'республика татарстан (татарстан)': TATARSTAN_CODE,
    'удмуртская республика': '94000000000',
    'чувашская республика': '97000000000',
    'чувашская республика - чувашия': '97000000000',
    'пермский край': '57000000000',
    'кировская область': '33000000000',
    'нижегородская область': '22000000000',
    'оренбургская область': '53000000000',
    'пензенская область': '56000000000',
    'самарская область': '36000000000',
    'саратовская область': '63000000000',
    'ульяновская область': '73000000000',
}

OUTPUT_COLUMNS = [
    'period',
    'year',
    'month',
    'fuel_type',
    'fuel_name',
    'product_code',
    'price_ru_rub_liter',
    'price_pfo_rub_liter',
    'price_rt_rub_liter',
    'price_gap_rt_pfo_rub',
    'price_gap_rt_pfo_pct',
    'price_rank_rt_pfo',
    'pfo_regions_count',
    'source_file',
    'source_sheet',
]


def month_end(year: int, month: int) -> date:
    """Возвращает последний календарный день указанного месяца."""
    return date(year, month, calendar.monthrange(year, month)[1])


def sheet_period(sheet_name: str, file_name: str) -> tuple[int, int] | None:
    """Определяет год и месяц по названию листа и имени файла."""
    match = re.fullmatch(r'(\d{2})(?:\((\d{4})\))?', sheet_name.strip())
    if not match:
        return None

    month = int(match.group(1))
    if match.group(2):
        return int(match.group(2)), month

    year_match = re.search(r'(20\d{2})', file_name)
    return (int(year_match.group(1)), month) if year_match else None


def normalize_code(value: object) -> str:
    """Приводит код территории или товара к строке без десятичной части."""
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_number(value: object) -> float | None:
    """Преобразует числовую ячейку Росстата в float."""
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)

    if isinstance(value, str):
        cleaned = value.replace('\xa0', '').replace(' ', '').replace(',', '.')
        if re.fullmatch(r'-?\d+(?:\.\d+)?', cleaned):
            return float(cleaned)

    # Обозначения вроде многоточия считаются отсутствующим наблюдением.
    return None


def normalize_territory_name(value: object) -> str:
    """Нормализует пробелы и регистр в наименовании территории."""
    return ' '.join(str(value or '').split()).casefold()


def find_price_files(source_dir: Path) -> list[Path]:
    """Находит файлы средних цен и исключает таблицы ИПЦ."""
    files = sorted(
        path
        for path in source_dir.rglob('*.xlsx')
        if 'ipc' not in path.name.lower() and not path.name.startswith('~$')
    )

    if not files:
        raise FileNotFoundError(
            f'В каталоге {source_dir!s} не найдены файлы средних цен Росстата.'
        )

    return files


def extract_sheet_records(
    worksheet,
    period: date,
    source_file: str,
) -> list[dict]:
    """Извлекает целевые территории и виды топлива с одного листа."""
    product_columns: dict[int, tuple[str, str]] = {}
    product_names_read = False
    territory_rows: dict[str, tuple[tuple, str]] = {}

    for row in worksheet.iter_rows(values_only=True):
        # Сначала ищем строку со стабильными кодами видов топлива.
        if not product_columns:
            for column_index, cell_value in enumerate(row):
                product_code = normalize_code(cell_value)
                if product_code in PRICE_PRODUCT_CODES:
                    product_columns[column_index] = (
                        product_code,
                        PRICE_PRODUCT_CODES[product_code],
                    )

            if product_columns:
                missing_codes = set(PRICE_PRODUCT_CODES) - {
                    product_code
                    for product_code, _ in product_columns.values()
                }
                if missing_codes:
                    raise ValueError(
                        f'На листе {worksheet.title!r} отсутствуют коды товаров: '
                        f'{sorted(missing_codes)}'
                    )
                continue

        # Следующая строка содержит названия товаров. Для итоговой таблицы
        # используются единые названия из PRODUCT_LABELS_RU.
        if not product_names_read:
            product_names_read = True
            continue

        territory_code = normalize_code(row[0] if row else None)
        source_region_name = ''

        if territory_code in TARGET_TERRITORY_CODES:
            source_region_name = str(row[1] or '').strip()
        else:
            # В листах без кодов наименование находится в первом столбце.
            for cell_value in row[:2]:
                normalized_name = normalize_territory_name(cell_value)
                matched_code = TERRITORY_NAME_TO_CODE.get(normalized_name)
                if matched_code:
                    territory_code = matched_code
                    source_region_name = str(cell_value or '').strip()
                    break

        if territory_code in TARGET_TERRITORY_CODES:
            territory_rows[territory_code] = (row, source_region_name)

        # После нахождения всех нужных территорий оставшуюся часть листа
        # можно не читать: там находятся города и другие федеральные округа.
        if len(territory_rows) == len(TARGET_TERRITORY_CODES):
            break

    if not product_columns:
        raise ValueError(
            f'На листе {worksheet.title!r} не найдены коды видов топлива.'
        )

    missing_territories = TARGET_TERRITORY_CODES - set(territory_rows)
    if missing_territories:
        raise ValueError(
            f'На листе {worksheet.title!r} отсутствуют территории: '
            f'{sorted(missing_territories)}'
        )

    records: list[dict] = []

    for territory_code, (row, source_region_name) in territory_rows.items():

        for column_index, (product_code, fuel_type) in product_columns.items():
            raw_value = row[column_index] if column_index < len(row) else None
            records.append(
                {
                    'period': period,
                    'territory_code': territory_code,
                    'source_region_name': source_region_name,
                    'fuel_type': fuel_type,
                    'fuel_name': PRODUCT_LABELS_RU[fuel_type],
                    'product_code': product_code,
                    'price_rub_liter': parse_number(raw_value),
                    'source_file': source_file,
                    'source_sheet': worksheet.title,
                }
            )

    return records


def extract_rosstat_prices(source_dir: Path) -> pd.DataFrame:
    """Извлекает цены по России, ПФО и субъектам ПФО из всех файлов."""
    records: list[dict] = []

    for path in find_price_files(source_dir):
        workbook = load_workbook(path, read_only=True, data_only=True)

        try:
            for worksheet in workbook.worksheets:
                period_parts = sheet_period(worksheet.title, path.name)
                if period_parts is None:
                    continue

                year, month = period_parts
                records.extend(
                    extract_sheet_records(
                        worksheet=worksheet,
                        period=month_end(year, month),
                        source_file=path.name,
                    )
                )
        finally:
            workbook.close()

    prices = pd.DataFrame(records)
    if prices.empty:
        raise ValueError('Из файлов Росстата не извлечено ни одной записи.')

    return prices


def validate_extracted_prices(prices: pd.DataFrame) -> None:
    """Проверяет ключи, месячное покрытие и основные ценовые ряды."""
    key = ['period', 'territory_code', 'fuel_type']
    duplicated = prices.duplicated(key, keep=False)
    if duplicated.any():
        examples = prices.loc[duplicated, key].head().to_dict('records')
        raise ValueError(f'Обнаружены дубликаты исходного ключа: {examples}')

    actual_fuels = set(prices['fuel_type'].unique())
    expected_fuels = set(PRICE_PRODUCT_CODES.values())
    if actual_fuels != expected_fuels:
        raise ValueError(
            f'Набор видов топлива не совпадает с ожидаемым: {sorted(actual_fuels)}'
        )

    # Период должен быть непрерывным, но верхняя граница не фиксируется,
    # чтобы скрипт продолжал работать после появления новых месяцев.
    periods = pd.DatetimeIndex(pd.to_datetime(prices['period'].unique())).sort_values()
    expected_periods = pd.date_range(periods.min(), periods.max(), freq='ME')
    missing_periods = expected_periods.difference(periods)
    if not missing_periods.empty:
        missing_text = [value.strftime('%Y-%m-%d') for value in missing_periods]
        raise ValueError(f'В исходных данных отсутствуют месяцы: {missing_text}')

    core_codes = [RUSSIA_CODE, PFO_CODE, TATARSTAN_CODE]
    core = prices.loc[prices['territory_code'].isin(core_codes)]
    if core['price_rub_liter'].isna().any():
        missing = core.loc[
            core['price_rub_liter'].isna(),
            ['period', 'territory_code', 'fuel_type'],
        ].to_dict('records')
        raise ValueError(f'Есть пропуски в рядах России, ПФО или Татарстана: {missing}')


def build_comparison(prices: pd.DataFrame) -> pd.DataFrame:
    """Рассчитывает разницы цен и ранг Татарстана внутри ПФО."""
    index_columns = ['period', 'fuel_type', 'fuel_name', 'product_code']

    core_names = {
        RUSSIA_CODE: 'price_ru_rub_liter',
        PFO_CODE: 'price_pfo_rub_liter',
        TATARSTAN_CODE: 'price_rt_rub_liter',
    }

    core = prices.loc[
        prices['territory_code'].isin(core_names),
        [*index_columns, 'territory_code', 'price_rub_liter'],
    ].copy()
    core['territory_code'] = core['territory_code'].map(core_names)

    comparison = (
        core.pivot(
            index=index_columns,
            columns='territory_code',
            values='price_rub_liter',
        )
        .reset_index()
        .rename_axis(columns=None)
    )

    regional = prices.loc[
        prices['territory_code'].isin(PFO_REGIONS),
        [*index_columns, 'territory_code', 'price_rub_liter'],
    ].copy()

    # Ранг 1 соответствует самой низкой цене. При равных значениях регионы
    # получают одинаковый минимальный ранг.
    regional['price_rank_rt_pfo'] = regional.groupby(
        ['period', 'fuel_type']
    )['price_rub_liter'].rank(method='min', ascending=True)

    region_counts = (
        regional.groupby(['period', 'fuel_type'])['price_rub_liter']
        .count()
        .rename('pfo_regions_count')
        .reset_index()
    )

    tatarstan_ranks = regional.loc[
        regional['territory_code'] == TATARSTAN_CODE,
        ['period', 'fuel_type', 'price_rank_rt_pfo'],
    ]

    comparison = comparison.merge(
        tatarstan_ranks,
        on=['period', 'fuel_type'],
        how='left',
        validate='one_to_one',
    ).merge(
        region_counts,
        on=['period', 'fuel_type'],
        how='left',
        validate='one_to_one',
    )

    comparison['price_gap_rt_pfo_rub'] = (
        comparison['price_rt_rub_liter']
        - comparison['price_pfo_rub_liter']
    )
    comparison['price_gap_rt_pfo_pct'] = (
        comparison['price_rt_rub_liter']
        .div(comparison['price_pfo_rub_liter'])
        .sub(1)
        .mul(100)
    )

    source_columns = (
        prices.groupby(['period', 'fuel_type'], as_index=False)
        .agg(
            source_file=('source_file', 'first'),
            source_sheet=('source_sheet', 'first'),
        )
    )
    comparison = comparison.merge(
        source_columns,
        on=['period', 'fuel_type'],
        how='left',
        validate='one_to_one',
    )

    comparison['year'] = pd.to_datetime(comparison['period']).dt.year
    comparison['month'] = pd.to_datetime(comparison['period']).dt.month
    comparison['fuel_order'] = comparison['fuel_type'].map(FUEL_ORDER)

    comparison = (
        comparison.sort_values(['period', 'fuel_order'])
        .drop(columns='fuel_order')
        .reset_index(drop=True)
    )

    if comparison[OUTPUT_COLUMNS].isna().any().any():
        missing_columns = comparison[OUTPUT_COLUMNS].columns[
            comparison[OUTPUT_COLUMNS].isna().any()
        ].tolist()
        raise ValueError(f'В итоговой таблице есть пропуски: {missing_columns}')

    comparison['price_rank_rt_pfo'] = (
        comparison['price_rank_rt_pfo'].astype('int64')
    )
    comparison['pfo_regions_count'] = (
        comparison['pfo_regions_count'].astype('int64')
    )

    comparison['period'] = pd.to_datetime(
        comparison['period']
    ).dt.strftime('%Y-%m-%d')

    return comparison[OUTPUT_COLUMNS]


def save_dataset(frame: pd.DataFrame, output_path: Path) -> None:
    """Сохраняет CSV атомарно, не повреждая предыдущую версию при сбое."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_suffix(output_path.suffix + '.tmp')

    frame.to_csv(
        temporary_path,
        index=False,
        encoding='utf-8',
        float_format='%.2f',
        lineterminator='\n',
    )
    temporary_path.replace(output_path)


def parse_args() -> argparse.Namespace:
    """Читает параметры командной строки."""
    parser = argparse.ArgumentParser(
        description=(
            'Извлечь цены России и регионов ПФО и рассчитать показатели '
            'положения Татарстана.'
        )
    )
    parser.add_argument(
        '--source-dir',
        type=Path,
        default=Path('data/raw/rosstat'),
        help='Каталог с годовыми XLSX-файлами Росстата.',
    )
    parser.add_argument(
        '--output',
        type=Path,
        default=Path('data/interim/rosstat_regional_monthly.csv'),
        help='Путь к итоговому CSV-файлу.',
    )
    return parser.parse_args()


def main() -> None:
    """Запускает извлечение, расчёты, проверки и сохранение результата."""
    args = parse_args()

    prices = extract_rosstat_prices(args.source_dir)
    validate_extracted_prices(prices)
    comparison = build_comparison(prices)
    save_dataset(comparison, args.output)

    print(f'Файл сохранён: {args.output}')
    print(f'Строк: {len(comparison)}')
    print(
        f'Период: {comparison["period"].min()} — '
        f'{comparison["period"].max()}'
    )
    print(f'Месяцев: {comparison["period"].nunique()}')
    print(f'Видов топлива: {comparison["fuel_type"].nunique()}')
    print(
        'Количество регионов ПФО с ценой: '
        f'{comparison["pfo_regions_count"].min()}–'
        f'{comparison["pfo_regions_count"].max()}'
    )


if __name__ == '__main__':
    main()
