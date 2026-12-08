#!/usr/bin/env python3
'''Объединяет подготовленные месячные источники FuelPulse RT.

Ожидаемая структура проекта::

    data/processed/fuelpulse_monthly.csv
    data/interim/cbr_monthly.csv
    data/interim/rosstat_regional_monthly.csv

Результат::

    data/processed/fuelpulse_modeling_base.csv

Основная таблица определяет состав строк итогового датасета. Данные Банка
России присоединяются по месяцу, а региональные показатели Росстата — по
месяцу и техническому идентификатору вида топлива.

Зависимость: pandas.
'''

from __future__ import annotations

import argparse
import json
from pathlib import Path

import pandas as pd


BASE_KEY = ['period', 'region_id', 'fuel_type']
REGIONAL_KEY = ['period', 'fuel_type']

EXPECTED_REGION_ID = 'RU-TA'
EXPECTED_FUEL_TYPES = {
    'diesel',
    'gasoline_total',
    'gasoline_ai92',
    'gasoline_ai95',
    'gasoline_ai98_plus',
}

BASE_REQUIRED_COLUMNS = {
    'period',
    'year',
    'month',
    'region_id',
    'region_name',
    'fuel_type',
    'fuel_name',
    'product_code',
    'price_rub_liter',
}

REGIONAL_REQUIRED_COLUMNS = {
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
}

REGIONAL_FEATURE_COLUMNS = [
    'price_ru_rub_liter',
    'price_pfo_rub_liter',
    'price_gap_rt_pfo_rub',
    'price_gap_rt_pfo_pct',
    'price_rank_rt_pfo',
    'pfo_regions_count',
]

CBR_FEATURE_COLUMNS = [
    'key_rate_eom_pct',
    'inflation_ru_yoy_pct',
    'usd_rub_mean',
    'usd_rub_eom',
    'usd_rub_change_mom_pct',
    'cny_rub_mean',
    'cny_rub_eom',
    'cny_rub_change_mom_pct',
]

CBR_CHANGE_COLUMNS = [
    'usd_rub_change_mom_pct',
    'cny_rub_change_mom_pct',
]

BOOLEAN_COLUMNS = [
    'is_aggregate_fuel',
    'cpi_available',
]


def parse_args() -> argparse.Namespace:
    '''Читает пути к входным и выходному файлам.'''
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        '--fuel-file',
        type=Path,
        default=Path('data/processed/fuelpulse_monthly.csv'),
        help='Основная месячная таблица FuelPulse RT.',
    )
    parser.add_argument(
        '--cbr-file',
        type=Path,
        default=Path('data/interim/cbr_monthly.csv'),
        help='Месячные показатели Банка России.',
    )
    parser.add_argument(
        '--regional-file',
        type=Path,
        default=Path('data/interim/rosstat_regional_monthly.csv'),
        help='Месячное сравнение цен России, ПФО и Татарстана.',
    )
    parser.add_argument(
        '--output-file',
        type=Path,
        default=Path('data/processed/fuelpulse_modeling_base.csv'),
        help='Путь к объединённой базовой таблице.',
    )
    return parser.parse_args()


def require_file(file_path: Path) -> None:
    '''Проверяет существование входного файла.'''
    if not file_path.is_file():
        raise FileNotFoundError(f'Не найден входной файл: {file_path!s}')


def require_columns(
    frame: pd.DataFrame,
    required_columns: set[str],
    file_path: Path,
) -> None:
    '''Проверяет наличие обязательных столбцов.'''
    missing_columns = sorted(required_columns - set(frame.columns))

    if missing_columns:
        raise ValueError(
            f'В файле {file_path!s} отсутствуют обязательные столбцы: '
            f'{missing_columns}'
        )


def read_monthly_csv(
    file_path: Path,
    required_columns: set[str],
) -> pd.DataFrame:
    '''Читает месячный CSV и преобразует период в дату.'''
    require_file(file_path)
    frame = pd.read_csv(file_path, low_memory=False)
    require_columns(frame, required_columns, file_path)

    frame['period'] = pd.to_datetime(frame['period'], errors='coerce')

    if frame['period'].isna().any():
        invalid_rows = frame.index[frame['period'].isna()].tolist()[:10]
        raise ValueError(
            f'В файле {file_path!s} найдены некорректные даты. '
            f'Индексы строк: {invalid_rows}'
        )

    if not frame['period'].dt.is_month_end.all():
        invalid_periods = (
            frame.loc[~frame['period'].dt.is_month_end, 'period']
                .dt.strftime('%Y-%m-%d')
                .drop_duplicates()
                .tolist()[:10]
        )
        raise ValueError(
            f'В файле {file_path!s} есть даты, не являющиеся концом месяца: '
            f'{invalid_periods}'
        )

    return frame


def require_unique_key(
    frame: pd.DataFrame,
    key_columns: list[str],
    table_name: str,
) -> None:
    '''Проверяет уникальность ключа таблицы.'''
    duplicate_mask = frame.duplicated(key_columns, keep=False)

    if duplicate_mask.any():
        duplicate_keys = (
            frame.loc[duplicate_mask, key_columns]
                .drop_duplicates()
                .head(10)
                .assign(
                    period=lambda data: data['period'].dt.strftime('%Y-%m-%d')
                )
                .to_dict('records')
        )
        raise ValueError(
            f'В таблице {table_name} нарушена уникальность ключа '
            f'{key_columns}: {duplicate_keys}'
        )


def format_periods(periods: pd.Index) -> list[str]:
    '''Преобразует набор дат в короткий список строк.'''
    return [
        pd.Timestamp(period).strftime('%Y-%m-%d')
        for period in periods[:10]
    ]


def validate_base(base: pd.DataFrame) -> None:
    '''Проверяет структуру основной панели Татарстана.'''
    require_unique_key(base, BASE_KEY, 'fuelpulse_monthly')

    region_ids = set(base['region_id'].dropna().astype(str).unique())
    if region_ids != {EXPECTED_REGION_ID}:
        raise ValueError(
            f'Ожидался только регион {EXPECTED_REGION_ID}, получено: '
            f'{sorted(region_ids)}'
        )

    fuel_types = set(base['fuel_type'].dropna().astype(str).unique())
    if fuel_types != EXPECTED_FUEL_TYPES:
        raise ValueError(
            f'Состав видов топлива не соответствует ожидаемому. '
            f'Отсутствуют: {sorted(EXPECTED_FUEL_TYPES - fuel_types)}; '
            f'лишние: {sorted(fuel_types - EXPECTED_FUEL_TYPES)}'
        )

    # Каждый месяц основной панели должен содержать все пять видов топлива.
    fuel_sets = base.groupby('period')['fuel_type'].agg(set)
    incomplete_periods = fuel_sets[fuel_sets != EXPECTED_FUEL_TYPES].index
    if len(incomplete_periods) > 0:
        raise ValueError(
            'В основной таблице неполный состав топлива за периоды: '
            f'{format_periods(incomplete_periods)}'
        )

    if base['price_rub_liter'].isna().any():
        raise ValueError('В основной таблице обнаружены пропуски розничных цен.')

    # Год и месяц должны быть согласованы со столбцом period.
    invalid_calendar = (
        base['year'].ne(base['period'].dt.year)
        | base['month'].ne(base['period'].dt.month)
    )
    if invalid_calendar.any():
        raise ValueError(
            'В основной таблице столбцы year или month не соответствуют period.'
        )


def validate_cbr(cbr: pd.DataFrame, base: pd.DataFrame) -> None:
    '''Проверяет месячные показатели Банка России.'''
    require_unique_key(cbr, ['period'], 'cbr_monthly')

    missing_base_periods = (
        pd.Index(base['period'].unique())
        .difference(pd.Index(cbr['period'].unique()))
    )
    if len(missing_base_periods) > 0:
        raise ValueError(
            'В данных Банка России отсутствуют периоды основной таблицы: '
            f'{format_periods(missing_base_periods)}'
        )

    complete_columns = [
        column
        for column in CBR_FEATURE_COLUMNS
        if column not in CBR_CHANGE_COLUMNS
    ]
    missing_complete = cbr[complete_columns].isna().sum()
    missing_complete = missing_complete[missing_complete > 0]
    if not missing_complete.empty:
        raise ValueError(
            'В обязательных показателях Банка России есть пропуски: '
            f'{missing_complete.to_dict()}'
        )

    # Месячное изменение курса закономерно отсутствует только в первом месяце.
    first_period = cbr['period'].min()
    for column in CBR_CHANGE_COLUMNS:
        missing_periods = set(cbr.loc[cbr[column].isna(), 'period'])
        if missing_periods != {first_period}:
            formatted_periods = sorted(
                period.strftime('%Y-%m-%d')
                for period in missing_periods
            )
            raise ValueError(
                f'Неожиданный набор пропусков в {column}: '
                f'{formatted_periods}'
            )


def validate_regional_keys(
    regional: pd.DataFrame,
    base: pd.DataFrame,
) -> None:
    '''Проверяет совпадение ключей основной и региональной таблиц.'''
    require_unique_key(regional, REGIONAL_KEY, 'rosstat_regional_monthly')

    base_keys = pd.MultiIndex.from_frame(base[REGIONAL_KEY])
    regional_keys = pd.MultiIndex.from_frame(regional[REGIONAL_KEY])

    missing_keys = base_keys.difference(regional_keys)
    extra_keys = regional_keys.difference(base_keys)

    if len(missing_keys) > 0 or len(extra_keys) > 0:
        raise ValueError(
            'Ключи региональной таблицы не совпадают с основной панелью. '
            f'Отсутствуют: {list(missing_keys[:10])}; '
            f'лишние: {list(extra_keys[:10])}'
        )


def validate_regional_consistency(
    regional: pd.DataFrame,
    base: pd.DataFrame,
) -> None:
    '''Сверяет общие поля основной и региональной таблиц.'''
    reference_columns = [
        'year',
        'month',
        'fuel_name',
        'product_code',
        'price_rt_rub_liter',
    ]
    regional_reference = regional[
        [*REGIONAL_KEY, *reference_columns]
    ].rename(
        columns={column: f'regional_{column}' for column in reference_columns}
    )

    comparison = base[
        [
            *REGIONAL_KEY,
            'year',
            'month',
            'fuel_name',
            'product_code',
            'price_rub_liter',
        ]
    ].merge(
        regional_reference,
        on=REGIONAL_KEY,
        how='left',
        validate='one_to_one',
    )

    equality_pairs = [
        ('year', 'regional_year'),
        ('month', 'regional_month'),
        ('fuel_name', 'regional_fuel_name'),
        ('product_code', 'regional_product_code'),
    ]
    for base_column, regional_column in equality_pairs:
        mismatch = comparison[base_column].ne(comparison[regional_column])
        if mismatch.any():
            sample = comparison.loc[
                mismatch,
                [*REGIONAL_KEY, base_column, regional_column],
            ].head(10)
            raise ValueError(
                f'Не совпадают значения {base_column} в основной и '
                f'региональной таблицах:\n{sample.to_string(index=False)}'
            )

    price_difference = (
        comparison['price_rub_liter']
        - comparison['regional_price_rt_rub_liter']
    ).abs()
    price_mismatch = price_difference.gt(0.005)
    if price_mismatch.any():
        sample = comparison.loc[
            price_mismatch,
            [
                *REGIONAL_KEY,
                'price_rub_liter',
                'regional_price_rt_rub_liter',
            ],
        ].head(10)
        raise ValueError(
            'Цена Татарстана не совпадает в основной и региональной '
            f'таблицах:\n{sample.to_string(index=False)}'
        )


def build_modeling_base(
    base: pd.DataFrame,
    cbr: pd.DataFrame,
    regional: pd.DataFrame,
) -> pd.DataFrame:
    '''Объединяет источники без изменения состава основной панели.'''
    base = base.copy()
    base['_source_row_order'] = range(len(base))

    # Дублирующиеся справочные поля уже проверены и повторно не добавляются.
    regional_features = regional[
        [*REGIONAL_KEY, *REGIONAL_FEATURE_COLUMNS]
    ]
    cbr_features = cbr[['period', *CBR_FEATURE_COLUMNS]]

    modeling_base = base.merge(
        regional_features,
        on=REGIONAL_KEY,
        how='left',
        validate='one_to_one',
        sort=False,
    )
    modeling_base = modeling_base.merge(
        cbr_features,
        on='period',
        how='left',
        validate='many_to_one',
        sort=False,
    )

    modeling_base = (
        modeling_base
            .sort_values('_source_row_order')
            .drop(columns='_source_row_order')
            .reset_index(drop=True)
    )

    if len(modeling_base) != len(base):
        raise ValueError(
            'После объединения изменилось количество строк: '
            f'{len(base)} → {len(modeling_base)}'
        )

    require_unique_key(modeling_base, BASE_KEY, 'fuelpulse_modeling_base')

    missing_regional = modeling_base[REGIONAL_FEATURE_COLUMNS].isna().sum()
    missing_regional = missing_regional[missing_regional > 0]
    if not missing_regional.empty:
        raise ValueError(
            'После объединения появились пропуски региональных показателей: '
            f'{missing_regional.to_dict()}'
        )

    complete_cbr_columns = [
        column
        for column in CBR_FEATURE_COLUMNS
        if column not in CBR_CHANGE_COLUMNS
    ]
    missing_cbr = modeling_base[complete_cbr_columns].isna().sum()
    missing_cbr = missing_cbr[missing_cbr > 0]
    if not missing_cbr.empty:
        raise ValueError(
            'После объединения появились пропуски показателей Банка России: '
            f'{missing_cbr.to_dict()}'
        )

    return modeling_base


def save_dataset(frame: pd.DataFrame, output_path: Path) -> None:
    '''Атомарно сохраняет итоговую таблицу в CSV.'''
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_suffix(output_path.suffix + '.tmp')

    output_frame = frame.copy()
    output_frame['period'] = output_frame['period'].dt.strftime('%Y-%m-%d')

    # Сохраняем логические значения в том же формате, что и в основной таблице.
    for column in BOOLEAN_COLUMNS:
        if column in output_frame.columns:
            output_frame[column] = output_frame[column].map(
                {True: 'true', False: 'false'}
            )

    output_frame.to_csv(
        temporary_path,
        index=False,
        encoding='utf-8',
        na_rep='',
        lineterminator='\n',
    )
    temporary_path.replace(output_path)


def build_summary(
    frame: pd.DataFrame,
    input_files: dict[str, Path],
    output_path: Path,
) -> dict:
    '''Формирует сводку для проверки результата запуска.'''
    added_columns = [
        *REGIONAL_FEATURE_COLUMNS,
        *CBR_FEATURE_COLUMNS,
    ]
    return {
        'input_files': {
            name: str(path)
            for name, path in input_files.items()
        },
        'output_file': str(output_path),
        'rows': int(len(frame)),
        'columns': int(len(frame.columns)),
        'period_min': frame['period'].min().strftime('%Y-%m-%d'),
        'period_max': frame['period'].max().strftime('%Y-%m-%d'),
        'months': int(frame['period'].nunique()),
        'fuel_types': sorted(frame['fuel_type'].unique().tolist()),
        'duplicate_keys': int(frame.duplicated(BASE_KEY).sum()),
        'added_columns': added_columns,
        'missing_added_values': {
            column: int(value)
            for column, value in frame[added_columns].isna().sum().items()
        },
    }


def main() -> None:
    '''Читает, проверяет, объединяет и сохраняет месячные данные.'''
    args = parse_args()
    input_files = {
        'fuel': args.fuel_file,
        'cbr': args.cbr_file,
        'regional': args.regional_file,
    }

    base = read_monthly_csv(args.fuel_file, BASE_REQUIRED_COLUMNS)
    cbr = read_monthly_csv(
        args.cbr_file,
        {'period', *CBR_FEATURE_COLUMNS},
    )
    regional = read_monthly_csv(
        args.regional_file,
        REGIONAL_REQUIRED_COLUMNS,
    )

    validate_base(base)
    validate_cbr(cbr, base)
    validate_regional_keys(regional, base)
    validate_regional_consistency(regional, base)

    modeling_base = build_modeling_base(base, cbr, regional)
    save_dataset(modeling_base, args.output_file)

    summary = build_summary(modeling_base, input_files, args.output_file)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
