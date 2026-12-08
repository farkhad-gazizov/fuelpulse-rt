#!/usr/bin/env python3
'''Подготовка месячных внешних факторов Банка России для FuelPulse RT.

Ожидаемая структура проекта::

    data/raw/cbr/
        Инфляция и ключевая ставка Банка России ...xlsx
        Динамика курса USD ...xlsx
        Динамика курса Юаня ...xlsx

Результат::

    data/interim/cbr_monthly.csv

Скрипт проверяет исходные таблицы, нормализует валютные курсы,
агрегирует их по месяцам и объединяет с ключевой ставкой и инфляцией.

Зависимости: pandas, openpyxl.
'''

from __future__ import annotations

import argparse
import json
import warnings
from datetime import date
from pathlib import Path

import pandas as pd


# Файлы, выгруженные с сайта Банка России, могут не содержать стандартный
# стиль Excel. Это не влияет на значения, поэтому скрываем служебное предупреждение.
warnings.filterwarnings(
    'ignore',
    message='Workbook contains no default style, apply openpyxl.*',
    category=UserWarning
)


KEY_RATE_PATTERN = 'Инфляция и ключевая ставка Банка России*.xlsx'
USD_PATTERN = 'Динамика курса USD*.xlsx'
CNY_PATTERN = 'Динамика курса Юаня*.xlsx'

KEY_RATE_REQUIRED_COLUMNS = {
    'Дата',
    'Ключевая ставка, % годовых',
    'Инфляция, % г/г',
    'Цель по инфляции'
}

CURRENCY_REQUIRED_COLUMNS = {
    'nominal',
    'data',
    'curs',
    'cdx'
}

OUTPUT_COLUMNS = [
    'period',
    'key_rate_eom_pct',
    'inflation_ru_yoy_pct',
    'usd_rub_mean',
    'usd_rub_eom',
    'usd_rub_change_mom_pct',
    'cny_rub_mean',
    'cny_rub_eom',
    'cny_rub_change_mom_pct'
]


def find_single_file(input_dir: Path, pattern: str) -> Path:
    '''Находит единственный исходный файл по шаблону имени.'''
    matched_files = sorted(input_dir.glob(pattern))

    if not matched_files:
        raise FileNotFoundError(
            f'В каталоге {input_dir!s} не найден файл по шаблону: {pattern}'
        )

    if len(matched_files) > 1:
        file_names = [path.name for path in matched_files]
        raise ValueError(
            f'По шаблону {pattern} найдено несколько файлов: {file_names}. '
            'Оставьте в каталоге одну актуальную версию.'
        )

    return matched_files[0]


def require_columns(
    frame: pd.DataFrame,
    required_columns: set[str],
    file_path: Path
) -> None:
    '''Проверяет наличие обязательных столбцов в исходной таблице.'''
    missing_columns = sorted(required_columns - set(frame.columns))

    if missing_columns:
        raise ValueError(
            f'В файле {file_path.name} отсутствуют обязательные столбцы: '
            f'{missing_columns}'
        )


def validate_complete_monthly_periods(
    periods: pd.Series,
    source_name: str
) -> None:
    '''Проверяет уникальность и непрерывность месячного ряда.'''
    if periods.duplicated().any():
        duplicate_periods = (
            periods.loc[periods.duplicated(keep=False)]
                .dt.strftime('%Y-%m-%d')
                .tolist()
        )
        raise ValueError(
            f'В источнике {source_name} обнаружены повторяющиеся месяцы: '
            f'{duplicate_periods}'
        )

    expected_periods = pd.date_range(
        periods.min(),
        periods.max(),
        freq='ME'
    )

    missing_periods = expected_periods.difference(periods)

    if not missing_periods.empty:
        formatted_periods = missing_periods.strftime('%Y-%m-%d').tolist()
        raise ValueError(
            f'В источнике {source_name} отсутствуют месяцы: '
            f'{formatted_periods}'
        )


def parse_month_period(values: pd.Series, source_name: str) -> pd.Series:
    '''Преобразует строки формата MM.YYYY в даты конца месяца.'''
    month_values = values.astype('string').str.strip()
    valid_format = month_values.str.fullmatch(r'(0?[1-9]|1[0-2])\.\d{4}')

    if not valid_format.all():
        invalid_values = month_values.loc[~valid_format].head(10).tolist()
        raise ValueError(
            f'В источнике {source_name} найдены некорректные периоды: '
            f'{invalid_values}'
        )

    normalized_values = month_values.str.zfill(7)
    month_starts = pd.to_datetime(
        '01.' + normalized_values,
        format='%d.%m.%Y',
        errors='raise'
    )

    return month_starts + pd.offsets.MonthEnd(0)


def read_key_rate_data(file_path: Path) -> pd.DataFrame:
    '''Читает и проверяет месячные данные о ставке и инфляции.'''
    frame = pd.read_excel(
        file_path,
        engine='openpyxl',
        dtype={'Дата': 'string'}
    )
    frame.columns = frame.columns.astype('string').str.strip()
    require_columns(frame, KEY_RATE_REQUIRED_COLUMNS, file_path)

    frame = frame[list(KEY_RATE_REQUIRED_COLUMNS)].copy()
    frame['period'] = parse_month_period(frame['Дата'], file_path.name)

    numeric_columns = [
        'Ключевая ставка, % годовых',
        'Инфляция, % г/г',
        'Цель по инфляции'
    ]

    for column in numeric_columns:
        frame[column] = pd.to_numeric(frame[column], errors='coerce')

    if frame[numeric_columns].isna().any().any():
        raise ValueError(
            f'В файле {file_path.name} обнаружены пустые или некорректные '
            'числовые значения.'
        )

    if (frame[numeric_columns] <= 0).any().any():
        raise ValueError(
            f'В файле {file_path.name} обнаружены неположительные значения.'
        )

    validate_complete_monthly_periods(frame['period'], file_path.name)

    result = (
        frame.rename(columns={
            'Ключевая ставка, % годовых': 'key_rate_eom_pct',
            'Инфляция, % г/г': 'inflation_ru_yoy_pct'
        })
        [[
            'period',
            'key_rate_eom_pct',
            'inflation_ru_yoy_pct'
        ]]
        .sort_values('period')
        .reset_index(drop=True)
    )

    return result


def read_currency_data(
    file_path: Path,
    expected_currency_name: str
) -> pd.DataFrame:
    '''Читает валютный ряд и рассчитывает курс одной единицы валюты.'''
    frame = pd.read_excel(file_path, engine='openpyxl')
    frame.columns = frame.columns.astype('string').str.strip()
    require_columns(frame, CURRENCY_REQUIRED_COLUMNS, file_path)

    frame = frame[list(CURRENCY_REQUIRED_COLUMNS)].copy()
    frame['data'] = pd.to_datetime(frame['data'], errors='coerce')
    frame['nominal'] = pd.to_numeric(frame['nominal'], errors='coerce')
    frame['curs'] = pd.to_numeric(frame['curs'], errors='coerce')
    frame['cdx'] = frame['cdx'].astype('string').str.strip()

    if frame[['data', 'nominal', 'curs', 'cdx']].isna().any().any():
        raise ValueError(
            f'В файле {file_path.name} обнаружены пустые или некорректные '
            'значения.'
        )

    if (frame[['nominal', 'curs']] <= 0).any().any():
        raise ValueError(
            f'В файле {file_path.name} обнаружены неположительные значения '
            'курса или номинала.'
        )

    if frame['data'].duplicated().any():
        duplicate_dates = (
            frame.loc[frame['data'].duplicated(keep=False), 'data']
                .dt.strftime('%Y-%m-%d')
                .tolist()
        )
        raise ValueError(
            f'В файле {file_path.name} обнаружены повторяющиеся даты: '
            f'{duplicate_dates[:10]}'
        )

    currency_names = set(frame['cdx'].unique())

    if currency_names != {expected_currency_name}:
        raise ValueError(
            f'В файле {file_path.name} ожидалась валюта '
            f'{expected_currency_name!r}, получено: {sorted(currency_names)}'
        )

    # Деление на nominal приводит все значения к курсу одной единицы валюты.
    # Это особенно важно для юаня: в исходных данных nominal равен 1 или 10.
    frame['rate_per_unit'] = frame['curs'] / frame['nominal']

    return (
        frame[['data', 'rate_per_unit']]
            .sort_values('data')
            .reset_index(drop=True)
    )


def aggregate_currency_monthly(
    currency_data: pd.DataFrame,
    currency_prefix: str
) -> pd.DataFrame:
    '''Рассчитывает месячные показатели валютного курса.'''
    # Исключаем текущий и будущие месяцы до календарной агрегации.
    current_month_start = pd.Timestamp(date.today().replace(day=1))
    currency_data = currency_data[
        currency_data['data'] < current_month_start
    ]

    if currency_data.empty:
        raise ValueError(
            f'{currency_prefix.upper()}: нет данных за завершённые месяцы.'
        )
    series = (
        currency_data.set_index('data')['rate_per_unit']
            .sort_index()
    )

    first_month_start = series.index.min().to_period('M').start_time
    last_month_end = series.index.max().to_period('M').end_time.normalize()
    calendar_days = pd.date_range(
        first_month_start,
        last_month_end,
        freq='D'
    )

    # Официальный курс действует до публикации следующего значения.
    # Поэтому переносим последнее известное значение на дни без публикаций.
    calendar_series = series.reindex(calendar_days).ffill()

    if calendar_series.isna().any():
        first_valid_date = calendar_series.first_valid_index()
        raise ValueError(
            'В начале валютного ряда отсутствует курс, необходимый для '
            f'календарной агрегации. Первая доступная дата: {first_valid_date}'
        )

    monthly = (
        calendar_series.to_frame('rate')
            .assign(period=lambda frame: frame.index + pd.offsets.MonthEnd(0))
            .groupby('period', as_index=False)
            .agg(
                monthly_mean=('rate', 'mean'),
                month_end=('rate', 'last')
            )
    )

    monthly[f'{currency_prefix}_rub_change_mom_pct'] = (
        monthly['month_end']
            .pct_change(fill_method=None)
            .mul(100)
    )

    monthly = monthly.rename(columns={
        'monthly_mean': f'{currency_prefix}_rub_mean',
        'month_end': f'{currency_prefix}_rub_eom'
    })

    return monthly


def validate_matching_periods(
    reference: pd.DataFrame,
    comparison: pd.DataFrame,
    comparison_name: str
) -> None:
    '''Проверяет совпадение месячного покрытия двух таблиц.'''
    reference_periods = set(reference['period'])
    comparison_periods = set(comparison['period'])

    missing_periods = sorted(reference_periods - comparison_periods)
    extra_periods = sorted(comparison_periods - reference_periods)

    if missing_periods or extra_periods:
        missing_formatted = [period.strftime('%Y-%m-%d') for period in missing_periods]
        extra_formatted = [period.strftime('%Y-%m-%d') for period in extra_periods]
        raise ValueError(
            f'Покрытие {comparison_name} не совпадает с таблицей ключевой '
            f'ставки. Отсутствуют месяцы: {missing_formatted}; '
            f'лишние месяцы: {extra_formatted}'
        )


def build_monthly_dataset(
    key_rate_data: pd.DataFrame,
    usd_monthly: pd.DataFrame,
    cny_monthly: pd.DataFrame
) -> pd.DataFrame:
    '''Объединяет все месячные показатели в одну таблицу.'''
    validate_matching_periods(key_rate_data, usd_monthly, 'USD/RUB')
    validate_matching_periods(key_rate_data, cny_monthly, 'CNY/RUB')

    monthly = (
        key_rate_data.merge(
            usd_monthly,
            on='period',
            how='left',
            validate='one_to_one'
        )
        .merge(
            cny_monthly,
            on='period',
            how='left',
            validate='one_to_one'
        )
        .sort_values('period')
        .reset_index(drop=True)
    )

    # Процентные изменения не определены только для первого месяца ряда.
    allowed_missing = {
        'usd_rub_change_mom_pct': 1,
        'cny_rub_change_mom_pct': 1
    }

    actual_missing = monthly.isna().sum().to_dict()

    for column in OUTPUT_COLUMNS:
        expected_missing = allowed_missing.get(column, 0)
        observed_missing = actual_missing.get(column, 0)

        if observed_missing != expected_missing:
            raise ValueError(
                f'В столбце {column} ожидалось пропусков: '
                f'{expected_missing}, получено: {observed_missing}'
            )

    result = monthly[OUTPUT_COLUMNS].copy()

    if result['period'].duplicated().any():
        raise ValueError('В итоговой таблице появились повторяющиеся месяцы.')

    return result


def save_dataset(frame: pd.DataFrame, output_path: Path) -> None:
    '''Атомарно сохраняет итоговую таблицу в формате CSV.'''
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = output_path.with_suffix(output_path.suffix + '.tmp')

    output_frame = frame.copy()
    output_frame['period'] = output_frame['period'].dt.strftime('%Y-%m-%d')
    output_frame.to_csv(
        temporary_path,
        index=False,
        encoding='utf-8',
        float_format='%.6f',
        na_rep='',
        lineterminator='\n'
    )
    temporary_path.replace(output_path)


def build_summary(
    frame: pd.DataFrame,
    input_files: dict[str, Path],
    output_path: Path
) -> dict:
    '''Формирует краткую сводку выполненной обработки.'''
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
        'duplicate_periods': int(frame['period'].duplicated().sum()),
        'missing_values': {
            column: int(value)
            for column, value in frame.isna().sum().items()
        }
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        '--input-dir',
        type=Path,
        default=Path('data/raw/cbr'),
        help='Каталог с исходными файлами Банка России.'
    )
    parser.add_argument(
        '--output-file',
        type=Path,
        default=Path('data/interim/cbr_monthly.csv'),
        help='Путь к итоговой месячной таблице.'
    )
    args = parser.parse_args()

    if not args.input_dir.exists():
        raise FileNotFoundError(
            f'Не найден каталог с исходными данными: {args.input_dir!s}'
        )

    input_files = {
        'key_rate': find_single_file(args.input_dir, KEY_RATE_PATTERN),
        'usd': find_single_file(args.input_dir, USD_PATTERN),
        'cny': find_single_file(args.input_dir, CNY_PATTERN)
    }

    key_rate_data = read_key_rate_data(input_files['key_rate'])
    usd_data = read_currency_data(input_files['usd'], 'Доллар США')
    cny_data = read_currency_data(input_files['cny'], 'Юань')

    # Ограничиваем таблицу ставки и инфляции завершёнными месяцами.
    current_month_start = pd.Timestamp(date.today().replace(day=1))
    key_rate_data = key_rate_data[
        key_rate_data['period'] < current_month_start
    ]

    usd_monthly = aggregate_currency_monthly(usd_data, 'usd')
    cny_monthly = aggregate_currency_monthly(cny_data, 'cny')

    monthly = build_monthly_dataset(
        key_rate_data,
        usd_monthly,
        cny_monthly
    )

    save_dataset(monthly, args.output_file)

    summary = build_summary(monthly, input_files, args.output_file)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
