"""
月度预测-不递延-第一步-更新新格式实际数
========================================

用途:
  1) 把月度预测历史库里最新一版预测铺到 输入/预测/月度预测流水_新格式.xlsx / 预测流水。
  2) 把已关账月份的实际数回填进去, 并用浅绿底色标识。
  第七步会自动跳过这些标绿实际月份。

默认从 202604 开始, 本次回填 202604、202605; 后续月份推进时可传参:
  python3 月度预测-不递延-第一步-更新新格式实际数.py 202604 202605 202606
也可设置环境变量:
  LX_FORECAST_START_MONTH=202604 LX_FORECAST_ACTUAL_MONTHS=202604,202605 python3 ...
"""

import argparse
import os
import re
from pathlib import Path
from typing import Optional

import duckdb
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


BASE_DIR = Path('/Users/yuqingchen/Desktop/LX系统化')
TEMPLATE_PATH = BASE_DIR / '输入/预测/月度预测流水_新格式.xlsx'
SHEET_NAME = '预测流水'

ACTUAL_DUCKDB_PATH = (
    BASE_DIR / '输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
)
FORECAST_HISTORY_PATH = BASE_DIR / '输出中间数据/处理月度预测/月度预测历史.duckdb'
EXCHANGE_RATE_PATH = BASE_DIR / '输入/handle/初始参数/handle-汇率.xlsx'

DEFAULT_START_MONTH = '202604'
STEP1_ACTUAL_PARQUET = BASE_DIR / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第一步-入账数值.parquet'


def derive_default_actual_months(start_month_key: str) -> list[str]:
    """从展示报表实际数源动态推导默认回填月份.
    口径: 展示报表数据源 DuckDB 真实有实际数的月份 ∩ >= 起始月 ∩ <= 上月.
    这样新模式默认能拿到 2026-04/2026-05 这类已关账实际月, 不再依赖 step1 parquet."""
    if ACTUAL_DUCKDB_PATH.exists():
        try:
            con = duckdb.connect(str(ACTUAL_DUCKDB_PATH), read_only=True)
            df = con.execute(
                """
                SELECT DISTINCT 月份
                FROM data
                WHERE 数据类型 = '实际数'
                  AND 考核科目 IN ('流水', '买量成本', '营销费用')
                """
            ).df()
            con.close()
            last_closed_month = (
                pd.Timestamp.today().normalize().replace(day=1) - pd.offsets.MonthBegin(1)
            ).strftime('%Y%m')
            months = sorted({m for m in (parse_month_key(v) for v in df['月份'].unique()) if m})
            months = [m for m in months if start_month_key <= m <= last_closed_month]
            if months:
                return months
        except Exception as e:
            print(f'[warn] 读展示报表实际数源失败, 回退到 step1 parquet: {e}')

    # fallback: step1 入账数值 parquet 真实有数据的月份 (核算已发) ∩ >= 起始月
    if not STEP1_ACTUAL_PARQUET.exists():
        print(f'[warn] step1 入账数值 parquet 不存在, 无法推导默认月份: {STEP1_ACTUAL_PARQUET}')
        return []
    try:
        df = pd.read_parquet(STEP1_ACTUAL_PARQUET, columns=['入账月份'])
    except Exception as e:
        print(f'[warn] 读 step1 入账数值失败: {e}')
        return []
    months = sorted({m for m in (parse_month_key(v) for v in df['入账月份'].unique()) if m})
    return [m for m in months if m >= start_month_key]
ID_COLUMNS = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称']
METRICS = {'流水', '买量成本', '营销费用'}
ACTUAL_FILL = PatternFill(start_color='FFC6EFCE', end_color='FFC6EFCE', fill_type='solid')
HEADER_FILL = PatternFill(start_color='FFE6E6E6', end_color='FFE6E6E6', fill_type='solid')
NO_FILL = PatternFill(fill_type=None)
ACTUAL_FILL_RGB = {'C6EFCE'}
TEMPLATE_TO_SOURCE_L4_ALIASES = {
    # 新预测模板只有 X41海外, 展示数据源里历史口径仍可能叫 X41Steam。
    'X41海外': ['X41Steam'],
}
HK_TW_L4 = {
    'M2G港台': {'TW': 'M2G台湾', '_OTHER': 'M2G港澳'},
    'StarG港台': {'TW': 'StarG台湾', '_OTHER': 'StarG港澳'},
}


def parse_month_key(value) -> Optional[str]:
    """把 202504 / 2025年04月 / Timestamp / Excel serial 统一成 YYYYMM."""
    if pd.isna(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.strftime('%Y%m')
    if hasattr(value, 'year') and hasattr(value, 'month'):
        return f'{value.year}{value.month:02d}'

    text = str(value).strip()
    if not text:
        return None
    m = re.fullmatch(r'(\d{4})(\d{2})', text)
    if m:
        return text
    m = re.search(r'(\d{4})\s*年\s*(\d{1,2})\s*月', text)
    if m:
        return f'{int(m.group(1)):04d}{int(m.group(2)):02d}'
    try:
        num = float(text)
        if 40000 < num < 60000:
            ts = pd.Timestamp('1899-12-30') + pd.Timedelta(days=num)
            return ts.strftime('%Y%m')
    except Exception:
        pass
    ts = pd.to_datetime(text, errors='coerce')
    if pd.isna(ts):
        return None
    return ts.strftime('%Y%m')


def month_key_to_iso(month_key: str) -> str:
    return f'{month_key[:4]}-{month_key[4:]}-01'


def is_actual_fill(cell) -> bool:
    fill = cell.fill
    if fill is None or fill.fill_type != 'solid':
        return False
    rgb = getattr(fill.fgColor, 'rgb', None)
    return isinstance(rgb, str) and rgb.upper()[-6:] in ACTUAL_FILL_RGB


def parse_args() -> argparse.Namespace:
    env_months = os.environ.get('LX_FORECAST_ACTUAL_MONTHS', '').strip()
    start_month = parse_month_key(os.environ.get('LX_FORECAST_START_MONTH', DEFAULT_START_MONTH))
    if start_month is None:
        raise ValueError('LX_FORECAST_START_MONTH 无法识别')
    default = [m.strip() for m in env_months.split(',') if m.strip()] or derive_default_actual_months(start_month)

    parser = argparse.ArgumentParser(description='回填月度预测新格式模板中的实际数')
    parser.add_argument('months', nargs='*', help='待回填月份, 格式 YYYYMM, 如 202504 202505')
    parser.add_argument('--start-month', default=start_month, help='预测起始月份, 默认 202604')
    args = parser.parse_args()
    args.months = args.months or default
    args.start_month = parse_month_key(args.start_month)
    if args.start_month is None:
        raise ValueError('起始月份无法识别')

    normalized = []
    for month in args.months:
        month_key = parse_month_key(month)
        if month_key is None:
            raise ValueError(f'无法识别月份: {month}')
        if month_key >= args.start_month:
            normalized.append(month_key)
    args.months = sorted(set(normalized))
    if not args.months:
        raise ValueError(
            f'没有 >= {args.start_month} 的实际数月份可回填.\n'
            f'  原因: step1 入账数值 parquet ({STEP1_ACTUAL_PARQUET}) 中没有 >= {args.start_month} 的月份\n'
            f'  解决: 等核算发实际数 → 跑 step1-计提数值 → 再回来'
        )

    # Sanity: 校验用户传入的月份在 step1 里真实有数据 (避免日历关账但核算未发的空洞)
    if STEP1_ACTUAL_PARQUET.exists():
        try:
            step1_months = {parse_month_key(v) for v in pd.read_parquet(
                STEP1_ACTUAL_PARQUET, columns=['入账月份'])['入账月份'].unique()}
            step1_months.discard(None)
            ghost = [m for m in args.months if m not in step1_months]
            if ghost:
                print(f'⚠️  WARNING: 月份 {ghost} 不在 step1 入账数值里 (核算实际数可能未到位).')
                print(f'    后果: 这些月在模板里会被标绿/跳过预测, 但下游 step3 实际数合并里也无数据')
                print(f'    → 第十一步该月会出现数据空洞.')
                print(f'    建议: 先跑 step1-计提数值 拿核算实际数, 或从月份列表里去掉这些月.')
        except Exception as e:
            print(f'[warn] sanity 校验失败: {e}')
    return args


def load_exchange_rates():
    if not EXCHANGE_RATE_PATH.exists():
        raise FileNotFoundError(f'汇率文件不存在: {EXCHANGE_RATE_PATH}')

    df = pd.read_excel(EXCHANGE_RATE_PATH)
    required = {'月份', '美元汇率'}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f'汇率文件缺列: {sorted(missing)}')

    df = df.copy()
    df['月份日期'] = pd.to_datetime(df['月份'], errors='coerce')
    df = df.dropna(subset=['月份日期']).sort_values('月份日期')
    df['美元汇率'] = pd.to_numeric(df['美元汇率'], errors='coerce').ffill()
    df['月份key'] = df['月份日期'].dt.strftime('%Y%m')
    return df


def get_exchange_rate(rate_df: pd.DataFrame, month_key: str) -> float:
    exact = rate_df[rate_df['月份key'] == month_key]
    if not exact.empty:
        return float(exact.iloc[-1]['美元汇率'])

    target = pd.to_datetime(month_key_to_iso(month_key), errors='coerce')
    prior = rate_df[rate_df['月份日期'] <= target]
    if not prior.empty:
        return float(prior.iloc[-1]['美元汇率'])
    return float(rate_df.iloc[-1]['美元汇率'])


def normalize_region(value):
    if pd.isna(value):
        return None
    text = str(value).strip()
    if not text or text.lower() == 'nan':
        return None
    return text


def derive_l4(row):
    l3 = str(row['三级游戏名称'])
    region = normalize_region(row.get('地区'))
    if l3 == 'X41Steam':
        return 'X41海外'
    if l3 in ('M2G港台', 'StarG港台'):
        return HK_TW_L4[l3]['TW'] if region == 'TW' else HK_TW_L4[l3]['_OTHER']
    return l3


def convert_to_cny(value, currency, month_key: str, rate_df: pd.DataFrame) -> float:
    amount = float(value or 0)
    currency_text = '' if pd.isna(currency) else str(currency).strip()
    if currency_text in ('美元', 'USD', 'usd'):
        return amount * get_exchange_rate(rate_df, month_key)
    return amount


def load_actuals_from_duckdb(months: set[str]) -> dict[tuple[str, str, str, str, str, str], float]:
    """读取展示报表第六步 DuckDB 实际数, 统一转为 CNY 后按四级模板粒度聚合。"""
    if not ACTUAL_DUCKDB_PATH.exists():
        raise FileNotFoundError(f'展示报表实际数 DuckDB 不存在: {ACTUAL_DUCKDB_PATH}')

    month_iso = [month_key_to_iso(m) for m in sorted(months)]
    month_sql = ', '.join(f"'{m}'" for m in month_iso)
    query = f"""
        SELECT
            考核科目, 一级游戏名称, 二级游戏名称, 三级游戏名称,
            月份, 数据类型, 币种, 地区, 数据源标识, 数值
        FROM data
        WHERE 月份 IN ({month_sql})
          AND 数据类型 = '实际数'
          AND 考核科目 IN ('流水', '买量成本', '营销费用')
    """

    con = duckdb.connect(str(ACTUAL_DUCKDB_PATH), read_only=True)
    df = con.execute(query).df()
    con.close()
    if df.empty:
        return {}

    rate_df = load_exchange_rates()
    df['月份key'] = df['月份'].apply(parse_month_key)
    df = df[df['月份key'].isin(months)].copy()
    df['数值'] = pd.to_numeric(df['数值'], errors='coerce').fillna(0)
    df['金额'] = df.apply(lambda r: convert_to_cny(r['数值'], r['币种'], r['月份key'], rate_df), axis=1)
    df['四级游戏名称'] = df.apply(derive_l4, axis=1)
    df = df.rename(columns={'考核科目': '指标'})

    group_cols = ID_COLUMNS + ['指标', '月份key']
    grouped = df.groupby(group_cols, as_index=False, dropna=False)['金额'].sum()
    return {
        tuple(str(row[c]) for c in ID_COLUMNS) + (row['指标'], row['月份key']): float(row['金额'])
        for _, row in grouped.iterrows()
    }


def load_latest_forecast_base() -> tuple[dict[tuple[str, str, str, str, str, str], float], str]:
    """读取月度预测历史库最新版本, 输出新模板三项指标的铺底金额。"""
    if not FORECAST_HISTORY_PATH.exists():
        raise FileNotFoundError(f'月度预测历史库不存在: {FORECAST_HISTORY_PATH}')

    con = duckdb.connect(str(FORECAST_HISTORY_PATH), read_only=True)
    latest = con.execute('SELECT MAX(生成日期) FROM 递延第六步当年数据').fetchone()[0]
    if latest is None:
        con.close()
        return {}, ''

    df = con.execute(
        """
        SELECT
            一级游戏名称, 二级游戏名称, 三级游戏名称, 四级游戏名称,
            入账科目, 入账科目二级分类, 月份, 金额
        FROM 递延第六步当年数据
        WHERE 生成日期 = ?
          AND (入账科目 = '流水' OR 入账科目二级分类 IN ('买量成本', '营销费用'))
        """,
        [latest],
    ).df()
    con.close()
    if df.empty:
        return {}, str(latest)

    df = df.copy()
    df['月份key'] = df['月份'].apply(parse_month_key)
    df['金额'] = pd.to_numeric(df['金额'], errors='coerce').fillna(0)
    df['指标'] = df.apply(
        lambda r: '流水' if r['入账科目'] == '流水' else r['入账科目二级分类'],
        axis=1,
    )
    df = df[df['指标'].isin(METRICS)].copy()

    group_cols = ID_COLUMNS + ['指标', '月份key']
    grouped = df.groupby(group_cols, as_index=False, dropna=False)['金额'].sum()
    forecast_map = {
        tuple(str(row[c]) for c in ID_COLUMNS) + (row['指标'], row['月份key']): float(row['金额'])
        for _, row in grouped.iterrows()
    }
    return forecast_map, str(latest)


def lookup_actual(actual_map: dict, ids: list[str], metric: str, month_key: str):
    key = tuple(ids) + (metric, month_key)
    if key in actual_map:
        return actual_map[key]

    # 台湾-还原行在部分实际数源里只存在非还原名, 做一次兼容匹配。
    if ids[3].endswith('-还原'):
        alt_ids = ids.copy()
        alt_ids[3] = alt_ids[3].replace('-还原', '')
        key = tuple(alt_ids) + (metric, month_key)
        if key in actual_map:
            return actual_map[key]
    else:
        alt_ids = ids.copy()
        alt_ids[3] = f'{alt_ids[3]}-还原'
        key = tuple(alt_ids) + (metric, month_key)
        if key in actual_map:
            return actual_map[key]

    for source_l4 in TEMPLATE_TO_SOURCE_L4_ALIASES.get(ids[3], []):
        alt_ids = ids.copy()
        alt_ids[2] = source_l4
        key = tuple(alt_ids) + (metric, month_key)
        if key in actual_map:
            return actual_map[key]

        alt_ids = ids.copy()
        alt_ids[2] = source_l4
        alt_ids[3] = source_l4
        key = tuple(alt_ids) + (metric, month_key)
        if key in actual_map:
            return actual_map[key]
    return None


def clear_before_start(ws, start_month: str) -> int:
    """清空起始月之前的数据和旧实际数标色。"""
    cleared = 0
    for col_idx in range(7, ws.max_column + 1):
        month_key = parse_month_key(ws.cell(1, col_idx).value)
        if not month_key or month_key >= start_month:
            continue
        header = ws.cell(1, col_idx)
        header.fill = HEADER_FILL
        header.number_format = 'yyyy-mm'
        for row_idx in range(2, ws.max_row + 1):
            metric = ws.cell(row_idx, 6).value
            ids = [ws.cell(row_idx, c).value for c in range(1, 5)]
            if metric in METRICS and not any(v in (None, '') for v in ids):
                cell = ws.cell(row_idx, col_idx)
                if cell.value not in (None, ''):
                    cleared += 1
                cell.value = None
                cell.fill = NO_FILL
                cell.number_format = '#,##0'
    return cleared


def update_template(months: list[str], start_month: str) -> dict[str, int]:
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(f'新格式模板不存在: {TEMPLATE_PATH}')

    wb = load_workbook(TEMPLATE_PATH)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f'模板缺 sheet「{SHEET_NAME}」')
    ws = wb[SHEET_NAME]

    month_set = set(months)
    actual_map = load_actuals_from_duckdb(month_set)
    forecast_map, latest_forecast_date = load_latest_forecast_base()
    cleared_before_start = clear_before_start(ws, start_month)

    month_cols = {}
    actual_month_cols = set()
    for col_idx in range(1, ws.max_column + 1):
        month_key = parse_month_key(ws.cell(1, col_idx).value)
        if month_key and month_key >= start_month and is_actual_fill(ws.cell(1, col_idx)):
            actual_month_cols.add(month_key)
        if month_key in month_set:
            month_cols[month_key] = col_idx

    missing_month_cols = sorted(month_set - set(month_cols))
    if missing_month_cols:
        raise ValueError(f'模板缺月份列: {missing_month_cols}')

    stats = {
        'forecast_cells': 0,
        'forecast_blank_cells': 0,
        'updated_cells': 0,
        'blank_actual_cells': 0,
        'skipped_rows': 0,
        'latest_forecast_date': latest_forecast_date,
        'start_month': start_month,
        'cleared_before_start': cleared_before_start,
    }
    missing_keys: set[tuple[str, str, str]] = set()

    # 先用最新预测版本铺底: 覆盖非标绿月份, 标绿实际月份保持不动。
    for row_idx in range(2, ws.max_row + 1):
        ids = [ws.cell(row_idx, col_idx).value for col_idx in range(1, 5)]
        metric = ws.cell(row_idx, 6).value
        if not metric or metric not in METRICS or any(v in (None, '') for v in ids):
            continue

        ids = [str(v) for v in ids]
        for col_idx in range(7, ws.max_column + 1):
            month_key = parse_month_key(ws.cell(1, col_idx).value)
            if not month_key or month_key < start_month or month_key in actual_month_cols:
                continue
            value = lookup_actual(forecast_map, ids, str(metric), month_key)
            cell = ws.cell(row_idx, col_idx)
            cell.number_format = '#,##0'
            if value is None:
                cell.value = None
                stats['forecast_blank_cells'] += 1
            else:
                cell.value = value
                stats['forecast_cells'] += 1

    for month_key, col_idx in month_cols.items():
        header = ws.cell(1, col_idx)
        header.fill = ACTUAL_FILL
        header.number_format = 'yyyy-mm'

    for row_idx in range(2, ws.max_row + 1):
        ids = [ws.cell(row_idx, col_idx).value for col_idx in range(1, 5)]
        metric = ws.cell(row_idx, 6).value
        if not metric or metric not in METRICS or any(v in (None, '') for v in ids):
            stats['skipped_rows'] += 1
            continue

        ids = [str(v) for v in ids]
        for month_key, col_idx in month_cols.items():
            value = lookup_actual(actual_map, ids, str(metric), month_key)
            cell = ws.cell(row_idx, col_idx)
            cell.fill = ACTUAL_FILL
            cell.number_format = '#,##0'
            if value is None:
                cell.value = None
                stats['blank_actual_cells'] += 1
                missing_keys.add((str(metric), ids[1], ids[3]))
            else:
                cell.value = value
                stats['updated_cells'] += 1

    wb.save(TEMPLATE_PATH)

    stats['months'] = len(months)
    stats['missing_row_keys'] = len(missing_keys)
    return stats


def main():
    args = parse_args()
    print('=' * 60)
    print('月度预测新格式 · 回填实际数')
    print('=' * 60)
    print(f'模板: {TEMPLATE_PATH}')
    print(f'起始月份: {args.start_month}')
    print(f'月份: {", ".join(args.months)}')

    stats = update_template(args.months, args.start_month)

    print(f"✅ 实际数回填完成: {TEMPLATE_PATH}")
    print(f"  起始月份: {stats['start_month']}")
    print(f"  清空起始月前单元格: {stats['cleared_before_start']}")
    if stats['latest_forecast_date']:
        print(f"  最新预测底稿生成日期: {stats['latest_forecast_date']}")
    print(f"  写入预测底稿单元格: {stats['forecast_cells']}")
    print(f"  无预测底稿留空单元格: {stats['forecast_blank_cells']}")
    print(f"  月份数: {stats['months']}")
    print(f"  写入实际数单元格: {stats['updated_cells']}")
    print(f"  无实际数留空单元格: {stats['blank_actual_cells']}")
    print(f"  空白/分隔行跳过: {stats['skipped_rows']}")
    if stats['missing_row_keys']:
        print(f"  无匹配实际数的模板行组合: {stats['missing_row_keys']} 个")


if __name__ == '__main__':
    main()
