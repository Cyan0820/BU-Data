#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import math

import duckdb
import pandas as pd
from openpyxl import load_workbook

FPA_FILE = Path('/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/项目损益汇总-毛利以上.xlsx')
DUCKDB_FILE = Path('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb')
MANUAL_TEMPLATE_FILE = Path('/Users/yuqingchen/Desktop/LX系统化/输入/handle/手工调整/手工临时数据.xlsx')
CONFIG_FILE = Path('/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-月报校验映射配置.xlsx')
OUTPUT_FILE = Path('/Users/yuqingchen/Desktop') / f'月报校验差异清单_{datetime.now().strftime("%Y%m%d")}.xlsx'
START_MONTH = pd.Timestamp('2025-04-01')

SHEET_PRODUCT_MAP = {}
M2G_BLOCK_PRODUCTS = {}
METRIC_MAP = {}
PARQUET_METRIC_MAP = {}
PRODUCT_META = {}
DATA_SCOPE_MAP = {}

EXCLUDED_PRODUCTS = {'X41Steam'}
ALLOWED_METRICS = set(METRIC_MAP.values())
NOISE_METRICS_IF_FPA_MISSING = {'手续费'}

# 产品级指标覆盖：{产品名: {FPA原始指标 → 统一指标名}}
# 优先级高于全局 METRIC_MAP
PRODUCT_METRIC_OVERRIDE: dict[str, dict[str, str]] = {
    'UWM港台': {
        '渠道分成后收入': '收入',
        'CP成本': 'IP成本',
    },
}
IGNORE_PARQUET_ONLY_AFTER_FPA_MAX_MONTH = True
NEAR_ZERO_EPSILON = 1.0
DIFF_FILTER_EPSILON = 1.0

def load_config() -> None:
    global START_MONTH, SHEET_PRODUCT_MAP, M2G_BLOCK_PRODUCTS, METRIC_MAP, PARQUET_METRIC_MAP, PRODUCT_META, DATA_SCOPE_MAP, ALLOWED_METRICS, IGNORE_PARQUET_ONLY_AFTER_FPA_MAX_MONTH, NEAR_ZERO_EPSILON, DIFF_FILTER_EPSILON

    sheet_map_df = pd.read_excel(CONFIG_FILE, sheet_name='sheet_product_map')
    SHEET_PRODUCT_MAP = dict(zip(sheet_map_df['sheet_name'], sheet_map_df['product']))

    m2g_df = pd.read_excel(CONFIG_FILE, sheet_name='m2g_block_products')
    M2G_BLOCK_PRODUCTS = dict(zip(m2g_df['block_keyword'], m2g_df['product']))

    metric_df = pd.read_excel(CONFIG_FILE, sheet_name='metric_map')
    METRIC_MAP = dict(zip(metric_df['source_metric'], metric_df['fpa_metric']))
    PARQUET_METRIC_MAP = dict(zip(metric_df['fpa_metric'], metric_df['parquet_metric']))
    ALLOWED_METRICS = set(metric_df['fpa_metric'].dropna().astype(str))

    product_meta_df = pd.read_excel(CONFIG_FILE, sheet_name='product_meta')
    PRODUCT_META = product_meta_df.set_index('product').to_dict(orient='index')

    data_scope_df = pd.read_excel(CONFIG_FILE, sheet_name='data_scope')
    DATA_SCOPE_MAP = dict(zip(data_scope_df['metric'], data_scope_df['数据口径']))

    control_df = pd.read_excel(CONFIG_FILE, sheet_name='control')
    control = dict(zip(control_df['key'], control_df['value']))
    START_MONTH = pd.Timestamp(control.get('start_month', START_MONTH))
    NEAR_ZERO_EPSILON = float(control.get('near_zero_epsilon', NEAR_ZERO_EPSILON))
    DIFF_FILTER_EPSILON = float(control.get('diff_filter_epsilon', DIFF_FILTER_EPSILON))
    IGNORE_PARQUET_ONLY_AFTER_FPA_MAX_MONTH = str(control.get('ignore_parquet_only_after_fpa_max_month', True)).lower() in {'true', '1', 'yes'}


@dataclass
class ExtractRow:
    月份: pd.Timestamp
    产品: str
    指标: str
    FPA值: float
    来源sheet: str
    原始指标: str


def normalize_month(value) -> Optional[pd.Timestamp]:
    if value is None:
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_period('M').to_timestamp()
    if hasattr(value, 'year') and hasattr(value, 'month'):
        return pd.Timestamp(year=value.year, month=value.month, day=1)
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        dt = pd.to_datetime(s, errors='coerce')
        if pd.notna(dt):
            return pd.Timestamp(dt).to_period('M').to_timestamp()
    return None


def to_number(value) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        s = value.strip().replace(',', '')
        if not s or s.lower() in {'n/a', 'na', 'nan', 'none'}:
            return None
        try:
            return float(s)
        except Exception:
            return None
    return None


def parse_block_title(text: str) -> Optional[str]:
    if not isinstance(text, str):
        return None
    t = ' '.join(text.replace('\n', ' ').split())
    for key, product in M2G_BLOCK_PRODUCTS.items():
        if key in t:
            return product
    return None


def extract_regular_sheet(ws, sheet_name: str) -> list[ExtractRow]:
    product = SHEET_PRODUCT_MAP[sheet_name]
    header_row = 3
    metric_col = 2

    month_cols = {}
    for col in range(1, ws.max_column + 1):
        month = normalize_month(ws.cell(header_row, col).value)
        if month is not None and month >= START_MONTH:
            month_cols[col] = month

    product_override = PRODUCT_METRIC_OVERRIDE.get(product, {})
    rows: list[ExtractRow] = []
    for row in range(1, ws.max_row + 1):
        raw_metric = ws.cell(row, metric_col).value
        if not isinstance(raw_metric, str):
            continue
        raw_metric = raw_metric.strip()
        # 产品级覆盖优先，其次全局 METRIC_MAP
        metric = product_override.get(raw_metric) or METRIC_MAP.get(raw_metric)
        if not metric:
            continue

        for col, month in month_cols.items():
            val = to_number(ws.cell(row, col).value)
            if val is None:
                continue
            cell_ref = f'{sheet_name}!{ws.cell(row, col).coordinate}'
            rows.append(ExtractRow(month, product, metric, val, cell_ref, raw_metric))
    return rows


def extract_m2g_sheet(ws, sheet_name: str) -> list[ExtractRow]:
    header_row = 3
    block_title_col = 3
    metric_col = 3
    rows: list[ExtractRow] = []

    current_product = None
    month_cols = {}

    for row in range(1, ws.max_row + 1):
        title = ws.cell(row, block_title_col).value
        parsed_product = parse_block_title(title) if isinstance(title, str) else None
        if parsed_product:
            current_product = parsed_product
            month_cols = {}
            for col in range(1, ws.max_column + 1):
                month = normalize_month(ws.cell(row, col).value)
                if month is not None and month >= START_MONTH:
                    month_cols[col] = month
            continue

        if current_product is None or not month_cols:
            continue

        raw_metric = ws.cell(row, metric_col).value
        if not isinstance(raw_metric, str):
            continue
        raw_metric = raw_metric.strip()
        metric = METRIC_MAP.get(raw_metric)
        if not metric:
            continue

        for col, month in month_cols.items():
            val = to_number(ws.cell(row, col).value)
            if val is None:
                continue
            cell_ref = f'{sheet_name}!{ws.cell(row, col).coordinate}'
            rows.append(ExtractRow(month, current_product, metric, val, cell_ref, raw_metric))

    return rows


def extract_fpa() -> pd.DataFrame:
    wb = load_workbook(FPA_FILE, data_only=True, read_only=True)
    all_rows: list[ExtractRow] = []
    try:
        for sheet_name in wb.sheetnames:
            if sheet_name == 'M2G':
                all_rows.extend(extract_m2g_sheet(wb[sheet_name], sheet_name))
            elif sheet_name in SHEET_PRODUCT_MAP:
                all_rows.extend(extract_regular_sheet(wb[sheet_name], sheet_name))
    finally:
        wb.close()

    df = pd.DataFrame([r.__dict__ for r in all_rows])
    if df.empty:
        return df

    # 同一「月份+产品+指标」下，FPA 可能多行（如 IP成本、IP分成、IP联动（计入IP成本）均映射到 IP成本）。
    # 必须先按指标求和再与 parquet 对比；若仍按「原始指标」分行，会把同一 parquet 一行匹配多次，出现假差异。
    df = (
        df.groupby(['月份', '产品', '指标'], as_index=False)
        .agg(
            FPA值=('FPA值', 'sum'),
            来源sheet=(
                '来源sheet',
                lambda s: '; '.join(sorted(s.dropna().astype(str).unique())),
            ),
            原始指标=(
                '原始指标',
                lambda s: '+'.join(sorted(x for x in s.dropna().astype(str).unique() if x)),
            ),
        )
        .sort_values(['产品', '指标', '月份'])
        .reset_index(drop=True)
    )
    df = df[~df['产品'].isin(EXCLUDED_PRODUCTS)].copy()
    df = df[df['指标'].isin(ALLOWED_METRICS)].copy()
    return df


def load_parquet_monthly() -> tuple[pd.DataFrame, Path]:
    con = duckdb.connect(str(DUCKDB_FILE), read_only=True)
    df = con.execute("SELECT * FROM data").df()
    con.close()

    df['月份'] = pd.to_datetime(df['月份']).dt.to_period('M').dt.to_timestamp()

    # 保留数据口径为"管报调整"的行，参与校验汇总
    if '数据口径' in df.columns:
        adjust_count = (df['数据口径'] == '管报调整').sum()
        print(f"   保留'管报调整'数据 {adjust_count:,} 行")

    df = df[df['月份'] >= START_MONTH].copy()
    df = df[~df['三级游戏名称'].isin(EXCLUDED_PRODUCTS)].copy()
    df = df[df['考核科目'].isin(ALLOWED_METRICS)].copy()

    if '数据源标识' in df.columns:
        flag = df['数据源标识'].astype(str)
        df = df[~flag.str.contains('预测|预算', na=False)].copy()

    df['考核科目'] = df['考核科目'].map(lambda x: PARQUET_METRIC_MAP.get(x, x))

    grouped = (
        df.groupby(['月份', '三级游戏名称', '考核科目'], as_index=False)['数值']
        .sum()
        .rename(columns={'三级游戏名称': '产品', '考核科目': '指标', '数值': 'parquet值'})
        .sort_values(['产品', '指标', '月份'])
        .reset_index(drop=True)
    )
    return grouped, DUCKDB_FILE


def build_diff(fpa_df: pd.DataFrame, pq_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    merged = fpa_df.merge(pq_df, on=['月份', '产品', '指标'], how='outer')
    merged['月份文本'] = pd.to_datetime(merged['月份']).dt.strftime('%Y-%m')
    merged['差额'] = merged['FPA值'] - merged['parquet值']
    merged['绝对差额'] = merged['差额'].abs()
    merged['备注'] = pd.NA

    fpa_max_month = (
        fpa_df.groupby(['产品', '指标'], as_index=False)['月份']
        .max()
        .rename(columns={'月份': 'FPA最大月份'})
    )
    merged = merged.merge(fpa_max_month, on=['产品', '指标'], how='left')

    def status(row):
        fpa_val = row['FPA值']
        pq_val = row['parquet值']
        if pd.isna(fpa_val):
            return 'FPA缺失'
        if pd.isna(pq_val):
            return 'parquet缺失'
        if abs(fpa_val) <= NEAR_ZERO_EPSILON and abs(pq_val) <= NEAR_ZERO_EPSILON:
            return '一致'
        if abs(row['差额']) <= 1e-6:
            return '一致'
        return '有差异'

    merged['状态'] = merged.apply(status, axis=1)

    noise_mask = pd.Series(False, index=merged.index)

    # 1) FPA没填、parquet也只是0，这类手续费噪音不报
    noise_mask |= (
        merged['状态'].eq('FPA缺失')
        & merged['指标'].isin(NOISE_METRICS_IF_FPA_MISSING)
        & merged['parquet值'].fillna(0).abs().le(1e-9)
    )
    merged.loc[
        merged['状态'].eq('FPA缺失')
        & merged['指标'].isin(NOISE_METRICS_IF_FPA_MISSING)
        & merged['parquet值'].fillna(0).abs().le(1e-9),
        '备注'
    ] = '忽略: FPA未维护且parquet为0'

    # 2) FPA最新月份之后，parquet多出来的尾部月份先不报，避免把未来月份都当缺失
    if IGNORE_PARQUET_ONLY_AFTER_FPA_MAX_MONTH:
        tail_mask = (
            merged['状态'].eq('FPA缺失')
            & merged['FPA最大月份'].notna()
            & (merged['月份'] > merged['FPA最大月份'])
        )
        noise_mask |= tail_mask
        merged.loc[tail_mask, '备注'] = '忽略: 超出FPA当前维护月份'

    detail_cols = ['月份', '产品', '指标', 'FPA值', '来源sheet', '原始指标', 'parquet值', '差额', '绝对差额', '差异率', '月份文本', '状态', '备注']

    kept = merged.loc[~noise_mask].copy()
    kept['差异率'] = kept['绝对差额'] / kept['parquet值'].abs()
    kept.loc[kept['parquet值'].abs() <= 1e-12, '差异率'] = pd.NA

    detail = kept[detail_cols].copy()

    zero_missing_mask = (
        (
            detail['状态'].eq('FPA缺失')
            & detail['parquet值'].fillna(0).abs().le(NEAR_ZERO_EPSILON)
        )
        |
        (
            detail['状态'].eq('parquet缺失')
            & detail['FPA值'].fillna(0).abs().le(NEAR_ZERO_EPSILON)
        )
    )

    small_diff_mask = detail['状态'].eq('有差异') & detail['绝对差额'].fillna(0).lt(DIFF_FILTER_EPSILON)

    detail = detail[
        ~detail['状态'].eq('一致')
        & ~zero_missing_mask
        & ~small_diff_mask
    ].sort_values(['状态', '绝对差额', '产品', '指标', '月份'], ascending=[True, False, True, True, True]).reset_index(drop=True)

    # 差异汇总：包含有差异、FPA缺失、parquet缺失，缺失方计为0
    summary_src = detail[detail['状态'].isin(['有差异', 'FPA缺失', 'parquet缺失'])].copy()
    summary_src['差额_汇总'] = summary_src['FPA值'].fillna(0) - summary_src['parquet值'].fillna(0)
    summary_src['绝对差额_汇总'] = summary_src['差额_汇总'].abs()
    summary = (
        summary_src
        .groupby(['产品', '指标'], as_index=False)
        .agg(差异月数=('月份', 'nunique'), 累计差异=('差额_汇总', 'sum'), 累计绝对差额=('绝对差额_汇总', 'sum'), 最大单月差额=('绝对差额_汇总', 'max'))
        .sort_values(['累计绝对差额', '最大单月差额'], ascending=False)
        .reset_index(drop=True)
    )
    return detail, summary


def infer_fiscal_year(month: pd.Timestamp) -> str:
    if pd.isna(month):
        return pd.NA
    year = int(month.year)
    return f'FY{str(year + 1)[-2:]}' if int(month.month) >= 4 else f'FY{str(year)[-2:]}'


def build_adjustment_sheet(detail_df: pd.DataFrame) -> pd.DataFrame:
    adjust = detail_df[detail_df['状态'].isin(['有差异', 'parquet缺失', 'FPA缺失'])].copy()
    if adjust.empty:
        return pd.DataFrame(columns=['考核科目', '三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '月份', '数据来源', '数据类型', '数据口径', '币种', '财年', '日期', '数值', '项目累计', '数据源标识', '备注'])

    adjust['数值'] = adjust['FPA值'].fillna(0) - adjust['parquet值'].fillna(0)
    adjust = adjust[adjust['数值'].abs() > DIFF_FILTER_EPSILON].copy()

    rows = []
    for _, row in adjust.iterrows():
        product = row['产品']
        meta = PRODUCT_META.get(product)
        if not meta:
            continue
        month = pd.Timestamp(row['月份']).to_period('M').to_timestamp()
        rows.append({
            '考核科目': row['指标'],
            '三级游戏名称': product,
            '二级游戏名称': meta['二级游戏名称'],
            '一级游戏名称': meta['一级游戏名称'],
            '是否国服': meta['是否国服'],
            '月份': month,
            '数据来源': '月数据',
            '数据类型': '实际数',
            '数据口径': DATA_SCOPE_MAP.get(row['指标'], pd.NA),
            '币种': meta['币种'],
            '财年': infer_fiscal_year(month),
            '日期': month,
            '数值': row['数值'],
            '项目累计': '项目累计',
            '数据源标识': '手工',
            '备注': f"月报校验调整; 来源={row['来源sheet']}; FPA={'' if pd.isna(row['FPA值']) else row['FPA值']}; parquet={'' if pd.isna(row['parquet值']) else row['parquet值']}"
        })

    result = pd.DataFrame(rows)
    if result.empty:
        return pd.DataFrame(columns=['考核科目', '三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服', '月份', '数据来源', '数据类型', '数据口径', '币种', '财年', '日期', '数值', '项目累计', '数据源标识', '备注'])

    template_cols = list(pd.read_excel(MANUAL_TEMPLATE_FILE, sheet_name='临时调整', nrows=0).columns)
    if '数据口径' not in template_cols:
        insert_at = template_cols.index('数据类型') + 1 if '数据类型' in template_cols else len(template_cols)
        template_cols.insert(insert_at, '数据口径')
    for col in template_cols:
        if col not in result.columns:
            result[col] = pd.NA
    result = result[template_cols]
    return result.sort_values(['财年', '月份', '三级游戏名称', '考核科目']).reset_index(drop=True)


def main():
    load_config()
    print('开始重跑月报校验...')
    print('FPA文件:', FPA_FILE)
    print('映射配置文件:', CONFIG_FILE)

    fpa_df = extract_fpa()
    pq_df, parquet_result_file = load_parquet_monthly()
    print('数据源来源:', parquet_result_file)
    detail_df, summary_df = build_diff(fpa_df, pq_df)
    adjust_df = build_adjustment_sheet(detail_df)

    with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
        summary_df.to_excel(writer, sheet_name='差异汇总', index=False)
        detail_df.to_excel(writer, sheet_name='差异明细', index=False)
        adjust_df.to_excel(writer, sheet_name='调整sheet', index=False)
        fpa_df.to_excel(writer, sheet_name='FPA抽取结果', index=False)
        pq_df.to_excel(writer, sheet_name='parquet月聚合结果', index=False)

    print('✅输出完成:', OUTPUT_FILE)
    print('FPA抽取行数:', len(fpa_df))
    print('parquet月聚合行数:', len(pq_df))
    print('差异明细行数:', len(detail_df))
    print('差异汇总行数:', len(summary_df))
    print('调整sheet行数:', len(adjust_df))


if __name__ == '__main__':
    main()
