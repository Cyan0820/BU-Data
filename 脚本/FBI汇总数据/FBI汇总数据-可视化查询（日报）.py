import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# ====================== 通用工具 ======================

UNIT_FACTORS = {
    '万': 10000,
    '千': 1000,
    '百万': 1000000,
    '亿': 100000000
}


def print_flush(message: str):
    print(message)
    sys.stdout.flush()


# ====================== 第一步：合并FBI汇总源数据 ======================

BASE_DIR = '/Users/yuqingchen/Desktop/LX系统化'
FBI_SOURCE_DIR = f'{BASE_DIR}/输入/system/汇总数据'
FBI_OUTPUT_DIR = f'{BASE_DIR}/输出中间数据/FBI汇总数据'
FBI_PARQUET_PATH = f'{FBI_OUTPUT_DIR}/FBI汇总数据.parquet'


def load_single_file(path: Path) -> pd.DataFrame:
    """根据扩展名读取单个文件，支持 parquet / xlsx / xls / csv"""
    suffix = path.suffix.lower()
    if suffix == '.parquet':
        return pd.read_parquet(path)
    if suffix in {'.xlsx', '.xls'}:
        return pd.read_excel(path)
    if suffix == '.csv':
        return pd.read_csv(path)
    raise ValueError(f'不支持的文件类型: {path}')


def merge_fbi_source_to_parquet() -> str:
    """合并输入/system/汇总数据 下所有文件并输出为单个 parquet，返回parquet路径"""
    print_flush(f'开始合并FBI汇总源数据，目录: {FBI_SOURCE_DIR}')

    src_dir = Path(FBI_SOURCE_DIR)
    if not src_dir.exists():
        raise FileNotFoundError(f'源目录不存在: {FBI_SOURCE_DIR}')

    files = [
        p for p in src_dir.iterdir()
        if p.is_file() and p.suffix.lower() in {'.parquet', '.xlsx', '.xls', '.csv'}
    ]

    if not files:
        raise FileNotFoundError(f'源目录中未找到可识别的数据文件: {FBI_SOURCE_DIR}')

    dfs = []
    for f in files:
        try:
            print_flush(f'读取文件: {f.name}')
            df = load_single_file(f)
            # 附加来源文件名，便于追溯
            df['来源文件'] = f.name
            dfs.append(df)
        except Exception as e:
            print_flush(f'读取文件失败，已跳过 {f.name}: {e}')

    if not dfs:
        raise ValueError('所有文件读取失败，无法生成汇总数据')

    merged = pd.concat(dfs, ignore_index=True)
    print_flush(f'合并完成，共 {len(merged)} 条记录')

    os.makedirs(FBI_OUTPUT_DIR, exist_ok=True)
    merged.to_parquet(FBI_PARQUET_PATH, index=False)
    print_flush(f'FBI汇总数据已保存为 parquet: {FBI_PARQUET_PATH}')
    return FBI_PARQUET_PATH


# ====================== 第二步：按展示报表日报逻辑处理 ======================

def load_template():
    template_path = f'{BASE_DIR}/输入/报表模板/考核日报.xlsx'
    if not os.path.exists(template_path):
        raise FileNotFoundError(f'模板文件不存在: {template_path}')
    try:
        wb = load_workbook(template_path, data_only=True)
        return wb
    except Exception as e:
        raise Exception(f'加载模板文件失败: {str(e)}')


def get_template_sheet_name(game_name):
    """根据游戏名称返回对应的模板工作表名称（与原展示报表脚本保持一致）"""
    if game_name == 'X36国服':
        return 'X36国服2'
    elif game_name in ['ROR国服', 'UWM国服', 'SG1国服']:
        return '代理自发'
    elif game_name in ['StarG东南亚', 'M2G欧美']:
        return '自研外发'
    else:
        return '自研'


def load_source_data_from_fbi():
    """从第一步生成的FBI parquet加载数据"""
    if not os.path.exists(FBI_PARQUET_PATH):
        raise FileNotFoundError(f'FBI parquet数据不存在，请先确认第一步已成功生成: {FBI_PARQUET_PATH}')
    print_flush('尝试加载FBI parquet数据源...')
    try:
        return pd.read_parquet(FBI_PARQUET_PATH)
    except Exception as e:
        raise Exception(f'加载FBI parquet失败: {e}')


def process_header(ws):
    unit = ws.cell(2, 1).value
    return unit


def get_time_filter(col_name, filter_value, df):
    if col_name not in df.columns:
        return pd.Series([False] * len(df), index=df.index)

    if col_name == '数据源标识':
        return df[col_name].fillna('').astype(str).str.contains(str(filter_value), na=False)

    if '日期' in col_name or '月份' in col_name:
        try:
            if isinstance(filter_value, (int, float)):
                excel_epoch = pd.Timestamp('1899-12-30')
                filter_date = excel_epoch + pd.Timedelta(days=filter_value)
            else:
                filter_date = pd.to_datetime(filter_value)

            if pd.api.types.is_datetime64_any_dtype(df[col_name]):
                df_date = df[col_name]
            else:
                df_date = pd.to_datetime(df[col_name])

            if '月份' in col_name:
                return df_date.dt.strftime('%Y年%m月') == filter_date.strftime('%Y年%m月')
            else:
                return df_date.dt.date == filter_date.date()
        except Exception as e:
            print(f'日期转换失败: {e}')
            return pd.Series([False] * len(df), index=df.index)

    return df[col_name].astype(str) == str(filter_value)


def fill_sheet_optimized_smart(ws, merged_df, game):
    """直接复用展示报表-第二步-可视化查询（日报）脚本的优化逻辑（数据源已换成FBI parquet）"""
    print_flush(f'\n开始处理游戏: {game}')
    unit = process_header(ws)

    currency = merged_df[merged_df['二级游戏名称'] == game]['币种'].iloc[0]
    game_data = merged_df[merged_df['二级游戏名称'] == game].copy()

    row_map = {}
    for row_idx in range(5, ws.max_row + 1):
        subject = ws.cell(row_idx, 1).value
        if subject:
            row_map[str(subject).strip()] = row_idx

    col_info = {}
    for col_idx in range(2, ws.max_column + 1):
        col_name = ws.cell(1, col_idx).value
        filter_value = ws.cell(2, col_idx).value
        if col_name and filter_value:
            col_info[col_idx] = (col_name, filter_value)

    column_filters = {}
    for col_idx, (col_name, filter_value) in col_info.items():
        column_filters[col_idx] = get_time_filter(col_name, filter_value, merged_df)

    for subject, row_idx in row_map.items():
        if subject in ['渠道分成后收入', 'CP收入', '税金', '市场投入', '市场投入%', '发行毛利', '毛利%', '活跃天数',
                       'DAU', '正式', '外包', '客服', '发行HC', 'HC天数', '项目利润', '项目利润%']:
            continue

        subject_data = game_data[game_data['考核科目'] == subject]
        if subject_data.empty:
            continue

        for col_idx, col_filter in column_filters.items():
            try:
                filtered = subject_data[col_filter.loc[subject_data.index]]
            except KeyError:
                filtered = subject_data[subject_data.index.isin(col_filter[col_filter].index)]

            if not filtered.empty:
                value = filtered['数值'].sum() / UNIT_FACTORS.get(unit, 1)
                if any(s in subject for s in ['正式HC', '外包HC', '客服HC']):
                    value = filtered['数值'].sum()

                ws.cell(row_idx, col_idx).value = value

                if '活跃账号' in subject and '活跃天数' in row_map:
                    day_count = int(filtered['日期'].nunique()) if not filtered.empty else 0
                    ws.cell(row_map['活跃天数'], col_idx).value = day_count
                    ws.cell(row_map['活跃天数'], col_idx).data_type = 'n'

                if '正式HC' in subject and 'HC天数' in row_map:
                    day_count_hc = int(filtered['日期'].nunique()) if not filtered.empty else 0
                    ws.cell(row_map['HC天数'], col_idx).value = day_count_hc
                    ws.cell(row_map['HC天数'], col_idx).data_type = 'n'

    calculate_derived_fields_optimized_daily(ws, row_map, merged_df, game)

    ws.cell(3, 1).value = f"{game} {currency} {unit}"
    print_flush(f'完成游戏: {game}')


def calculate_derived_fields_optimized_daily(ws, row_map, merged_df, game):
    for col_idx in range(2, ws.max_column + 1):
        if 'DAU' in row_map and '活跃账号' in row_map and '活跃天数' in row_map:
            active_value = ws.cell(row_map['活跃账号'], col_idx).value
            day_value = ws.cell(row_map['活跃天数'], col_idx).value

            if active_value is not None and day_value is not None and day_value != 0:
                ws.cell(row_map['DAU'], col_idx).value = active_value / day_value
            else:
                ws.cell(row_map['DAU'], col_idx).value = None

        for hc_type in ['正式', '外包', '客服']:
            if hc_type in row_map and f'{hc_type}HC' in row_map and 'HC天数' in row_map:
                hc_value = ws.cell(row_map[f'{hc_type}HC'], col_idx).value or 0
                hc_days = ws.cell(row_map['HC天数'], col_idx).value or 0

                if hc_days != 0:
                    ws.cell(row_map[hc_type], col_idx).value = hc_value / hc_days
                else:
                    ws.cell(row_map[hc_type], col_idx).value = None

        if '渠道分成后收入' in row_map and '收入' in row_map and '渠道成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cost = ws.cell(row_map['渠道成本'], col_idx).value or 0
            ws.cell(row_map['渠道分成后收入'], col_idx).value = income + cost

        if 'CP收入' in row_map and '收入' in row_map and 'CP成本' in row_map:
            income = ws.cell(row_map['收入'], col_idx).value or 0
            cp_cost = ws.cell(row_map['CP成本'], col_idx).value or 0
            ws.cell(row_map['CP收入'], col_idx).value = income + cp_cost

        if '市场投入' in row_map and '营销费用' in row_map and '买量成本' in row_map:
            marketing = ws.cell(row_map['营销费用'], col_idx).value or 0
            buy_cost = ws.cell(row_map['买量成本'], col_idx).value or 0
            ws.cell(row_map['市场投入'], col_idx).value = marketing + buy_cost

        if '税金' in row_map:
            calculate_tax_optimized_daily(ws, row_map, col_idx, merged_df, game)

        if '市场投入%' in row_map and '市场投入' in row_map and '流水' in row_map:
            market = ws.cell(row_map['市场投入'], col_idx).value or 0
            revenue = ws.cell(row_map['流水'], col_idx).value or 0

            if revenue != 0:
                ws.cell(row_map['市场投入%'], col_idx).value = market / revenue
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['市场投入%'], col_idx).value = 0
                ws.cell(row_map['市场投入%'], col_idx).number_format = '0%'

        if '发行毛利' in row_map:
            calculate_gross_profit_optimized_daily(ws, row_map, col_idx)

        if '毛利%' in row_map and '发行毛利' in row_map and '流水' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value

            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['毛利%'], col_idx).value = round(profit / revenue * 100) / 100
                ws.cell(row_map['毛利%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['毛利%'], col_idx).value = None

        if '项目利润' in row_map:
            profit = ws.cell(row_map['发行毛利'], col_idx).value or 0 if '发行毛利' in row_map else 0
            cost = ws.cell(row_map['研发成本'], col_idx).value or 0 if '研发成本' in row_map else 0
            hc = ws.cell(row_map['发行人力'], col_idx).value or 0 if '发行人力' in row_map else 0
            ws.cell(row_map['项目利润'], col_idx).value = profit + cost + hc

    if '发行HC' in row_map and '正式' in row_map and '外包' in row_map and '客服' in row_map:
        for col_idx in range(2, ws.max_column + 1):
            formal = ws.cell(row_map['正式'], col_idx).value or 0
            outsource = ws.cell(row_map['外包'], col_idx).value or 0
            service = ws.cell(row_map['客服'], col_idx).value or 0
            ws.cell(row_map['发行HC'], col_idx).value = formal + outsource + service

    if '项目利润%' in row_map and '项目利润' in row_map and '流水' in row_map:
        for col_idx in range(2, ws.max_column + 1):
            profit = ws.cell(row_map['项目利润'], col_idx).value
            revenue = ws.cell(row_map['流水'], col_idx).value

            if profit is not None and revenue is not None and revenue != 0:
                ws.cell(row_map['项目利润%'], col_idx).value = profit / revenue
                ws.cell(row_map['项目利润%'], col_idx).number_format = '0%'
            else:
                ws.cell(row_map['项目利润%'], col_idx).value = None


def calculate_tax_optimized_daily(ws, row_map, col_idx, merged_df, game):
    is_domestic = merged_df[merged_df['二级游戏名称'] == game]['是否国服'].iloc[0]

    if is_domestic == '是':
        required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本',
                         '客服&信息费用', '手续费', '其他费用', '营销费用', '买量成本']

        if all(row in row_map for row in required_rows):
            tax_base = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
            ws.cell(row_map['税金'], col_idx).value = -tax_base * 0.0072
        else:
            ws.cell(row_map['税金'], col_idx).value = 0
    else:
        ws.cell(row_map['税金'], col_idx).value = 0


def calculate_gross_profit_optimized_daily(ws, row_map, col_idx):
    required_rows = ['收入', '渠道成本', 'IP成本', 'CP成本', '运维成本',
                     '客服&信息费用', '手续费', '其他费用', '营销费用', '买量成本', '税金']

    if all(row in row_map for row in required_rows):
        total = sum(ws.cell(row_map[row], col_idx).value or 0 for row in required_rows)
        ws.cell(row_map['发行毛利'], col_idx).value = total


def get_max_date_from_template(ws):
    max_date = None
    for col_idx in range(2, ws.max_column + 1):
        cell_value = ws.cell(2, col_idx).value
        if cell_value and (ws.cell(1, col_idx).value in ['日期', '月份']):
            try:
                if isinstance(cell_value, (int, float)):
                    excel_epoch = pd.Timestamp('1899-12-30')
                    current_date = excel_epoch + pd.Timedelta(days=cell_value)
                else:
                    current_date = pd.to_datetime(cell_value)

                if max_date is None or current_date > max_date:
                    max_date = current_date
            except Exception:
                continue
    return max_date


def main():
    try:
        print_flush('FBI汇总数据-可视化查询（日报）脚本开始执行')

        # 第一步：合并FBI源数据为parquet
        parquet_path = merge_fbi_source_to_parquet()
        print_flush(f'第一步完成，parquet路径: {parquet_path}')

        # 第二步：按展示报表逻辑处理FBI数据
        template_wb = load_template()
        df = load_source_data_from_fbi()
        print_flush(f'FBI数据源加载完成，共 {len(df)} 条记录')

        default_template_ws = template_wb['自研']
        max_date = get_max_date_from_template(default_template_ws)

        if max_date is not None:
            print_flush(f'过滤掉日期晚于 {max_date.strftime("%Y-%m-%d")} 的数据')
            df['日期'] = pd.to_datetime(df['日期'])
            filtered_df = df[df['日期'].isna() | (df['日期'] <= max_date)]
            print_flush(f'过滤后数据条数: {len(filtered_df)}')
        else:
            filtered_df = df
            print_flush('未找到有效日期限制，使用全部FBI数据')

        output_wb = template_wb
        unique_games = filtered_df['二级游戏名称'].unique()
        print_flush(f'开始处理 {len(unique_games)} 个游戏...')

        deleted_sheets = set()

        for i, game in enumerate(unique_games, 1):
            print_flush(f'处理第 {i}/{len(unique_games)} 个游戏: {game}')
            template_sheet_name = get_template_sheet_name(game)
            print_flush(f'使用模板工作表: {template_sheet_name}')

            template_ws = template_wb[template_sheet_name]
            new_ws = output_wb.copy_worksheet(template_ws)
            new_ws.title = game
            fill_sheet_optimized_smart(new_ws, filtered_df, game)
            new_ws.sheet_view.showGridLines = False

        print_flush('删除模板工作表...')
        for sheet_name in ['自研', 'X36国服2', '自研外发', '代理自发', 'SG1国服2']:
            if sheet_name in output_wb.sheetnames and sheet_name not in deleted_sheets:
                try:
                    output_wb.remove(output_wb[sheet_name])
                    deleted_sheets.add(sheet_name)
                    print_flush(f'已删除模板工作表: {sheet_name}')
                except Exception as e:
                    print_flush(f'删除模板工作表 {sheet_name} 时出错: {str(e)}')

        current_date = datetime.now().strftime('%Y%m%d')
        output_dir = f'{BASE_DIR}/输出中间数据/FBI汇总数据'
        os.makedirs(output_dir, exist_ok=True)

        output_path = f'{output_dir}/FBI汇总数据-可视化查询结果（日报）.xlsx'
        desktop_path = f'/Users/yuqingchen/Desktop/FBI考核日报_{current_date}.xlsx'

        output_wb.save(output_path)
        output_wb.save(desktop_path)
        print_flush(f'文件已保存到: {desktop_path}')
        print_flush('✅FBI汇总数据-可视化查询（日报）脚本执行完成')

    except Exception as e:
        print_flush(f'❌执行失败: {str(e)}')
        import traceback
        traceback.print_exc()
        raise


if __name__ == '__main__':
    main()

