import pandas as pd
import os
import re
import duckdb
from openpyxl import load_workbook

def get_start_month() -> pd.Timestamp:
    start_month = os.getenv('LX_FORECAST_START_MONTH', '').strip()
    if not start_month:
        return None
    try:
        return pd.to_datetime(start_month, format='%Y%m')
    except ValueError as exc:
        raise ValueError(f'LX_FORECAST_START_MONTH 格式应为 YYYYMM，当前值: {start_month}') from exc


def is_new_mode() -> bool:
    return os.getenv('LX_FORECAST_NEW_MODE') == '1'


def fiscal_year_number(value):
    m = re.search(r'FY(\d+)', str(value))
    return int(m.group(1)) if m else None


def parse_month_key(value):
    if pd.isna(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.strftime('%Y%m')
    if hasattr(value, 'year') and hasattr(value, 'month'):
        return f'{value.year}{value.month:02d}'
    text = str(value).strip()
    m = re.fullmatch(r'(\d{4})(\d{2})', text)
    if m:
        return text
    m = re.search(r'(\d{4})\s*年\s*(\d{1,2})\s*月', text)
    if m:
        return f'{int(m.group(1)):04d}{int(m.group(2)):02d}'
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
    return isinstance(rgb, str) and rgb.upper()[-6:] == 'C6EFCE'


def get_green_actual_months(template_file: str, start_month: pd.Timestamp) -> set[str]:
    if not os.path.exists(template_file):
        return set()
    wb = load_workbook(template_file, read_only=False, data_only=False)
    if '预测流水' not in wb.sheetnames:
        return set()
    ws = wb['预测流水']
    start_key = start_month.strftime('%Y%m') if start_month is not None else ''
    months = set()
    for col_idx in range(1, ws.max_column + 1):
        month_key = parse_month_key(ws.cell(1, col_idx).value)
        if month_key and month_key >= start_key and is_actual_fill(ws.cell(1, col_idx)):
            months.add(month_key)
    return months


def normalize_text(value):
    if pd.isna(value):
        return ''
    text = str(value).strip()
    return '' if text.lower() in {'nan', 'none', '<na>'} else text


def derive_l4_from_actual(row):
    l3 = normalize_text(row.get('三级游戏名称'))
    region = normalize_text(row.get('地区'))
    if l3 == 'X41Steam':
        return 'X41海外'
    if l3 == 'M2G港台':
        return 'M2G台湾' if region == 'TW' else 'M2G港澳'
    if l3 == 'StarG港台':
        return 'StarG台湾' if region == 'TW' else 'StarG港澳'
    return l3


def platform_sub_account(row):
    platform = normalize_text(row.get('平台')).lower()
    channel = normalize_text(row.get('渠道')).lower()
    if channel in {'samsung', '三星'} or platform == 'samsung':
        return '-国服三星'
    if platform == 'ios':
        return '-国服IOS'
    if platform in {'android', 'harmonyos', '4'}:
        return '-国服安卓'
    return '-国服官网'


def map_actual_account(row):
    metric = normalize_text(row.get('考核科目'))
    if metric in {'流水', '收入', '渠道成本'}:
        return metric, platform_sub_account(row)
    if metric == 'CP成本':
        return 'CP成本', 'CP分成3-分成金额'
    if metric == 'IP成本':
        return 'IP成本', 'IP分成2-分成金额'
    if metric in {'买量成本', '营销费用'}:
        return '市场投入', metric
    return metric, metric


def load_exchange_rates(base_dir: str):
    path = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-汇率.xlsx')
    df = pd.read_excel(path)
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


def convert_to_cny(value, currency, month_key: str, rate_df: pd.DataFrame) -> float:
    amount = float(value or 0)
    currency_text = normalize_text(currency)
    if currency_text in {'美元', 'USD', 'usd'}:
        return amount * get_exchange_rate(rate_df, month_key)
    return amount


def load_direct_actuals(base_dir: str, months: set[str], fiscal_df: pd.DataFrame) -> pd.DataFrame:
    if not months:
        return pd.DataFrame()
    db_path = os.path.join(base_dir, '输出中间数据', '展示报表数据源', '展示报表数据源-第六步-添加临时数据源.duckdb')
    if not os.path.exists(db_path):
        print(f"展示报表实际数 DuckDB 不存在，跳过直接实际数补充: {db_path}")
        return pd.DataFrame()

    month_sql = ', '.join(f"'{month_key_to_iso(m)}'" for m in sorted(months))
    query = f"""
        SELECT
            考核科目, 一级游戏名称, 二级游戏名称, 三级游戏名称,
            月份, 数据类型, 币种, 地区, 平台, 渠道, 数值
        FROM data
        WHERE 月份 IN ({month_sql})
          AND 数据类型 = '实际数'
          AND 考核科目 IN (
              '流水', '收入', '渠道成本', 'CP成本', 'IP成本',
              '买量成本', '营销费用', '手续费', '运维成本',
              '客服&信息处理', '其他费用'
          )
    """
    con = duckdb.connect(db_path, read_only=True)
    df = con.execute(query).df()
    con.close()
    if df.empty:
        return pd.DataFrame()

    rate_df = load_exchange_rates(base_dir)
    df['月份key'] = df['月份'].apply(parse_month_key)
    df = df[df['月份key'].isin(months)].copy()
    df['数值'] = pd.to_numeric(df['数值'], errors='coerce').fillna(0)
    df['金额'] = df.apply(lambda r: convert_to_cny(r['数值'], r['币种'], r['月份key'], rate_df), axis=1)
    df['四级游戏名称'] = df.apply(derive_l4_from_actual, axis=1)
    account_pairs = df.apply(map_actual_account, axis=1)
    df['入账科目'] = [p[0] for p in account_pairs]
    df['入账科目二级分类'] = [p[1] for p in account_pairs]
    df['月份'] = pd.to_datetime(df['月份key'].apply(month_key_to_iso), errors='coerce')

    group_cols = [
        '一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称',
        '入账科目', '入账科目二级分类', '月份'
    ]
    grouped = df.groupby(group_cols, as_index=False, dropna=False)['金额'].sum()
    grouped = pd.merge_asof(
        grouped.sort_values('月份'),
        fiscal_df.sort_values('起始日期'),
        left_on='月份',
        right_on='起始日期',
        direction='backward'
    ).drop(columns=['起始日期', '结束日期'], errors='ignore')
    print(f"新模式直接补充展示报表实际数: {len(grouped)} 行，月份 {', '.join(sorted(months))}")
    return grouped


def filter_replaced_actual_rows(df: pd.DataFrame, replacement_keys: set) -> pd.DataFrame:
    """删除 df 里 (四级游戏名称, 月份, 入账科目) 命中 replacement_keys 的行.
    只按 (月份, 入账科目) 会把无替代源的行 (如 X-还原 在 DuckDB 没有) 一并误删."""
    if df.empty or not replacement_keys:
        return df
    work = df.copy()
    work['月份'] = pd.to_datetime(work['月份'], errors='coerce')
    keys = list(zip(work['四级游戏名称'].astype(str),
                     work['月份'].dt.strftime('%Y%m'),
                     work['入账科目'].astype(str)))
    mask = pd.Series([key in replacement_keys for key in keys], index=work.index)
    return work[~mask].copy()


def main():
    # 输入输出路径配置
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    
    # 输入文件路径
    step1_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第三步-入账数值合并.parquet')
    fixed_cost_file = os.path.join(base_dir, '输出中间数据', '月数据', '不递延固定', '月数据-第四步-固定成本筛选（考核）-CNY.parquet')
    step8_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第十步-预测数据合并.parquet')
    fiscal_year_file = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-财年.xlsx')
    mapping_file = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-mapping表.xlsx')
    
    # 输出文件路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_file = os.path.join(output_dir, '月度预测-不递延-第十一步-当年数据.xlsx')
    
    try:
        # 检查输入文件是否存在
        if not os.path.exists(step1_file):
            raise FileNotFoundError(f'第一步计提数值文件不存在: {step1_file}')
        if not os.path.exists(fixed_cost_file):
            raise FileNotFoundError(f'固定成本筛选文件不存在: {fixed_cost_file}')
        if not os.path.exists(step8_file):
            raise FileNotFoundError(f'第八步预测数据合并文件不存在: {step8_file}')
        if not os.path.exists(fiscal_year_file):
            raise FileNotFoundError(f'财年文件不存在: {fiscal_year_file}')
        if not os.path.exists(mapping_file):
            raise FileNotFoundError(f'映射文件不存在: {mapping_file}')
        
        print("正在读取第一步计提数值数据...")
        # 1. 读取月度预测-不递延-第一步-全部数值.parquet
        df_step1 = pd.read_parquet(step1_file)
        
        # 将parquet中转换为字符串的列转换回数字类型（如果需要）
        numeric_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
        for col in numeric_columns:
            if col in df_step1.columns:
                df_step1[col] = pd.to_numeric(df_step1[col], errors='coerce')
        
        # 2. 保留指定列并聚合金额列
        required_cols = ['一级游戏名称','二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '入账月份']
        
        # 检查必要列是否存在
        missing_cols = [col for col in required_cols if col not in df_step1.columns]
        if missing_cols:
            raise ValueError(f'第一步数据缺少必要列: {missing_cols}')
        
        # 聚合数据
        df_step1_agg = df_step1.groupby(required_cols)['金额'].sum().reset_index()
        
        # 重命名列以便后续处理
        df_step1_agg = df_step1_agg.rename(columns={'入账月份': '月份'})
        print(f"第一步数据聚合后共 {len(df_step1_agg)} 行")
        
        # 3. 读取财年数据并匹配财年
        print("正在读取财年数据...")
        fiscal_df = pd.read_excel(fiscal_year_file, parse_dates=['起始日期', '结束日期'])
        
        # 处理月份格式，确保为日期类型
        def parse_month(month_str):
            try:
                if pd.isna(month_str):
                    return pd.NaT
                
                # 如果已经是日期类型
                if isinstance(month_str, pd.Timestamp):
                    return month_str
                
                # 处理字符串格式
                month_str = str(month_str).strip()
                
                # 处理"YYYY年MM月"格式
                if '年' in month_str and '月' in month_str:
                    year = int(month_str.split('年')[0])
                    month = int(month_str.split('年')[1].replace('月', ''))
                    return pd.Timestamp(year=year, month=month, day=1)
                
                # 尝试直接转换
                return pd.to_datetime(month_str, errors='coerce')
            except:
                return pd.NaT
        
        df_step1_agg['月份'] = df_step1_agg['月份'].apply(parse_month)
        df_step1_agg = df_step1_agg.dropna(subset=['月份'])
        
        # 匹配财年信息
        df_step1_agg = pd.merge_asof(
            df_step1_agg.sort_values('月份'),
            fiscal_df.sort_values('起始日期'),
            left_on='月份',
            right_on='起始日期',
            direction='backward'
        )
        
        # 删除临时财年列
        df_step1_agg = df_step1_agg.drop(columns=['起始日期', '结束日期'], errors='ignore')
        
        new_mode = is_new_mode()

        # 4. 保留财年数据
        if '财年' in df_step1_agg.columns:
            latest_fiscal_year = df_step1_agg['财年'].max()
            if new_mode:
                fy_num = df_step1_agg['财年'].apply(fiscal_year_number)
                df_step1_final = df_step1_agg[fy_num.ge(26).fillna(False)].copy()
                fiscal_years = sorted(df_step1_final['财年'].dropna().unique())
                print(f"新模式保留FY26起实际财年 {fiscal_years} 的数据，共 {len(df_step1_final)} 行")
            else:
                df_step1_final = df_step1_agg[df_step1_agg['财年'] == latest_fiscal_year].copy()
                print(f"保留最新财年 {latest_fiscal_year} 的数据，共 {len(df_step1_final)} 行")
        else:
            df_step1_final = df_step1_agg.copy()
            print("未找到财年列，保留所有数据")
        
        print("正在读取固定成本数据...")
        # 5. 读取月数据-第二步-固定成本筛选（考核）.parquet
        df_fixed_cost = pd.read_parquet(fixed_cost_file)
        
        # 6. 固定成本: 新模式保留全部财年，旧模式保留原最新财年口径；币种只保留CNY
        if '财年' in df_fixed_cost.columns:
            latest_fiscal_year_fixed = df_fixed_cost['财年'].max()
            if new_mode:
                fy_num_fixed = df_fixed_cost['财年'].apply(fiscal_year_number)
                df_fixed_cost = df_fixed_cost[
                    (df_fixed_cost['币种'] == 'CNY') &
                    fy_num_fixed.ge(26).fillna(False)
                ].copy()
                fiscal_years_fixed = sorted(df_fixed_cost['财年'].dropna().unique())
                print(f"新模式固定成本保留FY26起财年 {fiscal_years_fixed} 且币种为CNY的数据，共 {len(df_fixed_cost)} 行")
            else:
                df_fixed_cost = df_fixed_cost[
                    (df_fixed_cost['财年'] == latest_fiscal_year_fixed) & 
                    (df_fixed_cost['币种'] == 'CNY')
                ].copy()
                print(f"固定成本数据保留最新财年 {latest_fiscal_year_fixed} 且币种为CNY的数据，共 {len(df_fixed_cost)} 行")
        else:
            df_fixed_cost = df_fixed_cost[df_fixed_cost['币种'] == 'CNY'].copy()
            print(f"固定成本数据保留币种为CNY的数据，共 {len(df_fixed_cost)} 行")
        
        # 7. 固定成本中只保留指定列并重命名
        fixed_cost_required_cols = ['数值', '考核科目', '四级游戏名称', '三级游戏名称', '二级游戏名称', '月份', '财年']
        
        # 检查固定成本数据的必要列
        missing_fixed_cols = [col for col in fixed_cost_required_cols if col not in df_fixed_cost.columns]
        if missing_fixed_cols:
            raise ValueError(f'固定成本数据缺少必要列: {missing_fixed_cols}')
        
        df_fixed_cost_processed = df_fixed_cost[fixed_cost_required_cols].copy()
        
        # 删除考核科目中的发行人力和研发成本行
        df_fixed_cost_processed = df_fixed_cost_processed[~df_fixed_cost_processed['考核科目'].isin(['发行人力', '研发成本'])]
        print(f"已删除考核科目中的发行人力和研发成本行，剩余 {len(df_fixed_cost_processed)} 行")
        
        # 按关键维度聚合，消除同一(四级游戏名称+月份+考核科目)存在多行的重复
        group_cols = ['考核科目', '四级游戏名称', '三级游戏名称', '二级游戏名称', '月份', '财年']
        df_fixed_cost_processed = df_fixed_cost_processed.groupby(group_cols, as_index=False)['数值'].sum()
        df_fixed_cost_processed = df_fixed_cost_processed.rename(columns={'数值': '金额'})
        print(f"固定成本聚合后行数: {len(df_fixed_cost_processed)}")
        
        # 重命名列
        df_fixed_cost_processed = df_fixed_cost_processed.rename(columns={
            '月份': '入账月份',
            '考核科目': '入账科目二级分类',
            '数值': '金额'
        })
        
        # 新增入账科目列，列值=入账科目二级分类
        df_fixed_cost_processed['入账科目'] = df_fixed_cost_processed['入账科目二级分类']
        
        # 对于入账科目二级分类为买量成本或营销费用的，入账科目值改为市场投入
        mask = df_fixed_cost_processed['入账科目二级分类'].isin(['买量成本', '营销费用'])
        df_fixed_cost_processed.loc[mask, '入账科目'] = '市场投入'
        
        print(f"固定成本数据处理完成，共 {len(df_fixed_cost_processed)} 行")
        
        print("正在读取第八步预测数据...")
        # 8. 读取月度预测-不递延-第八步-预测数据合并.parquet
        df_step8 = pd.read_parquet(step8_file)
        
        # 将parquet中转换为字符串的列转换回数字类型（如果需要）
        for col in numeric_columns:
            if col in df_step8.columns:
                df_step8[col] = pd.to_numeric(df_step8[col], errors='coerce')
        
        # 检查第八步数据的必要列
        step8_required_cols = ['二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '月份']
        
        # 处理第八步数据的月份格式
        if '月份' in df_step8.columns:
            df_step8['月份'] = df_step8['月份'].apply(parse_month)
            df_step8 = df_step8.dropna(subset=['月份'])
        
        # 为第八步数据匹配财年信息
        df_step8 = pd.merge_asof(
            df_step8.sort_values('月份'),
            fiscal_df.sort_values('起始日期'),
            left_on='月份',
            right_on='起始日期',
            direction='backward'
        )
        
        # 删除临时财年列
        df_step8 = df_step8.drop(columns=['起始日期', '结束日期'], errors='ignore')
        
        # 保留第八步数据的所有财年
        df_step8_final = df_step8.copy()
        if '财年' in df_step8.columns:
            fiscal_years_step8 = df_step8['财年'].unique()
            print(f"第八步数据保留所有财年，包含财年: {sorted(fiscal_years_step8)}，共 {len(df_step8_final)} 行")
        else:
            print("第八步数据未找到财年列，保留所有数据")
        
        print(f"第八步数据处理完成，共 {len(df_step8_final)} 行")
        
        # 9. 合并三者数据
        print("正在合并数据...")
        
        # 确保三个数据框有相同的列结构
        final_columns = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '月份', '金额', '财年']
        
        # 重命名第一步数据的月份列
        if '月份' in df_step1_final.columns:
            df_step1_final = df_step1_final.rename(columns={'月份': '入账月份'})
        
        # 调整列名以匹配
        df_step1_final = df_step1_final.rename(columns={'入账月份': '月份'})
        df_fixed_cost_processed = df_fixed_cost_processed.rename(columns={'入账月份': '月份'})
        
        # 确保第八步数据有金额列
        if '金额' not in df_step8_final.columns and '数值' in df_step8_final.columns:
            df_step8_final = df_step8_final.rename(columns={'数值': '金额'})
        
        # 确保所有数据框都有财年列
        if '财年' not in df_step1_final.columns:
            df_step1_final['财年'] = latest_fiscal_year if 'latest_fiscal_year' in locals() else None
        if '财年' not in df_step8_final.columns:
            df_step8_final['财年'] = None
        
        # 为固定成本和第八步数据添加一级游戏名称列（如果不存在）
        if '一级游戏名称' not in df_fixed_cost_processed.columns:
            df_fixed_cost_processed['一级游戏名称'] = None
        if '一级游戏名称' not in df_step8_final.columns:
            df_step8_final['一级游戏名称'] = None
        
        # 确保所有数据框都有必要的列
        for col in final_columns:
            if col not in df_step1_final.columns:
                df_step1_final[col] = None
            if col not in df_fixed_cost_processed.columns:
                df_fixed_cost_processed[col] = None
            if col not in df_step8_final.columns:
                df_step8_final[col] = None
        
        # 选择最终列
        df_step1_final = df_step1_final[final_columns]
        df_fixed_cost_processed = df_fixed_cost_processed[final_columns]
        df_step8_final = df_step8_final[final_columns]
        
        direct_actual_df = pd.DataFrame(columns=final_columns)
        if new_mode:
            template_file = os.path.join(base_dir, '输入', '预测', '月度预测流水_新格式.xlsx')
            actual_months = get_green_actual_months(template_file, get_start_month())
            if actual_months:
                direct_actual_df = load_direct_actuals(base_dir, actual_months, fiscal_df)
                if not direct_actual_df.empty:
                    for col in final_columns:
                        if col not in direct_actual_df.columns:
                            direct_actual_df[col] = None
                    direct_actual_df = direct_actual_df[final_columns]
                    direct_actual_df['月份'] = pd.to_datetime(direct_actual_df['月份'], errors='coerce')
                    replacement_keys = set(zip(
                        direct_actual_df['四级游戏名称'].astype(str),
                        direct_actual_df['月份'].dt.strftime('%Y%m'),
                        direct_actual_df['入账科目'].astype(str)
                    ))
                    before_step1 = len(df_step1_final)
                    before_fixed = len(df_fixed_cost_processed)
                    before_step8 = len(df_step8_final)
                    df_step1_final = filter_replaced_actual_rows(df_step1_final, replacement_keys)
                    df_fixed_cost_processed = filter_replaced_actual_rows(df_fixed_cost_processed, replacement_keys)
                    df_step8_final = filter_replaced_actual_rows(df_step8_final, replacement_keys)
                    print(
                        "已用展示报表实际数替换标绿月份旧数据: "
                        f"step1 {before_step1}->{len(df_step1_final)}, "
                        f"固定 {before_fixed}->{len(df_fixed_cost_processed)}, "
                        f"预测 {before_step8}->{len(df_step8_final)}"
                    )

        # 合并数据集
        merged_df = pd.concat([df_step1_final, df_fixed_cost_processed, df_step8_final, direct_actual_df], ignore_index=True)

        # FY26 不再输出 (无论新旧模式), 只保留 FY27 起
        if '财年' in merged_df.columns:
            _fy_num = merged_df['财年'].apply(fiscal_year_number)
            before_fy_filter = len(merged_df)
            merged_df = merged_df[_fy_num.ge(27).fillna(False)].copy()
            print(f"过滤 FY26: {before_fy_filter} -> {len(merged_df)} 行 (只保留 FY27+)")

        print(f"数据合并完成，总共 {len(merged_df)} 行")
        print(f"其中第一步数据: {len(df_step1_final)} 行")
        print(f"固定成本数据: {len(df_fixed_cost_processed)} 行")
        print(f"第八步数据: {len(df_step8_final)} 行")
        if not direct_actual_df.empty:
            print(f"展示报表实际数: {len(direct_actual_df)} 行")
        
        # 读取映射表并匹配是否国服
        print("正在读取映射表...")
        mapping_df = pd.read_excel(mapping_file, sheet_name='日报表')
        
        # 匹配是否国服
        print("正在匹配是否国服标识...")
        mapping_dedup = mapping_df[['三级游戏名称', '是否国服', '游戏类型']].drop_duplicates(subset=['三级游戏名称'])
        merged_df = pd.merge(
            merged_df,
            mapping_dedup,
            on='三级游戏名称',
            how='left'
        )

        # LX_FORECAST_START_MONTH 只用于实际数回填/校验的起始月份。
        # 最终报表仍保留完整财年，避免FY26等历史财年在成品中消失。
        start_month = get_start_month()
        merged_df['月份'] = pd.to_datetime(merged_df['月份'], errors='coerce')
        if start_month is not None:
            print(f"检测到实际数起始月份 {start_month.strftime('%Y-%m')}；第十一步保留完整财年数据")
        else:
            print("未设置 LX_FORECAST_START_MONTH，保留原当年数据口径")
        
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
        
        # 保存结果
        merged_df.to_excel(output_file, index=False)
        print(f'✅ Excel文件已保存至: {output_file}')
        
        # 同时保存为Parquet格式
        parquet_output = output_file.replace('.xlsx', '.parquet')
        
        # 处理混合类型列以安全保存parquet
        merged_df_parquet = merged_df.copy()
        mixed_type_columns = ['渠道', 'IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
        for col in mixed_type_columns:
            if col in merged_df_parquet.columns:
                merged_df_parquet[col] = merged_df_parquet[col].astype(str)
        
        merged_df_parquet.to_parquet(parquet_output, engine='pyarrow')
        print(f'✅ Parquet文件已保存至: {parquet_output}')
        
    except Exception as e:
        print(f'数据处理过程中发生错误: {str(e)}')
        raise

if __name__ == "__main__":
    main()
