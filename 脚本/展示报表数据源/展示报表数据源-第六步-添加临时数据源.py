import pandas as pd
import numpy as np
import os
import duckdb
from pathlib import Path
import time

# 输入配置
base_dir = Path('/Users/yuqingchen/Desktop/LX系统化')
input_source1_duckdb = base_dir / '输出中间数据/展示报表数据源/展示报表数据源-第四步-数据源合并结果.duckdb'
input_source2_excel = base_dir / '输入/handle/手工调整/手工临时数据.xlsx'
input_source3_excel = Path('/Users/yuqingchen/Desktop/HH/发行业务/预算/FY27预算/FY27预算-20260313v2_结构化抽取_递延vs不递延.xlsx')
input_source4_parquet = base_dir / '输出中间数据/展示报表数据源/展示报表数据源-第五步-SG1的CP成本.parquet'
input_source6_excel   = base_dir / '输入/handle/手工调整/管报调整.xlsx'
input_source5_parquet = base_dir / '输出中间数据/处理月度预测/不递延/月度预测-不递延-第十一步-当年数据.parquet'
input_archive_duckdb = base_dir / '输出中间数据/历史归档/FY26/FY26及以前_存档.duckdb'
input_exchange_rate = base_dir / '输入/handle/初始参数/handle-汇率.xlsx'

# 输出配置
output_dir = base_dir / '输出中间数据/展示报表数据源'
os.makedirs(output_dir, exist_ok=True)


def load_exchange_rates():
    """读取汇率表并前向填充缺失月份（用最近已知汇率补齐未来月份）"""
    exchange_rates = pd.read_excel(str(input_exchange_rate))
    exchange_rates['月份'] = pd.to_datetime(exchange_rates['月份'], errors='coerce')
    exchange_rates = exchange_rates.sort_values('月份')
    exchange_rates['美元汇率'] = exchange_rates['美元汇率'].ffill()
    exchange_rates['月份'] = exchange_rates['月份'].dt.strftime('%Y-%m-%d')
    last_rate = exchange_rates['美元汇率'].iloc[-1]
    print(f'   汇率已加载，最新可用汇率: {last_rate}（已前向填充至 {exchange_rates["月份"].iloc[-1]}）')
    return exchange_rates


def process_source1():
    """处理数据源1：读取合并结果"""
    print('📖 正在读取数据源1...')
    con = duckdb.connect(str(input_source1_duckdb), read_only=True)
    df = con.execute("SELECT * FROM data").df()
    con.close()
    # 不在此处筛选财年，保留所有数据，在保存Excel时再筛选最新财年
    if '月份' in df.columns:
        df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')
    print(f'   ✅ 数据源1读取完成，共 {len(df):,} 行')
    return df

def process_source2():
    """处理数据源2：读取手工临时数据"""
    print('📖 正在读取数据源2（手工临时数据）...')
    excel_file = pd.ExcelFile(str(input_source2_excel))
    all_sheets = []
    
    for idx, sheet_name in enumerate(excel_file.sheet_names, 1):
        print(f'   📄 读取 sheet {idx}/{len(excel_file.sheet_names)}: {sheet_name}')
        # 读取当前sheet
        df = pd.read_excel(str(input_source2_excel), sheet_name=sheet_name)
        # 删除所有列都为空的行
        df = df.dropna(how='all')
        # 删除所有行都为空的列
        df = df.dropna(axis=1, how='all')
        # 处理月份列
        if '月份' in df.columns:
            df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')
        all_sheets.append(df)
    
    # 合并所有sheet
    df_combined = pd.concat(all_sheets, ignore_index=True) if all_sheets else pd.DataFrame()
    print(f'   ✅ 数据源2读取完成，共 {len(df_combined):,} 行')
    return df_combined

def process_source6():
    """处理数据源6：读取管报调整数据（所有sheet）"""
    print('📖 正在读取数据源6（管报调整）...')
    excel_file = pd.ExcelFile(str(input_source6_excel))
    all_sheets = []

    for idx, sheet_name in enumerate(excel_file.sheet_names, 1):
        print(f'   📄 读取 sheet {idx}/{len(excel_file.sheet_names)}: {sheet_name}')
        df = pd.read_excel(str(input_source6_excel), sheet_name=sheet_name)
        df = df.dropna(how='all')
        df = df.dropna(axis=1, how='all')
        if '月份' in df.columns:
            df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')
        all_sheets.append(df)

    df_combined = pd.concat(all_sheets, ignore_index=True) if all_sheets else pd.DataFrame()
    print(f'   ✅ 数据源6读取完成，共 {len(df_combined):,} 行')
    return df_combined

def process_source3():
    """处理数据源3：FY27预算（只取不递延，台湾用还原版，海外汇率换算，聚合为财年数）"""
    print('📖 正在读取数据源3（FY27预算）...')
    df = pd.read_excel(str(input_source3_excel))
    print(f'   读取原始数据: {len(df):,} 行')

    # 只取不递延
    df = df.copy()
    df['数值'] = pd.to_numeric(df['不递延'], errors='coerce')
    df = df[df['数值'].notna()].copy()
    print(f'   仅保留不递延后: {len(df):,} 行')

    # 台湾只取还原版（四级游戏名称含"台湾"的只保留含"还原"的，非台湾不影响）
    initial_count = len(df)
    is_taiwan = df['四级游戏名称'].str.contains('台湾', na=False)
    is_taiwan_huanyuan = is_taiwan & df['四级游戏名称'].str.contains('还原', na=False)
    df = df[~is_taiwan | is_taiwan_huanyuan].copy()
    print(f'   台湾只保留还原版: 删除 {initial_count - len(df):,} 行')

    # 筛选FY27财年
    if '财年' in df.columns:
        fy_count_before = len(df)
        df = df[df['财年'].astype(str) == 'FY27']
        print(f'   筛选FY27财年: 保留 {len(df):,} 行（删除 {fy_count_before - len(df):,} 行）')

    # 读取汇率数据（已前向填充缺失月份）
    print('   📖 读取汇率数据...')
    exchange_rates = load_exchange_rates()

    if '月份' in df.columns:
        df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')

    # 创建人民币数据副本
    print('   💱 处理币种转换...')
    df_cny = df.copy()
    df_cny['币种'] = '人民币'

    # 创建美元数据（按月份汇率换算，缺失汇率用最近已知值）
    df_usd = df.copy()
    df_usd = df_usd.merge(exchange_rates[['月份', '美元汇率']], on='月份', how='left')
    last_known_rate = exchange_rates.dropna(subset=['美元汇率'])['美元汇率'].iloc[-1]
    df_usd['美元汇率'] = df_usd['美元汇率'].fillna(last_known_rate)
    df_usd['数值'] = df_usd['数值'] / df_usd['美元汇率']
    df_usd['币种'] = '美元'
    df_usd = df_usd.drop('美元汇率', axis=1)

    # 合并后按国服/非国服取目标币种
    df_combined_tmp = pd.concat([df_cny, df_usd], ignore_index=True)
    df_final = df_combined_tmp[
        ((df_combined_tmp['是否国服'] == '是') & (df_combined_tmp['币种'] == '人民币')) |
        ((df_combined_tmp['是否国服'] != '是') & (df_combined_tmp['币种'] == '美元'))
    ].copy()
    print(f'   币种筛选后: {len(df_final):,} 行')

    # 市场投入取二级分类
    mask = df_final['入账科目'] == '市场投入'
    df_final.loc[mask, '入账科目'] = df_final.loc[mask, '入账科目二级分类']

    # 对齐展示报表数据源结构
    df_final['考核科目'] = df_final['入账科目']
    df_final['数据来源'] = '预算'
    df_final['数据类型'] = '预算'
    df_final['数据口径'] = None
    df_final['项目累计'] = None
    df_final['数据源标识'] = 'FY27预算'
    df_final['地区'] = None
    df_final['平台'] = None
    df_final['渠道'] = None
    df_final['备注'] = None
    df_final['Unnamed: 15'] = None

    # 删除月份、日期列，按财年维度聚合
    dim_columns = [
        '考核科目', '三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服',
        '数据来源', '数据类型', '币种', '财年', '数据口径', '项目累计',
        '数据源标识', '地区', '平台', '渠道', '备注', 'Unnamed: 15', '游戏类型'
    ]
    dim_columns = [c for c in dim_columns if c in df_final.columns]
    df_final = df_final.groupby(dim_columns, as_index=False, observed=True, dropna=False).agg(数值=('数值', 'sum'))
    print(f'   聚合为财年数后: {len(df_final):,} 行')

    print(f'   ✅ 数据源3处理完成，共 {len(df_final):,} 行')
    return df_final

def process_source4():
    """处理数据源4：SG1的CP分成数据"""
    print('📖 正在读取数据源4（SG1的CP分成）...')
    df = pd.read_parquet(str(input_source4_parquet))
    
    # 删除原始科目和原始数值列
    columns_to_drop = ['原始科目', '原始数值']
    existing_columns = [col for col in columns_to_drop if col in df.columns]
    if existing_columns:
        df = df.drop(columns=existing_columns)
        print(f'   删除列: {", ".join(existing_columns)}')
    
    # 标准化月份格式
    if '月份' in df.columns:
        df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')
    
    # 聚合数值列（按所有非数值列分组）
    print(f'   聚合前: {len(df):,} 行')
    group_columns = [col for col in df.columns if col != '数值']
    df_aggregated = df.groupby(group_columns, as_index=False, observed=True, dropna=False).agg(
        数值=('数值', 'sum')
    )
    print(f'   聚合后: {len(df_aggregated):,} 行')
    
    print(f'   ✅ 数据源4读取完成，共 {len(df_aggregated):,} 行')
    return df_aggregated

def process_source5():
    """处理数据源5：FY27预测（筛选FY27，海外汇率换算，聚合为财年数）"""
    print('📖 正在读取数据源5（FY27月度预测）...')
    df = pd.read_parquet(str(input_source5_parquet))
    print(f'   读取原始数据: {len(df):,} 行')

    df = df.copy()
    df['数值'] = pd.to_numeric(df['金额'], errors='coerce')
    df = df[df['数值'].notna()].copy()

    # 台湾只取还原版（四级游戏名称含"台湾"的只保留含"还原"的，非台湾不影响）
    if '四级游戏名称' in df.columns:
        initial_count = len(df)
        is_taiwan = df['四级游戏名称'].str.contains('台湾', na=False)
        is_taiwan_huanyuan = is_taiwan & df['四级游戏名称'].str.contains('还原', na=False)
        df = df[~is_taiwan | is_taiwan_huanyuan].copy()
        print(f'   台湾只保留还原版: 删除 {initial_count - len(df):,} 行')

    # 筛选FY27财年
    if '财年' in df.columns:
        fy_count_before = len(df)
        df = df[df['财年'].astype(str) == 'FY27']
        print(f'   筛选FY27财年: 保留 {len(df):,} 行（删除 {fy_count_before - len(df):,} 行）')

    if '月份' in df.columns:
        df['月份'] = pd.to_datetime(df['月份'], errors='coerce').dt.strftime('%Y-%m-%d')

    # 读取汇率（已前向填充缺失月份）
    print('   📖 读取汇率数据...')
    exchange_rates = load_exchange_rates()

    # CNY 副本
    print('   💱 处理币种转换...')
    df_cny = df.copy()
    df_cny['币种'] = '人民币'

    # USD 副本：按月份汇率换算（缺失汇率用最近已知值）
    df_usd = df.copy()
    df_usd = df_usd.merge(exchange_rates[['月份', '美元汇率']], on='月份', how='left')
    last_known_rate = exchange_rates.dropna(subset=['美元汇率'])['美元汇率'].iloc[-1]
    df_usd['美元汇率'] = df_usd['美元汇率'].fillna(last_known_rate)
    df_usd['数值'] = df_usd['数值'] / df_usd['美元汇率']
    df_usd['币种'] = '美元'
    df_usd = df_usd.drop('美元汇率', axis=1)

    df_combined_tmp = pd.concat([df_cny, df_usd], ignore_index=True)
    df_final = df_combined_tmp[
        ((df_combined_tmp['是否国服'] == '是') & (df_combined_tmp['币种'] == '人民币')) |
        ((df_combined_tmp['是否国服'] != '是') & (df_combined_tmp['币种'] == '美元'))
    ].copy()
    print(f'   币种筛选后: {len(df_final):,} 行')

    # 市场投入取二级分类
    if '入账科目' in df_final.columns and '入账科目二级分类' in df_final.columns:
        mask = df_final['入账科目'] == '市场投入'
        df_final.loc[mask, '入账科目'] = df_final.loc[mask, '入账科目二级分类']

    df_final['考核科目'] = df_final['入账科目']
    df_final['数据来源'] = '预测'
    df_final['数据类型'] = '预测'
    df_final['数据源标识'] = 'FY27预测'
    df_final['数据口径'] = None
    df_final['项目累计'] = None
    df_final['地区'] = None
    df_final['平台'] = None
    df_final['渠道'] = None
    df_final['备注'] = None
    df_final['Unnamed: 15'] = None

    # 删除月份、日期列，按财年维度聚合
    dim_columns = [
        '考核科目', '三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服',
        '数据来源', '数据类型', '币种', '财年', '数据口径', '项目累计',
        '数据源标识', '地区', '平台', '渠道', '备注', 'Unnamed: 15', '游戏类型'
    ]
    dim_columns = [c for c in dim_columns if c in df_final.columns]
    df_final = df_final.groupby(dim_columns, as_index=False, observed=True, dropna=False).agg(数值=('数值', 'sum'))
    print(f'   聚合为财年数后: {len(df_final):,} 行')

    print(f'   ✅ 数据源5处理完成，共 {len(df_final):,} 行')
    return df_final


def process_archive():
    """处理存档数据：读取 FY26 及以前静态存档（不参与重算）"""
    print('📖 正在读取存档数据（FY26及以前）...')
    con = duckdb.connect(str(input_archive_duckdb), read_only=True)
    df = con.execute("SELECT * FROM data").df()
    con.close()
    if '月份' in df.columns:
        df['月份'] = df['月份'].astype(str)
    print(f'   ✅ 存档数据读取完成，共 {len(df):,} 行')
    return df


try:
    print('='*60)
    print('📊 开始处理展示报表数据源 - 第三步')
    print('='*60)
    
    start_time = time.time()
    
    # 处理各个数据源
    df_source1 = process_source1()
    df_source2 = process_source2()
    df_source3 = process_source3()
    df_source4 = process_source4()
    df_source5 = process_source5()
    df_source6 = process_source6()
    df_archive = process_archive()

    # 合并所有数据源
    print('\n🔗 合并所有数据源...')
    df_combined = pd.concat([df_source1, df_source2, df_source3, df_source4, df_source5, df_source6, df_archive], ignore_index=True)
    print(f'   ✅ 合并完成，总计 {len(df_combined):,} 行')
    
    # 最后再次确保月份列的格式正确
    if '月份' in df_combined.columns:
        df_combined['月份'] = df_combined['月份'].astype(str)

    # 统一日期列类型，避免 TIMESTAMP vs DOUBLE 冲突
    if '日期' in df_combined.columns:
        df_combined['日期'] = pd.to_datetime(df_combined['日期'], errors='coerce')

    # 保存DuckDB文件
    output_path_duckdb = output_dir / '展示报表数据源-第六步-添加临时数据源.duckdb'
    print('\n💾 保存DuckDB文件...')
    con = duckdb.connect(str(output_path_duckdb))
    con.execute("CREATE OR REPLACE TABLE data AS SELECT * FROM df_combined")
    con.close()
    print(f'   ✅ DuckDB文件已保存: {output_path_duckdb}')
    
    # 处理统计
    elapsed_time = time.time() - start_time
    print('\n' + '='*60)
    print('📈 处理完成统计:')
    print('='*60)
    print(f'数据源1（合并结果）: {len(df_source1):,} 行')
    print(f'数据源2（手工数据）: {len(df_source2):,} 行')
    print(f'数据源3（FY27预算）: {len(df_source3):,} 行')
    print(f'数据源4（SG1的CP分成）: {len(df_source4):,} 行')
    print(f'数据源5（FY27预测）: {len(df_source5):,} 行')
    print(f'数据源6（管报调整）: {len(df_source6):,} 行')
    print(f'存档（FY26及以前）: {len(df_archive):,} 行')
    print(f'合并后总计: {len(df_combined):,} 行')
    print(f'处理耗时: {elapsed_time:.2f} 秒')
    print('='*60)
    print('✅ 处理完成！')
    print('='*60)

except Exception as e:
    print(f'\n❌ 处理失败：{str(e)}')
    import traceback
    traceback.print_exc()
    raise