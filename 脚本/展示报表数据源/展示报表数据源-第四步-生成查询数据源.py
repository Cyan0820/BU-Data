import pandas as pd
import numpy as np
import os
import duckdb
from tqdm import tqdm

# 输入配置
input_source1_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/生成日数据-第一步-固定成本日数据.parquet'
input_source3_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第一步-日数据固定成本预测数.xlsx'
input_source2_daily_parquet  = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第六步-合并处理结果-全币种.parquet'
input_source2_step15_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第二步-日数据买量成本补差结果.parquet'
input_source2_step16_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第三步-无理论值游戏递延科目补差结果.parquet'
input_source4_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第二步-日数据HC预测数.xlsx'
input_source5_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/生成日数据-第二步-HC日数据.parquet'
input_source6_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第一步-生成台湾分成数据源.xlsx'

# 输出配置
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
os.makedirs(output_dir, exist_ok=True)

# 数据源1处理函数
def process_source1():
    # 读取月度整合数据
    df_monthly = pd.read_parquet(input_source1_parquet)
    
    # 直接操作df_monthly而不是combined
    df_monthly['项目累计'] = '项目累计'
    df_monthly['数据源标识'] = '数据源1'

    # 不再进行聚合，直接返回处理后的数据
    return df_monthly
    
# 数据源2处理函数：日数据全量 + 第1.5步买量补差 + 第1.6步无理论值固定成本补差
def process_source2():
    # 读取日数据第六步全量，重命名指标→考核科目
    df_daily = pd.read_parquet(input_source2_daily_parquet)
    df_daily = df_daily.rename(columns={'指标': '考核科目'})

    # 读取两个补差记录并合并
    df_step15 = pd.read_parquet(input_source2_step15_parquet)
    df_step16 = pd.read_parquet(input_source2_step16_parquet)
    df_daily = pd.concat([df_daily, df_step15, df_step16], ignore_index=True)

    # 过滤财务流水
    df_daily = df_daily[df_daily['考核科目'] != '财务流水']

    df_daily['数据源标识'] = '数据源2'
    df_daily['项目累计'] = '项目累计'  # 新增项目累计列

    # 确保所有必需的列都存在
    if '数据类型' not in df_daily.columns:
        df_daily['数据类型'] = '实际数'
    if '数据来源' not in df_daily.columns:
        df_daily['数据来源'] = '日数据'

    # 新增日数据聚合逻辑（保留平台、渠道、数据口径维度）
    group_columns = ['经分游戏名称', '三级游戏名称', '二级游戏名称', '一级游戏名称', '日期', '考核科目', '币种', '是否国服', '数据类型', '数据来源', '月份', '项目累计', '财年', '地区', '平台', '渠道', '数据口径']
    group_columns = [c for c in group_columns if c in df_daily.columns]
    aggregated = df_daily.groupby(group_columns, as_index=False, observed=True).agg(
        数值=('数值', 'sum'),
        数据源标识=('数据源标识', 'first')
    )

    return aggregated

# 数据源3处理函数
def process_source3():
    # 读取预测数
    df_forecast = pd.read_excel(input_source3_excel, engine='openpyxl')
    
    # 确保包含必要字段
    required_columns = ['是否国服', '币种']
    for col in required_columns:
        if col not in df_forecast.columns:
            df_forecast[col] = '是' if col == '是否国服' else 'CNY'  # 设置默认值
    
    # 处理数据
    df_forecast = df_forecast.drop(columns=['实际数月份'], errors='ignore')
    df_forecast['数据源标识'] = '数据源3'
    df_forecast['项目累计'] = '项目累计'
    
    return df_forecast

def filter_currency(df):
    # 创建一个副本以避免SettingWithCopyWarning
    filtered_df = df.copy()
    
    # 创建条件
    condition = (
        (filtered_df['是否国服'] == '是') & (filtered_df['币种'] == 'CNY') |
        (filtered_df['是否国服'] != '是') & (filtered_df['币种'] == 'USD')
    )
    
    # 过滤数据
    filtered_df = filtered_df.loc[condition].copy()
    
    # 使用.loc安全地替换币种值
    filtered_df.loc[:, '币种'] = filtered_df.loc[:, '币种'].replace({
        'CNY': '人民币',
        'USD': '美元'
    })
    
    return filtered_df

# 数据源4处理函数（新增）
def process_source4():
    # 读取HC预测数
    df_hc = pd.read_excel(input_source4_excel, engine='openpyxl')
    
    # 处理数据（根据实际需求调整）
    df_hc = df_hc.drop(columns=['实际数月份'], errors='ignore')  # 示例处理
    df_hc['数据源标识'] = '数据源4'
    df_hc['项目累计'] = '项目累计'
    
    return df_hc

# 数据源5处理函数（新增）
def process_source5():
    # 读取HC日数据（修正为parquet格式）
    df_hc = pd.read_parquet(input_source5_parquet)
    
    # 确保包含必要字段
    required_columns = ['是否国服', '币种']
    for col in required_columns:
        if col not in df_hc.columns:
            df_hc[col] = '是' if col == '是否国服' else 'CNY'
    
    # 处理数据
    df_hc['数据源标识'] = '数据源5'
    df_hc['项目累计'] = '项目累计'
    
    return df_hc

# 数据源6处理函数（台湾分成数据）
def process_source6():
    # 读取台湾分成数据
    df_taiwan = pd.read_excel(input_source6_excel, engine='openpyxl')
    
    # 确保包含必要字段
    required_columns = ['是否国服', '币种']
    for col in required_columns:
        if col not in df_taiwan.columns:
            df_taiwan[col] = '否' if col == '是否国服' else 'USD'  # 台湾数据默认非国服，使用美元
    
    # 处理数据
    df_taiwan['数据源标识'] = '数据源6'
    df_taiwan['项目累计'] = '项目累计'
    
    return df_taiwan

try:
    print("开始处理数据源...")
    with tqdm(total=20, desc="数据处理进度") as pbar:
        # 处理所有数据源
        df_source1 = process_source1()
        pbar.update(1)
        df_source2 = process_source2()
        pbar.update(1)
        df_source3 = process_source3()
        pbar.update(1)
        df_source4 = process_source4()
        pbar.update(1)
        df_source5 = process_source5()
        pbar.update(1)
        df_source6 = process_source6()
        pbar.update(1)
        
        # 应用币种筛选
        df_source1 = filter_currency(df_source1)
        pbar.update(1)
        df_source2 = filter_currency(df_source2)
        pbar.update(1)
        df_source3 = filter_currency(df_source3)
        pbar.update(1)
        df_source4 = filter_currency(df_source4)
        pbar.update(1)
        df_source5 = filter_currency(df_source5)
        pbar.update(1)
        df_source6 = filter_currency(df_source6)
        pbar.update(1)

        # 统一月份列格式
        def standardize_month_format(df):
            if '月份' in df.columns:
                df['月份'] = pd.to_datetime(df['月份']).dt.strftime('%Y-%m-01 00:00:00')
            return df

        df_source1 = standardize_month_format(df_source1)
        pbar.update(1)
        df_source2 = standardize_month_format(df_source2)
        pbar.update(1)
        df_source3 = standardize_month_format(df_source3)
        pbar.update(1)
        df_source4 = standardize_month_format(df_source4)
        pbar.update(1)
        df_source5 = standardize_month_format(df_source5)
        pbar.update(1)
        df_source6 = standardize_month_format(df_source6)
        pbar.update(1)

        # 合并所有数据源并保存
        merged_df = pd.concat([df_source1, df_source2, df_source3, df_source4, df_source5, df_source6])
        pbar.update(1)

        # 抛弃 FY26 及以前的历史数据（已存档，由第六步静态加载）
        before_filter = len(merged_df)
        merged_df = merged_df[merged_df['财年'].isna() | (merged_df['财年'] >= 'FY27')]
        print(f'\n   已过滤历史数据: 删除 {before_filter - len(merged_df):,} 行（FY26及以前），保留 {len(merged_df):,} 行')

        # 保存结果
        output_path_duckdb = os.path.join(output_dir, '展示报表数据源-第四步-数据源合并结果.duckdb')

        con = duckdb.connect(output_path_duckdb)
        con.execute("CREATE OR REPLACE TABLE data AS SELECT * FROM merged_df")
        con.close()
        print(f'✅ DuckDB文件已保存至: {output_path_duckdb}')
        pbar.update(1)

    print("\n处理完成统计:")
    print(f'数据源1记录数: {len(df_source1):,}')
    print(f'数据源2记录数: {len(df_source2):,}')
    print(f'数据源3记录数: {len(df_source3):,}')
    print(f'数据源4记录数: {len(df_source4):,}')
    print(f'数据源5记录数: {len(df_source5):,}')
    print(f'数据源6记录数: {len(df_source6):,}')
    print("\n✅ 处理完成！")

except Exception as e:
    print(f'❌数据处理失败: {str(e)}')
    raise
