import pandas as pd
import os
from datetime import datetime, timedelta

# 输入输出配置
input_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/人力/人力-第二步-HC.xlsx'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/'
output_file = os.path.join(output_dir, '生成日数据-第二步-HC日数据.parquet')

try:
    # 读取月数据
    if not os.path.exists(input_excel):
        raise FileNotFoundError(f'HC数据文件不存在: {input_excel}')
    
    # 修改为读取Excel文件
    df = pd.read_excel(input_excel)
    
    # 分组聚合（根据实际数据调整分组字段）
    group_keys = [
        '考核科目',
        '一级游戏名称',
        '二级游戏名称',
        '三级游戏名称',
        '是否国服',
        '月份',
        '数据来源',
        '数据类型',
        '币种',
        '财年'
    ]
    agg_df = df.groupby(group_keys).agg(
        数值=('数值', 'sum')
    ).reset_index()
    
    # 计算日均值后新增日期扩展逻辑
    # 生成当月所有日期列表
    agg_df['日期'] = agg_df.apply(lambda x: pd.date_range(
        start=pd.to_datetime(x['月份']).to_period('M').start_time,  # 修改为月份首日
        periods=pd.Period(x['月份'], freq='M').days_in_month,       # 获取月份自然天数
        freq='D'
    ).tolist(), axis=1)
    
    # 展开日期列表为独立行
    daily_df = agg_df.explode('日期')
    
    # 调整保留列并重置数值（移除天数、日均值、原日期列）
    keep_columns = group_keys + ['日期']
    daily_df = daily_df[keep_columns].assign(数值=daily_df['数值'])  # 移除了日均值计算
    
    # 筛选最新的31天数据
    latest_date = daily_df['日期'].max()
    start_date = latest_date - timedelta(days=31)  # 包含最新日期在内的31天
    
    # 筛选最近31天的数据
    daily_df_filtered = daily_df[daily_df['日期'] >= start_date].copy()
    
    # 按日期排序
    daily_df = daily_df.sort_values('日期', ascending=False)
    
    # 保存全量数据到Parquet文件
    os.makedirs(output_dir, exist_ok=True)
    daily_df.to_parquet(output_file)  # Parquet文件保存全量日粒度数据
    
    # 筛选最新的31天数据（仅用于Excel输出）
    latest_date = daily_df['日期'].max()
    start_date = latest_date - timedelta(days=31)  # 包含最新日期在内的31天
    daily_df_filtered = daily_df[daily_df['日期'] >= start_date].copy()
    
    # 修改为正确的第二步文件名
    excel_output = os.path.join(output_dir, '生成日数据-第二步-HC日数据.xlsx')
    
    # 保存筛选后的数据到Excel
    daily_df_filtered.to_excel(
        excel_output,
        sheet_name='日粒度数据',
        index=False
    )
    
    print(f'✅处理完成，Parquet文件(全量数据)已保存至: {output_file}')
    print(f'✅Excel文件(最新31天)已保存至: {excel_output}')
    print(f'✅Excel数据范围: {start_date.strftime("%Y-%m-%d")} 至 {latest_date.strftime("%Y-%m-%d")}')
    print(f'✅Excel总记录数: {len(daily_df_filtered):,} 条')
    print(f'✅Parquet总记录数: {len(daily_df):,} 条')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise
