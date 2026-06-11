import pandas as pd
import os
from datetime import datetime

# 设置输入输出路径
input_path = "输出中间数据/展示报表/展示报表-第二步-可视化查询结果（日报）-临时数据版.xlsx"
exchange_rate_path = "输入/handle/初始参数/handle-汇率.xlsx"
output_path = "输出中间数据/展示报表/展示报表-第五步-合并M2数据.xlsx"

# 确保输出目录存在
os.makedirs(os.path.dirname(output_path), exist_ok=True)

# 读取汇率数据
exchange_rates = pd.read_excel(exchange_rate_path)
# 假设汇率表有 '月份' 和 '美元汇率' 列
exchange_rates['月份'] = pd.to_datetime(exchange_rates['月份'])

# 读取M2G和M2国服数据
m2g_df = pd.read_excel(input_path, sheet_name='M2G')
m2cn_df = pd.read_excel(input_path, sheet_name='M2国服')

# 确保日期列是datetime类型
m2g_df['日期'] = pd.to_datetime(m2g_df['日期'])
m2cn_df['日期'] = pd.to_datetime(m2cn_df['日期'])

# 为每行数据添加对应月份的汇率
def add_exchange_rate(df):
    # 创建一个新的月份列，格式为 YYYY-MM-01
    df['月份'] = df['日期'].dt.strftime('%Y-%m-01')
    df['月份'] = pd.to_datetime(df['月份'])
    df = pd.merge(df, exchange_rates[['月份', '美元汇率']], on='月份', how='left')
    return df

m2g_df = add_exchange_rate(m2g_df)
m2cn_df = add_exchange_rate(m2cn_df)

# 将M2G的美元金额转换为人民币
numeric_columns = m2g_df.select_dtypes(include=['float64', 'int64']).columns
for col in numeric_columns:
    if col not in ['美元汇率', '月份']:  # 跳过汇率列和月份列
        m2g_df[col] = m2g_df[col] * m2g_df['美元汇率']

# 合并两个DataFrame
merged_df = pd.concat([m2g_df, m2cn_df], ignore_index=True)

# 获取需要求和的数值列（排除日期和月份列）
sum_columns = merged_df.select_dtypes(include=['float64', 'int64']).columns
sum_columns = [col for col in sum_columns if col not in ['美元汇率']]

# 按日期分组并求和数值列
result_df = merged_df.groupby('日期')[sum_columns].sum().reset_index()

# 保存结果
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    result_df.to_excel(writer, sheet_name='合并后的M2数据', index=False)

print(f"处理完成，结果已保存至: {output_path}")
