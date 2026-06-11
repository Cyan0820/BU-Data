import pandas as pd
import os

input_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延.parquet'
exchange_rate_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动'

df = pd.read_parquet(input_path)
df['月份'] = pd.to_datetime(df['月份'])
print(f'原始数据行数: {len(df)}，币种: {df["币种"].unique()}')

exchange_rate_df = pd.read_excel(exchange_rate_path)
exchange_rate_df['月份'] = pd.to_datetime(exchange_rate_df['月份'])
exchange_rate_df['美元汇率'] = pd.to_numeric(exchange_rate_df['美元汇率'], errors='coerce').fillna(1)

df = pd.merge(df, exchange_rate_df[['月份', '美元汇率']], on='月份', how='left')
df['美元汇率'] = df['美元汇率'].fillna(1)

# CNY 数据保持原样
cny_df = df.copy()
cny_df['币种'] = 'CNY'

# USD 数据：数值除以汇率
usd_df = df.copy()
usd_df['数值'] = usd_df['数值'] / usd_df['美元汇率']
usd_df['币种'] = 'USD'

# 删除汇率列
cny_df = cny_df.drop(columns=['美元汇率'])
usd_df = usd_df.drop(columns=['美元汇率'])

combined = pd.concat([cny_df, usd_df], ignore_index=True)
print(f'全币种数据行数: {len(combined)}，币种: {combined["币种"].unique()}')

os.makedirs(output_dir, exist_ok=True)
output_path = os.path.join(output_dir, '月数据-第三步-变动成本筛选（入账）-递延-全币种.parquet')
combined.to_parquet(output_path)
print(f'✅ 已保存至: {output_path}')
output_xlsx = output_path.replace('.parquet', '.xlsx')
combined.to_excel(output_xlsx, index=False)
print(f'✅ 已保存至: {output_xlsx}')
