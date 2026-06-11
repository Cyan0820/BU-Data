import pandas as pd
import os
import datetime

def process_currency_conversion():
    # 1. 读取日数据-第五步-合并处理结果.parquet
    input_path = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第五步-合并处理结果.parquet"
    df = pd.read_parquet(input_path)
    
    # 打印原始数据信息
    print(f"原始数据行数: {len(df)}")
    
    # 2. 读取汇率表
    exchange_rate_path = "/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx"
    exchange_rate_df = pd.read_excel(exchange_rate_path)
    exchange_rate_df['月份'] = pd.to_datetime(exchange_rate_df['月份'])
    
    # 确保日期列是datetime格式
    if '日期' in df.columns:
        df['日期'] = pd.to_datetime(df['日期'])
        # 创建月份列用于匹配汇率
        df['月份'] = df['日期'].dt.to_period('M').dt.start_time
    
    # 3. 合并汇率数据
    df = pd.merge(df, exchange_rate_df, on='月份', how='left')
    
    # 4. 数据清洗确保数值有效性
    # 找到所有数值列
    numeric_columns = df.select_dtypes(include=['float64', 'int64']).columns.tolist()
    # 排除汇率列
    if '美元汇率' in numeric_columns:
        numeric_columns.remove('美元汇率')
    
    # 确保汇率列为数值类型
    df['美元汇率'] = pd.to_numeric(df['美元汇率'], errors='coerce').fillna(1)
    
    # 5. 检查是否已有币种列，如果没有则添加默认币种为空
    if '币种' not in df.columns:
        df['币种'] = ''  # 默认为空
    
    # 6. 分离CNY和USD数据
    cny_data = df[df['币种'] == 'CNY'].copy() if '币种' in df.columns else pd.DataFrame()
    usd_data = df[df['币种'] == 'USD'].copy() if '币种' in df.columns else pd.DataFrame()
    empty_data = df[df['币种'] == ''].copy() if '币种' in df.columns else df.copy()
    
    # 保存原始USD数据的副本，用于后续转换为CNY
    original_usd_data = usd_data.copy()
    
    # 7. 生成USD数据（从CNY和空币种转换）
    # 从CNY转换为USD
    cny_to_usd = cny_data.copy()
    if not cny_data.empty:
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份':
                cny_to_usd[col] = cny_to_usd[col] / cny_to_usd['美元汇率']
        cny_to_usd['币种'] = 'USD'
    
    # 从空币种转换为USD
    empty_to_usd = empty_data.copy()
    if not empty_data.empty:
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份':
                empty_to_usd[col] = empty_to_usd[col] / empty_to_usd['美元汇率']
        empty_to_usd['币种'] = 'USD'
    
    # 8. 生成CNY数据（只从原始USD和空币种转换）
    # 从原始USD转换为CNY（不包括从CNY转换来的USD数据）
    usd_to_cny = original_usd_data.copy()
    if not original_usd_data.empty:
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份':
                usd_to_cny[col] = usd_to_cny[col] * usd_to_cny['美元汇率']
        usd_to_cny['币种'] = 'CNY'
    
    # 从空币种转换为CNY
    empty_to_cny = empty_data.copy()
    if not empty_data.empty:
        empty_to_cny['币种'] = 'CNY'
    
    # 9. 合并所有数据（避免重复）
    # 合并CNY数据：原始CNY + 从原始USD转换的CNY + 从空币种转换的CNY
    all_cny = pd.concat([cny_data, usd_to_cny, empty_to_cny], ignore_index=True)
    
    # 合并USD数据：原始USD + 从原始CNY转换的USD + 从空币种转换的USD
    all_usd = pd.concat([usd_data, cny_to_usd, empty_to_usd], ignore_index=True)
    
    # 合并所有币种数据
    final_combined = pd.concat([all_cny, all_usd], ignore_index=True)
    
    # 10. 删除汇率列和月份列(如果是新创建的)
    if '月份' not in df.columns and '月份' in final_combined.columns:
        final_combined = final_combined.drop(columns=['月份'])
    final_combined = final_combined.drop(columns=['美元汇率'])
    
    # 11. 分别保存CNY和USD数据
    output_dir = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据"
    os.makedirs(output_dir, exist_ok=True)
    
    # CNY数据
    cny_all = final_combined[final_combined['币种'] == 'CNY']
    cny_output_path = os.path.join(output_dir, "日数据-第六步-合并处理结果-CNY.parquet")
    cny_all.to_parquet(cny_output_path)
    
    # USD数据
    usd_all = final_combined[final_combined['币种'] == 'USD']
    usd_output_path = os.path.join(output_dir, "日数据-第六步-合并处理结果-USD.parquet")
    usd_all.to_parquet(usd_output_path)
    
    # 合并数据也保存一份
    combined_output_path = os.path.join(output_dir, "日数据-第六步-合并处理结果-全币种.parquet")
    final_combined.to_parquet(combined_output_path)
    
    print(f"✅处理完成，结果已保存至：")
    print(f"CNY数据: {cny_output_path}")
    print(f"USD数据: {usd_output_path}")
    print(f"合并数据: {combined_output_path}")
    
    # 已删除Excel输出部分
    
    return cny_output_path, usd_output_path, combined_output_path

if __name__ == "__main__":
    try:
        cny_file, usd_file, combined_file = process_currency_conversion()
    except Exception as e:
        print(f"错误：处理过程中发生异常 - {str(e)}")