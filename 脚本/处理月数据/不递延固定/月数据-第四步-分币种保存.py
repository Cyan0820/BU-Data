import pandas as pd
import os
import datetime
import shutil
import tempfile

def process_currency_conversion():
    # 1. 读取月数据-第三步-固定成本筛选（考核）.parquet
    input_path = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第三步-固定成本筛选（考核）.parquet"
    df = pd.read_parquet(input_path)
    
    # 打印原始数据信息
    print(f"原始数据行数: {len(df)}")
    
    # 2. 读取汇率表
    exchange_rate_path = "/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx"
    exchange_rate_df = pd.read_excel(exchange_rate_path)
    exchange_rate_df['月份'] = pd.to_datetime(exchange_rate_df['月份'])
    
    # 确保月份列是datetime格式
    if '月份' in df.columns:
        df['月份'] = pd.to_datetime(df['月份'])
    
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
    
    # 5. 处理币种列（不默认标记为CNY）
    if '币种' not in df.columns:
        # 如果没有币种列，添加一个空的币种列
        df['币种'] = ''
    
    # 6. 分离CNY和USD数据
    cny_data = df[df['币种'] == 'CNY'].copy() if 'CNY' in df['币种'].values else pd.DataFrame()
    usd_data = df[df['币种'] == 'USD'].copy() if 'USD' in df['币种'].values else pd.DataFrame()
    
    # 保存原始USD数据的副本，用于后续转换为CNY
    original_usd_data = usd_data.copy()
    
    # 处理没有币种标记的数据
    unmarked_data = df[df['币种'] == ''].copy() if '' in df['币种'].values else pd.DataFrame()
    if not unmarked_data.empty:
        # 将未标记的数据复制两份，一份标记为CNY，一份标记为USD
        unmarked_cny = unmarked_data.copy()
        unmarked_cny['币种'] = 'CNY'
        
        unmarked_usd = unmarked_data.copy()
        unmarked_usd['币种'] = 'USD'
        # 对USD数据进行汇率转换
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份' and col == '数值':  # 主要转换数值列
                unmarked_usd[col] = unmarked_usd[col] / unmarked_usd['美元汇率']
        
        # 合并到已有的CNY和USD数据中
        cny_data = pd.concat([cny_data, unmarked_cny], ignore_index=True)
        usd_data = pd.concat([usd_data, unmarked_usd], ignore_index=True)
    
    # 7. 生成USD数据（从CNY复制）
    if not cny_data.empty:
        cny_to_usd = cny_data.copy()
        # 对数值列进行汇率转换
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份' and col == '数值':  # 主要转换数值列
                cny_to_usd[col] = cny_to_usd[col] / cny_to_usd['美元汇率']
        cny_to_usd['币种'] = 'USD'
        # 合并到已有的USD数据
        usd_data = pd.concat([usd_data, cny_to_usd], ignore_index=True)
    
    # 8. 生成CNY数据（只从原始USD复制，不包括从CNY转换来的USD数据）
    if not original_usd_data.empty:
        usd_to_cny = original_usd_data.copy()
        # 对数值列进行汇率转换
        for col in numeric_columns:
            if col != '美元汇率' and col != '月份' and col == '数值':  # 主要转换数值列
                usd_to_cny[col] = usd_to_cny[col] * usd_to_cny['美元汇率']
        usd_to_cny['币种'] = 'CNY'
        # 合并到已有的CNY数据
        cny_data = pd.concat([cny_data, usd_to_cny], ignore_index=True)
    
    # 9. 合并两种币种数据
    final_combined = pd.concat([cny_data, usd_data], ignore_index=True)
    
    # 10. 删除汇率列
    if '美元汇率' in final_combined.columns:
        final_combined = final_combined.drop(columns=['美元汇率'])
    
    # 11. 分别保存CNY和USD数据
    output_dir = "/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定"
    os.makedirs(output_dir, exist_ok=True)
    
    # CNY数据
    cny_output_path = os.path.join(output_dir, "月数据-第四步-固定成本筛选（考核）-CNY.parquet")
    cny_data = final_combined[final_combined['币种'] == 'CNY']
    cny_data.to_parquet(cny_output_path)
    
    # USD数据
    usd_output_path = os.path.join(output_dir, "月数据-第四步-固定成本筛选（考核）-USD.parquet")
    usd_data = final_combined[final_combined['币种'] == 'USD']
    usd_data.to_parquet(usd_output_path)
    
    # 合并数据也保存一份
    combined_output_path = os.path.join(output_dir, "月数据-第四步-固定成本筛选（考核）-全币种.parquet")
    final_combined.to_parquet(combined_output_path)
    
    # 12. 只为全币种数据保存Excel格式
    # 先写临时文件再原子替换，避免 iCloud 同步 / Excel 占用导致写入超时（Errno 60）
    combined_excel_path = os.path.join(output_dir, "月数据-第四步-固定成本筛选（考核）-全币种.xlsx")
    with tempfile.NamedTemporaryFile(
        prefix='分币种保存_', suffix='.xlsx', dir=output_dir, delete=False
    ) as _tmp:
        tmp_path = _tmp.name
    try:
        final_combined.to_excel(tmp_path, index=False, engine='openpyxl')
        shutil.move(tmp_path, combined_excel_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    
    print(f"✅处理完成，结果已保存至：")
    print(f"CNY数据: {cny_output_path}")
    print(f"USD数据: {usd_output_path}")
    print(f"合并数据: {combined_output_path}")
    print(f"全币种数据Excel: {combined_excel_path}")
    
    return cny_output_path, usd_output_path, combined_output_path

if __name__ == "__main__":
    try:
        cny_file, usd_file, combined_file = process_currency_conversion()
    except Exception as e:
        print(f"❌ 错误：处理过程中发生异常 - {str(e)}")
        raise