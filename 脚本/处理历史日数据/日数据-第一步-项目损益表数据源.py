import pandas as pd
import os
import re
import time
import datetime

# 设置超时重试函数
def retry_operation(operation, max_retries=3, timeout=60):
    for attempt in range(max_retries):
        try:
            return operation()
        except Exception as e:
            if 'timed out' in str(e).lower() and attempt < max_retries - 1:
                print(f"操作超时，正在进行第{attempt+1}次重试...")
                time.sleep(2)  # 短暂等待后重试
            else:
                raise

input_folder = '/Users/yuqingchen/Desktop/LX系统化/输入/system/日数据/历史项目损益表数据源/FY24'
# 移除Excel输出路径，只保留Parquet输出

merged_data = pd.DataFrame()

try:
    # 遍历输入文件夹
    for filename in [f for f in os.listdir(input_folder) if f.endswith(('.xlsx', '.xls'))]:
        file_path = os.path.join(input_folder, filename)
        
        # 读取Excel文件，使用重试机制
        print(f"正在处理文件: {filename}")
        df = retry_operation(lambda: pd.read_excel(file_path, engine='openpyxl'))
        
        # 设置固定列和需要逆透视的列
        fixed_columns = df.columns[:5].tolist()
        melt_columns = df.columns[5:]
        
        # 清洗列名生成日期列
        date_columns = [re.findall(r'(\d{6,8})', col)[-1] if re.findall(r'(\d{6,8})', col) else '' for col in melt_columns]
        valid_dates = [col for col in date_columns if 6 <= len(col) <=8 and col.isdigit()]
        
        # 执行逆透视
        melted = pd.melt(df,
                        id_vars=fixed_columns,
                        value_vars=melt_columns,
                        var_name='原始列名',
                        value_name='数值')
        
        # 添加清洗后的日期列
        melted['日期'] = pd.to_datetime(
            melted['原始列名'].map(dict(zip(melt_columns, date_columns))),
            format='%Y%m%d',
            errors='coerce'
        )
        melted = melted.drop(columns=['原始列名'])
        melted = melted.dropna(subset=['日期'])
        
        # 新增日期处理逻辑
        melted['年份'] = melted['日期'].dt.year
        melted['月份'] = melted['日期'].dt.month.astype(str).str.zfill(2)
        
        # 添加季度列计算
        melted['季度'] = (pd.to_numeric(melted['月份'], errors='coerce') - 1) // 3 + 1
        
        # 添加有效性检查
        valid_months = melted['月份'].notna() & melted['月份'].between('01','12')
        melted = melted[valid_months]
        
        # 过滤空值并转换类型
        melted = melted.dropna(subset=['月份'])
        
        # 合并前检查数据量
        if not melted.empty:
            if '游戏' in melted.columns:
                melted = melted.rename(columns={'游戏': '三级游戏名称'})
            merged_data = pd.concat([merged_data, melted], ignore_index=True)
        else:
            print(f'⚠️ 文件 {filename} 无有效数据')
    
    # 最终保存前检查
    if not merged_data.empty:
        # 创建parquet子目录
        parquet_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据'
        os.makedirs(parquet_dir, exist_ok=True)
        
        # 只保存Parquet格式
        parquet_path = os.path.join(parquet_dir, '日数据-第一步-项目损益表数据源.parquet')
        try:
            import pyarrow
            # 扩展文本字段转换范围
            text_columns = ['渠道', '三级游戏名称', '指标', '是否国服', '地区', '季度']
            for col in text_columns:
                if col in merged_data.columns:
                    merged_data[col] = merged_data[col].astype(str)
            
            # 使用重试机制保存Parquet文件
            retry_operation(lambda: merged_data.to_parquet(parquet_path, engine='pyarrow'))
            print(f'✅ Parquet文件已保存: {parquet_path}')
            
            # 新增：筛选文件中最新的31天数据并保存为Excel
            if not merged_data.empty:
                # 获取文件中的最新日期
                latest_date = merged_data['日期'].max()
                days_31_ago = latest_date - datetime.timedelta(days=31)
                recent_data = merged_data[merged_data['日期'] >= days_31_ago]
                
                if not recent_data.empty:
                    excel_path = os.path.join(parquet_dir, '日数据-第一步-最近31天数据.xlsx')
                    retry_operation(lambda: recent_data.to_excel(excel_path, index=False, engine='openpyxl'))
                    print(f'✅ 文件中最新的31天数据Excel文件已保存: {excel_path}')
                    print(f'✅ 最新31天数据共 {len(recent_data)} 条')
                    print(f'✅ 数据日期范围: {recent_data["日期"].min().strftime("%Y-%m-%d")} 至 {recent_data["日期"].max().strftime("%Y-%m-%d")}')
                else:
                    print('⚠️ 文件中最新的31天无有效数据，未生成Excel文件')
                
            print(f'✅ 处理完成，共合并 {len(merged_data)} 条数据')
        except Exception as parquet_error:
            print(f'❌ Parquet保存失败：{str(parquet_error)}')
            if 'No module named' in str(parquet_error):
                print('💡 请执行安装命令：pip3 install pyarrow')
            elif 'Permission denied' in str(parquet_error):
                print(f'❌ 目录无写入权限：{parquet_dir}')
    else:
        print('❌ 所有文件数据均被过滤，未生成有效数据')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    if 'merged_data' in locals() and not merged_data.empty:
        print(f'💡 已成功合并 {len(merged_data)} 条数据')