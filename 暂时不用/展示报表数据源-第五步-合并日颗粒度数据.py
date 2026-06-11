import pandas as pd
import os
from datetime import datetime, timedelta

# 输入配置
input_adjusted_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第四步-日数据调整买量成本后-全币种.parquet'
input_fixed_cost_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/生成日数据-第一步-固定成本日数据.parquet'
input_hc_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成日数据/生成日数据-第二步-HC日数据.parquet'
input_fixed_cost_forecast_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第一步-日数据固定成本预测数.xlsx'
input_hc_forecast_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/生成预测数/生成预测数-第二步-日数据HC预测数.xlsx'

# 输出配置
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/'
os.makedirs(output_dir, exist_ok=True)
output_file = os.path.join(output_dir, '展示报表数据源-第五步-合并日颗粒度数据.parquet')
output_csv = os.path.join(output_dir, '展示报表数据源-第五步-合并日颗粒度数据-最近30天.csv')
output_excel = os.path.join(output_dir, '展示报表数据源-第五步-合并日颗粒度数据-最近10天.xlsx')

print("开始合并日颗粒度数据...")

try:
    # 1. 读取买量成本调整后的数据
    print("步骤1: 读取买量成本调整后的数据...")
    df_adjusted = pd.read_parquet(input_adjusted_file)
    
    # 将指标改为考核科目
    if '指标' in df_adjusted.columns and '考核科目' not in df_adjusted.columns:
        df_adjusted = df_adjusted.rename(columns={'指标': '考核科目'})
    
    # 删除原始数据和买量成本比例列
    if '原始数据' in df_adjusted.columns:
        df_adjusted = df_adjusted.drop(columns=['原始数据'])
    if '买量成本比例' in df_adjusted.columns:
        df_adjusted = df_adjusted.drop(columns=['买量成本比例'])
    
    # 添加数据来源和数据类型列
    df_adjusted['数据来源'] = '日数据'
    df_adjusted['数据类型'] = '实际数'
    
    print(f"买量成本调整后数据: {len(df_adjusted)} 行")
    
    # 2. 读取固定成本日数据
    print("步骤2: 读取固定成本日数据...")
    df_fixed_cost = pd.read_parquet(input_fixed_cost_file)
    print(f"固定成本日数据: {len(df_fixed_cost)} 行")
    
    # 3. 读取HC日数据
    print("步骤3: 读取HC日数据...")
    df_hc = pd.read_parquet(input_hc_file)
    print(f"HC日数据: {len(df_hc)} 行")
    
    # 4. 读取固定成本预测数据
    print("步骤4: 读取固定成本预测数据...")
    df_fixed_cost_forecast = pd.read_excel(input_fixed_cost_forecast_file)
    print(f"固定成本预测数据: {len(df_fixed_cost_forecast)} 行")
    
    # 删除实际数月份列
    if '实际数月份' in df_fixed_cost_forecast.columns:
        df_fixed_cost_forecast.drop(columns=['实际数月份'], inplace=True)
    
    # 5. 读取HC预测数据
    print("步骤5: 读取HC预测数据...")
    df_hc_forecast = pd.read_excel(input_hc_forecast_file)
    print(f"HC预测数据: {len(df_hc_forecast)} 行")
    
    # 删除实际数月份列
    if '实际数月份' in df_hc_forecast.columns:
        df_hc_forecast.drop(columns=['实际数月份'], inplace=True)
    
    # 6. 合并所有数据
    print("步骤6: 合并所有数据...")
    
    # 确保所有数据框有相同的列结构
    # 添加数据源标识
    if 'data_source' not in df_adjusted.columns:
        df_adjusted['数据源标识'] = '买量成本调整'
    if 'data_source' not in df_fixed_cost.columns:
        df_fixed_cost['数据源标识'] = '固定成本日数据'
    if 'data_source' not in df_hc.columns:
        df_hc['数据源标识'] = 'HC日数据'
    if 'data_source' not in df_fixed_cost_forecast.columns:
        df_fixed_cost_forecast['数据源标识'] = '固定成本预测'
    if 'data_source' not in df_hc_forecast.columns:
        df_hc_forecast['数据源标识'] = 'HC预测'
    
    # 合并所有数据框
    dfs = [df_adjusted, df_fixed_cost, df_hc, df_fixed_cost_forecast, df_hc_forecast]
    
    # 确保所有数据框都有日期列
    for i, df in enumerate(dfs):
        if '日期' not in df.columns and '月份' in df.columns:
            # 如果没有日期列但有月份列，尝试转换
            try:
                dfs[i]['日期'] = pd.to_datetime(df['月份'])
            except:
                print(f"警告: 无法将数据框 {i+1} 的月份列转换为日期")
    
    # 合并所有数据框
    df_combined = pd.concat(dfs, ignore_index=True)
    
    print(f"合并后总数据: {len(df_combined)} 行")
    
    # 7. 保存合并后的数据
    print("步骤7: 保存合并后的数据...")
    df_combined.to_parquet(output_file)
    
    # 8. 筛选最近30天的数据并保存为CSV
    print("步骤8: 筛选最近30天的数据并保存为CSV...")
    if '日期' in df_combined.columns:
        # 获取当前日期
        today = pd.Timestamp.now()
        # 计算30天前的日期
        days_30_ago = today - pd.Timedelta(days=30)
        
        # 筛选最近30天的数据
        recent_data = df_combined[df_combined['日期'] >= days_30_ago]
        
        if not recent_data.empty:
            # 保存最近30天的数据为CSV文件
            recent_data.to_csv(output_csv, index=False)
            print(f"最近30天数据已保存至: {output_csv}，共 {len(recent_data)} 行")
        else:
            print("警告: 最近30天没有数据")
    else:
        print("警告: 数据中没有日期列，无法筛选最近30天数据")
    
    print(f"✅ 处理完成！结果已保存至:\n- {output_file}")
    if os.path.exists(output_csv):
        print(f"- {output_csv}")
    
    # 显示数据统计
    print("\n数据统计:")
    print(f"买量成本调整后数据: {len(df_adjusted)} 行")
    print(f"固定成本日数据: {len(df_fixed_cost)} 行")
    print(f"HC日数据: {len(df_hc)} 行")
    print(f"固定成本预测数据: {len(df_fixed_cost_forecast)} 行")
    print(f"HC预测数据: {len(df_hc_forecast)} 行")
    print(f"合并后总数据: {len(df_combined)} 行")
    if '日期' in df_combined.columns:
        print(f"最近30天数据: {len(recent_data)} 行")
    
except Exception as e:
    print(f"❌ 处理失败: {str(e)}")
    raise