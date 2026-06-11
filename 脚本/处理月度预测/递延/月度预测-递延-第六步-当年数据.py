import pandas as pd
import numpy as np
import os

def process_monthly_forecast_defer_step5():
    # 设置基础路径
    base_dir = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(__file__))))
    
    # 设置输入输出路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测')
    
    # 读取月度预测-不递延-第九步数据
    input_parquet = os.path.join(output_dir, '不递延', '月度预测-不递延-第十一步-当年数据.parquet')
    df_forecast = pd.read_parquet(input_parquet)
    
    # 读取递延率数据
    input_excel = os.path.join(output_dir, '递延', '月度预测-递延-第五步-月递延率.xlsx')
    df_defer_rates = pd.read_excel(input_excel)
   
    # 按照四级游戏名称与月份进行匹配（引入收入递延率与渠道成本递延率）
    df_merged = pd.merge(
        df_forecast,
        df_defer_rates[['四级游戏名称', '月份', '收入递延率', '渠道成本递延率']],
        on=['四级游戏名称', '月份'],
        how='left'
    )
    
    # 填充可能的空值（不存在的递延率按1处理）
    if '收入递延率' not in df_merged.columns:
        df_merged['收入递延率'] = 1
    else:
        df_merged['收入递延率'] = df_merged['收入递延率'].fillna(1)
    if '渠道成本递延率' not in df_merged.columns:
        df_merged['渠道成本递延率'] = 1
    else:
        df_merged['渠道成本递延率'] = df_merged['渠道成本递延率'].fillna(1)
    
    # 根据入账科目计算递延后金额
    def calculate_deferred_amount(row):
        if row['入账科目'] == '收入':
            return row['金额'] * row['收入递延率']
        if row['入账科目'] == '渠道成本':
            return row['金额'] * row['渠道成本递延率']
        if row['入账科目'] == 'CP成本':
            return row['金额'] * row['收入递延率']
        return row['金额']
        
    df_merged['递延后金额'] = df_merged.apply(calculate_deferred_amount, axis=1)
    
    # 保存结果
    output_path = os.path.join(output_dir, '递延')
    os.makedirs(output_path, exist_ok=True)
    
    # 保存为parquet格式
    output_parquet = os.path.join(output_path, '月度预测-递延-第六步-当年数据.parquet')
    df_merged.to_parquet(output_parquet)
    
    # 保存为excel格式
    output_excel = os.path.join(output_path, '月度预测-递延-第六步-当年数据.xlsx')
    df_merged.to_excel(output_excel, index=False)
    
    print(f"✅处理完成，结果已保存至:")
    print(f"- Parquet文件: {output_parquet}")
    print(f"- Excel文件: {output_excel}")
    print(f"数据行数: {len(df_merged)}")

if __name__ == "__main__":
    process_monthly_forecast_defer_step5() 