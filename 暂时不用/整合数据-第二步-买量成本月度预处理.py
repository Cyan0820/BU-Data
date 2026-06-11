import pandas as pd
import numpy as np
import os

# 输入输出配置
input_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-合并处理结果.parquet'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/整合数据/'
output_file = os.path.join(output_dir, '整合数据-第二步-买量成本预处理.parquet')

try:
    # 读取日数据
    if not os.path.exists(input_parquet):
        raise FileNotFoundError(f'日数据文件不存在: {input_parquet}')
    
    df = pd.read_parquet(input_parquet)
    df = df.rename(columns={'指标': '考核科目'})
    
    # 筛选买量成本指标
    cost_df = df[df['考核科目'] == '买量成本'].copy()
    
    # 日期转换并提取月份
    cost_df['日期'] = pd.to_datetime(cost_df['日期'])
    cost_df['月份'] = cost_df['日期'].dt.to_period('M').dt.to_timestamp()
    
    # 读取固定成本数据
    fixed_cost_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/月数据-第二步-固定成本筛选（考核）.parquet'
    fixed_cost_df = pd.read_parquet(fixed_cost_path)
    fixed_cost_df = fixed_cost_df[fixed_cost_df['考核科目'] == '买量成本']

    # 合并数据集
    merged_df = pd.concat([cost_df, fixed_cost_df], ignore_index=True)

    # 数据透视处理（新增）
    # 移除平台、地区、渠道、日期字段
    merged_df = merged_df.drop(columns=['平台', '地区', '渠道', '日期','年份','季度'], errors='ignore')
    
    # 优化后的核心维度（新增数据来源字段）
    core_columns = ['项目损益表游戏名称', '一级游戏名称', '财年', '月份', '考核科目', '币种', '是否国服', '数据类型', '数据来源']
    
    # 精确分组聚合（包含数据来源）
    merged_agg = (
        merged_df
        .groupby(core_columns, as_index=False, dropna=False)
        .agg({'数值':'sum'})
    )
    
    # 直接执行透视（基于已聚合数据）
    pivot_df = pd.pivot_table(
        merged_agg,
        index=core_columns[:-1],  # 排除数据来源作为行索引
        columns='数据来源',
        values='数值',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    # 生成买量成本预处理列
    # 生成买量成本预处理列及数据来源列
    conditions = (pivot_df['月数据'] > 0) | (pivot_df['月数据'] < 0)
    pivot_df['买量成本预处理'] = np.where(conditions, pivot_df['月数据'], pivot_df['日数据'].fillna(0))
    pivot_df['数据来源'] = np.where(conditions, '月数据', '日数据')

    # 处理空值情况并更新数据来源
    pivot_df['买量成本预处理'] = pivot_df['买量成本预处理'].fillna(pivot_df['日数据'])
    pivot_df['数据来源'] = np.where(pivot_df['买量成本预处理'].isna(), '日数据', pivot_df['数据来源'])

    # 修改列名并删除冗余列
    pivot_df = pivot_df.rename(columns={'买量成本预处理': '数值'})
    pivot_df = pivot_df.drop(columns=['日数据', '月数据'], errors='ignore')

    # 直接保存透视结果
    os.makedirs(output_dir, exist_ok=True)
    pivot_df.to_parquet(output_file)
    
    



    # Excel格式输出
    excel_output = os.path.join(output_dir, '整合数据-第二步-买量成本预处理.xlsx')
    pivot_df.to_excel(excel_output, index=False)
    print(f'预处理完成，Parquet文件已保存至: {output_file}')
    print(f'Excel文件已保存至: {excel_output}')

except Exception as e:
    print(f'预处理失败: {str(e)}')
    raise