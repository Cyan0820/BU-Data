import pandas as pd
import os

# 输入输出配置
input_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-合并处理结果.parquet'
output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/整合数据/'
output_file = os.path.join(output_dir, '整合数据-第三步-月度数据整合.parquet')

try:
    # 读取日数据
    if not os.path.exists(input_parquet):
        raise FileNotFoundError(f'日数据文件不存在: {input_parquet}')
    
    df = pd.read_parquet(input_parquet)
    df = df.rename(columns={'指标': '考核科目'})
    
    # 过滤不需要的考核科目
    filtered_df = df[~df['考核科目'].isin(['买量成本'])].copy()
    
    # 删除冗余列
    columns_to_drop = ['年份', '季度', '平台', '渠道']
    filtered_df = filtered_df.drop(columns=[col for col in columns_to_drop if col in filtered_df.columns])

    # 日期转换并提取月份
    filtered_df['日期'] = pd.to_datetime(filtered_df['日期'])
    filtered_df['月份'] = filtered_df['日期'].dt.to_period('M').dt.to_timestamp()

    # 核心分组维度
    group_columns = ['项目损益表游戏名称', '一级游戏名称', '财年', '月份', '考核科目', '币种', '是否国服', '数据类型', '数据来源']

    # 主数据分组聚合
    aggregated_df = (
        filtered_df
        .groupby(group_columns, as_index=False)
        .agg({'数值': 'sum'})
    )

    # 读取预处理数据并验证字段
    active_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/整合数据/整合数据-第一步-活跃账号预处理.parquet'
    cost_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/整合数据/整合数据-第二步-买量成本预处理.parquet'
    fixed_cost_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/月数据-第二步-固定成本筛选（考核）.parquet'

    # 处理买量成本数据（补充缺失字段）
    cost_df = pd.read_parquet(cost_path)

    # 处理固定成本数据（过滤买量成本）
    fixed_cost_df = pd.read_parquet(fixed_cost_path)
    fixed_cost_df = fixed_cost_df[~fixed_cost_df['考核科目'].isin(['买量成本'])]

    # 固定成本分组聚合（与主数据维度一致）
    fixed_cost_df = (
        fixed_cost_df
        .groupby(group_columns, as_index=False)
        .agg({'数值': 'sum'})
    )
   

    # 合并所有数据
    aggregated_df = pd.concat([aggregated_df,cost_df, fixed_cost_df], ignore_index=True)
    
    # 保存结果
    os.makedirs(output_dir, exist_ok=True)
    aggregated_df.to_parquet(output_file)
    
    # Excel格式输出
    excel_output = os.path.join(output_dir, '整合数据-第三步-月度数据整合.xlsx')
    aggregated_df.to_excel(excel_output, index=False)
    print(f'Parquet文件已保存至: {output_file}')
    print(f'Excel文件已保存至: {excel_output}')

except Exception as e:
    print(f'数据处理失败: {str(e)}')
    raise