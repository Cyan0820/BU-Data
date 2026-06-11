import pandas as pd
import numpy as np
import os

# 输入输出路径配置
input_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/处理月度预测-第二步-跑递延的流水.xlsx'
output_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/递延系统/流水递延-第一步-预测数流水递延.parquet'

try:
    # 读取源数据
    df = pd.read_excel(input_excel)
    print(f'步骤1/7：已读取源数据，共 {len(df)} 条记录')
    
    processed = df.copy()
    # 按日期绝对排序并验证
    processed = processed.sort_values('日期', ascending=True).reset_index(drop=True)
    print('步骤2/7：数据按日期排序完成')
    
    # 生成完整日期范围并验证
    date_check = processed[['日期']].drop_duplicates().sort_values('日期')
    print('\n原始数据日期范围:', date_check['日期'].min(), '至', date_check['日期'].max())
    min_date = processed['日期'].min()
    max_date = processed['日期'].max()
    full_dates = pd.date_range(start=min_date, end=max_date, freq='D')
    print(f'步骤3/7：生成完整日期范围，覆盖 {len(full_dates)} 天（{min_date.date()} 至 {max_date.date()}）')

    # 生成全量日期列
    all_dates = processed['日期'].unique()
    date_columns = pd.Series(all_dates).sort_values().dt.strftime('%Y-%m-%d').tolist()

    # 创建日期矩阵计算函数
    def calculate_date_matrix(row):
        date_diff = (pd.to_datetime(row['日期_matrix']) - row['日期']).days
        return np.where((date_diff >= 0) & (date_diff <= 59), row['数值']/60, 0)

    # 生成日期矩阵数据
    matrix_data = processed.copy()
    matrix_data = pd.concat([matrix_data, pd.DataFrame(columns=date_columns)], axis=1)
    print(f'步骤4/7：初始化日期矩阵，包含 {len(date_columns)} 个日期列')

    # 应用矩阵计算
    print(f'步骤5/7：开始应用日期矩阵计算（共 {len(date_columns)} 列）')
    for col in date_columns:
        matrix_data['日期_matrix'] = pd.to_datetime(col)
        matrix_data[col] = matrix_data.apply(calculate_date_matrix, axis=1)
    print('步骤5/7：日期矩阵计算完成')
    matrix_data = matrix_data.drop(columns=['日期_matrix', '数值', '数据类型'], errors='ignore')

    # 生成最终结果
    # 对矩阵数据进行逆透视
    matrix_melted = matrix_data.melt(
        id_vars=['项目损益表游戏名称', '日期', '入账科目'],
        value_vars=date_columns,
        var_name='递延后日期',
        value_name='递延后'
    )
    print(f'步骤6/7：矩阵逆透视完成，生成 {len(matrix_melted)} 条记录')
    
    # 按项目和日期分组计算递延后总和
    grouped_data = matrix_melted.groupby(['项目损益表游戏名称', '递延后日期', '入账科目'], as_index=False)['递延后'].sum()
    print(f'步骤6/7：分组聚合完成，共 {len(grouped_data)} 组数据')
    # 重命名递延后日期列为日期
    grouped_data = grouped_data.rename(columns={'递延后日期': '日期'})
    # 转换日期列为datetime类型以匹配processed的日期类型
    grouped_data['日期'] = pd.to_datetime(grouped_data['日期'])
    
    # 将分组聚合数据与原始数据合并
    merged_data = pd.merge(
        processed,
        grouped_data,
        on=['项目损益表游戏名称', '入账科目','日期'],
        how='left'
    )
    print(f'步骤7/7：数据合并完成，最终记录数 {len(merged_data)}')

    # 生成最终结果
    final_output = pd.concat([
        merged_data[['项目损益表游戏名称', '入账科目', '日期', '数值', '递延后']],
        matrix_data[date_columns]
    ], axis=1)


    # 新增调试输出
    print('日期范围:', processed['日期'].min(), '至', processed['日期'].max())
    print('分组后唯一日期验证:', processed.groupby(['项目损益表游戏名称', '入账科目'])['日期'].nunique().describe())
    
    # 保存处理结果
    os.makedirs(os.path.dirname(output_parquet), exist_ok=True)
    merged_data.to_parquet(output_parquet)
    
    # 新增Excel输出
    excel_output = output_parquet.replace('.parquet', '.xlsx')
    merged_data.to_excel(excel_output, index=False)
    print(f'递延处理完成，Parquet文件已保存至: {output_parquet}')
    print(f'Excel文件已生成: {excel_output}')

except Exception as e:
    print(f'数据处理失败: {str(e)}')
    raise