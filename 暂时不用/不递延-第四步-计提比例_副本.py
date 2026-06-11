import pandas as pd
import os

# 输入输出配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第三步-计提数值.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第四步-计提比例.xlsx'

try:
    # 补充必要库导入
    import numpy as np
    import re
    
    # 读取第三步结果
    df = pd.read_excel(input_file)
    
    # 统一列名格式并获取数值列
    def process_columns(df):
        # 保持原始列名不变
        return df

    # 读取各sheet并处理列名
    original_pivot = pd.read_excel(input_file, sheet_name='计提实际数').pipe(process_columns)
    detail_pivot = pd.read_excel(input_file, sheet_name='计提分平台流水').pipe(process_columns)
    simplified_pivot = pd.read_excel(input_file, sheet_name='计提月度预测游戏名称流水').pipe(process_columns)
    first_level_pivot = pd.read_excel(input_file, sheet_name='计提一级游戏名称流水').pipe(process_columns)

    # 提取数值列
    numeric_cols = {
        'original': original_pivot.select_dtypes(include=[np.number]).columns.tolist(),
        'detail': detail_pivot.select_dtypes(include=[np.number]).columns.tolist(),
        'simplified': simplified_pivot.select_dtypes(include=[np.number]).columns.tolist()
    }
    
    # 列名一致性验证
    common_columns = set(numeric_cols['original']) & set(numeric_cols['detail']) & set(numeric_cols['simplified'])
    if not common_columns:
        raise ValueError('各工作表数值列名不一致，请检查数据源格式')
    numeric_columns = list(common_columns)
    
    # 初始化结果DataFrame
    result_df = pd.DataFrame()
    
    # 遍历原始数据计算比例
    for _, row in original_pivot.iterrows():
        # 根据科目类型匹配分母
        if row['入账科目'] in ['流水', 'IP成本']:
            denominator = simplified_pivot.loc[
                (simplified_pivot['月度预测游戏名称'] == row['月度预测游戏名称']) 
            ][numeric_columns].sum()
        else:
            denominator = detail_pivot.loc[
                (detail_pivot['月度预测游戏名称'] == row['月度预测游戏名称']) &
                (detail_pivot['入账科目二级分类'] == row['入账科目二级分类'])
            ][numeric_columns].sum()
        
        # 计算比例并记录异常
        valid_mask = denominator != 0
        ratio = np.full_like(row[numeric_columns], np.nan)
        
        if valid_mask.any():
            # 使用更高精度计算并保留更多小数位
            ratio_values = np.array(row[numeric_columns][valid_mask] / denominator[valid_mask], dtype=np.float64)
            ratio[valid_mask] = np.round(ratio_values, 4)
        else:
            ratio[:] = np.nan
        
        # 记录计算状态
        status = '有效' if valid_mask.any() else '无效_分母为零'
        
        # 收集异常信息
        if not valid_mask.all():
            invalid_cols = np.array(numeric_columns)[~valid_mask]
            invalid_values = denominator[~valid_mask]
            error_info = {
                '游戏名称': row['月度预测游戏名称'],
                '科目': row['入账科目'],
                '异常列': invalid_cols.tolist(),
                '分母值': invalid_values.tolist(),
                '时间戳': pd.Timestamp.now()
            }
        
        # 组装结果
        result_row = row[['项目损益表游戏名称', '月度预测游戏名称', '入账科目', '入账科目二级分类']].copy()
        # 保留原始数值用于计算
        ratio_num = pd.Series(ratio, index=numeric_columns)
        result_row = pd.concat([result_row, ratio_num], axis=0)
        
        # 筛选最近三个月的数值列
        def extract_date(col):
            if isinstance(col, str) and '年' in col and '月' in col:
                year = int(col.split('年')[0])
                month = int(col.split('年')[1].replace('月', ''))
                return pd.Timestamp(year=year, month=month, day=1)
            return None

        month_cols = sorted([col for col in numeric_columns if isinstance(col, str) and '年' in col and '月' in col],
                          key=lambda x: extract_date(x))
        latest_months = month_cols[-3:] if len(month_cols) >= 3 else month_cols
        result_row = result_row[['项目损益表游戏名称', '月度预测游戏名称', '入账科目', '入账科目二级分类'] + latest_months]
        
        result_df = pd.concat([result_df, pd.DataFrame([result_row])], ignore_index=True)
    
    # 计算分地区流水占比
    # 1. 创建新的DataFrame存储占比结果，只选择需要的列
    needed_cols = ['一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', '入账科目', '入账科目二级分类'] + numeric_columns
    ratio_df = simplified_pivot[needed_cols].copy()
    ratio_df = ratio_df.reset_index(drop=True)  # 确保删除任何可能的索引列
    
    # 2. 获取月份列
    month_cols = [col for col in numeric_columns if re.match(r'\d{4}-\d{2}$', str(col))]
    
    # 3. 计算占比
    for month in month_cols:
        # 创建一级游戏名称到总流水的映射
        total_dict = first_level_pivot.set_index('一级游戏名称')[month].to_dict()
        
        # 计算占比
        ratio_df[month] = ratio_df.apply(
            lambda row: row[month] / total_dict.get(row['一级游戏名称'], 0) 
            if total_dict.get(row['一级游戏名称'], 0) != 0 
            else 0, 
            axis=1
        )
    
    # 筛选最近三个月的数据
    latest_months = sorted(month_cols, key=lambda x: extract_date(x))[-3:]
    non_month_cols = ['一级游戏名称', '项目损益表游戏名称', '月度预测游戏名称', '入账科目', '入账科目二级分类']  # 明确指定要保留的非月份列
    ratio_df = ratio_df[non_month_cols + latest_months]
    
    # 保存结果
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # 保存计提比例结果，改用新的sheet名称
        result_df.to_excel(writer, sheet_name='月度预测游戏计提比例', index=False)
        
        # 保存分地区流水占比
        ratio_df.to_excel(writer, sheet_name='分地区流水占比', index=False)
        
        # 设置百分比格式
        # 为计提比例sheet设置格式，修改为保留两位小数
        worksheet1 = writer.sheets['月度预测游戏计提比例']
        for col in numeric_columns:
            if col in result_df.columns:
                col_idx = result_df.columns.get_loc(col)
                for row in range(1, len(result_df)+1):
                    if pd.notna(result_df.at[row-1, col]):
                        worksheet1.cell(row=row+1, column=col_idx+1).number_format = '0.00%'  # 改为保留两位小数
        
        # 为分地区流水占比sheet设置格式
        worksheet2 = writer.sheets['分地区流水占比']
        for col in month_cols:
            if col in ratio_df.columns:
                col_idx = ratio_df.columns.get_loc(col)
                for row in range(1, len(ratio_df)+1):
                    if pd.notna(ratio_df.at[row-1, col]):
                        worksheet2.cell(row=row+1, column=col_idx+1).number_format = '0.00%'
    
    print(f"✅计提比例计算完成，结果已保存至: {output_file}")

except Exception as e:
    print(f"处理过程中发生错误: {str(e)}")
    raise

# 初始化占位代码（后续开发使用）
# 此处可添加新的处理逻辑