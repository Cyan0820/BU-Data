import pandas as pd
import os

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第四步-固定成本筛选（考核）-CNY.parquet'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第五步-固定成本比例结果.parquet'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'第二步处理结果不存在: {input_file}')

    # 读取第二步处理结果
    df = pd.read_parquet(input_file)

    # 重命名考核科目列为入账科目
    if '考核科目' in df.columns:
        df.rename(columns={'考核科目': '入账科目'}, inplace=True)

    # 检查三级游戏名称列是否存在
    if '三级游戏名称' not in df.columns:
        raise ValueError("数据中缺少'三级游戏名称'列，请检查第二步处理结果")

    # 新增入账科目二级分类列，值等于入账科目
    df['入账科目二级分类'] = df['入账科目']

    # 确定数值列和非数值列，分组聚合合并重复行（仅保留指定非数值列）
    numeric_cols = df.select_dtypes(include=['number']).columns.tolist()
    non_numeric_cols = ['月份', '入账科目', '三级游戏名称', '二级游戏名称', '四级游戏名称', '入账科目二级分类', '一级游戏名称']  # 手动指定分组的非数值列，包含新增的二级分类列和一级游戏名称
    df = df.groupby(non_numeric_cols, as_index=False)[numeric_cols].sum()

    # 过滤考核科目：删除发行人力、研发成本行
    df = df[~df['入账科目'].isin(['发行人力', '研发成本', '买量成本', '营销费用'])]

    # 处理月份列，保留从2025年4月1日起的所有月份
    if '月份' not in df.columns:
        raise ValueError("数据中缺少'月份'列，请检查第二步处理结果")

    # 转换月份为日期类型
    df['月份'] = pd.to_datetime(df['月份'])

    # 筛选从2025年4月1日起的数据
    target_date = pd.Timestamp(2025, 4, 1)
    df = df[df['月份'] >= target_date]

    # 检查筛选后的数据是否为空
    if len(df) == 0:
        raise ValueError(f"筛选从{target_date.strftime('%Y年%m月')}起的数据后，没有找到任何记录")
    
    print(f"筛选从{target_date.strftime('%Y年%m月')}起的数据，保留行数: {len(df)}")
    print(f"筛选后的月份范围: {df['月份'].min().strftime('%Y年%m月')} 至 {df['月份'].max().strftime('%Y年%m月')}")

    # 读取不递延-第三步-计提数值.parquet文件（假设路径与不递延变动模块一致）
    jiti_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第三步-计提数值合并.parquet'
    if not os.path.exists(jiti_file):
        raise FileNotFoundError(f'不递延-第三步-计提数值文件不存在: {jiti_file}')
    jiti_df = pd.read_parquet(jiti_file)
    
    # 将第三步中转换为字符串的列转换回数字类型（如果需要）
    numeric_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
    for col in numeric_columns:
        if col in jiti_df.columns:
            jiti_df[col] = pd.to_numeric(jiti_df[col], errors='coerce')

    # 将'入账月份'列重命名为'月份'
    jiti_df.rename(columns={'入账月份': '月份'}, inplace=True)

    # 确保计提数据中的月份列与当前数据格式一致
    jiti_df['月份'] = pd.to_datetime(jiti_df['月份'], format='%Y年%m月')

    # 筛选入账科目为'流水'的记录
    jiti_df = jiti_df[jiti_df['入账科目'] == '流水']
    
    print(f"\n流水数据筛选后行数: {len(jiti_df)}")
    print(f"流水数据列名: {list(jiti_df.columns)}")
    
    # 检查是否有二级游戏名称列
    if '二级游戏名称' in jiti_df.columns:
        print(f"流水数据中唯一的二级游戏名称: {sorted(jiti_df['二级游戏名称'].unique())}")
        # 改用二级游戏名称聚合
        jiti_df_agg = jiti_df.groupby(['二级游戏名称', '月份'], as_index=False)['金额'].sum()
        print(f"按二级游戏名称聚合后行数: {len(jiti_df_agg)}")
        
        # 显示固定成本数据中的二级游戏名称
        if '二级游戏名称' in df.columns:
            print(f"\n固定成本数据中唯一的二级游戏名称: {sorted(df['二级游戏名称'].unique())}")
            merge_key = '二级游戏名称'
        else:
            print("⚠️ 固定成本数据中没有二级游戏名称列，无法使用二级游戏名称匹配")
            merge_key = '四级游戏名称'
            jiti_df_agg = jiti_df.groupby(['四级游戏名称', '月份'], as_index=False)['金额'].sum()
    else:
        print(f"流水数据中唯一的四级游戏名称: {sorted(jiti_df['四级游戏名称'].unique())}")
        merge_key = '四级游戏名称'
        jiti_df_agg = jiti_df.groupby(['四级游戏名称', '月份'], as_index=False)['金额'].sum()
        print(f"按四级游戏名称聚合后行数: {len(jiti_df_agg)}")
        print(f"\n固定成本数据中唯一的四级游戏名称: {sorted(df['四级游戏名称'].unique())}")

    # 使用确定的merge_key合并流水数据
    print(f"\n开始合并流水数据（使用 {merge_key} 作为合并键）...")
    df_before_merge = df.copy()
    df = df.merge(jiti_df_agg[[merge_key, '月份', '金额']], on=[merge_key, '月份'], how='left')
    
    # 检查哪些游戏匹配上了流水
    matched_games = df[df['金额'].notna()][merge_key].unique()
    unmatched_games = df[df['金额'].isna()][merge_key].unique()
    
    print(f"匹配到流水的游戏 ({len(matched_games)}个): {sorted(matched_games)}")
    print(f"未匹配到流水的游戏 ({len(unmatched_games)}个): {sorted(unmatched_games)}")
    
    # 显示匹配统计
    total_games = len(matched_games) + len(unmatched_games)
    print(f"匹配率: {len(matched_games)}/{total_games} = {len(matched_games)/total_games*100:.1f}%")
    
    df['金额'] = df['金额'].fillna(0)  # 填充缺失值为0
    
    # 调试信息：检查匹配情况
    print(f"\n固定成本数据行数: {len(df)}")
    print(f"流水为0或NaN的行数: {len(df[df['金额'] == 0])}")
    print(f"固定成本数值不为0但流水为0的行数: {len(df[(df['数值'] != 0) & (df['金额'] == 0)])}")
    
    # 显示一些异常案例
    abnormal = df[(df['数值'].abs() > 1000) & (df['金额'].abs() < 100)]
    if len(abnormal) > 0:
        print(f"\n⚠️ 发现 {len(abnormal)} 条异常数据（固定成本>1000但流水<100）:")
        print(abnormal[['四级游戏名称', '入账科目', '月份', '数值', '金额']].head(10))

    # 计算占游戏流水比例（处理分母为0的情况）
    df['占游戏流水比例'] = df['数值'].div(df['金额']).where(df['金额'] != 0, 0)
    
    # 检查异常比例
    abnormal_ratio = df[df['占游戏流水比例'].abs() > 10]
    if len(abnormal_ratio) > 0:
        print(f"\n⚠️ 发现 {len(abnormal_ratio)} 条比例>1000%的异常数据:")
        print(abnormal_ratio[['四级游戏名称', '入账科目', '月份', '数值', '金额', '占游戏流水比例']].head(10))

    # 保存透视前的原始比例数据
    df_original = df.copy()

    # 透视月份列（将月份作为列，数值列作为值）
    non_numeric_cols_pivot = [col for col in non_numeric_cols if col != '月份']  # 排除月份列作为行索引
    if not non_numeric_cols_pivot:
        non_numeric_cols_pivot = ['四级游戏名称']  # 备用索引列
    df = df.pivot_table(index=non_numeric_cols_pivot, columns='月份', values='占游戏流水比例', aggfunc='sum', fill_value=0).reset_index()
    # 重命名列以符合规范（处理元组形式列名）
    # 优化列名格式化逻辑：直接提取时间戳的年月信息（兼容元组列名），并确保月份带有前导0
    df.columns = [f'{col.year}年{col.month:02d}月' if isinstance(col, pd.Timestamp) else f'{col[1].year}年{col[1].month:02d}月' if isinstance(col, tuple) and isinstance(col[1], pd.Timestamp) else str(col) if isinstance(col, (int, float)) else col for col in df.columns]

    # 保存结果
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    df.to_parquet(output_file, engine='pyarrow')

    # 同时保存Excel格式，包含原始比例和透视结果
    excel_output = output_file.replace('.parquet', '.xlsx')
    with pd.ExcelWriter(excel_output, engine='openpyxl') as writer:
        # 写入透视后的结果（原输出）
        df.to_excel(writer, sheet_name='固定成本比例结果', index=False)
        # 写入透视前的原始比例数据
        df_original.to_excel(writer, sheet_name='固定成本原始比例', index=False)

        # 设置百分比格式（保留1位小数）
        for sheet_name in ['固定成本比例结果', '固定成本原始比例']:
            worksheet = writer.sheets[sheet_name]
            for col_idx in range(4, worksheet.max_column+1):  # 索引列后开始
                for row_idx in range(2, worksheet.max_row+1):  # 跳过标题行
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '0.0%'

    print(f'✅ 数据处理完成，结果已保存至: {output_file} 和 {excel_output}')
except Exception as e:
    print(f'数据处理出错: {str(e)}')
    raise