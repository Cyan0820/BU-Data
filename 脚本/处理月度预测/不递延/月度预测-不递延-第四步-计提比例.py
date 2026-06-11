import pandas as pd
import os

# 输入输出配置
base_dir = '/Users/yuqingchen/Desktop/LX系统化'
input_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第三步-计提数值合并.parquet')
input_jiuyou_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第三步-九游数据.parquet')
output_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第四步-计提比例原始表.xlsx')

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'第三步处理结果不存在: {input_file}')

    # 读取第三步处理结果
    df = pd.read_parquet(input_file)
    
    # 读取九游数据文件（如果存在）
    jiuyou_data = None
    if os.path.exists(input_jiuyou_file):
        jiuyou_data = pd.read_parquet(input_jiuyou_file)
        print(f"✅ 已读取九游数据文件，行数: {len(jiuyou_data)}")
        if '二级游戏名称' in jiuyou_data.columns:
            print(f"   九游相关游戏: {sorted(jiuyou_data['二级游戏名称'].unique())}")
        
        # 检查九游数据是否包含必要的流水列
        required_jiuyou_cols = ['金额', '二级游戏名称流水', '四级游戏名称流水', '二级分类流水']
        missing_jiuyou_cols = [col for col in required_jiuyou_cols if col not in jiuyou_data.columns]
        if missing_jiuyou_cols:
            print(f"⚠️ 九游数据缺少必要列: {missing_jiuyou_cols}")
            print(f"   九游数据现有列: {list(jiuyou_data.columns)}")
        else:
            # 计算九游数据的比例字段
            def safe_divide(numerator, denominator):
                return numerator / denominator if denominator != 0 else 0
            
            jiuyou_data['流水占比'] = jiuyou_data.apply(lambda row: safe_divide(row['金额'], row['二级游戏名称流水']), axis=1)
            jiuyou_data['占游戏流水比'] = jiuyou_data.apply(lambda row: safe_divide(row['金额'], row['四级游戏名称流水']), axis=1)
            jiuyou_data['占二级分类流水比'] = jiuyou_data.apply(lambda row: safe_divide(row['金额'], row['二级分类流水']), axis=1)
            print(f"✅ 已为九游数据计算比例字段")
    else:
        print(f"⚠️ 九游数据文件不存在: {input_jiuyou_file}")
        print("   将尝试从计提数值合并文件中筛选九游数据")
    
    # 将第三步中转换为字符串的列转换回数字类型（如果需要）
    numeric_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
    for col in numeric_columns:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # 检查必要列是否存在
    required_cols = ['金额', '二级游戏名称流水', '四级游戏名称流水', '二级分类流水']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        raise ValueError(f'数据缺少必要列: {missing_cols}')

    # 处理分母为零的情况（设置为0或NaN）
    def safe_divide(numerator, denominator):
        return numerator / denominator if denominator != 0 else 0

    # 生成新列
    df['流水占比'] = df.apply(lambda row: safe_divide(row['金额'], row['二级游戏名称流水']), axis=1)
    df['占游戏流水比'] = df.apply(lambda row: safe_divide(row['金额'], row['四级游戏名称流水']), axis=1)
    df['占二级分类流水比'] = df.apply(lambda row: safe_divide(row['金额'], row['二级分类流水']), axis=1)

    # 生成Excel文件（原计提比例数据）
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='计提比例', index=False)

    # 生成parquet文件
    output_parquet = output_file.replace('.xlsx', '.parquet')
    # 确保入账月份为字符串类型，避免parquet写入时类型错误
    df['入账月份'] = df['入账月份'].astype(str)
    
    # 处理混合类型列以安全保存parquet
    df_parquet = df.copy()
    mixed_type_columns = ['渠道', 'IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
    for col in mixed_type_columns:
        if col in df_parquet.columns:
            df_parquet[col] = df_parquet[col].astype(str)
    
    df_parquet.to_parquet(output_parquet, engine='pyarrow')

    # ======================================
    # 以下为原'不递延-第四步-计提比例-刷新表.py'迁移逻辑
    # ======================================
    # 定义刷新表输出路径
    refresh_output_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第四步-计提比例刷新表.xlsx')

    # 检查必要列（包含比例列）
    required_cols = ['金额', '二级游戏名称流水', '四级游戏名称流水', '二级分类流水', '流水占比', '占游戏流水比', '占二级分类流水比', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '入账月份']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        raise ValueError(f'数据缺少必要列: {missing_cols}')

    # 处理入账月份格式（确保为'YYYY年MM月'）
    df['入账月份'] = df['入账月份'].apply(lambda x: x if isinstance(x, str) else f'{x.year}年{x.month:02d}月' if pd.notna(x) else x)

    # Sheet1: 分地区流水占比
    sheet1_df = df[df['入账科目'] == '流水']
    sheet1_pivot = pd.pivot_table(
        sheet1_df,
        index=['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目'],
        columns='入账月份',
        values='流水占比',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # Sheet2: 占游戏流水比例
    sheet2_df = df[df['入账科目'].isin(['流水', 'IP成本', 'CP成本'])]
    sheet2_pivot = pd.pivot_table(
        sheet2_df,
        index=['一级游戏名称', '二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类'],
        columns='入账月份',
        values='占游戏流水比',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 九游比例sheet：使用第三步生成的九游数据文件
    if jiuyou_data is not None and len(jiuyou_data) > 0:
        # 使用单独的九游数据文件
        jiuyou_pivot = pd.pivot_table(
            jiuyou_data,
            index=['一级游戏名称', '二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类'],
            columns='入账月份',
            values='占游戏流水比',
            aggfunc='sum',
            fill_value=0
        ).reset_index()
        print(f"✅ 九游比例数据生成成功，游戏数量: {jiuyou_pivot['二级游戏名称'].nunique()}")
    else:
        # 回退方案：从df中筛选（但由于渠道列已删除，这里可能为空）
        if '渠道' in df.columns:
            jiuyou_df = df[(df['渠道'] == '九游') & (df['入账科目'] == '流水')]
        else:
            print("⚠️ 计提数值合并文件中没有渠道列，九游比例将为空")
            jiuyou_df = pd.DataFrame()
        
        jiuyou_pivot = pd.pivot_table(
            jiuyou_df,
            index=['一级游戏名称', '二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类'],
            columns='入账月份',
            values='占游戏流水比',
            aggfunc='sum',
            fill_value=0
        ).reset_index() if len(jiuyou_df) > 0 else pd.DataFrame()

    # Sheet3: 占二级流水比例
    sheet3_df = df[df['入账科目'].isin(['收入', '渠道成本'])]
    sheet3_pivot = pd.pivot_table(
        sheet3_df,
        index=['一级游戏名称', '二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类'],
        columns='入账月份',
        values='占二级分类流水比',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 提取日期并筛选从2025年4月1日起的数据的函数
    def extract_date(col):
        if isinstance(col, str) and '年' in col and '月' in col:
            year = int(col.split('年')[0])
            month = int(col.split('年')[1].replace('月', ''))
            return pd.Timestamp(year=year, month=month, day=1)
        return None

    def filter_from_2025_april(pivot_df):
        month_cols = [col for col in pivot_df.columns if isinstance(col, str) and '年' in col and '月' in col]
        # 筛选从2025年4月1日起的数据
        target_date = pd.Timestamp(2025, 4, 1)
        filtered_months = []
        for month_col in month_cols:
            date = extract_date(month_col)
            if date and date >= target_date:
                filtered_months.append(month_col)
        
        index_cols = [col for col in pivot_df.columns if col not in month_cols]
        return pivot_df[index_cols + filtered_months]

    # 应用筛选逻辑
    sheet1_pivot = filter_from_2025_april(sheet1_pivot)
    sheet2_pivot = filter_from_2025_april(sheet2_pivot)
    sheet3_pivot = filter_from_2025_april(sheet3_pivot)
    if len(jiuyou_pivot) > 0:
        jiuyou_pivot = filter_from_2025_april(jiuyou_pivot)
    else:
        print("⚠️ 九游比例数据为空，跳过日期筛选")

    # 写入刷新表Excel文件并设置格式
    with pd.ExcelWriter(refresh_output_file, engine='openpyxl') as writer:
        sheet1_pivot.to_excel(writer, sheet_name='分地区流水占比', index=False)
        sheet2_pivot.to_excel(writer, sheet_name='占游戏流水比例', index=False)
        sheet3_pivot.to_excel(writer, sheet_name='占二级流水比例', index=False)
        jiuyou_pivot.to_excel(writer, sheet_name='九游比例', index=False)

        # 设置百分比格式（保留1位小数）
        for sheet_name in ['分地区流水占比', '占游戏流水比例', '占二级流水比例', '九游比例']:
            worksheet = writer.sheets[sheet_name]
            for col_idx in range(4, worksheet.max_column+1):  # 索引列后开始
                for row_idx in range(2, worksheet.max_row+1):  # 跳过标题行
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '0.0%'

    print(f'✅ 新文件已生成: {refresh_output_file}')

    print(f'✅ 数据处理完成，Excel文件已保存至: {output_file}')
    print(f'✅ Parquet文件已保存: {output_parquet}')
except Exception as e:
    print(f'数据处理出错: {str(e)}')
    raise

