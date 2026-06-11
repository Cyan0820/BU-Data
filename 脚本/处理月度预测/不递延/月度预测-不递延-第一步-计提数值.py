import pandas as pd
import os

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第二步-变动成本整理结果.parquet'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第一步-计提数值.xlsx'
output_file_all = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延/月度预测-不递延-第一步-入账数值.parquet'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'第二步处理结果不存在: {input_file}')

    # 读取第二步处理结果
    df = pd.read_parquet(input_file)

    # 检查类型1列是否存在
    if '类型一' not in df.columns:
        raise ValueError("数据中缺少'类型1'列，请检查第二步处理结果")
    
    # 保存一份完整的数据（不筛选）
    df_all = df.copy()

    # 筛选当月计提数据
    df = df[df['类型一'] == '当月计提']

    # 处理入账月份格式
    def format_month(month_str):
        try:
            # 确保月份是字符串类型
            month_str = str(month_str).strip()
            
            # 如果是日期类型，转换为xxxx年xx月格式
            if pd.notnull(pd.to_datetime(month_str, errors='coerce')):
                date = pd.to_datetime(month_str)
                return f"{date.year}年{str(date.month).zfill(2)}月"
            return month_str
        except:
            return month_str

    # 对两个数据集都应用月份格式处理
    df['入账月份'] = df['入账月份'].apply(format_month)
    df_all['入账月份'] = df_all['入账月份'].apply(format_month)

    # 检查必要列是否存在
    required_cols = ['二级游戏名称', '四级游戏名称', '入账月份', '入账科目二级分类', '入账科目', '金额']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        raise ValueError(f'数据缺少必要列: {missing_cols}')

    # 创建原始数据透视表（筛选后的数据）
    original_pivot = pd.pivot_table(
        df,
        index=['二级游戏名称','三级游戏名称', '四级游戏名称', '一级游戏名称', '入账科目', '入账科目二级分类'],  # 添加'一级游戏名称'
        columns='入账月份',
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 创建流水科目透视表（筛选后的数据）
    liushui_pivot = original_pivot[original_pivot['入账科目'] == '流水'].copy()

    # 创建用于计算流水比例的透视表
    flow_pivot = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['四级游戏名称', '入账月份', '入账科目二级分类'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    flow_by_game = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['四级游戏名称', '入账月份'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    flow_by_first_level = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['二级游戏名称', '入账月份'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 转换为字典便于快速查找
    flow_dict = {
        (row['四级游戏名称'], row['入账月份'], row['入账科目二级分类']): row['金额']
        for _, row in flow_pivot.iterrows()
    }
    game_flow_dict = {
        (row['四级游戏名称'], row['入账月份']): row['金额']
        for _, row in flow_by_game.iterrows()
    }
    first_level_flow_dict = {
        (row['二级游戏名称'], row['入账月份']): row['金额']
        for _, row in flow_by_first_level.iterrows()
    }

    # 添加流水相关列
    df['二级分类流水'] = df.apply(
        lambda row: flow_dict.get((row['四级游戏名称'], row['入账月份'], row['入账科目二级分类']), 0), 
        axis=1
    )
    df['四级游戏名称流水'] = df.apply(
        lambda row: game_flow_dict.get((row['四级游戏名称'], row['入账月份']), 0), 
        axis=1
    )
    df['二级游戏名称流水'] = df.apply(
        lambda row: first_level_flow_dict.get((row['二级游戏名称'], row['入账月份']), 0), 
        axis=1
    )

    # 保存筛选后的数据为parquet
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    df.to_parquet(output_file.replace('.xlsx', '.parquet'))
    
    # 保存全部数据为parquet和Excel
    df_all.to_parquet(output_file_all)
    df_all.to_excel(output_file_all.replace('.parquet', '.xlsx'), index=False)
    
    # 保存Excel版本（筛选后的数据）
    df.to_excel(output_file, index=False)
    
    print(f'✅筛选后数据已保存至: {output_file} 和 {output_file.replace(".xlsx", ".parquet")}')
    print(f'✅全部数据已保存至: {output_file_all} 和 {output_file_all.replace(".parquet", ".xlsx")}')

except Exception as e:
    print(f'数据处理失败: {str(e)}')
    raise