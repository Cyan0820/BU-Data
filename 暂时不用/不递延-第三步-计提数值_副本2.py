import pandas as pd
import os

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第二步-变动成本整理结果.parquet'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第三步-计提数值.xlsx'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'第二步处理结果不存在: {input_file}')

    # 读取第二步处理结果
    df = pd.read_parquet(input_file)

    # 检查类型1列是否存在
    if '类型一' not in df.columns:
        raise ValueError("数据中缺少'类型1'列，请检查第二步处理结果")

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

    df['入账月份'] = df['入账月份'].apply(format_month)

    # 创建原始数据透视表
    original_pivot = pd.pivot_table(
        df,
        index=['一级游戏名称','项目损益表游戏名称', '月度预测游戏名称', '入账科目', '入账科目二级分类'],
        columns='入账月份',
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 创建流水科目透视表
    liushui_pivot = original_pivot[original_pivot['入账科目'] == '流水'].copy()

    # 创建简化版流水透视表（移除二级分类）
    simplified_pivot = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['一级游戏名称','项目损益表游戏名称', '月度预测游戏名称', '入账科目'],
        columns='入账月份',
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    # 添加固定值列
    simplified_pivot['入账科目二级分类'] = '总流水'
    
    # 创建一级游戏名称流水透视表
    first_level_pivot = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['一级游戏名称', '入账科目'],  # 只保留一级游戏名称和入账科目
        columns='入账月份',
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    # 添加固定值列
    first_level_pivot['入账科目二级分类'] = '总流水'
    
    # 添加sheet名称
    original_pivot['sheet'] = '计提实际数'
    liushui_pivot['sheet'] = '计提分平台流水'
    simplified_pivot['sheet'] = '计提月度预测游戏名称流水'
    first_level_pivot['sheet'] = '计提一级游戏名称流水'

    # 确保所有透视表都存在并且格式正确
    if 'original_pivot' in locals() and 'liushui_pivot' in locals() and 'simplified_pivot' in locals() and 'first_level_pivot' in locals():
        all_pivots = pd.concat([
            original_pivot,
            liushui_pivot,
            simplified_pivot,
            first_level_pivot
        ], axis=0, ignore_index=True)
        
        print("合并后的所有sheet：", all_pivots['sheet'].unique())
        
        # 写入Excel时确保sheet名称都是字符串
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for sheet_name in all_pivots['sheet'].unique():
                if pd.notna(sheet_name):  # 只处理非nan的sheet名称
                    sheet_data = all_pivots[all_pivots['sheet'] == sheet_name]
                    sheet_data.to_excel(writer, sheet_name=str(sheet_name), index=False)

    # 生成parquet文件
    output_parquet = output_file.replace('.xlsx', '.parquet')
    all_pivots.to_parquet(output_parquet, engine='pyarrow')

    print(f'✅ 数据透视完成，文件已保存至: {output_file}')
    print(f'✅ Parquet文件已保存: {output_parquet}')

except Exception as e:
    print(f'数据处理出错: {str(e)}')
    raise