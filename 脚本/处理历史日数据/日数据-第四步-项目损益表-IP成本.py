import pandas as pd
import os

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-IP成本率.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第四步-IP成本.xlsx'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'输入文件不存在: {input_file}')

    # 读取所有sheet
    all_sheets = pd.read_excel(input_file, sheet_name=None, engine='openpyxl')

    # 添加sheet名称列并合并
    merged_data = []
    for sheet_name, df in all_sheets.items():
        df['sheet名称'] = sheet_name
        merged_data.append(df)
    # 清除初始合并数据
    final_df = pd.DataFrame()

    # 读取并处理IP成本率数据
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'IP成本率文件不存在: {input_file}')
    
    # 生成mapping列
    ip_cost_sheets = pd.read_excel(input_file, sheet_name=None, engine='openpyxl')
    ip_merged = []
    for sheet_name, df in ip_cost_sheets.items():
        df['mapping'] = df.apply(lambda x: '|'.join([
            str(x['三级游戏名称']).strip(),
            str(x['年份']).strip(),
            str(x['月份']).strip()
        ]), axis=1)
        ip_merged.append(df)
    ip_cost_df = pd.concat(ip_merged, ignore_index=True)

    # 读取并处理第一步数据源
    input_data_source = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第一步-项目损益表数据源.xlsx'
    if not os.path.exists(input_data_source):
        raise FileNotFoundError(f'数据源文件不存在: {input_data_source}')
    
    df_source = pd.read_excel(input_data_source, engine='openpyxl')
    df_filtered = df_source[df_source['指标'] == '流水']
    
    # 创建一个副本而不是视图
    df_filtered = df_filtered.copy()

    # 使用 loc 来安全地设置值
    df_filtered.loc[:, 'mapping'] = df_filtered.apply(lambda x: '|'.join([
        str(x[col]).strip().replace('nan', '').replace('<NA>', '') 
        for col in ['三级游戏名称', '年份', '月份']
    ]), axis=1)
    
    # 合并IP成本数据
    df_filtered = pd.merge(df_filtered, 
                          ip_cost_df[['mapping', 'IP分成1-分成比例','IP分成2-分成比例']],
                          on='mapping',
                          how='inner')

    # 添加分成金额计算列
    df_filtered['IP分成1-分成金额'] = df_filtered['数值'] * df_filtered['IP分成1-分成比例']
    df_filtered['IP分成2-分成金额'] = df_filtered['数值'] * df_filtered['IP分成2-分成比例']
    
    # 新增IP分成字段
    df_filtered['IP成本'] = df_filtered['IP分成1-分成金额'].fillna(0) + df_filtered['IP分成2-分成金额'].fillna(0)
    
    # 仅保留最终处理结果
    final_df = df_filtered.drop(columns=['mapping'])

    # 输出合并结果
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    final_df.to_excel(output_file, index=False)
    print(f'✅文件已成功保存至: {output_file}')
    
    # 新增Parquet格式输出
    parquet_output = output_file.replace('.xlsx', '.parquet')
    # 确保渠道列类型统一
    if '渠道' in final_df.columns:
        final_df['渠道'] = final_df['渠道'].astype(str)
    final_df.to_parquet(parquet_output, engine='pyarrow')
    print(f'✅Parquet文件已保存至: {parquet_output}')

except Exception as e:
    print(f'处理过程中发生错误: {str(e)}')