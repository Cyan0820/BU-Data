import pandas as pd
import os

# 输入文件路径
input_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-渠道成本率.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第二步-渠道成本率.xlsx'

try:
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'输入文件不存在: {input_file}')

    # 读取所有sheet
    all_sheets = pd.read_excel(input_file, sheet_name=None, engine='openpyxl')

    # 添加mapping列
    def generate_mapping(row):
        # 处理平台列，CN地区默认为android
        if row['地区'] == 'CN':
            platform = row['平台'] if '平台' in row and pd.notna(row['平台']) else 'android'
            return '|'.join([str(int(row[col])) if col in ['年份','季度'] and pd.notna(row[col]) else '' if col in ['年份','季度'] else str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in ['三级游戏名称', '年份', '季度', '地区', '渠道']]) + '|' + platform
        else:
            return '|'.join([str(int(row[col])) if col in ['年份','季度'] and pd.notna(row[col]) else '' if col in ['年份','季度'] else str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in ['三级游戏名称', '年份', '季度', '地区', '渠道']])

    # 添加sheet名称列并合并
    merged_data = []
    for sheet_name, df in all_sheets.items():
        # 只保留有实际列名的列
        df = df.loc[:, ~df.columns.str.contains('^Unnamed')].copy()
        df['sheet名称'] = sheet_name
        merged_data.append(df)

    # 纵向合并数据
    final_df = pd.concat(merged_data, ignore_index=True)

    # 统一平台、渠道为小写（消除大小写差异，影响 mapping 生成、去重、保存）
    for col in ['平台', '渠道']:
        if col in final_df.columns:
            final_df[col] = final_df[col].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})

    # 生成 mapping（在小写化之后）
    final_df['mapping'] = final_df.apply(generate_mapping, axis=1)

    # 删除重复值并记录统计信息
    original_count = len(final_df)
    final_df = final_df.drop_duplicates()
    removed_count = original_count - len(final_df)
    print(f'原始数据量: {original_count}条, 删除重复值{removed_count}条, 剩余有效数据: {len(final_df)}条')

    # 输出合并结果
    final_df.to_excel(output_file, index=False)
    print(f'✅文件已成功保存至: {output_file}')

except Exception as e:
    print(f'处理过程中发生错误: {str(e)}')