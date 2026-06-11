import pandas as pd
import os

input_path = '/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/互娱 PL（历史数据-FY25）.xlsx'
output_base = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延-入账-毛利以上-历史成本'
output_parquet = f'{output_base}.parquet'
output_excel = f'{output_base}.xlsx'

try:
    # 读取两个sheet数据
    if not os.path.exists(input_path):
        raise FileNotFoundError(f'输入文件不存在: {input_path}')

    # 读取并合并两个sheet
    df1 = pd.read_excel(input_path, sheet_name=0, header=0)
    df2 = pd.read_excel(input_path, sheet_name=1, header=0)
    merged_df = pd.concat([df1, df2], ignore_index=True)

    # 过滤无效行（游戏名称/地区为空或为合计）
    merged_df = merged_df[
        (merged_df['游戏名称'].notna()) & 
        (merged_df['游戏名称'] != '合计') & 
        (merged_df['地区'].notna()) & 
        (merged_df['地区'] != '合计')
    ]

    # 清理无效列（表头为空或为'合计'）
    valid_columns = [col for col in merged_df.columns 
                    if str(col).strip() not in ['', '合计']]
    merged_df = merged_df[valid_columns]

    # 生成入账游戏名称列
    merged_df['入账游戏名称'] = merged_df['游戏名称'].astype(str) + '&' + merged_df['地区'].astype(str)

    # 保留指定列并逆透视
    id_vars = ['入账科目', '入账游戏名称', '地区', '产品类型']
    value_vars = [col for col in merged_df.columns if col not in id_vars]

    # 执行逆透视操作
    melted_df = pd.melt(merged_df,
                       id_vars=id_vars,
                       value_vars=value_vars,
                       var_name='月份',
                       value_name='金额')

    # 保存处理结果
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    melted_df.to_parquet(output_parquet, engine='pyarrow')
    melted_df.to_excel(output_excel, index=False, engine='openpyxl')
    print(f'Parquet文件已保存至: {output_parquet}')
    print(f'Excel文件已保存至: {output_excel}')

except Exception as e:
    print(f'数据处理失败: {str(e)}')
    raise