import pandas as pd
import os
from datetime import datetime

# 输入输出路径配置（保持与原脚本一致）
input_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第二步-跑递延的流水.xlsx'
output_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第三步-预测数流水递延.parquet'

try:
    # 读取并预处理数据
    df = pd.read_excel(input_excel)
    print(f'步骤1/4：已读取源数据，共 {len(df)} 条记录')
    
    # 按日期排序并转换时间类型
    processed = df.sort_values('日期').assign(日期=lambda x: pd.to_datetime(x['日期']))
    
    # 新模式下仅用最近原始流水补预测开始日前的 carry-in。
    # 旧模式未传 LX_FORECAST_NEW_MODE 时保留原来的替换口径。
    raw_30d = pd.read_excel('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/最近30天原始流水.xlsx')
    raw_30d['日期'] = pd.to_datetime(raw_30d['日期'])
    if os.getenv('LX_FORECAST_NEW_MODE') == '1':
        forecast_start_date = processed.loc[processed['数据类型'] == '预测数', '日期'].min()
        raw_30d = raw_30d[raw_30d['日期'] < forecast_start_date]

    # 以“四级游戏名称”和“日期”为key合并，只替换数值列
    processed = processed.merge(
        raw_30d[['四级游戏名称', '日期', '数值']],
        on=['四级游戏名称', '日期'],
        how='left',
        suffixes=('', '_raw')
    )

    # 替换数值列
    processed['数值'] = processed['数值_raw'].combine_first(processed['数值'])

    # 删除多余的列
    processed = processed.drop(columns=['数值_raw'])
    
    # 输出替换后的文件（同时输出至桌面）
    current_date = datetime.now().strftime('%Y%m%d')
    replaced_output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延'
    replaced_output_file = os.path.join(replaced_output_dir, f'替换后的预测数流水_{current_date}.xlsx')
    replaced_desktop_file = os.path.join('/Users/yuqingchen/Desktop', f'替换后的预测数流水_{current_date}.xlsx')
    
    os.makedirs(replaced_output_dir, exist_ok=True)
    processed.to_excel(replaced_output_file, index=False)
    processed.to_excel(replaced_desktop_file, index=False)
    print(f'已输出替换后的文件至:\n系统路径: {replaced_output_file}\n桌面路径: {replaced_desktop_file}')
    
    # 根据是否递延的值来处理递延计算
    def calculate_deferred(group):
        # 创建结果DataFrame
        result = pd.DataFrame()
        
        # 复制所有原始列
        for col in group.columns:
            result[col] = group[col]
        
        if group['是否递延'].iloc[0] == '是':
            # 对于需要递延的数据，使用60天递延
            result['递延值'] = group['数值'] / 60
            # 创建临时DataFrame用于计算
            temp_df = pd.DataFrame({
                '日期': group['日期'],
                '递延值': result['递延值']
            })
            result['递延后'] = temp_df.rolling('59D', on='日期', closed='both')['递延值'].sum()
        else:
            # 对于不需要递延的数据，递延值为0，递延后等于原值
            result['递延值'] = 0
            result['递延后'] = group['数值']
        
        return result

    # 按项目分组应用递延计算
    print('步骤2/4：开始分组计算')
    
    # 创建一个空的结果DataFrame
    result_dfs = []
    
    # 对每个组分别处理
    for name, group in processed.groupby(['四级游戏名称', '是否递延']):
        result_dfs.append(calculate_deferred(group))
    
    # 合并所有结果
    processed = pd.concat(result_dfs, ignore_index=True)
    
    # 生成最终结果
    print('步骤3/4：生成最终数据集')
    # 筛选数据类型为预测数的记录
    processed = processed[processed['数据类型'] == '预测数']
    final_output = processed[['二级游戏名称','三级游戏名称','四级游戏名称', '日期','是否递延', '数值', '递延后', '递延值', '数据类型']]
    
    # 保存结果
    os.makedirs(os.path.dirname(output_parquet), exist_ok=True)
    final_output.to_parquet(output_parquet)
    
    # 生成Excel副本
    excel_output = output_parquet.replace('.parquet', '.xlsx')
    final_output.to_excel(excel_output, index=False)
    print(f'步骤4/4：✅处理完成，文件已保存至:\n{output_parquet}\n{excel_output}')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise
