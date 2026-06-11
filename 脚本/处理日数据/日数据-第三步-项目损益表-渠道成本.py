import pandas as pd
import os
from datetime import datetime

# 输入输出路径配置
input_data_source = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第一步-项目损益表数据源.parquet'
input_cost_rate = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第二步-渠道成本率.xlsx'
output_final = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第三步-收入及渠道成本.parquet'
output_excel = output_final.replace('.parquet', '.xlsx')

# 获取当前日期
today = datetime.now().strftime('%Y%m%d')

try:
    # 第一步：筛选流水数据
    if not os.path.exists(input_data_source):
        raise FileNotFoundError(f'数据源文件不存在: {input_data_source}')
    
    df_source = pd.read_parquet(input_data_source)
    if '指标' not in df_source.columns:
        raise KeyError('数据源文件中缺少"指标"列')
    
    # 筛选包含"流水"的指标
    df_filtered = df_source[df_source.apply(lambda row: '财务流水' in row['指标'] if row['地区'] == 'CN' else '流水' in row['指标'], axis=1)]
    # 添加游戏名-mapping列
    def generate_game_mapping(row):
        if row['三级游戏名称'] != 'M2G':
            return row['三级游戏名称']
        elif row['地区'] in ['HKMO', 'TW', 'OTHER']:
            return 'M2G港台'
        elif row['地区'] == 'KR':
            return 'M2G韩国'
        elif row['地区'] == 'JP':
            return 'M2G日本'
        elif row['地区'] in ['SEA', 'VN']:
            return 'M2G东南亚'

    # 创建一个副本而不是视图
    df_filtered = df_filtered.copy()
    
    # 使用 loc 来安全地设置值
    df_filtered.loc[:, '游戏名mapping'] = df_filtered.apply(generate_game_mapping, axis=1)

    # 生成mapping组合键
    required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道', '平台']
    missing_cols = [col for col in required_columns if col not in df_filtered.columns]
    if missing_cols:
        raise KeyError(f'缺少必要字段: {missing_cols}')
    
    # 处理空值并用竖线分隔
    # 根据地区动态生成mapping列
    def generate_mapping(row):
        if row['地区'] == 'CN':
            return '|'.join([str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in required_columns])
        else:
            return '|'.join([str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in required_columns[:-1]])
    
    df_filtered.loc[:, 'mapping'] = df_filtered.apply(generate_mapping, axis=1)
    
    # 第二步：读取渠道成本率
    if not os.path.exists(input_cost_rate):
        raise FileNotFoundError(f'渠道成本率文件不存在: {input_cost_rate}')
    
    df_cost = pd.read_excel(input_cost_rate, engine='openpyxl')
    
    # 处理空值并统一类型
    df_cost['渠道'] = df_cost['渠道'].astype(str)
    df_cost['平台'] = df_cost['平台'].fillna('android')
    df_cost['地区'] = df_cost['地区'].replace({'HKMO':'CN'})
    
    # 导出渠道成本率样本数据
    cost_sample_path = '/tmp/cost_sample.csv'
    df_cost.head(10).to_csv(cost_sample_path, index=False)
    print(f'渠道成本率样本数据已保存到: {cost_sample_path}')
    # 通过mapping列匹配渠道成本率数据
    merged_df = pd.merge(df_filtered, df_cost[['mapping', '实收率', '渠道成本率']], on='mapping', how='left')
    
    # 保留最终输出逻辑
    # 检查实收率列为空且数值列不为0也不为空的行
    # 根据地区分为CN和非CN两组数据
    cn_df = merged_df[(merged_df['实收率'].isna()) & (merged_df['数值'].notna()) & (merged_df['数值'] != 0) & (merged_df['地区'] == 'CN')]
    non_cn_df = merged_df[(merged_df['实收率'].isna()) & (merged_df['数值'].notna()) & (merged_df['数值'] != 0) & (merged_df['地区'] != 'CN')]
    
    # 创建ExcelWriter对象
    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        # 写入原始数据
        merged_df['收入'] = merged_df['数值'] * merged_df['实收率']
        merged_df['渠道成本'] = merged_df['收入'] * merged_df['渠道成本率']
        merged_df.to_excel(writer, sheet_name='原始数据', index=False)
        
        # 如果存在符合条件的行，写入新sheet
        # 处理CN地区数据
        if not cn_df.empty:
            # 删除重复行时排除数值、月份和指标列
            # 对于CN地区，保留平台字段
            cn_df = cn_df.drop(columns=['日期','数值','月份', '指标'])
            cn_df = cn_df.drop_duplicates(subset=['三级游戏名称', '年份', '季度', '地区','渠道','平台','mapping'])
            cn_df = cn_df.sort_values(by=['三级游戏名称', '年份', '季度', '地区', '渠道', '实收率', '渠道成本率','mapping'], ascending=[False, True, True, False, True, True, True, True])

        # 处理非CN地区数据
        if not non_cn_df.empty:
            non_cn_df = non_cn_df.drop(columns=['平台','日期','数值','月份', '指标'])
            non_cn_df = non_cn_df.drop_duplicates(subset=['三级游戏名称', '年份', '季度', '地区','渠道','mapping'])
            non_cn_df = non_cn_df.sort_values(by=['三级游戏名称', '年份', '季度', '地区', '渠道', '实收率', '渠道成本率','mapping'], ascending=[False, True, True, False, True, True, True, True])
            # 合并CN和非CN数据
            combined_df = pd.concat([cn_df, non_cn_df], ignore_index=True)
            # 按照游戏名称降序和地区降序排序
            combined_df = combined_df.sort_values(by=['三级游戏名称', '地区'], ascending=[False, False])
            # 将渠道成本缺失数据写入新sheet
            combined_df.to_excel(writer, sheet_name='渠道成本缺失', index=False)
            print(f'渠道成本缺失数据已写入项目损益表-渠道成本.xlsx文件的新sheet中')
    
    # 生成单独的渠道成本缺失文件
    missing_cost_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第三步-渠道成本缺失数据.xlsx'
    desktop_missing_cost_file = f'/Users/yuqingchen/Desktop/渠道成本缺失数据_{today}.xlsx'
    columns = ['三级游戏名称', '地区', '年份', '季度', '渠道', '平台', '游戏名mapping', 'mapping', '实收率', '渠道成本率']
    
    # 保存到系统目录
    with pd.ExcelWriter(missing_cost_file, engine='openpyxl') as writer:
        if 'combined_df' in locals() and not combined_df.empty:
            combined_df[columns].to_excel(writer, index=False)
        else:
            pd.DataFrame(columns=columns).to_excel(writer, index=False)
    print(f'✅ 渠道成本缺失数据已保存到文件: {missing_cost_file}')
    
    # 同时保存到桌面
    with pd.ExcelWriter(desktop_missing_cost_file, engine='openpyxl') as writer:
        if 'combined_df' in locals() and not combined_df.empty:
            combined_df[columns].to_excel(writer, index=False)
            print(f'✅ 渠道成本缺失数据已保存到桌面: {desktop_missing_cost_file}')
        else:
            pd.DataFrame(columns=columns).to_excel(writer, index=False)
            print(f'💡 无渠道成本缺失数据，已生成空文件: {desktop_missing_cost_file}')
    
    # 保存Parquet格式
    merged_df.to_parquet(output_final)
    # 同时保存Excel格式
    merged_df.to_excel(output_excel, index=False)
    print(f'✅ 最终文件已生成: {output_final} 和 {output_excel}')
    

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    # 清理中间文件