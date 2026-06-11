import pandas as pd
import os

# 输入输出路径配置
input_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第三步-预测数流水递延.parquet'
output_excel = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第五步-月递延率.xlsx'

try:
    # 读取第一步生成的parquet文件
    df = pd.read_parquet(input_parquet)
    
    # 生成月份列（转换为当月首日）
    df['月份'] = pd.to_datetime(df['日期']).dt.to_period('M').dt.to_timestamp()
    
    # 按月份和游戏名称聚合数值和递延后总和
    grouped = df.groupby(['月份', '二级游戏名称','三级游戏名称','四级游戏名称'], as_index=False).agg(
        递延前=('数值', 'sum'),
        递延后=('递延后', 'sum')
    )
    
    # 计算递延率（处理除零异常）
    grouped['收入递延率'] = grouped.apply(
        lambda x: x['递延后'] / x['递延前'] if x['递延前'] != 0 else 0,
        axis=1
    )
    # 新增列：渠道成本递延率，等于收入递延率
    grouped['渠道成本递延率'] = grouped['收入递延率']
    
    # 合并第四步实际数递延率数据
    actual_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第四步-实际数月递延率.xlsx'
    df_actual = pd.read_excel(actual_path)
    
    # 纵向合并数据（预测与实际都有时，保留预测，去重）
    grouped['__来源__'] = '预测'
    df_actual['__来源__'] = '实际'
    temp_df = pd.concat([grouped, df_actual], ignore_index=True)
    # 预测优先：按来源排序后按键去重
    priority_map = {'预测': 1, '实际': 0}
    temp_df = temp_df.sort_values('__来源__', key=lambda s: s.map(priority_map))
    # 按关键维度去重
    dedup_keys = ['月份', '二级游戏名称', '三级游戏名称', '四级游戏名称']
    final_df = temp_df.drop_duplicates(subset=dedup_keys, keep='first').drop(columns=['__来源__'])

    # 追加步骤：匹配并追加渠道成本递延率（按月份、四级游戏名称）
    cost_rate_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第四步-实际数渠道成本月递延率.xlsx'
    if os.path.exists(cost_rate_path):
        df_cost_rate = pd.read_excel(cost_rate_path)
        if {'月份','四级游戏名称','渠道成本递延率'}.issubset(df_cost_rate.columns):
            df_cost_rate = df_cost_rate[['月份','四级游戏名称','渠道成本递延率']]
            # 使用后缀控制并优先采用实际渠道成本递延率
            final_df = pd.merge(
                final_df,
                df_cost_rate,
                on=['月份','四级游戏名称'],
                how='left',
                suffixes=("", "_actual")
            )
            # 如果存在实际值，则覆盖；否则保留原有同名列
            if '渠道成本递延率_actual' in final_df.columns:
                final_df['渠道成本递延率'] = final_df['渠道成本递延率_actual'].combine_first(final_df.get('渠道成本递延率'))
                final_df = final_df.drop(columns=['渠道成本递延率_actual'])
        else:
            print('⚠️ 渠道成本递延率文件缺少必要列，已跳过追加。')
    else:
        print('⚠️ 未找到渠道成本递延率文件，已跳过追加。')
    
    # 输出结果
    os.makedirs(os.path.dirname(output_excel), exist_ok=True)
    final_df.to_excel(output_excel, index=False)
    print(f'✅文件已成功保存至: {output_excel}')

except Exception as e:
    print(f'数据处理失败: {str(e)}')
    raise