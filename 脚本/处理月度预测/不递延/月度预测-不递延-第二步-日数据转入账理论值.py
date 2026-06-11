import pandas as pd
import os
from datetime import datetime

def ensure_dir_exists(dir_path):
    """
    确保目录存在，如果不存在则创建
    """
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)

def get_latest_fiscal_year(df):
    """
    获取最新财年的数据
    """
    # 假设财年列名为'财年'，如果不是请根据实际情况调整
    if '财年' in df.columns:
        latest_fy = df['财年'].max()
        return df[df['财年'] == latest_fy].copy()
    else:
        print("警告：未找到财年列，返回所有数据")
        return df.copy()

def filter_by_domestic_status(df):
    """
    根据是否国服筛选不同的入账科目
    """
    # 对于是否国服为否的，筛选保留流水、收入、渠道成本、IP成本
    non_domestic = df[df['是否国服'] == '否'].copy()
    non_domestic_filtered = non_domestic[non_domestic['入账科目'].isin(['流水', '收入', '渠道成本', 'IP成本'])]
    
    # 对于是否国服为是的，筛选保留财务流水、收入、渠道成本、IP成本
    domestic = df[df['是否国服'] == '是'].copy()
    domestic_filtered = domestic[domestic['入账科目'].isin(['财务流水', '收入', '渠道成本', 'IP成本'])]
    
    # 合并两部分数据
    result_df = pd.concat([non_domestic_filtered, domestic_filtered], ignore_index=True)
    
    return result_df

def add_secondary_classification(df):
    """
    新增入账科目二级分类列
    """
    def get_secondary_classification(row):
        if row['是否国服'] == '是':
            # 对于是否国服为是的
            if row['平台'] == 'ios':
                return '-国服IOS'
            elif row['平台'] == 'web':
                return '-国服官网'
            elif row['平台'] == 'android':
                if row['渠道'] in ['灵犀互娱', '好游快爆', 'TapTap']:
                    return '-国服官网'
                else:
                    return '-国服安卓'
            else:
                return '-国服官网'  # 默认值
        else:
            # 对于是否国服为否的
            if row['渠道'] == 'Apple':
                return '-国服IOS'
            elif row['渠道'] == 'Google':
                return '-国服安卓'
            elif row['渠道'] == 'Samsung':
                return '-国服三星'
            else:
                return '-国服官网'
    
    df['入账科目二级分类'] = df.apply(get_secondary_classification, axis=1)
    return df

def group_and_aggregate(df):
    """
    分组聚合数据
    保留：三级游戏名称、入账科目、入账科目二级分类、月份、二级游戏名称、一级游戏名称、币种
    聚合：数值列
    """
    group_columns = [
        '四级游戏名称', 
        '三级游戏名称', 
        '入账科目', 
        '入账科目二级分类', 
        '月份', 
        '二级游戏名称', 
        '一级游戏名称', 
        '渠道', 
        '币种'
    ]
    
    # 检查所有分组列是否存在
    missing_columns = [col for col in group_columns if col not in df.columns]
    if missing_columns:
        print(f"警告：以下分组列不存在，将跳过：{missing_columns}")
        group_columns = [col for col in group_columns if col in df.columns]
    
    # 执行分组聚合
    aggregated_df = df.groupby(group_columns, as_index=False)['金额'].sum()
    
    return aggregated_df

# 删除函数定义（第83-110行）
# 删除以下内容：
# def convert_usd_to_cny(df):
#     """
#     将USD币种转换为CNY
#     参考人力-第一步-成本.py的处理逻辑
#     """
#     try:
#         # 读取汇率表
#         exchange_rate_path = "/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx"
#         exchange_rate_df = pd.read_excel(exchange_rate_path)
#         
#         # 确保月份格式一致
#         if '月份' in exchange_rate_df.columns:
#             exchange_rate_df['月份'] = pd.to_datetime(exchange_rate_df['月份'])
#             df['月份'] = pd.to_datetime(df['月份'])
#         
#         # 合并汇率数据
#         df_with_rate = pd.merge(df, exchange_rate_df, on='月份', how='left')
#         
#         # 数据清洗确保数值有效性
#         df_with_rate['金额'] = pd.to_numeric(df_with_rate['金额'], errors='coerce').fillna(0)
#         df_with_rate['美元汇率'] = pd.to_numeric(df_with_rate['美元汇率'], errors='coerce').fillna(1)
#         
#         # 处理USD币种的数据
#         usd_mask = df_with_rate['币种'] == 'USD'
#         df_with_rate.loc[usd_mask, '金额'] = df_with_rate.loc[usd_mask, '金额'] * df_with_rate.loc[usd_mask, '美元汇率']
#         df_with_rate.loc[usd_mask, '币种'] = 'CNY'
#         
#         # 删除汇率列
#         if '美元汇率' in df_with_rate.columns:
#             df_with_rate = df_with_rate.drop(columns=['美元汇率'])
#         
#         return df_with_rate
#         
#     except Exception as e:
#         print(f"汇率转换错误: {str(e)}")
#         return df

def process_daily_data_to_theoretical_value():
    """
    处理日数据转入账理论值
    1. 读取日数据-第五步-合并处理结果.parquet
    2. 筛选保留地区是TW的行以及项目损益表名称为花花与幕间剧
    3. 新增四级游戏名称列
    4. 筛选最新财年的数据
    5. 重命名指标为入账科目，根据是否国服筛选不同的入账科目
    6. 把入账科目的财务流水改为流水
    7. 新增入账科目二级分类列
    8. 修改IP成本的入账科目二级分类为IP分成2-分成金额
    9. 分组聚合数据
    10. 将USD币种转换为CNY
    """
    try:
        # 设置路径
        base_dir = '/Users/yuqingchen/Desktop/LX系统化'
        input_file = os.path.join(base_dir, '输出中间数据', '日数据', '日数据-第六步-合并处理结果-CNY.parquet')
        output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
        
        # 确保输出目录存在
        ensure_dir_exists(output_dir)
        
        print("正在读取数据...")
        
        # 读取parquet文件
        df = pd.read_parquet(input_file)
        
        print(f"原始数据: {len(df)}行")
        
        # 步骤1：筛选条件：地区是TW 或者 三级游戏名称为花花与幕间剧
        condition = (df['地区'] == 'TW') | (df['三级游戏名称'] == '花花与幕间剧')
        filtered_df = df[condition].copy()
        
        print(f"筛选后: {len(filtered_df)}行")
        
        # 步骤2：新增四级游戏名称列
        def get_monthly_forecast_game_name(row):
            if row['地区'] == 'TW':
                return row['二级游戏名称'] + '台湾-还原'
            else:
                return row['三级游戏名称']
        
        filtered_df['四级游戏名称'] = filtered_df.apply(get_monthly_forecast_game_name, axis=1)
        
        # 步骤3：筛选最新财年的数据
        filtered_df = get_latest_fiscal_year(filtered_df)
        
        # 步骤4：重命名指标为入账科目，数值为金额
        filtered_df.rename(columns={'指标': '入账科目', '数值': '金额'}, inplace=True)
        
        # 步骤5：根据是否国服筛选不同的入账科目
        filtered_df = filter_by_domestic_status(filtered_df)
        
        # 步骤6：把入账科目的财务流水改为流水
        filtered_df.loc[filtered_df['入账科目'] == '财务流水', '入账科目'] = '流水'
        
        # 步骤7：新增入账科目二级分类列
        filtered_df = add_secondary_classification(filtered_df)
        
        # 步骤8：修改IP成本的入账科目二级分类为IP分成2-分成金额
        filtered_df.loc[filtered_df['入账科目'] == 'IP成本', '入账科目二级分类'] = 'IP分成2-分成金额'
        
        # 步骤9：分组聚合数据
        filtered_df = group_and_aggregate(filtered_df)
        print(f"聚合后: {len(filtered_df)}行")
        
        # 步骤10：计算流水相关列
        filtered_df = calculate_flow_columns(filtered_df)
        
        # 步骤11：将月份列重命名为入账月份（原步骤12）
        filtered_df.rename(columns={'月份': '入账月份'}, inplace=True)
        
        # 输出文件
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_file_excel = os.path.join(output_dir, f'月度预测-不递延-第二步-日数据转入账理论值.xlsx')
        output_file_parquet = os.path.join(output_dir, f'月度预测-不递延-第二步-日数据转入账理论值.parquet')
        
        # 保存为Excel和Parquet格式
        filtered_df.to_excel(output_file_excel, index=False)
        filtered_df.to_parquet(output_file_parquet, index=False)
        
        print(f"✅处理完成！最终数据: {len(filtered_df)}行")
        print(f"✅文件已保存至: {output_file_excel}")
        
        return filtered_df
        
    except Exception as e:
        print(f"处理过程中发生错误: {str(e)}")
        import traceback
        traceback.print_exc()
        return None

def calculate_flow_columns(df):
    """
    计算二级分类流水、四级游戏名称流水、二级游戏名称流水
    """
    # 创建用于计算流水比例的透视表
    flow_pivot = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['四级游戏名称', '月份', '入账科目二级分类'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    flow_by_game = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['四级游戏名称', '月份'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()
    
    flow_by_first_level = pd.pivot_table(
        df[df['入账科目'] == '流水'],
        index=['二级游戏名称', '月份'],
        values='金额',
        aggfunc='sum',
        fill_value=0
    ).reset_index()

    # 转换为字典便于快速查找
    flow_dict = {
        (row['四级游戏名称'], row['月份'], row['入账科目二级分类']): row['金额']
        for _, row in flow_pivot.iterrows()
    }
    game_flow_dict = {
        (row['四级游戏名称'], row['月份']): row['金额']
        for _, row in flow_by_game.iterrows()
    }
    first_level_flow_dict = {
        (row['二级游戏名称'], row['月份']): row['金额']
        for _, row in flow_by_first_level.iterrows()
    }

    # 添加流水相关列
    df['二级分类流水'] = df.apply(
        lambda row: flow_dict.get((row['四级游戏名称'], row['月份'], row['入账科目二级分类']), 0), 
        axis=1
    )
    df['四级游戏名称流水'] = df.apply(
        lambda row: game_flow_dict.get((row['四级游戏名称'], row['月份']), 0), 
        axis=1
    )
    df['二级游戏名称流水'] = df.apply(
        lambda row: first_level_flow_dict.get((row['二级游戏名称'], row['月份']), 0), 
        axis=1
    )
    
    return df

def main():
    """
    主函数
    """
    print("=" * 50)
    print("月度预测-不递延-第N步-日数据转入账理论值")
    print("=" * 50)
    
    result = process_daily_data_to_theoretical_value()
    
    if result is not None:
        print("\n✅处理成功完成！")
    else:
        print("\n❌处理失败！")

if __name__ == "__main__":
    main()