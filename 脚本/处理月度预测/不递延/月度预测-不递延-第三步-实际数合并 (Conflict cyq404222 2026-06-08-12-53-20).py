import pandas as pd
import os
from datetime import datetime

def ensure_dir_exists(dir_path):
    """
    确保目录存在，如果不存在则创建
    """
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)

def format_month(month_str):
    """
    统一月份格式处理
    """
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

def get_max_month_from_step1(file_path):
    """
    获取第一步计提数值数据中的最大月份
    """
    print("正在获取计提数值的最大月份...")
    
    # 读取第一步数据
    df1 = pd.read_parquet(file_path)
    
    if '入账月份' not in df1.columns:
        raise ValueError('第一步数据缺少入账月份列')
    
    # 统一月份格式并转换为日期进行比较
    df1['入账月份_formatted'] = df1['入账月份'].apply(format_month)
    
    # 将月份转换为日期格式以便比较
    def month_to_date(month_str):
        try:
            # 处理"xxxx年xx月"格式
            if '年' in str(month_str) and '月' in str(month_str):
                year = int(str(month_str).split('年')[0])
                month = int(str(month_str).split('年')[1].replace('月', ''))
                return pd.to_datetime(f"{year}-{month:02d}-01")
            else:
                return pd.to_datetime(month_str)
        except:
            return pd.NaT
    
    df1['入账月份_date'] = df1['入账月份_formatted'].apply(month_to_date)
    
    # 获取最大月份
    max_date = df1['入账月份_date'].max()
    max_month_str = df1.loc[df1['入账月份_date'] == max_date, '入账月份_formatted'].iloc[0]
    
    print(f"计提数值的最大月份: {max_month_str}")
    return max_month_str, max_date

def filter_theory_data_by_max_month(theory_df, max_month_str, max_date):
    """
    根据最大月份过滤理论值数据，删除大于最大月份的数据
    """
    print(f"正在过滤理论值数据，保留大于 {max_month_str} 的数据（未来预测月份）...")
    
    original_count = len(theory_df)
    
    # 统一理论值数据的月份格式
    theory_df['入账月份_formatted'] = theory_df['入账月份'].apply(format_month)
    
    # 将月份转换为日期格式以便比较
    def month_to_date(month_str):
        try:
            # 处理"xxxx年xx月"格式
            if '年' in str(month_str) and '月' in str(month_str):
                year = int(str(month_str).split('年')[0])
                month = int(str(month_str).split('年')[1].replace('月', ''))
                return pd.to_datetime(f"{year}-{month:02d}-01")
            else:
                return pd.to_datetime(month_str)
        except:
            return pd.NaT
    
    theory_df['入账月份_date'] = theory_df['入账月份_formatted'].apply(month_to_date)
    
    # 过滤数据：保留大于最大月份的数据（理论值用于预测未来月份，实际值已覆盖最大月份及之前）
    filtered_df = theory_df[theory_df['入账月份_date'] > max_date].copy()
    
    # 删除临时列
    filtered_df = filtered_df.drop(columns=['入账月份_formatted', '入账月份_date'])
    
    filtered_count = len(filtered_df)
    deleted_count = original_count - filtered_count
    
    print(f"原始理论值数据行数: {original_count}")
    print(f"过滤后理论值数据行数: {filtered_count}")
    print(f"删除的数据行数: {deleted_count}")
    
    return filtered_df

def process_step1_data(file_path):
    """
    处理第一步数据：读取并聚合
    先筛选入账科目为"流水"的记录
    然后保留：二级游戏名称、月份
    聚合：金额列
    """
    print("正在处理第一步数据...")
    
    # 读取第一步数据
    df1 = pd.read_parquet(file_path)
    print(f"第一步数据原始行数: {len(df1)}")
    
    # 调试：检查是否有ROR相关数据
    if '二级游戏名称' in df1.columns:
        unique_games = df1['二级游戏名称'].unique()
        # 排序前剔除 None/NaN，避免 Python 3 中 None 与 str 不可比的 TypeError
        sortable_games = sorted([g for g in unique_games if pd.notna(g)])
        none_count = sum(1 for g in unique_games if pd.isna(g))
        suffix = f"，另含 {none_count} 个空值" if none_count else ""
        print(f"第一步数据中的唯一游戏名称 ({len(unique_games)}个): {sortable_games}{suffix}")
        
        # 检查是否有ROR
        ror_related = [g for g in unique_games if 'ROR' in str(g).upper()]
        if ror_related:
            print(f"  ✓ 发现ROR相关游戏: {ror_related}")
            ror_data = df1[df1['二级游戏名称'].isin(ror_related)]
            print(f"  ROR数据行数: {len(ror_data)}")
            if '入账科目' in ror_data.columns:
                print(f"  ROR的入账科目: {ror_data['入账科目'].unique()}")
        else:
            print(f"  ⚠️ 未发现ROR相关游戏")
    
    # 检查必要列是否存在
    required_cols = ['二级游戏名称', '入账月份', '金额', '入账科目']
    missing_cols = [col for col in required_cols if col not in df1.columns]
    if missing_cols:
        raise ValueError(f'第一步数据缺少必要列: {missing_cols}')
    
    # 先筛选入账科目为"流水"的记录
    df1_flow = df1[df1['入账科目'] == '流水'].copy()
    print(f"筛选入账科目为'流水'后行数: {len(df1_flow)}")
    
    # 显示筛选后的游戏名称
    if len(df1_flow) > 0 and '二级游戏名称' in df1_flow.columns:
        flow_games = df1_flow['二级游戏名称'].unique()
        print(f"流水数据中的唯一游戏名称 ({len(flow_games)}个): {sorted([g for g in flow_games if pd.notna(g)])}")
    
    if len(df1_flow) == 0:
        print("警告：筛选后没有找到入账科目为'流水'的记录")
        # 返回空的DataFrame但保持结构
        return pd.DataFrame(columns=['二级游戏名称', '入账月份', '金额'])
    
    # 统一月份格式
    df1_flow['月份'] = df1_flow['入账月份'].apply(format_month)
    
    # 按二级游戏名称和月份聚合金额
    df1_agg = df1_flow.groupby(['二级游戏名称', '入账月份'], as_index=False)['金额'].sum()
    
    print(f"第一步数据聚合后行数: {len(df1_agg)}")
    print(f"第一步数据列名: {list(df1_agg.columns)}")
    print(f"聚合后金额总和: {df1_agg['金额'].sum():,.2f}")
    
    return df1_agg

def process_step2_data(file_path, step1_agg_data, max_month_str, max_date):
    """
    处理第二步数据：读取并改写二级游戏名称流水列值
    改写方法：以二级游戏名称+月份为key，去匹配第一步聚合后的金额列
    如果有值则改写，如果无值则保留
    新增：根据计提数值的最大月份过滤理论值数据
    """
    print("正在处理第二步数据...")
    
    # 读取第二步数据
    df2 = pd.read_parquet(file_path)
    print(f"第二步数据原始行数: {len(df2)}")
    
    # 根据最大月份过滤理论值数据
    df2 = filter_theory_data_by_max_month(df2, max_month_str, max_date)
    
    # 删除不需要的列（币种、渠道等）
    columns_to_drop = ['币种', '渠道']
    existing_columns_to_drop = [col for col in columns_to_drop if col in df2.columns]
    if existing_columns_to_drop:
        df2 = df2.drop(columns=existing_columns_to_drop)
        print(f"已删除列: {existing_columns_to_drop}")
    else:
        print("无需删除的列不存在，跳过删除")
    
    # 检查必要列是否存在
    required_cols = ['二级游戏名称', '入账月份', '二级游戏名称流水']
    missing_cols = [col for col in required_cols if col not in df2.columns]
    if missing_cols:
        raise ValueError(f'第二步数据缺少必要列: {missing_cols}')
    
    # 统一月份格式
    df2['入账月份'] = df2['入账月份'].apply(format_month)
    
    # 创建第一步聚合数据的查找字典
    lookup_dict = {}
    for _, row in step1_agg_data.iterrows():
        key = (row['二级游戏名称'], row['入账月份'])
        lookup_dict[key] = row['金额']
    
    print(f"创建查找字典，包含 {len(lookup_dict)} 个键值对")
    
    # 改写二级游戏名称流水列值
    def update_flow_value(row):
        key = (row['二级游戏名称'], row['入账月份'])
        if key in lookup_dict:
            return lookup_dict[key]
        else:
            return row['二级游戏名称流水']  # 保留原值
    
    # 记录改写前的统计信息
    original_flow_sum = df2['二级游戏名称流水'].sum()
    original_non_zero_count = (df2['二级游戏名称流水'] != 0).sum()
    
    # 执行改写
    df2['二级游戏名称流水'] = df2.apply(update_flow_value, axis=1)
    
    # 记录改写后的统计信息
    updated_flow_sum = df2['二级游戏名称流水'].sum()
    updated_non_zero_count = (df2['二级游戏名称流水'] != 0).sum()
    
    print(f"改写前二级游戏名称流水总和: {original_flow_sum:,.2f}")
    print(f"改写后二级游戏名称流水总和: {updated_flow_sum:,.2f}")
    print(f"改写前非零值数量: {original_non_zero_count}")
    print(f"改写后非零值数量: {updated_non_zero_count}")
    
    # 统计匹配情况
    matched_count = 0
    for _, row in df2.iterrows():
        key = (row['二级游戏名称'], row['入账月份'])
        if key in lookup_dict:
            matched_count += 1
    
    print(f"成功匹配并更新的记录数: {matched_count}")
    if len(df2) > 0:
        print(f"匹配率: {matched_count/len(df2)*100:.2f}%")
    else:
        print("匹配率: N/A (过滤后无理论值数据)")
    
    return df2

def process_step1_jiuyou_data(file_path):
    """
    单独处理第一步实际值中的九游数据：保留渠道列，用于第四步生成九游比例
    """
    print("\n=== 步骤1.5：处理第一步实际值中的九游数据（保留渠道列）===")
    
    # 读取第一步数据
    df = pd.read_parquet(file_path)
    print(f"第一步实际值数据行数: {len(df)}")
    
    # 检查渠道列
    if '渠道' not in df.columns:
        print("⚠️ 第一步实际值数据中没有渠道列")
        return pd.DataFrame()
    
    # 筛选九游渠道的流水数据
    if '入账科目' in df.columns:
        jiuyou_df = df[(df['渠道'] == '九游') & (df['入账科目'] == '流水')].copy()
        print(f"第一步实际值九游流水数据行数: {len(jiuyou_df)}")
        
        if len(jiuyou_df) > 0 and '二级游戏名称' in jiuyou_df.columns:
            print(f"第一步实际值九游相关游戏: {sorted([g for g in jiuyou_df['二级游戏名称'].unique() if pd.notna(g)])}")
        
        return jiuyou_df
    else:
        print("⚠️ 第一步实际值数据中缺少入账科目列")
        return pd.DataFrame()

def process_step2_jiuyou_data(file_path, max_month_str, max_date):
    """
    处理第二步理论值中的九游数据：保留渠道列，用于第四步生成九游比例
    """
    print("\n=== 步骤1.6：处理第二步理论值中的九游数据（保留渠道列）===")
    
    # 读取第二步数据
    df = pd.read_parquet(file_path)
    
    # 根据最大月份过滤理论值数据
    df = filter_theory_data_by_max_month(df, max_month_str, max_date)
    
    # 检查渠道列
    if '渠道' not in df.columns:
        print("⚠️ 第二步理论值数据中没有渠道列")
        return pd.DataFrame()
    
    # 筛选九游渠道的流水数据
    if '入账科目' in df.columns:
        jiuyou_df = df[(df['渠道'] == '九游') & (df['入账科目'] == '流水')].copy()
        print(f"第二步理论值九游流水数据行数: {len(jiuyou_df)}")
        
        if len(jiuyou_df) > 0:
            # 统一月份格式为"YYYY年MM月"
            if '入账月份' in jiuyou_df.columns:
                jiuyou_df['入账月份'] = jiuyou_df['入账月份'].apply(format_month)
                print(f"已统一第二步九游数据的月份格式")
            
            # 添加类型一和类型二的默认值
            jiuyou_df['类型一'] = '当月计提'
            jiuyou_df['类型二'] = '1.当月计提'
            print(f"已为第二步九游数据添加类型一和类型二列")
            
            if '二级游戏名称' in jiuyou_df.columns:
                print(f"第二步理论值九游相关游戏: {sorted([g for g in jiuyou_df['二级游戏名称'].unique() if pd.notna(g)])}")
        
        return jiuyou_df
    else:
        print("⚠️ 第二步理论值数据中缺少入账科目列")
        return pd.DataFrame()

def process_step1_data_aggregated(file_path):
    """
    步骤1：再次读取第一步数据，删除类型一、类型二、地区、渠道后聚合
    """
    print("\n=== 步骤1：处理第一步数据（删除指定列后聚合）===")
    
    # 读取第一步数据
    df = pd.read_parquet(file_path)
    print(f"原始数据行数: {len(df)}")
    print(f"原始数据列名: {list(df.columns)}")
    
    # 检查ROR是否在原始数据中
    if '二级游戏名称' in df.columns:
        ror_before = df[df['二级游戏名称'].str.contains('ROR', na=False, case=False)]
        print(f"  ✓ ROR在原始数据中: {len(ror_before)} 行")
        if len(ror_before) > 0 and '入账科目' in ror_before.columns:
            print(f"    ROR科目: {ror_before['入账科目'].unique()}")
    
    # 删除指定列（添加渠道列）
    columns_to_drop = ['类型一', '类型二', '地区', '渠道']
    existing_columns_to_drop = [col for col in columns_to_drop if col in df.columns]
    if existing_columns_to_drop:
        df = df.drop(columns=existing_columns_to_drop)
        print(f"删除列: {existing_columns_to_drop}")
    else:
        print("警告：指定的删除列在数据中不存在")
    
    # 统一月份格式
    # 在 process_step1_data_aggregated 函数中（删除第161-162行）
    # if '入账月份' in df.columns:
    #     df['月份'] = df['入账月份'].apply(format_month)
    
    # 修改聚合分组列逻辑（第165行）
    group_columns = [col for col in df.columns if col not in ['金额']]
    print(f"聚合分组列: {group_columns}")
    
    # 检查聚合前ROR是否存在
    if '二级游戏名称' in df.columns:
        ror_before_agg = df[df['二级游戏名称'].str.contains('ROR', na=False, case=False)]
        print(f"  聚合前ROR行数: {len(ror_before_agg)}")
        if len(ror_before_agg) > 0:
            print(f"    ROR科目: {ror_before_agg['入账科目'].unique() if '入账科目' in ror_before_agg.columns else 'N/A'}")
            print(f"    ROR金额总和: {ror_before_agg['金额'].sum():,.2f}")
    
    # 执行聚合
    df_agg = df.groupby(group_columns, as_index=False)['金额'].sum()
    print(f"聚合后数据行数: {len(df_agg)}")
    print(f"聚合后金额总和: {df_agg['金额'].sum():,.2f}")
    
    # 检查聚合后ROR是否存在
    if '二级游戏名称' in df_agg.columns:
        ror_after_agg = df_agg[df_agg['二级游戏名称'].str.contains('ROR', na=False, case=False)]
        print(f"  聚合后ROR行数: {len(ror_after_agg)}")
        if len(ror_after_agg) > 0:
            print(f"    ROR金额总和: {ror_after_agg['金额'].sum():,.2f}")
            print(f"    ROR数据样例:")
            print(ror_after_agg[['二级游戏名称', '入账科目', '入账月份', '金额']].head(5).to_string())
        else:
            # ROR消失了，检查是否有渠道列为NaN的问题
            if '渠道' in group_columns:
                print(f"  ⚠️ ROR在聚合后消失，检查渠道列...")
                if '渠道' in df.columns:
                    ror_before_check = df[df['二级游戏名称'].str.contains('ROR', na=False, case=False)]
                    print(f"    聚合前ROR的渠道值: {ror_before_check['渠道'].unique()}")
                    print(f"    渠道为NaN的ROR行数: {ror_before_check['渠道'].isna().sum()}")
    
    return df_agg

def process_step1_ruzhangshuzi_data(file_path):
    """
    步骤3：按照步骤1的方法聚合月度预测-不递延-第一步-入账数值.parquet
    """
    print("\n=== 步骤3：处理第一步入账数值数据 ===")
    
    # 读取入账数值数据
    df = pd.read_parquet(file_path)
    print(f"入账数值原始数据行数: {len(df)}")
    print(f"入账数值原始数据列名: {list(df.columns)}")
    
    # 删除指定列
    columns_to_drop = ['类型一', '类型二', '地区', '渠道']
    existing_columns_to_drop = [col for col in columns_to_drop if col in df.columns]
    if existing_columns_to_drop:
        df = df.drop(columns=existing_columns_to_drop)
        print(f"删除列: {existing_columns_to_drop}")
    else:
        print("警告：指定的删除列在数据中不存在")
    
    # 统一月份格式
    # 在 process_step1_ruzhangshuzi_data 函数中（删除第195-196行）
    # if '入账月份' in df.columns:
    #     df['月份'] = df['入账月份'].apply(format_month)
    
    # 修改聚合分组列逻辑（第199行）
    group_columns = [col for col in df.columns if col not in ['金额']]
    print(f"聚合分组列: {group_columns}")
    
    # 执行聚合
    df_agg = df.groupby(group_columns, as_index=False)['金额'].sum()
    print(f"聚合后数据行数: {len(df_agg)}")
    print(f"聚合后金额总和: {df_agg['金额'].sum():,.2f}")
    
    return df_agg

def vertical_merge_data(base_df, theory_df, data_source_name):
    """
    纵向合并数据
    """
    print(f"\n=== 纵向合并{data_source_name}数据 ===")
    
    # 为理论值数据添加数据来源标识
    theory_df_copy = theory_df.copy()
    theory_df_copy['数据来源'] = '理论值'
    
    # 为基础数据添加数据来源标识（如果没有的话）
    base_df_copy = base_df.copy()
    if '数据来源' not in base_df_copy.columns:
        base_df_copy['数据来源'] = '实际值'
    
    print(f"基础数据行数: {len(base_df_copy)}")
    print(f"理论值数据行数: {len(theory_df_copy)}")
    
    # 纵向合并
    merged_df = pd.concat([base_df_copy, theory_df_copy], ignore_index=True)
    print(f"合并后数据行数: {len(merged_df)}")
    print(f"合并后金额总和: {merged_df['金额'].sum():,.2f}")
    
    return merged_df

def main():
    """
    主函数
    """
    print("=" * 60)
    print("月度预测-不递延-第三步-实际数合并（完整版）")
    print("=" * 60)
    
    try:
        # 设置文件路径
        base_dir = '/Users/yuqingchen/Desktop/LX系统化'
        input_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
        output_dir = input_dir  # 输出到同一目录
        
        # 输入文件路径
        step1_file = os.path.join(input_dir, '月度预测-不递延-第一步-计提数值.parquet')
        step2_file = os.path.join(input_dir, '月度预测-不递延-第二步-日数据转入账理论值.parquet')
        step1_ruzhangshuzi_file = os.path.join(input_dir, '月度预测-不递延-第一步-入账数值.parquet')
        
        # 输出文件路径 - 修改为新的命名格式
        output_file_parquet = os.path.join(output_dir, '月度预测-不递延-第三步-实际数合并.parquet')
        output_file_excel = os.path.join(output_dir, '月度预测-不递延-第三步-实际数合并.xlsx')
        output_file_jiti_parquet = os.path.join(output_dir, '月度预测-不递延-第三步-计提数值合并.parquet')
        output_file_jiti_excel = os.path.join(output_dir, '月度预测-不递延-第三步-计提数值合并.xlsx')
        output_file_ruzhang_parquet = os.path.join(output_dir, '月度预测-不递延-第三步-入账数值合并.parquet')
        output_file_ruzhang_excel = os.path.join(output_dir, '月度预测-不递延-第三步-入账数值合并.xlsx')
        
        # 检查输入文件是否存在
        if not os.path.exists(step1_file):
            raise FileNotFoundError(f'第一步文件不存在: {step1_file}')
        if not os.path.exists(step2_file):
            raise FileNotFoundError(f'第二步文件不存在: {step2_file}')
        if not os.path.exists(step1_ruzhangshuzi_file):
            raise FileNotFoundError(f'第一步入账数值文件不存在: {step1_ruzhangshuzi_file}')
        
        # 确保输出目录存在
        ensure_dir_exists(output_dir)
        
        # 新增：获取计提数值的最大月份
        max_month_str, max_date = get_max_month_from_step1(step1_file)
        
        # 原有逻辑：处理流水数据
        print("\n=== 原有逻辑：处理流水数据 ===")
        step1_agg_data = process_step1_data(step1_file)
        result_df = process_step2_data(step2_file, step1_agg_data, max_month_str, max_date)
        
        # 步骤1：再次读取第一步数据，删除指定列后聚合（删除渠道列）
        step1_aggregated = process_step1_data_aggregated(step1_file)
        
        # 步骤1.5：单独处理九游数据（保留渠道列）用于第四步
        # 从第一步和第二步都读取九游数据并合并
        step1_jiuyou = process_step1_jiuyou_data(step1_file)
        step2_jiuyou = process_step2_jiuyou_data(step2_file, max_month_str, max_date)
        
        # 合并第一步和第二步的九游数据
        if len(step1_jiuyou) > 0 and len(step2_jiuyou) > 0:
            step1_jiuyou['数据来源'] = '实际值'
            step2_jiuyou['数据来源'] = '理论值'
            jiuyou_combined = pd.concat([step1_jiuyou, step2_jiuyou], ignore_index=True)
            print(f"✅ 九游数据合并完成：实际值{len(step1_jiuyou)}行 + 理论值{len(step2_jiuyou)}行 = 共{len(jiuyou_combined)}行")
        elif len(step1_jiuyou) > 0:
            jiuyou_combined = step1_jiuyou.copy()
            jiuyou_combined['数据来源'] = '实际值'
            print(f"✅ 九游数据仅包含实际值：{len(jiuyou_combined)}行")
        elif len(step2_jiuyou) > 0:
            jiuyou_combined = step2_jiuyou.copy()
            jiuyou_combined['数据来源'] = '理论值'
            print(f"✅ 九游数据仅包含理论值：{len(jiuyou_combined)}行")
        else:
            jiuyou_combined = pd.DataFrame()
            print("⚠️ 没有九游数据")
        
        # 步骤2：把改写好的入账理论值纵合并进步骤1
        merged_step1_theory = vertical_merge_data(step1_aggregated, result_df, "计提数值")
        
        # 步骤3：按照步骤1的方法聚合入账数值数据
        step1_ruzhangshuzi_aggregated = process_step1_ruzhangshuzi_data(step1_ruzhangshuzi_file)
        
        # 步骤4：把改写好的入账理论值纵合并进步骤3
        # 在合并前删除理论值数据中的指定流水列
        result_df_for_ruzhang = result_df.copy()
        flow_columns_to_drop = ['二级分类流水', '四级游戏名称流水', '二级游戏名称流水']
        existing_flow_columns = [col for col in flow_columns_to_drop if col in result_df_for_ruzhang.columns]
        if existing_flow_columns:
            result_df_for_ruzhang = result_df_for_ruzhang.drop(columns=existing_flow_columns)
            print(f"步骤4：删除理论值中的流水列: {existing_flow_columns}")
        else:
            print("步骤4：理论值数据中未找到需要删除的流水列")
        
        merged_step3_theory = vertical_merge_data(step1_ruzhangshuzi_aggregated, result_df_for_ruzhang, "入账数值")
        
        # 步骤5：输出结果
        print("\n=== 步骤5：保存结果 ===")
        
        # 辅助函数：安全保存parquet（处理混合类型列）
        def safe_to_parquet(df, path):
            df_copy = df.copy()
            # 处理混合类型列和日期列
            mixed_type_columns = ['渠道', 'IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额', '入账月份']
            for col in mixed_type_columns:
                if col in df_copy.columns:
                    df_copy[col] = df_copy[col].astype(str)
            df_copy.to_parquet(path, index=False)
        
        # 保存中间结果（改写后的理论值）
        safe_to_parquet(result_df, output_file_parquet)
        result_df.to_excel(output_file_excel, index=False, engine='openpyxl')
        print(f"✅ 改写后理论值已保存: {output_file_parquet}")
        
        # 保存计提数值合并结果
        print("\n保存计提数值合并结果...")
        safe_to_parquet(merged_step1_theory, output_file_jiti_parquet)
        merged_step1_theory.to_excel(output_file_jiti_excel, index=False, engine='openpyxl')
        print(f"✅ 计提数值合并结果已保存: {output_file_jiti_parquet}")
        
        # 保存九游数据（用于第四步）
        output_file_jiuyou_parquet = os.path.join(output_dir, '月度预测-不递延-第三步-九游数据.parquet')
        output_file_jiuyou_excel = os.path.join(output_dir, '月度预测-不递延-第三步-九游数据.xlsx')
        if len(jiuyou_combined) > 0:
            safe_to_parquet(jiuyou_combined, output_file_jiuyou_parquet)
            jiuyou_combined.to_excel(output_file_jiuyou_excel, index=False, engine='openpyxl')
            print(f"✅ 九游数据已保存: {output_file_jiuyou_parquet} 和 {output_file_jiuyou_excel}（行数: {len(jiuyou_combined)}）")
            if '二级游戏名称' in jiuyou_combined.columns:
                print(f"   九游相关游戏: {sorted([g for g in jiuyou_combined['二级游戏名称'].unique() if pd.notna(g)])}")
        else:
            print('⚠️ 没有九游数据，跳过保存')
        
        # 保存入账数值合并结果
        print("\n保存入账数值合并结果...")
        safe_to_parquet(merged_step3_theory, output_file_ruzhang_parquet)
        merged_step3_theory.to_excel(output_file_ruzhang_excel, index=False, engine='openpyxl')
        print(f"✅ 入账数值合并结果已保存: {output_file_ruzhang_parquet}")
        
        # 输出统计信息
        print("\n=== 最终统计信息 ===")
        print(f"改写后理论值数据行数: {len(result_df)}")
        print(f"计提数值合并结果行数: {len(merged_step1_theory)}")
        print(f"入账数值合并结果行数: {len(merged_step3_theory)}")
        print(f"计提数值合并金额总和: {merged_step1_theory['金额'].sum():,.2f}")
        print(f"入账数值合并金额总和: {merged_step3_theory['金额'].sum():,.2f}")
        
        # 验证ROR是否在最终输出中
        print("\n=== 验证ROR数据 ===")
        if '二级游戏名称' in merged_step1_theory.columns:
            ror_in_jiti = merged_step1_theory[merged_step1_theory['二级游戏名称'].str.contains('ROR', na=False)]
            print(f"计提数值合并中ROR行数: {len(ror_in_jiti)}")
            if len(ror_in_jiti) > 0:
                print(f"  ROR游戏名称: {ror_in_jiti['二级游戏名称'].unique()}")
                print(f"  ROR科目: {ror_in_jiti['入账科目'].unique()}")
        
        if '二级游戏名称' in merged_step3_theory.columns:
            ror_in_ruzhang = merged_step3_theory[merged_step3_theory['二级游戏名称'].str.contains('ROR', na=False)]
            print(f"入账数值合并中ROR行数: {len(ror_in_ruzhang)}")
            if len(ror_in_ruzhang) > 0:
                print(f"  ROR游戏名称: {ror_in_ruzhang['二级游戏名称'].unique()}")
                print(f"  ROR科目: {ror_in_ruzhang['入账科目'].unique()}")
        
        print("\n✅ 所有处理步骤完成！")
        
        return {
            'theory_data': result_df,
            'merged_jiti': merged_step1_theory,
            'merged_ruzhang': merged_step3_theory
        }
        
    except Exception as e:
        print(f"❌ 处理失败: {str(e)}")
        raise

if __name__ == "__main__":
    main()