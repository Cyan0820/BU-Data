import pandas as pd
import os
import duckdb

# 输入输出路径配置
input_source_db = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
input_exchange_rate = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
input_monthly = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第一步-月流水转日流水.parquet'
output_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第二步-跑递延的流水.parquet'

try:
    # 读取数据源 DB，取流水行（排除预测/预算标识）
    con = duckdb.connect(input_source_db, read_only=True)
    df_source = con.execute(
        "SELECT * FROM data WHERE 考核科目 = '流水' AND 数据源标识 NOT IN ('FY26预测', 'FY27预算', 'FY27预测')"
    ).df()
    con.close()
    df_source = df_source.rename(columns={'考核科目': '指标'})
    print(f'DB 数据源（流水）: {len(df_source):,} 行，币种分布：{df_source["币种"].value_counts().to_dict()}')

    # 读取汇率表，按月匹配，将美元转换为人民币
    df_rate = pd.read_excel(input_exchange_rate)
    df_rate['月份'] = pd.to_datetime(df_rate['月份']).dt.to_period('M')
    df_source['_月份'] = pd.to_datetime(df_source['日期']).dt.to_period('M')
    df_rate = df_rate.rename(columns={'月份': '_汇率月份'})
    df_source = df_source.merge(df_rate[['_汇率月份', '美元汇率']], left_on='_月份', right_on='_汇率月份', how='left')
    df_source.drop(columns=['_月份', '_汇率月份'], inplace=True)

    usd_mask = df_source['币种'] == '美元'
    df_source.loc[usd_mask, '数值'] = df_source.loc[usd_mask, '数值'] * df_source.loc[usd_mask, '美元汇率']
    df_source.drop(columns=['美元汇率'], inplace=True)

    # 统一币种标签为 CNY
    df_source['币种'] = 'CNY'
    print(f'汇率转换完成，统一为 CNY，共 {len(df_source):,} 行')
    
    # 步骤2-3：筛选流水指标并删除列
    filtered = df_source[
        (df_source['指标'] == '流水')
    ].drop(columns=['平台', '渠道', '年份', '月份', '季度'], errors='ignore')

    # 步骤2-4：按项目名称和日期维度聚合数值
    filtered = filtered.groupby(
        ['三级游戏名称','地区', '日期', '币种'], 
        as_index=False,
        observed=True  # 显式指定observed参数以消除FutureWarning
    )['数值'].sum()

    # 新增数据类型列标识实际数
    filtered['数据类型'] = '实际数'

    # 读取handle-mapping表中的递延使用sheet
    mapping_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
    mapping_df = pd.read_excel(mapping_path, sheet_name='递延使用')
    
    # 删除汇率相关处理，保留原始币种
    
    # 处理特殊的地区映射逻辑
    def apply_mapping(row, mapping_df):
        game_name = row['三级游戏名称']
        region = row['地区']
        
        # 处理特殊游戏的地区映射
        if game_name in ['M2G港台', 'StarG港台']:
            if region == 'TW':
                # 对于TW地区，使用台湾版本的映射
                mapping_row = mapping_df[
                    (mapping_df['三级游戏名称'] == game_name) & 
                    (mapping_df['地区'].str.contains('TW', na=False))
                ].iloc[0] if len(mapping_df[
                    (mapping_df['三级游戏名称'] == game_name) & 
                    (mapping_df['地区'].str.contains('TW', na=False))
                ]) > 0 else None
            else:
                # 对于非TW地区，使用港澳版本的映射
                mapping_row = mapping_df[
                    (mapping_df['三级游戏名称'] == game_name) & 
                    (~mapping_df['地区'].str.contains('TW', na=False))
                ].iloc[0] if len(mapping_df[
                    (mapping_df['三级游戏名称'] == game_name) & 
                    (~mapping_df['地区'].str.contains('TW', na=False))
                ]) > 0 else None
        else:
            # 对于其他游戏，直接匹配三级游戏名称
            mapping_row = mapping_df[
                mapping_df['三级游戏名称'] == game_name
            ].iloc[0] if len(mapping_df[
                mapping_df['三级游戏名称'] == game_name
            ]) > 0 else None
        
        if mapping_row is not None:
            return pd.Series({
                '四级游戏名称': mapping_row['四级游戏名称'],
                '是否递延': mapping_row['是否递延'],
                '二级游戏名称': mapping_row['二级游戏名称']
            })
        else:
            return pd.Series({
                '四级游戏名称': None,
                '是否递延': None,
                '二级游戏名称': None
            })
    
    # 应用映射逻辑
    mapping_result = filtered.apply(lambda row: apply_mapping(row, mapping_df), axis=1)
    filtered['四级游戏名称'] = mapping_result['四级游戏名称']
    filtered['是否递延'] = mapping_result['是否递延']
    filtered['二级游戏名称'] = mapping_result['二级游戏名称']
    
    # 筛选最近30天数据并导出到桌面Excel
    recent_days = 60
    cutoff_date = pd.Timestamp.now() - pd.Timedelta(days=recent_days)
    recent_data = filtered[filtered['日期'] >= cutoff_date]
    
    # 在输出前进行聚合，保留所有列名只聚合数值列
    recent_data = recent_data.groupby(
        ['三级游戏名称','二级游戏名称','四级游戏名称','是否递延', '日期', '数据类型', '币种'], 
        as_index=False
    )['数值'].sum()
    
    # 选择所需列：四级游戏名称、日期、是否递延
    output_columns = ['三级游戏名称','二级游戏名称','四级游戏名称','是否递延', '日期', '数据类型', '币种', '数值']
    result = recent_data[output_columns]
    # 同时导出到桌面和 recent_output_path
    desktop_path = '/Users/yuqingchen/Desktop/最近30天原始流水.xlsx'
    result.to_excel(desktop_path, index=False)
    print(f'✅最近30天数据已导出至桌面: {desktop_path}')
    # 输出到 output_path 的同目录下，文件名为最近30天原始流水.xlsx
    output_dir = os.path.dirname(output_path)
    output_excel_path = os.path.join(output_dir, '最近30天原始流水.xlsx')
    result.to_excel(output_excel_path, index=False)
    print(f'✅最近30天数据已导出至: {output_excel_path}')
    
    # 读取月流水转日流水数据
    df_monthly = pd.read_parquet(input_monthly)
    
    # 从mapping表中按四级游戏名称匹配是否递延
    def match_deferred(row, mapping_df):
        if pd.isna(row['四级游戏名称']):
            return None
        matches = mapping_df[mapping_df['四级游戏名称'] == row['四级游戏名称']]
        if len(matches) > 0:
            return matches.iloc[0]['是否递延']
        return None

    # 应用匹配逻辑到月度数据
    df_monthly['是否递延'] = df_monthly.apply(lambda row: match_deferred(row, mapping_df), axis=1)
    
    # 步骤4：获取前59天阈值日期和月流水最小日期
    # 只考虑需要递延的游戏
    df_monthly_deferred = df_monthly[df_monthly['是否递延'] != '否']
    min_date = df_monthly_deferred['日期'].min() - pd.Timedelta(days=59)
    max_date = df_monthly_deferred['日期'].min()
    print(f'日期筛选下限（仅考虑递延游戏）: {min_date}')
    print(f'日期筛选上限（仅考虑递延游戏）: {max_date}')

    # 步骤5：筛选源数据
    filtered = filtered[
        (filtered['日期'] >= min_date) & 
        (filtered['日期'] < max_date)
    ]

    # 重命名考核科目列为入账科目
    filtered = filtered.rename(columns={'指标': '入账科目'})
    
    # 步骤6：合并数据集
    merged = pd.concat([filtered, df_monthly], ignore_index=True)
    
    # 数据验证
    print('合并后数据量:', len(merged))
    print('日期范围:', merged['日期'].min(), '至', merged['日期'].max())
    
    # 最终聚合：按币种和其他维度进行聚合
    # 使用dropna=False确保包含空值的行也被保留
    merged = merged.groupby(
        ['三级游戏名称', '二级游戏名称', '四级游戏名称', '是否递延', '日期', '数据类型', '币种'], 
        as_index=False, dropna=False
    )['数值'].sum()
    
    # 保存结果
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    merged.to_parquet(output_path)
    print(f'✅处理完成，结果已保存至: {output_path}')

    # 生成Excel备份
    excel_path = output_path.replace('.parquet', '.xlsx')
    merged.to_excel(excel_path, index=False)
    print(f'✅Excel文件已生成: {excel_path}')

except Exception as e:
    print(f'处理失败: {str(e)}')
    raise