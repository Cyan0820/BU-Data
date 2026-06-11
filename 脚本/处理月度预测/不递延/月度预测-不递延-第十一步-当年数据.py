import pandas as pd
import os

def main():
    # 输入输出路径配置
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    
    # 输入文件路径
    step1_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第三步-入账数值合并.parquet')
    fixed_cost_file = os.path.join(base_dir, '输出中间数据', '月数据', '不递延固定', '月数据-第四步-固定成本筛选（考核）-CNY.parquet')
    step8_file = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延', '月度预测-不递延-第十步-预测数据合并.parquet')
    fiscal_year_file = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-财年.xlsx')
    mapping_file = os.path.join(base_dir, '输入', 'handle', '初始参数', 'handle-mapping表.xlsx')
    
    # 输出文件路径
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_file = os.path.join(output_dir, '月度预测-不递延-第十一步-当年数据.xlsx')
    
    try:
        # 检查输入文件是否存在
        if not os.path.exists(step1_file):
            raise FileNotFoundError(f'第一步计提数值文件不存在: {step1_file}')
        if not os.path.exists(fixed_cost_file):
            raise FileNotFoundError(f'固定成本筛选文件不存在: {fixed_cost_file}')
        if not os.path.exists(step8_file):
            raise FileNotFoundError(f'第八步预测数据合并文件不存在: {step8_file}')
        if not os.path.exists(fiscal_year_file):
            raise FileNotFoundError(f'财年文件不存在: {fiscal_year_file}')
        if not os.path.exists(mapping_file):
            raise FileNotFoundError(f'映射文件不存在: {mapping_file}')
        
        print("正在读取第一步计提数值数据...")
        # 1. 读取月度预测-不递延-第一步-全部数值.parquet
        df_step1 = pd.read_parquet(step1_file)
        
        # 将parquet中转换为字符串的列转换回数字类型（如果需要）
        numeric_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
        for col in numeric_columns:
            if col in df_step1.columns:
                df_step1[col] = pd.to_numeric(df_step1[col], errors='coerce')
        
        # 2. 保留指定列并聚合金额列
        required_cols = ['一级游戏名称','二级游戏名称','三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '入账月份']
        
        # 检查必要列是否存在
        missing_cols = [col for col in required_cols if col not in df_step1.columns]
        if missing_cols:
            raise ValueError(f'第一步数据缺少必要列: {missing_cols}')
        
        # 聚合数据
        df_step1_agg = df_step1.groupby(required_cols)['金额'].sum().reset_index()
        
        # 重命名列以便后续处理
        df_step1_agg = df_step1_agg.rename(columns={'入账月份': '月份'})
        print(f"第一步数据聚合后共 {len(df_step1_agg)} 行")
        
        # 3. 读取财年数据并匹配财年
        print("正在读取财年数据...")
        fiscal_df = pd.read_excel(fiscal_year_file, parse_dates=['起始日期', '结束日期'])
        
        # 处理月份格式，确保为日期类型
        def parse_month(month_str):
            try:
                if pd.isna(month_str):
                    return pd.NaT
                
                # 如果已经是日期类型
                if isinstance(month_str, pd.Timestamp):
                    return month_str
                
                # 处理字符串格式
                month_str = str(month_str).strip()
                
                # 处理"YYYY年MM月"格式
                if '年' in month_str and '月' in month_str:
                    year = int(month_str.split('年')[0])
                    month = int(month_str.split('年')[1].replace('月', ''))
                    return pd.Timestamp(year=year, month=month, day=1)
                
                # 尝试直接转换
                return pd.to_datetime(month_str, errors='coerce')
            except:
                return pd.NaT
        
        df_step1_agg['月份'] = df_step1_agg['月份'].apply(parse_month)
        df_step1_agg = df_step1_agg.dropna(subset=['月份'])
        
        # 匹配财年信息
        df_step1_agg = pd.merge_asof(
            df_step1_agg.sort_values('月份'),
            fiscal_df.sort_values('起始日期'),
            left_on='月份',
            right_on='起始日期',
            direction='backward'
        )
        
        # 删除临时财年列
        df_step1_agg = df_step1_agg.drop(columns=['起始日期', '结束日期'], errors='ignore')
        
        # 4. 保留最新财年的值
        if '财年' in df_step1_agg.columns:
            latest_fiscal_year = df_step1_agg['财年'].max()
            df_step1_final = df_step1_agg[df_step1_agg['财年'] == latest_fiscal_year].copy()
            print(f"保留最新财年 {latest_fiscal_year} 的数据，共 {len(df_step1_final)} 行")
        else:
            df_step1_final = df_step1_agg.copy()
            print("未找到财年列，保留所有数据")
        
        print("正在读取固定成本数据...")
        # 5. 读取月数据-第二步-固定成本筛选（考核）.parquet
        df_fixed_cost = pd.read_parquet(fixed_cost_file)
        
        # 6. 只保留固定成本中最新财年的值，币种只保留为CNY的值
        if '财年' in df_fixed_cost.columns:
            latest_fiscal_year_fixed = df_fixed_cost['财年'].max()
            df_fixed_cost = df_fixed_cost[
                (df_fixed_cost['财年'] == latest_fiscal_year_fixed) & 
                (df_fixed_cost['币种'] == 'CNY')
            ].copy()
            print(f"固定成本数据保留最新财年 {latest_fiscal_year_fixed} 且币种为CNY的数据，共 {len(df_fixed_cost)} 行")
        else:
            df_fixed_cost = df_fixed_cost[df_fixed_cost['币种'] == 'CNY'].copy()
            print(f"固定成本数据保留币种为CNY的数据，共 {len(df_fixed_cost)} 行")
        
        # 7. 固定成本中只保留指定列并重命名
        fixed_cost_required_cols = ['数值', '考核科目', '四级游戏名称', '三级游戏名称', '二级游戏名称', '月份', '财年']
        
        # 检查固定成本数据的必要列
        missing_fixed_cols = [col for col in fixed_cost_required_cols if col not in df_fixed_cost.columns]
        if missing_fixed_cols:
            raise ValueError(f'固定成本数据缺少必要列: {missing_fixed_cols}')
        
        df_fixed_cost_processed = df_fixed_cost[fixed_cost_required_cols].copy()
        
        # 删除考核科目中的发行人力和研发成本行
        df_fixed_cost_processed = df_fixed_cost_processed[~df_fixed_cost_processed['考核科目'].isin(['发行人力', '研发成本'])]
        print(f"已删除考核科目中的发行人力和研发成本行，剩余 {len(df_fixed_cost_processed)} 行")
        
        # 重命名列
        df_fixed_cost_processed = df_fixed_cost_processed.rename(columns={
            '月份': '入账月份',
            '考核科目': '入账科目二级分类',
            '数值': '金额'
        })
        
        # 新增入账科目列，列值=入账科目二级分类
        df_fixed_cost_processed['入账科目'] = df_fixed_cost_processed['入账科目二级分类']
        
        # 对于入账科目二级分类为买量成本或营销费用的，入账科目值改为市场投入
        mask = df_fixed_cost_processed['入账科目二级分类'].isin(['买量成本', '营销费用'])
        df_fixed_cost_processed.loc[mask, '入账科目'] = '市场投入'
        
        print(f"固定成本数据处理完成，共 {len(df_fixed_cost_processed)} 行")
        
        print("正在读取第八步预测数据...")
        # 8. 读取月度预测-不递延-第八步-预测数据合并.parquet
        df_step8 = pd.read_parquet(step8_file)
        
        # 将parquet中转换为字符串的列转换回数字类型（如果需要）
        for col in numeric_columns:
            if col in df_step8.columns:
                df_step8[col] = pd.to_numeric(df_step8[col], errors='coerce')
        
        # 检查第八步数据的必要列
        step8_required_cols = ['二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '月份']
        
        # 处理第八步数据的月份格式
        if '月份' in df_step8.columns:
            df_step8['月份'] = df_step8['月份'].apply(parse_month)
            df_step8 = df_step8.dropna(subset=['月份'])
        
        # 为第八步数据匹配财年信息
        df_step8 = pd.merge_asof(
            df_step8.sort_values('月份'),
            fiscal_df.sort_values('起始日期'),
            left_on='月份',
            right_on='起始日期',
            direction='backward'
        )
        
        # 删除临时财年列
        df_step8 = df_step8.drop(columns=['起始日期', '结束日期'], errors='ignore')
        
        # 保留第八步数据的所有财年
        df_step8_final = df_step8.copy()
        if '财年' in df_step8.columns:
            fiscal_years_step8 = df_step8['财年'].unique()
            print(f"第八步数据保留所有财年，包含财年: {sorted(fiscal_years_step8)}，共 {len(df_step8_final)} 行")
        else:
            print("第八步数据未找到财年列，保留所有数据")
        
        print(f"第八步数据处理完成，共 {len(df_step8_final)} 行")
        
        # 9. 合并三者数据
        print("正在合并数据...")
        
        # 确保三个数据框有相同的列结构
        final_columns = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类', '月份', '金额', '财年']
        
        # 重命名第一步数据的月份列
        if '月份' in df_step1_final.columns:
            df_step1_final = df_step1_final.rename(columns={'月份': '入账月份'})
        
        # 调整列名以匹配
        df_step1_final = df_step1_final.rename(columns={'入账月份': '月份'})
        df_fixed_cost_processed = df_fixed_cost_processed.rename(columns={'入账月份': '月份'})
        
        # 确保第八步数据有金额列
        if '金额' not in df_step8_final.columns and '数值' in df_step8_final.columns:
            df_step8_final = df_step8_final.rename(columns={'数值': '金额'})
        
        # 确保所有数据框都有财年列
        if '财年' not in df_step1_final.columns:
            df_step1_final['财年'] = latest_fiscal_year if 'latest_fiscal_year' in locals() else None
        if '财年' not in df_step8_final.columns:
            df_step8_final['财年'] = None
        
        # 为固定成本和第八步数据添加一级游戏名称列（如果不存在）
        if '一级游戏名称' not in df_fixed_cost_processed.columns:
            df_fixed_cost_processed['一级游戏名称'] = None
        if '一级游戏名称' not in df_step8_final.columns:
            df_step8_final['一级游戏名称'] = None
        
        # 确保所有数据框都有必要的列
        for col in final_columns:
            if col not in df_step1_final.columns:
                df_step1_final[col] = None
            if col not in df_fixed_cost_processed.columns:
                df_fixed_cost_processed[col] = None
            if col not in df_step8_final.columns:
                df_step8_final[col] = None
        
        # 选择最终列
        df_step1_final = df_step1_final[final_columns]
        df_fixed_cost_processed = df_fixed_cost_processed[final_columns]
        df_step8_final = df_step8_final[final_columns]
        
        # 合并三个数据集
        merged_df = pd.concat([df_step1_final, df_fixed_cost_processed, df_step8_final], ignore_index=True)
        
        print(f"数据合并完成，总共 {len(merged_df)} 行")
        print(f"其中第一步数据: {len(df_step1_final)} 行")
        print(f"固定成本数据: {len(df_fixed_cost_processed)} 行")
        print(f"第八步数据: {len(df_step8_final)} 行")
        
        # 读取映射表并匹配是否国服
        print("正在读取映射表...")
        mapping_df = pd.read_excel(mapping_file, sheet_name='日报表')
        
        # 匹配是否国服
        print("正在匹配是否国服标识...")
        merged_df = pd.merge(
            merged_df,
            mapping_df[['三级游戏名称', '是否国服', '游戏类型']],
            on='三级游戏名称',
            how='left'
        )
        
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
        
        # 保存结果
        merged_df.to_excel(output_file, index=False)
        print(f'✅ Excel文件已保存至: {output_file}')
        
        # 同时保存为Parquet格式
        parquet_output = output_file.replace('.xlsx', '.parquet')
        
        # 处理混合类型列以安全保存parquet
        merged_df_parquet = merged_df.copy()
        mixed_type_columns = ['渠道', 'IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
        for col in mixed_type_columns:
            if col in merged_df_parquet.columns:
                merged_df_parquet[col] = merged_df_parquet[col].astype(str)
        
        merged_df_parquet.to_parquet(parquet_output, engine='pyarrow')
        print(f'✅ Parquet文件已保存至: {parquet_output}')
        
    except Exception as e:
        print(f'数据处理过程中发生错误: {str(e)}')
        raise

if __name__ == "__main__":
    main()