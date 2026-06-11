import pandas as pd
import os
import logging

# 配置日志
log_file = '/tmp/ip_cost_debug.log'
logging.basicConfig(filename=log_file, level=logging.INFO, 
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    filemode='w')

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-CP成本率.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第四步-CP成本.xlsx'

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
        raise FileNotFoundError(f'CP成本率文件不存在: {input_file}')
    
    # 生成mapping列
    ip_cost_sheets = pd.read_excel(input_file, sheet_name=None, engine='openpyxl')
    ip_merged = []
    for sheet_name, df in ip_cost_sheets.items():
        # 确保列名存在
        if '三级游戏名称' not in df.columns or '年份' not in df.columns or '月份' not in df.columns:
            logging.warning(f'警告: Sheet {sheet_name} 缺少必要的列，跳过处理')
            logging.warning(f'现有列: {df.columns.tolist()}')
            continue
            
        # 打印调试信息
        logging.info(f'处理 Sheet {sheet_name}, 行数: {len(df)}')
        logging.info(f'前5行数据:\n{df.head()}')
        
        # 转换数据类型
        df['三级游戏名称'] = df['三级游戏名称'].astype(str)
        df['年份'] = df['年份'].astype(str)
        df['月份'] = df['月份'].astype(str)
        
        df['mapping'] = df.apply(lambda x: '|'.join([
            str(x['三级游戏名称']).strip(),
            str(x['年份']).strip(),
            str(x['月份']).strip()
        ]), axis=1)
        ip_merged.append(df)
    
    if not ip_merged:
        raise ValueError('没有有效的CP成本率数据可处理')
        
    ip_cost_df = pd.concat(ip_merged, ignore_index=True)
    logging.info(f'CP成本率数据合并后行数: {len(ip_cost_df)}')
    logging.info(f'CP成本率数据前5行mapping值:\n{ip_cost_df["mapping"].head()}')

    # 读取并处理第一步数据源
    input_data_source = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第一步-项目损益表数据源.parquet'
    if not os.path.exists(input_data_source):
        raise FileNotFoundError(f'数据源文件不存在: {input_data_source}')
    
    df_source = pd.read_parquet(input_data_source)
    logging.info(f'数据源总行数: {len(df_source)}')
    
    df_filtered = df_source[df_source['指标'] == '流水']
    logging.info(f'流水数据行数: {len(df_filtered)}')
    
    # 创建一个副本而不是视图
    df_filtered = df_filtered.copy()

    # 检查数据类型
    logging.info(f'流水数据中年年份的数据类型: {df_filtered["年份"].dtype}')
    logging.info(f'流水数据中月份的数据类型: {df_filtered["月份"].dtype}')
    logging.info(f'IP成本率数据中年年份的数据类型: {ip_cost_df["年份"].dtype}')
    logging.info(f'IP成本率数据中月份的数据类型: {ip_cost_df["月份"].dtype}')

    # 转换数据类型 - 确保年份和月份都是字符串类型
    df_filtered['三级游戏名称'] = df_filtered['三级游戏名称'].astype(str)
    # 处理年份：先转为float，然后处理NaN值，再转为int和str
    df_filtered['年份'] = pd.to_numeric(df_filtered['年份'], errors='coerce')
    df_filtered = df_filtered.dropna(subset=['年份'])  # 删除年份为NaN的行
    df_filtered['年份'] = df_filtered['年份'].astype(int).astype(str)
    df_filtered['月份'] = df_filtered['月份'].astype(str)
    
    ip_cost_df['三级游戏名称'] = ip_cost_df['三级游戏名称'].astype(str)
    # 处理年份：先转为float，然后处理NaN值，再转为int和str
    ip_cost_df['年份'] = pd.to_numeric(ip_cost_df['年份'], errors='coerce')
    ip_cost_df = ip_cost_df.dropna(subset=['年份'])  # 删除年份为NaN的行
    ip_cost_df['年份'] = ip_cost_df['年份'].astype(int).astype(str)
    ip_cost_df['月份'] = ip_cost_df['月份'].astype(str)
    
    # 确保月份格式统一（两位数字格式）
    ip_cost_df['月份'] = ip_cost_df['月份'].apply(lambda x: x.zfill(2) if x.isdigit() else x)
    df_filtered['月份'] = df_filtered['月份'].apply(lambda x: x.zfill(2) if x.isdigit() else x)
    
    # 打印一些样本数据进行检查
    logging.info(f'CP成本率数据样本:')
    for idx, row in ip_cost_df.head().iterrows():
        logging.info(f"游戏: {row['三级游戏名称']}, 年份: {row['年份']}, 月份: {row['月份']}")
    
    logging.info(f'流水数据样本:')
    for idx, row in df_filtered.head().iterrows():
        logging.info(f"游戏: {row['三级游戏名称']}, 年份: {row['年份']}, 月份: {row['月份']}")
    
    logging.info(f'格式化后CP成本率数据前5行月份值:\n{ip_cost_df["月份"].head()}')
    logging.info(f'格式化后流水数据前5行月份值:\n{df_filtered["月份"].head()}')

    # 使用 loc 来安全地设置值
    df_filtered.loc[:, 'mapping'] = df_filtered.apply(lambda x: '|'.join([
        str(x[col]).strip() for col in ['三级游戏名称', '年份', '月份']
    ]), axis=1)
    
    # 重新生成IP成本率数据的mapping列
    ip_cost_df.loc[:, 'mapping'] = ip_cost_df.apply(lambda x: '|'.join([
        str(x['三级游戏名称']).strip(),
        str(x['年份']).strip(),
        str(x['月份']).strip()
    ]), axis=1)
    
    logging.info(f'流水数据前5行mapping值:\n{df_filtered["mapping"].head()}')
    logging.info(f'CP成本率数据前5行mapping值:\n{ip_cost_df["mapping"].head()}')
    
    # 检查匹配情况
    ip_mappings = set(ip_cost_df['mapping'])
    source_mappings = set(df_filtered['mapping'])
    common_mappings = ip_mappings & source_mappings
    
    logging.info(f'CP成本率数据中的mapping数量: {len(ip_mappings)}')
    logging.info(f'流水数据中的mapping数量: {len(source_mappings)}')
    logging.info(f'共同的mapping数量: {len(common_mappings)}')
    logging.info(f'共同的mapping值: {common_mappings}')
    
    # 使用内连接，只保留有CP成本率的数据
    df_merged = pd.merge(df_filtered, 
                           ip_cost_df[['mapping', 'CP分成1-分成比例','CP分成2-分成比例']],
                           on='mapping',
                           how='inner')
    
    logging.info(f'内连接后的数据行数: {len(df_merged)}')
    logging.info(f'内连接后有CP分成1-分成比例的行数: {df_merged["CP分成1-分成比例"].notna().sum()}')
    
    # Merge后去重：删除完全重复的行
    original_merged_count = len(df_merged)
    df_merged = df_merged.drop_duplicates(keep='first')
    if len(df_merged) < original_merged_count:
        removed_count = original_merged_count - len(df_merged)
        logging.info(f'Merge后去重: 从 {original_merged_count} 行减少到 {len(df_merged)} 行（删除了 {removed_count} 个完全重复的行）')
        print(f'⚠️ Merge后发现完全重复的行，已去重: 删除 {removed_count} 行')
    logging.info(f'去重后的数据行数: {len(df_merged)}')
    
    # 如果左连接后仍然没有匹配的数据，尝试更宽松的匹配方式
    if df_merged["CP分成1-分成比例"].notna().sum() == 0:
        logging.info("尝试仅使用游戏名称进行匹配")
        # 创建仅基于游戏名称的mapping
        df_filtered['game_mapping'] = df_filtered['三级游戏名称'].str.strip()
        ip_cost_df['game_mapping'] = ip_cost_df['三级游戏名称'].str.strip()
        
        # 检查游戏名称匹配情况
        game_mappings_ip = set(ip_cost_df['game_mapping'])
        game_mappings_source = set(df_filtered['game_mapping'])
        common_games = game_mappings_ip & game_mappings_source
        
        logging.info(f'CP成本率数据中的游戏数量: {len(game_mappings_ip)}')
        logging.info(f'流水数据中的游戏数量: {len(game_mappings_source)}')
        logging.info(f'共同的游戏数量: {len(common_games)}')
        logging.info(f'共同的游戏: {common_games}')
        
        # 使用游戏名称进行内连接
        df_merged = pd.merge(df_filtered, 
                              ip_cost_df[['game_mapping', 'CP分成1-分成比例','CP分成2-分成比例']],
                              on='game_mapping',
                              how='inner')
        
        logging.info(f'基于游戏名称内连接后的数据行数: {len(df_merged)}')
        logging.info(f'基于游戏名称内连接后有CP分成1-分成比例的行数: {df_merged["CP分成1-分成比例"].notna().sum()}')
        
        # Merge后去重
        original_count = len(df_merged)
        df_merged = df_merged.drop_duplicates(keep='first')
        if len(df_merged) < original_count:
            logging.info(f'Merge后去重: 删除了 {original_count - len(df_merged)} 个重复行')
            print(f'⚠️ Merge后去重: 删除 {original_count - len(df_merged)} 行')
        
        # 如果基于游戏名称的匹配仍然没有结果，尝试更灵活的匹配方式
        if df_merged["CP分成1-分成比例"].notna().sum() == 0:
            logging.info("尝试更灵活的匹配方式 - 使用游戏名称和年份")
            # 创建基于游戏名称和年份的mapping
            df_filtered['game_year_mapping'] = df_filtered.apply(lambda x: f"{x['三级游戏名称']}|{x['年份']}", axis=1)
            ip_cost_df['game_year_mapping'] = ip_cost_df.apply(lambda x: f"{x['三级游戏名称']}|{x['年份']}", axis=1)
            
            # 检查游戏名称和年份匹配情况
            game_year_mappings_ip = set(ip_cost_df['game_year_mapping'])
            game_year_mappings_source = set(df_filtered['game_year_mapping'])
            common_game_years = game_year_mappings_ip & game_year_mappings_source
            
            logging.info(f'CP成本率数据中的游戏年份组合数量: {len(game_year_mappings_ip)}')
            logging.info(f'流水数据中的游戏年份组合数量: {len(game_year_mappings_source)}')
            logging.info(f'共同的游戏年份组合数量: {len(common_game_years)}')
            logging.info(f'共同的游戏年份组合: {common_game_years}')
            
            # 使用游戏名称和年份进行内连接
            df_merged = pd.merge(df_filtered, 
                                  ip_cost_df[['game_year_mapping', 'CP分成1-分成比例','CP分成2-分成比例']],
                                  on='game_year_mapping',
                                  how='inner')
            
            logging.info(f'基于游戏名称和年份内连接后的数据行数: {len(df_merged)}')
            logging.info(f'基于游戏名称和年份内连接后有CP分成1-分成比例的行数: {df_merged["CP分成1-分成比例"].notna().sum()}')
            
            # Merge后去重
            original_count = len(df_merged)
            df_merged = df_merged.drop_duplicates(keep='first')
            if len(df_merged) < original_count:
                logging.info(f'Merge后去重: 删除了 {original_count - len(df_merged)} 个重复行')
                print(f'⚠️ Merge后去重: 删除 {original_count - len(df_merged)} 行')
    
    # 使用合并后的数据框
    df_filtered = df_merged.copy()  # 使用copy()确保创建新的DataFrame而不是视图
    
    # 添加分成金额计算列
    df_filtered['CP分成1-分成金额'] = df_filtered['数值'] * df_filtered['CP分成1-分成比例']
    df_filtered['CP分成2-分成金额'] = df_filtered['数值'] * df_filtered['CP分成2-分成比例']
    
    # 新增CP成本字段
    df_filtered['CP成本'] = df_filtered['CP分成1-分成金额'].fillna(0) + df_filtered['CP分成2-分成金额'].fillna(0)
    
    # 仅保留最终处理结果
    columns_to_drop = [col for col in df_filtered.columns if col in ['mapping', 'game_mapping', 'game_year_mapping']]
    if columns_to_drop:
        df_filtered = df_filtered.drop(columns=columns_to_drop)
    
    final_df = df_filtered
    
    # 检查最终数据
    logging.info(f'最终数据行数: {len(final_df)}')
    logging.info(f'最终数据中有CP成本的行数: {final_df["CP成本"].notna().sum()}')
    logging.info(f'最终数据中CP成本的总和: {final_df["CP成本"].sum()}')
    
    # 确保最终数据不为空
    if len(final_df) == 0:
        logging.error("错误：最终数据为空，无法保存")
        raise ValueError("最终数据为空，无法保存")

    # 输出合并结果
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    
    # 先保存Parquet格式，避免Excel保存超时问题
    parquet_output = output_file.replace('.xlsx', '.parquet')
    # 确保渠道列类型统一
    if '渠道' in final_df.columns:
        final_df['渠道'] = final_df['渠道'].astype(str)
    
    # 保存前再次检查数据
    if len(final_df) > 0:
        # 使用优化的保存工具
        try:
            import sys
            sys.path.append('/Users/yuqingchen/Desktop/LX系统化/优化工具')
            from parquet_optimizer import ParquetOptimizer
            
            optimizer = ParquetOptimizer(max_retries=5, base_timeout=30)
            
            # 保存Parquet文件
            parquet_success = optimizer.save_parquet_with_retry(final_df, parquet_output)
            if parquet_success:
                parquet_msg = f'✅Parquet文件已保存至: {parquet_output}'
                logging.info(parquet_msg)
                print(parquet_msg)
            else:
                logging.error('❌ Parquet文件保存失败')
                print('❌ Parquet文件保存失败')
            
            # 保存Excel文件
            excel_success = optimizer.save_excel_with_retry(final_df, output_file)
            if excel_success:
                excel_msg = f'✅Excel文件已成功保存至: {output_file}'
                logging.info(excel_msg)
                print(excel_msg)
            else:
                error_msg = f'⚠️Excel文件保存失败，但Parquet文件已保存'
                logging.warning(error_msg)
                print(error_msg)
                
        except ImportError:
            # 如果优化工具不可用，回退到原始方法
            final_df.to_parquet(parquet_output, engine='pyarrow')
            parquet_msg = f'✅Parquet文件已保存至: {parquet_output}'
            logging.info(parquet_msg)
            print(parquet_msg)
            
            try:
                # 尝试保存Excel文件
                final_df.to_excel(output_file, index=False)
                excel_msg = f'✅Excel文件已成功保存至: {output_file}'
                logging.info(excel_msg)
                print(excel_msg)
            except Exception as e:
                error_msg = f'⚠️Excel文件保存失败，但Parquet文件已保存: {str(e)}'
                logging.warning(error_msg)
                print(error_msg)
    else:
        error_msg = "❌错误：最终数据为空，无法保存文件"
        logging.error(error_msg)
        print(error_msg)
    
    print(f'处理完成，详细日志请查看: {log_file}')

except Exception as e:
    error_msg = f'❌处理过程中发生错误: {str(e)}'
    logging.error(error_msg)
    import traceback
    logging.error(traceback.format_exc())
    print(error_msg)
    print(f'详细日志请查看: {log_file}')