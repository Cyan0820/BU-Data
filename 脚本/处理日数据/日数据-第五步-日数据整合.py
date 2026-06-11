import pandas as pd
import os
from tqdm import tqdm
import time
import pyarrow as pa
import pyarrow.parquet as pq
from datetime import datetime, timedelta

# 输入输出路径配置
input_files = {
    'step1': '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第一步-项目损益表数据源.parquet',
    'step3': '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第三步-收入及渠道成本.parquet',
    'step4': '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第四步-IP成本.parquet',
    'step2': '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第四步-CP成本.parquet',
    'mapping': '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
}
# 移除Excel输出路径，只保留Parquet输出
parquet_output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-合并处理结果.parquet'
# 修改：分批保存Excel输出路径
excel_output_file_part1 = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-最近1-16天数据.xlsx'
excel_output_file_part2 = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第五步-最近17-31天数据.xlsx'

# 设置超时重试函数
def retry_operation(operation, max_retries=3, timeout=60):
    for attempt in range(max_retries):
        try:
            return operation()
        except Exception as e:
            if 'timed out' in str(e).lower() and attempt < max_retries - 1:
                print(f"操作超时，正在进行第{attempt+1}次重试...")
                time.sleep(2)  # 短暂等待后重试
            else:
                raise

try:
    print("开始数据整合处理...")
    # 设置总进度条
    with tqdm(total=15, desc="数据处理进度") as pbar:  # 增加1个步骤
        # 文件存在性校验
        for step, path in input_files.items():
            if not os.path.exists(path):
                raise FileNotFoundError(f'{step}文件不存在: {path}')
        pbar.update(1)

        # 读取所有数据源
        dfs = {}
        for step, path in input_files.items():
            if not os.path.exists(path):
                raise FileNotFoundError(f'{step}文件不存在: {path}')
            
            if step == 'mapping':
                try:
                    # 使用重试机制读取Excel文件，指定日报表sheet
                    dfs[step] = retry_operation(lambda: pd.read_excel(path, sheet_name='日报表', usecols=['三级游戏名称','二级游戏名称','一级游戏名称'], engine='openpyxl'))
                    if '三级游戏名称' not in dfs[step].columns:
                        raise ValueError("mapping表缺少必需的列: '三级游戏名称'")
                    if '二级游戏名称' not in dfs[step].columns:
                        dfs[step]['二级游戏名称'] = dfs[step]['三级游戏名称']
                        print(f'警告: mapping表缺少二级游戏名称列，已使用三级游戏名称作为默认值')
                    if '一级游戏名称' not in dfs[step].columns:
                        dfs[step]['一级游戏名称'] = dfs[step]['三级游戏名称']
                        print(f'警告: mapping表缺少一级游戏名称列，已使用三级游戏名称作为默认值')
                except Exception as e:
                    raise ValueError(f"读取mapping表失败: {str(e)}")
            else:
                # 使用重试机制读取Parquet文件
                dfs[step] = retry_operation(lambda: pd.read_parquet(path))
                dfs[step]['渠道'] = dfs[step]['渠道'].astype(str)
        pbar.update(1)

        def ensure_jingfen_column(df):
            if '经分游戏名称' not in df.columns:
                df = df.copy()
                df['经分游戏名称'] = pd.NA
            return df

        for step in ['step1', 'step2', 'step3', 'step4']:
            dfs[step] = ensure_jingfen_column(dfs[step])

        # 处理第三步数据（收入及渠道成本）
        step3_df = dfs['step3'][['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度','收入','渠道成本']]
        pbar.update(1)

        # 逆透视收入和渠道成本列
        melted_step3 = pd.melt(step3_df,
                              id_vars=['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度'],
                              value_vars=['收入','渠道成本'],
                              var_name='指标',
                              value_name='数值')
        pbar.update(1)

        # 新增第四步数据处理
        step4_df = dfs['step4'][['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度','IP成本']]
        melted_step4 = pd.melt(step4_df,
                              id_vars=['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度'],
                              value_vars=['IP成本'],
                              var_name='指标',
                              value_name='数值')
        pbar.update(1)

        # 新增第五步数据处理
        step2_df = dfs['step2'][['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度','CP成本']]
        melted_step2 = pd.melt(step2_df,
                              id_vars=['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度'],
                              value_vars=['CP成本'],
                              var_name='指标',
                              value_name='数值')
        pbar.update(1)

        # 合并所有处理后的数据
        required_columns = ['经分游戏名称','三级游戏名称','地区','平台','渠道','日期','年份','月份','季度','指标','数值']
        # 确保渠道列类型统一
        for df in [dfs['step1'], melted_step3, melted_step4, melted_step2]:
            df['渠道'] = df['渠道'].astype(str)
        pbar.update(1)

        # 合并所有数据
        merged_df = pd.concat([
            dfs['step1'][required_columns],
            melted_step2,
            melted_step3,
            melted_step4
        ], ignore_index=True)
        pbar.update(1)

        # 先处理M2G的三级游戏名称（在合并mapping表之前）
        def get_m2g_name(row):
            # 这里需要根据原始数据判断是否为M2G
            # 可以通过其他字段来判断，比如二级游戏名称或其他标识
            if row['三级游戏名称'] == 'M2G':  # 假设原始数据中M2G就是"M2G"
                region_mapping = {
                    'JP': 'M2G日本',
                    'KR': 'M2G韩国', 
                    'SEA': 'M2G东南亚',
                    'VN': 'M2G东南亚',
                }
                return region_mapping.get(row['地区'], 'M2G港台')
            return row['三级游戏名称']
            
        merged_df['三级游戏名称'] = merged_df.apply(get_m2g_name, axis=1)

        # 然后合并mapping表的二级游戏名称和大项目游戏名称
        if 'mapping' in dfs:
            # mapping表中同一三级游戏名称可能存在多行，merge前先去重，避免行爆炸导致数值重复累加
            mapping_deduped = (
                dfs['mapping'][['三级游戏名称','二级游戏名称','一级游戏名称']]
                .drop_duplicates(subset=['三级游戏名称'], keep='first')
            )
            merged_df = merged_df.merge(mapping_deduped, 
                                      on='三级游戏名称', 
                                      how='left')
            merged_df['二级游戏名称'] = merged_df['二级游戏名称'].fillna(merged_df['三级游戏名称'])
        pbar.update(1)

        # 读取并处理财年数据
        fiscal_year_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-财年.xlsx'
        fiscal_df = retry_operation(lambda: pd.read_excel(fiscal_year_path, parse_dates=['起始日期','结束日期']))
        merged_df['日期'] = pd.to_datetime(merged_df['日期'])
        merged_df['月份'] = merged_df['日期'].dt.to_period('M').dt.to_timestamp()
        pbar.update(1)

        # 匹配财年信息
        merged_df = pd.merge_asof(merged_df.sort_values('日期'),
                                 fiscal_df.sort_values('起始日期'),
                                 left_on='日期',
                                 right_on='起始日期',
                                 direction='backward')
        pbar.update(1)

        # 处理其他列
        merged_df['是否国服'] = merged_df['地区'].apply(lambda x: '是' if x == 'CN' else '否')
        merged_df['币种'] = merged_df['地区'].apply(lambda x: 'CNY' if x == 'CN' else 'USD')
        
        # 处理M2G的三级游戏名称
        def get_m2g_name(row):
            if row['二级游戏名称'] != 'M2G':
                return row['三级游戏名称']  # 非M2G游戏保持原有名称不变
            
            region_mapping = {
                'JP': 'M2G日本',
                'KR': 'M2G韩国',
                'SEA': 'M2G东南亚',
                'VN': 'M2G东南亚',
            }
            return region_mapping.get(row['地区'], 'M2G港台')
            
        merged_df['三级游戏名称'] = merged_df.apply(get_m2g_name, axis=1)
        
        merged_df = merged_df.drop(columns=['起始日期','结束日期','年份','季度'], errors='ignore')
        pbar.update(1)

        # 处理成本指标：统一强制为负（FBI 不同时期可能返回正或负，下游期望都是负）
        cost_columns = ['买量成本', '渠道成本', 'IP成本','CP成本']
        cost_mask = merged_df['指标'].isin(cost_columns)
        merged_df.loc[cost_mask, '数值'] = -merged_df.loc[cost_mask, '数值'].abs()
        pbar.update(1)

        # 新增数据口径列
        deferred_indicators = ['收入', '渠道成本', 'IP成本', 'CP成本']
        merged_df['数据口径'] = merged_df['指标'].apply(
            lambda x: '不递延理论值' if x in deferred_indicators else ''
        )

        # 保存完整Parquet格式
        try:
            retry_operation(lambda: merged_df.to_parquet(parquet_output_file, engine='pyarrow'))
            print(f'✅ Parquet文件已保存: {parquet_output_file}')
        except Exception as e:
            print(f'❌ 保存Parquet文件失败: {str(e)}')
        pbar.update(1)

        # 修改：分批保存最近31天数据到两个Excel文件
        try:
            # 计算31天前的日期
            thirty_one_days_ago = datetime.now() - timedelta(days=31)
            sixteen_days_ago = datetime.now() - timedelta(days=16)
            
            # 筛选最近31天的数据
            recent_data = merged_df[merged_df['日期'] >= thirty_one_days_ago].copy()
            
            if len(recent_data) > 0:
                # 按日期排序
                recent_data = recent_data.sort_values('日期')
                
                # 分割数据：最近17-31天
                part2_data = recent_data[(recent_data['日期'] >= thirty_one_days_ago) & 
                                        (recent_data['日期'] < sixteen_days_ago)]
                
                # 分割数据：最近1-16天
                part1_data = recent_data[recent_data['日期'] >= sixteen_days_ago]
                
                # 保存第一部分：最近1-16天
                if len(part1_data) > 0:
                    retry_operation(lambda: part1_data.to_excel(excel_output_file_part1, index=False, engine='openpyxl'))
                    print(f'✅ 最近1-16天数据Excel文件已保存: {excel_output_file_part1}')
                    print(f'最近1-16天数据记录数: {len(part1_data):,}')
                    print(f'数据日期范围: {part1_data["日期"].min().strftime("%Y-%m-%d")} 至 {part1_data["日期"].max().strftime("%Y-%m-%d")}')
                else:
                    print('⚠️ 未找到最近1-16天的数据')
                
                # 保存第二部分：最近17-31天
                if len(part2_data) > 0:
                    retry_operation(lambda: part2_data.to_excel(excel_output_file_part2, index=False, engine='openpyxl'))
                    print(f'✅ 最近17-31天数据Excel文件已保存: {excel_output_file_part2}')
                    print(f'最近17-31天数据记录数: {len(part2_data):,}')
                    print(f'数据日期范围: {part2_data["日期"].min().strftime("%Y-%m-%d")} 至 {part2_data["日期"].max().strftime("%Y-%m-%d")}')
                else:
                    print('⚠️ 未找到最近17-31天的数据')
            else:
                print('⚠️ 未找到最近31天的数据')
        except Exception as e:
            print(f'❌ 保存Excel文件失败: {str(e)}')
        pbar.update(1)

    print(f'\n✅ 数据整合完成')
    print(f'✅ 完整数据文件已保存至: {parquet_output_file}')
    print(f'✅ 最近1-16天数据文件已保存至: {excel_output_file_part1}')
    print(f'✅ 最近17-31天数据文件已保存至: {excel_output_file_part2}')

except Exception as e:
    print(f'❌ 数据整合过程中发生错误: {str(e)}')
