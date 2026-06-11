import pandas as pd
import os
from datetime import datetime
import unicodedata

# 输入输出路径配置
input_data_source = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第一步-项目损益表数据源.parquet'
input_cost_rate = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/渠道成本率刷新/第四步-季度渠道成本率刷新.xlsx'
output_final = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第三步-收入及渠道成本.parquet'

# 获取当前日期
today = datetime.now().strftime('%Y%m%d')

def clean(val, force_int=False):
    if pd.isna(val):
        return ''
    s = str(val).strip().replace('nan', '').replace('<NA>', '')
    if s in ['None', '']:
        return ''
    if force_int:
        try:
            # 只要是数字都转成int
            return str(int(float(s)))
        except:
            return s
    return s

def generate_mapping(row, is_cn):
    if is_cn:
        required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道', '平台']
    else:
        required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道']
    # 对“年份”“季度”强制转int
    return '|'.join([
        clean(row[col], force_int=(col in ['年份', '季度']))
        for col in required_columns
    ])

def generate_cost_mapping(row):
    if pd.isna(row['地区']) or str(row['地区']).upper() != 'CN':
        # 非CN地区不包含平台列
        required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道']
        return '|'.join([str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in required_columns])
    else:
        # CN地区包含平台列
        required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道', '平台']
        return '|'.join([str(row[col]).strip().replace('nan', '').replace('<NA>', '') for col in required_columns])

def normalize_mapping(s):
    if pd.isna(s):
        return ''
    # 全部转为str，strip，去除所有空白字符
    s = str(s)
    s = ''.join(c for c in s if not unicodedata.category(c).startswith('Z'))  # 去除所有空白
    s = s.replace('\u3000', '').replace('\xa0', '').replace('\t', '').replace('\r', '').replace('\n', '')
    return s.strip()

def print_unicode(s):
    for c in s:
        print(f'{c} U+{ord(c):04X} {unicodedata.name(c, "UNKNOWN")}')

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

    # 统一平台、渠道为小写（与第二步保持一致，确保 mapping 能匹配）
    for col in ['平台', '渠道']:
        if col in df_filtered.columns:
            df_filtered[col] = df_filtered[col].astype(str).str.strip().str.lower().replace({'nan': '', '<na>': ''})

    # 使用 loc 来安全地设置值
    df_filtered.loc[:, '游戏名mapping'] = df_filtered.apply(generate_game_mapping, axis=1)

    # 检查基础必要字段（所有地区都需要）
    base_required_columns = ['三级游戏名称', '年份', '季度', '地区', '渠道']
    missing_cols = [col for col in base_required_columns if col not in df_filtered.columns]
    if missing_cols:
        raise KeyError(f'缺少必要字段: {missing_cols}')
    
    # 对于CN地区，检查是否有平台列（只在有CN数据且需要平台列时检查）
    cn_data = df_filtered[df_filtered['地区'] == 'CN']
    if not cn_data.empty:
        # 如果有CN地区数据，但数据源没有平台列，则添加默认值
        if '平台' not in df_filtered.columns:
            df_filtered.loc[:, '平台'] = 'android'  # 设置默认平台
    
    # 处理空值并用竖线分隔
    # 根据地区动态生成mapping列
    df_filtered.loc[:, 'mapping'] = df_filtered.apply(lambda row: generate_mapping(row, row['地区'] == 'CN'), axis=1)
    
    # 第二步：读取渠道成本率
    if not os.path.exists(input_cost_rate):
        raise FileNotFoundError(f'渠道成本率文件不存在: {input_cost_rate}')
    
    df_cost = pd.read_excel(input_cost_rate, engine='openpyxl')
    
    # 处理空值并统一类型
    df_cost['渠道'] = df_cost['渠道'].astype(str)
    
    # 确保df_cost中有平台列，如果没有则添加默认值
    if '平台' not in df_cost.columns:
        df_cost['平台'] = 'android'
    else:
        df_cost['平台'] = df_cost['平台'].fillna('android')
    
    # 生成df_cost的mapping列
    df_cost.loc[:, 'mapping'] = df_cost.apply(lambda row: generate_mapping(row, str(row['地区']).upper() == 'CN'), axis=1)
    df_cost['地区'] = df_cost['地区'].replace({'HKMO':'CN'})
    
    # merge 前，强制类型一致
    df_filtered['mapping'] = df_filtered['mapping'].astype(str)
    df_cost['mapping'] = df_cost['mapping'].astype(str)

    # 确保唯一
    df_cost = df_cost.drop_duplicates(subset=['mapping'])

    # merge
    merged_df = pd.merge(df_filtered, df_cost[['mapping', '实收率', '渠道成本率']], on='mapping', how='left')

    # 计算收入和渠道成本
    merged_df['收入'] = merged_df['数值'] * merged_df['实收率']
    merged_df['渠道成本'] = merged_df['收入'] * merged_df['渠道成本率']
    
    # 检查实收率列为空且数值列不为0也不为空的行
    # 根据地区分为CN和非CN两组数据
    cn_df = merged_df[(merged_df['实收率'].isna()) & (merged_df['数值'].notna()) & (merged_df['数值'] != 0) & (merged_df['地区'] == 'CN')]
    non_cn_df = merged_df[(merged_df['实收率'].isna()) & (merged_df['数值'].notna()) & (merged_df['数值'] != 0) & (merged_df['地区'] != 'CN')]
    
    # 处理渠道成本缺失数据
    combined_df = None
    
    if not cn_df.empty:
        cn_df = cn_df.drop(columns=['日期','数值','月份', '指标'])
        cn_df = cn_df.drop_duplicates(subset=['三级游戏名称', '年份', '季度', '地区','渠道','平台','mapping'])
        cn_df = cn_df.sort_values(by=['三级游戏名称', '年份', '季度', '地区', '渠道', '实收率', '渠道成本率','mapping'], 
                                ascending=[False, True, True, False, True, True, True, True])
        combined_df = cn_df.copy()

    if not non_cn_df.empty:
        # 确保non_cn_df中有平台列，如果没有则跳过
        drop_columns = ['日期','数值','月份', '指标']
        if '平台' in non_cn_df.columns:
            drop_columns.append('平台')
        non_cn_df = non_cn_df.drop(columns=drop_columns)
        non_cn_df = non_cn_df.drop_duplicates(subset=['三级游戏名称', '年份', '季度', '地区','渠道','mapping'])
        non_cn_df = non_cn_df.sort_values(by=['三级游戏名称', '年份', '季度', '地区', '渠道', '实收率', '渠道成本率','mapping'], 
                                   ascending=[False, True, True, False, True, True, True, True])
        
        # 合并CN和非CN数据
        if combined_df is None:
            combined_df = non_cn_df.copy()
        else:
            combined_df = pd.concat([combined_df, non_cn_df], ignore_index=True)
    
    # 如果有缺失数据，按照游戏名称降序和地区降序排序并保存
    if combined_df is not None and not combined_df.empty:
        # 按照游戏名称降序和地区降序排序
        combined_df = combined_df.sort_values(by=['三级游戏名称', '地区'], ascending=[False, False])
        
        # 定义输出文件路径
        missing_cost_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第三步-渠道成本缺失数据.xlsx'
        desktop_missing_cost_file = f'/Users/yuqingchen/Desktop/渠道成本缺失数据_{today}.xlsx'
        
        # 确保combined_df中有所有需要的列
        required_columns = ['三级游戏名称', '地区', '年份', '季度', '渠道', '游戏名mapping', 'mapping', '实收率', '渠道成本率']
        if '平台' in combined_df.columns:
            required_columns.insert(5, '平台')  # 在渠道后面插入平台列
        
        # 保存到系统目录 - Excel格式
        combined_df[required_columns].to_excel(missing_cost_file, index=False)
        print(f'✅ 渠道成本缺失数据已保存到系统目录: {missing_cost_file}')
        
        # 同时保存到桌面 - Excel格式
        combined_df[required_columns].to_excel(desktop_missing_cost_file, index=False)
        print(f'✅ 渠道成本缺失数据已保存到桌面: {desktop_missing_cost_file}')
    else:
        # 如果没有缺失数据，创建空文件
        missing_cost_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/日数据/日数据-第三步-渠道成本缺失数据.xlsx'
        desktop_missing_cost_file = f'/Users/yuqingchen/Desktop/渠道成本缺失数据_{today}.xlsx'
        
        columns = ['三级游戏名称', '地区', '年份', '季度', '渠道', '平台', '游戏名mapping', 'mapping', '实收率', '渠道成本率']
        pd.DataFrame(columns=columns).to_excel(missing_cost_file, index=False)
        pd.DataFrame(columns=columns).to_excel(desktop_missing_cost_file, index=False)
        print(f'💡 无渠道成本缺失数据，已生成空Excel文件: {missing_cost_file}')
        print(f'💡 无渠道成本缺失数据，已生成空Excel文件到桌面: {desktop_missing_cost_file}')
    
    # 只保存Parquet格式
    merged_df.to_parquet(output_final)
    print(f'✅ 最终文件已生成: {output_final}')

except Exception as e:
    print(f'❌ 处理失败：{str(e)}')
    raise  # 添加这行以显示完整的错误堆栈信息