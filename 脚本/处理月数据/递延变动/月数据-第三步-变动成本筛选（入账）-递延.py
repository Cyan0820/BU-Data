import pandas as pd
import os
import sys
sys.path.insert(0, '/Users/yuqingchen/Desktop/LX系统化/脚本')
from dataless_safe import safe_read

# 输入输出路径配置
new_input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第一步-原始数据整理结果（新）.parquet'
old_input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第一步-原始数据整理结果.parquet'
mapping_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
exchange_rate_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延.xlsx'
output_allcurrency_parquet = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延-全币种.parquet'
output_allcurrency_xlsx = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/递延变动/月数据-第三步-变动成本筛选（入账）-递延-全币种.xlsx'


def dedupe_mapping(mapping_df, key_col):
    duplicate_keys = mapping_df.loc[
        mapping_df[key_col].notna() & mapping_df[key_col].duplicated(keep=False),
        key_col
    ].drop_duplicates().tolist()
    if duplicate_keys:
        print(f'⚠️ mapping表"{key_col}"存在重复，已保留首行避免merge放大: {duplicate_keys}')
    return mapping_df.dropna(subset=[key_col]).drop_duplicates(subset=[key_col], keep='first')


def merge_game_mapping(df, mapping_file):
    mapping_df = safe_read(
        mapping_file,
        lambda p: pd.read_excel(
            p,
            sheet_name='通用',
            usecols=['D8损益表游戏名', '三级游戏名称', '二级游戏名称', '四级游戏名称', '是否国服'],
            engine='openpyxl'
        )
    )

    if '四级游戏名称' in df.columns:
        mapping_by_fourth = dedupe_mapping(
            mapping_df[['四级游戏名称', '三级游戏名称', '二级游戏名称', '是否国服']],
            '四级游戏名称'
        )
        df = df.merge(mapping_by_fourth, on='四级游戏名称', how='left')
    elif 'D8损益表游戏名' in df.columns:
        mapping_by_d8 = dedupe_mapping(mapping_df, 'D8损益表游戏名')
        df = df.merge(mapping_by_d8, on='D8损益表游戏名', how='left')
    else:
        raise ValueError("第一步输出缺少'四级游戏名称'或'D8损益表游戏名'，无法匹配游戏mapping")

    df['is_matched'] = df['三级游戏名称'].notnull()
    return df

try:
    # 检查输入文件是否存在
    input_file = new_input_file if os.path.exists(new_input_file) else old_input_file
    if not os.path.exists(input_file):
        raise FileNotFoundError(f'D8数据源文件不存在: {input_file}')
    if not os.path.exists(mapping_file):
        raise FileNotFoundError(f'mapping文件不存在: {mapping_file}')
    if not os.path.exists(exchange_rate_file):
        raise FileNotFoundError(f'汇率文件不存在: {exchange_rate_file}')
    
    # 读取D8数据源
    df = pd.read_parquet(input_file)
    df = df.rename(columns={'入账科目名称': '考核科目'})
    if '数据口径' not in df.columns:
        raise ValueError(
            "第一步输出缺少'数据口径'列，请先重新运行："
            "/Users/yuqingchen/Desktop/LX系统化/脚本/处理月数据/不递延固定/月数据-第一步-原始数据源（新）.py"
        )
    df['数据口径'] = df['数据口径'].replace(r'^\s*$', pd.NA, regex=True)

    # 读取mapping表并合并
    df = merge_game_mapping(df, mapping_file)

    # 处理月份列
    if '月份' in df.columns:
        
        # 优先保留有效日期格式
        date_format1 = pd.to_datetime(df['月份'], errors='coerce')
        valid_mask = date_format1.notna()
        
        # 处理特殊文本格式
        date_format2 = pd.to_datetime(df['月份'][~valid_mask], format='%b %Y', errors='coerce')
        
        # 合并有效日期并保留原始值
        df['日期'] = date_format1.where(valid_mask, date_format2)

        # 删除无效日期但保留原始数据
        df = df[df['日期'].notnull()].copy()

        # 删除原始月份列并将日期列重命名
        df = df.drop(columns=['月份'])
        df = df.rename(columns={'日期': '月份'})
    
    # 递延入账：只保留数据口径为「递延入账值」的行
    filter_conditions = (
        (df['数据口径'] == '递延入账值') &
        df['is_matched'] &
        df['三级游戏名称'].notnull() &
        df['月份'].notnull()
    )
    
    # 应用筛选条件
    variable_cost_df = df[filter_conditions].drop(columns=['D8损益表游戏名', 'is_matched'], errors='ignore').rename(columns={'金额': '数值'}).copy()
    
    
    # 新增币种列和USD列
    variable_cost_df['币种'] = 'CNY'

    # 新增数据来源和类型列（移动到合并台湾数据后）
    variable_cost_df['数据来源'] = '月数据'
    variable_cost_df['数据类型'] = '实际数'

    # 读取财年数据
    fiscal_year_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-财年.xlsx'
    fiscal_df = safe_read(fiscal_year_path, lambda p: pd.read_excel(p, parse_dates=['起始日期','结束日期']))
    
    # 转换日期格式
    variable_cost_df['月份'] = pd.to_datetime(variable_cost_df['月份'])
    
    # 匹配财年信息
    variable_cost_df = pd.merge_asof(variable_cost_df.sort_values('月份'),
                                 fiscal_df.sort_values('起始日期'),
                                 left_on='月份',
                                 right_on='起始日期',
                                 direction='backward')
    
    # 删除临时财年列
    variable_cost_df = variable_cost_df.drop(columns=['起始日期','结束日期'], errors='ignore')

    # 保存筛选结果
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    variable_cost_df = variable_cost_df.dropna(subset=['数值'])
    variable_cost_df.to_excel(output_file, index=False)
    print(f'✅文件已成功保存至: {output_file}')

    # 新增Parquet格式输出
    parquet_output = output_file.replace('.xlsx', '.parquet')
    variable_cost_df = variable_cost_df.dropna(subset=['数值'])
    variable_cost_df.to_parquet(parquet_output, engine='pyarrow')
    print(f'✅Parquet格式文件已保存至: {parquet_output}')

    # 全币种 CNY + USD（与第四步分币种逻辑一致）
    all_curr = variable_cost_df.copy()
    all_curr['月份'] = pd.to_datetime(all_curr['月份'])
    er = safe_read(exchange_rate_file, lambda p: pd.read_excel(p, engine='openpyxl'))
    er['月份'] = pd.to_datetime(er['月份'])
    er['美元汇率'] = pd.to_numeric(er['美元汇率'], errors='coerce').fillna(1)
    all_curr = pd.merge(all_curr, er[['月份', '美元汇率']], on='月份', how='left')
    all_curr['美元汇率'] = all_curr['美元汇率'].fillna(1)
    cny_part = all_curr.copy()
    cny_part['币种'] = 'CNY'
    usd_part = all_curr.copy()
    usd_part['数值'] = usd_part['数值'] / usd_part['美元汇率']
    usd_part['币种'] = 'USD'
    cny_part = cny_part.drop(columns=['美元汇率'])
    usd_part = usd_part.drop(columns=['美元汇率'])
    all_currency_df = pd.concat([cny_part, usd_part], ignore_index=True)
    all_currency_df.to_parquet(output_allcurrency_parquet, engine='pyarrow')
    all_currency_df.to_excel(output_allcurrency_xlsx, index=False)
    print(f'✅全币种Parquet已保存至: {output_allcurrency_parquet}')
    print(f'✅全币种Excel已保存至: {output_allcurrency_xlsx}')

except Exception as e:
    print(f'数据处理过程中发生错误: {str(e)}')
    raise
