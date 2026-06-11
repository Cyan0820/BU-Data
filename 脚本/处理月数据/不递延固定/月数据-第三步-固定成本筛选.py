import pandas as pd
import os
import shutil
import tempfile

# 输入输出路径配置
new_input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第一步-原始数据整理结果（新）.parquet'
old_input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第一步-原始数据整理结果.parquet'
mapping_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-mapping表.xlsx'
exchange_rate_file = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-汇率.xlsx'
taiwan_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第二步-台湾市场投入.xlsx'  # 新增台湾市场投入数据源
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定/月数据-第三步-固定成本筛选（考核）.xlsx'


def dedupe_mapping(mapping_df, key_col):
    duplicate_keys = mapping_df.loc[
        mapping_df[key_col].notna() & mapping_df[key_col].duplicated(keep=False),
        key_col
    ].drop_duplicates().tolist()
    if duplicate_keys:
        print(f'⚠️ mapping表"{key_col}"存在重复，已保留首行避免merge放大: {duplicate_keys}')
    return mapping_df.dropna(subset=[key_col]).drop_duplicates(subset=[key_col], keep='first')


def merge_game_mapping(df, mapping_file):
    mapping_df = pd.read_excel(
        mapping_file,
        sheet_name='通用',
        usecols=['D8损益表游戏名', '三级游戏名称', '四级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服'],
        engine='openpyxl'
    )

    if '四级游戏名称' in df.columns:
        mapping_by_fourth = dedupe_mapping(
            mapping_df[['四级游戏名称', '三级游戏名称', '二级游戏名称', '一级游戏名称', '是否国服']],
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
    
    # 固定成本筛选规则：只取数据口径为空（NaN）的科目，排除"不取"和"递延入账值"
    filter_conditions = (
        df['数据口径'].isna() &
        df['is_matched'] &
        df['三级游戏名称'].notnull() &
        df['月份'].notnull()
    )
    
    # 应用筛选条件
    fixed_cost_df = df[filter_conditions].drop(columns=['D8损益表游戏名', 'is_matched'], errors='ignore').rename(columns={'金额': '数值'}).copy()
    fixed_cost_df['固定成本来源'] = 'D8固定成本'
    
    # 只为原始数据添加CNY币种（如果没有币种列）
    if '币种' not in fixed_cost_df.columns:
        fixed_cost_df['币种'] = 'CNY'
    
    # 新增：读取并合并台湾市场投入数据
    taiwan_df = pd.read_excel(taiwan_file, engine='openpyxl')
    taiwan_df['固定成本来源'] = '台湾市场投入'
    # 新增：读取并合并人力成本数据
    human_cost_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/人力/人力-第一步-成本.xlsx'
    human_cost_df = pd.read_excel(human_cost_file, engine='openpyxl')
    human_cost_df['固定成本来源'] = '人力成本'
    
    # 合并数据
    fixed_cost_df = pd.concat([fixed_cost_df, taiwan_df, human_cost_df], ignore_index=True)
    
    # 新增数据来源和类型列
    fixed_cost_df['数据来源'] = '月数据'
    fixed_cost_df['数据类型'] = '实际数'

    # 读取财年数据
    fiscal_year_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-财年.xlsx'
    fiscal_df = pd.read_excel(fiscal_year_path, parse_dates=['起始日期','结束日期'])
    
    # 转换日期格式
    fixed_cost_df['月份'] = pd.to_datetime(fixed_cost_df['月份'])
    
    # 匹配财年信息
    fixed_cost_df = pd.merge_asof(fixed_cost_df.sort_values('月份'),
                                 fiscal_df.sort_values('起始日期'),
                                 left_on='月份',
                                 right_on='起始日期',
                                 direction='backward')
    
    # 删除临时财年列
    fixed_cost_df = fixed_cost_df.drop(columns=['起始日期','结束日期'], errors='ignore')

    # 保存筛选结果
    output_dir = os.path.dirname(output_file)
    os.makedirs(output_dir, exist_ok=True)
    fixed_cost_df = fixed_cost_df.dropna(subset=['数值'])

    # 先写到临时文件再原子替换，避免 iCloud 同步 / Excel 占用导致写入超时（Errno 60）
    with tempfile.NamedTemporaryFile(
        prefix='固定成本筛选_', suffix='.xlsx', dir=output_dir, delete=False
    ) as tmp:
        tmp_path = tmp.name
    try:
        fixed_cost_df.to_excel(tmp_path, index=False, engine='openpyxl')
        shutil.move(tmp_path, output_file)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    print(f'✅文件已成功保存至: {output_file}')

    # 新增Parquet格式输出
    parquet_output = output_file.replace('.xlsx', '.parquet')
    fixed_cost_df = fixed_cost_df.dropna(subset=['数值'])
    fixed_cost_df.to_parquet(parquet_output, engine='pyarrow')
    print(f'✅Parquet格式文件已保存至: {parquet_output}')

except Exception as e:
    print(f'数据处理过程中发生错误: {str(e)}')
    raise
