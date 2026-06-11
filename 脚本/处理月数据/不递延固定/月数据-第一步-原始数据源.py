import pandas as pd
import os
try:
    import pyarrow
except ImportError:
    exit(1)

# 新增tqdm导入
try:
    from tqdm import tqdm
except ImportError:
    print('缺少必要依赖，请执行安装命令：pip3 install tqdm')
    exit(1)

input_path = r'/Users/yuqingchen/Desktop/LX系统化/输入/system/月数据/【自研运营期项目】分月PL.xlsx'
output_dir = r'/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延固定'
mapping_path = '/Users/yuqingchen/Desktop/LX系统化/输入/handle/初始参数/handle-D8科目代码mapping.xlsx'


def read_code_mapping(path):
    code_mapping = pd.read_excel(path, engine='openpyxl')
    required_columns = ['一级入账科目代码', '入账科目名称']
    missing_columns = [col for col in required_columns if col not in code_mapping.columns]
    if missing_columns:
        raise ValueError(f'科目代码mapping缺少必要列: {missing_columns}')

    if '数据口径' not in code_mapping.columns:
        unnamed_columns = [col for col in code_mapping.columns if str(col).startswith('Unnamed')]
        data_scope_column = next(
            (col for col in unnamed_columns if code_mapping[col].notna().any()),
            None
        )
        if data_scope_column:
            code_mapping = code_mapping.rename(columns={data_scope_column: '数据口径'})
        else:
            code_mapping['数据口径'] = pd.NA

    return code_mapping[['一级入账科目代码', '入账科目名称', '数据口径']]

try:
    if not os.path.exists(input_path):
        raise FileNotFoundError(f'输入文件不存在：{input_path}')
    
    os.makedirs(output_dir, exist_ok=True)
    
    # 读取所有sheet
    all_sheets = pd.read_excel(input_path, sheet_name=None, header=None, keep_default_na=False, na_values=[''])
    all_data = pd.DataFrame()

    for sheet_name, df in tqdm(all_sheets.items(), desc='处理进度'):
        if len(df) >= 699:
            df.iloc[698, 2] = "A666"
            # 将第698行除了第2列以外的所有数值列乘以-1
            for col in range(len(df.columns)):
                if col != 2:  # 跳过第2列
                    try:
                        value = pd.to_numeric(df.iloc[698, col], errors='coerce')
                        if pd.notnull(value):  # 只处理数值型数据
                            df.iloc[698, col] = value * -1
                    except:
                        continue
        
        # 删除前8行
        df = df.drop(range(8)).reset_index(drop=True)
        
        # 设置新表头（原第9行作为header）
        df.columns = df.iloc[0]
        df = df[1:].reset_index(drop=True)
        
        # 重命名前8列
        new_columns = [
            'D8损益表游戏名',
            '人工科目名称',
            '一级入账科目代码',
            '二级入账科目代码',
            '一级入账科目名称',
            '二级入账科目名称',
            '三级入账科目名称',
            '四级入账科目名称'
        ]
        
        # 仅重命名前8列并保留有效列
        original_columns = list(df.columns)
        original_columns[:8] = new_columns
        df.columns = original_columns
        
        # 保留需要逆透视的有效列
        melt_columns = [col for col in df.columns[8:] if not pd.isna(col) and str(col).strip() != '']
        
        # 列名清洗（去除特殊字符）
        df.columns = [str(col).replace('（', '(').replace('）', ')').strip() for col in df.columns]
        melt_columns = [str(col).replace('（', '(').replace('）', ')').strip() for col in melt_columns]
        
        # 截断数据框只保留有效列
        df = df.iloc[:, :8].join(df[melt_columns])
        
        # 逆透视处理（将宽表转为长表）
        try:
            df = df.melt(
                id_vars=df.columns[:8].tolist(), 
                value_vars=melt_columns,
                var_name='月份',
                value_name='金额'
            )
        except Exception as melt_error:
            raise ValueError(f'逆透视处理失败，当前列名：{df.columns.tolist()}') from melt_error
        
        # 添加游戏名称列数据（使用sheet名称）
        df['D8损益表游戏名'] = sheet_name
        
        # 删除指定列后添加到总表
        columns_to_drop = [
            '人工科目名称',
            '二级入账科目代码',
            '一级入账科目名称',
            '二级入账科目名称',
            '三级入账科目名称',
            '四级入账科目名称'
        ]
        df = df.drop(columns=columns_to_drop, errors='ignore')

        # 加载并合并科目代码映射表
        code_mapping = read_code_mapping(mapping_path)
        df = df.merge(code_mapping, on='一级入账科目代码', how='inner')
        
        # 删除一级入账科目代码列
        df = df.drop(columns=['一级入账科目代码'])

        all_data = pd.concat([all_data, df], ignore_index=True)


    # 保存CSV格式
    csv_path = os.path.join(output_dir, '月数据-第一步-原始数据整理结果.csv')
    all_data.to_csv(csv_path, index=False)

    # 保存Parquet格式
    parquet_path = os.path.join(output_dir, '月数据-第一步-原始数据整理结果.parquet')
    all_data.to_parquet(parquet_path, engine='pyarrow')

    # 打印完成提示
    print(f'✅数据处理完成，CSV文件已保存至：{csv_path}')
    print(f'✅数据处理完成，Parquet文件已保存至：{parquet_path}')

except Exception as e:
    import traceback
    raise
