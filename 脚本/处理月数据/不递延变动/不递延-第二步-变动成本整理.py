import pandas as pd
import os
import re

# 输入输出路径配置
input_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第一步-原始数据整理结果.parquet'
output_file = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/月数据/不递延变动/不递延-第二步-变动成本整理结果.xlsx'

def process_cost_columns(df):
    """处理成本列数值反转并逆透视"""
    # 先处理国服数据的行，对非流水科目除以1.06
    if '地区' in df.columns:
        mask = (df['地区'] == '国服')
        # 仅处理非流水科目除以1.06
        columns_to_process = [col for col in ['收入', '渠道成本', 'IP分成1-分成金额', 
                               'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额'] 
                               if col in df.columns]
        
        # 排除"流水"列
        if '流水' in columns_to_process:
            columns_to_process.remove('流水')
        
        for col in columns_to_process:
            # 空值填0后再进行除法计算
            df.loc[mask, col] = df.loc[mask, col].fillna(0) / 1.06
    
    # 成本列反转
    cost_columns = [
        '渠道成本',
        'IP分成1-分成金额',
        'IP分成2-分成金额',
        'IP分成3-版权摊销',
        'IP分成4-其他', 
        'CP分成3-分成金额'
    ]
    
    for col in cost_columns:
        if col in df.columns:
            # 空值填0后再进行反转
            df[col] = df[col].fillna(0) * -1

    # 逆透视处理
    id_vars = [col for col in df.columns 
              if col not in ['流水', '收入', '渠道成本', 'IP分成1-分成金额', 
                           'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他',
                           '渠道分成后收入', 'CP分成3-分成金额']]
    
    df = df.melt(
        id_vars=id_vars,
        value_vars=['流水', '收入', '渠道成本', 'IP分成1-分成金额',
                  'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额'],
        var_name='入账科目',
        value_name='金额'
    )
    
    # 处理IP分成平台列
    ip_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
    df.loc[df['入账科目'].isin(ip_columns), '平台'] = df['入账科目']

    # 重命名IP分成科目
    df['入账科目'] = df['入账科目'].replace({
        'IP分成1-分成金额': 'IP成本',
        'IP分成2-分成金额': 'IP成本',
        'IP分成3-版权摊销': 'IP成本',
        'IP分成4-其他': 'IP成本',
        'CP分成3-分成金额': 'CP成本'
    })

    # 删除渠道分成后收入列（如果存在）
    if '渠道分成后收入' in df.columns:
        df = df.drop(columns=['渠道分成后收入'])
        
    return df

def add_income_column(df):
    """新增收入计算列"""
    if '流水' in df.columns and '渠道分成后收入' in df.columns and '渠道成本' in df.columns and '地区' in df.columns:
        # 先为所有记录添加收入列
        # 非台湾地区：收入 = 渠道分成后收入 + 渠道成本（空值填0）
        non_taiwan_mask = df['地区'] != '台湾'
        df.loc[non_taiwan_mask, '收入'] = (
            df.loc[non_taiwan_mask, '渠道分成后收入'].fillna(0) + 
            df.loc[non_taiwan_mask, '渠道成本'].fillna(0)
        )
        
        # 台湾地区：收入 = 渠道分成后收入（空值填0）
        taiwan_mask = df['地区'] == '台湾'
        df.loc[taiwan_mask, '收入'] = df.loc[taiwan_mask, '渠道分成后收入'].fillna(0)
        
        # 台湾地区的渠道成本设为None，这样在后续melt时会被过滤掉
        df.loc[taiwan_mask, '渠道成本'] = None
    
    return df

def format_month_column(df):
    """将月份格式转换为xxxx年xx月"""
    if '月份' in df.columns:
        # 确保月份列是字符串类型
        df['月份'] = df['月份'].astype(str)
        
        def format_month(month_str):
            try:
                # 移除可能存在的空格
                if isinstance(month_str, str):
                    month_str = month_str.strip()
                
                # 处理 pandas Timestamp 对象
                if isinstance(month_str, pd.Timestamp):
                    return f"{month_str.year}年{str(month_str.month).zfill(2)}月"
                
                # 处理 Excel 日期数字（从1900年1月1日开始的天数）
                if isinstance(month_str, (int, float)) or (isinstance(month_str, str) and month_str.isdigit()):
                    try:
                        excel_number = float(month_str)
                        excel_date = pd.Timestamp('1899-12-30') + pd.Timedelta(days=excel_number)
                        return f"{excel_date.year}年{str(excel_date.month).zfill(2)}月"
                    except:
                        pass
                
                # 如果已经是目标格式且月份是两位数，直接返回
                if isinstance(month_str, str) and re.match(r'\d{4}年\d{2}月$', month_str):
                    return month_str
                
                # 尝试转换为datetime
                date = pd.to_datetime(month_str, errors='coerce')
                if pd.notnull(date):
                    return f"{date.year}年{str(date.month).zfill(2)}月"
                
                # 处理类似 '2025-03' 的格式
                if isinstance(month_str, str) and '-' in month_str:
                    year, month = month_str.split('-')
                    return f"{year}年{month.zfill(2)}月"
                
                # 处理类似 '202503' 的格式
                if isinstance(month_str, str) and len(month_str) == 6 and month_str.isdigit():
                    year = month_str[:4]
                    month = month_str[4:]
                    return f"{year}年{month.zfill(2)}月"
                
                print(f"无法识别的日期格式: {month_str} 类型={type(month_str)}")
                return month_str
            except Exception as e:
                print(f"日期解析异常: {month_str} - {str(e)}")
                return month_str
            
        df['月份'] = df['月份'].apply(format_month)
    
    return df

def main():
    try:
        # 读取第一步处理结果
        if not os.path.exists(input_file):
            raise FileNotFoundError(f'第一步处理结果不存在: {input_file}')
            
        df = pd.read_parquet(input_file)
        
        # 将第一步中转换为字符串的列转换回数字类型（渠道列除外，保持为字符串）
        numeric_columns = ['IP分成1-分成金额', 'IP分成2-分成金额', 'IP分成3-版权摊销', 'IP分成4-其他', 'CP分成3-分成金额']
        for col in numeric_columns:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')

        # 修改执行顺序：先添加收入列，再处理成本
        df = add_income_column(df)
        df = process_cost_columns(df)

        # 重命名平台列为入账科目二级分类
        df = df.rename(columns={'平台': '入账科目二级分类'})

        # 删除金额为0或空的行
        df = df.dropna(subset=['金额'])
        df = df[df['金额'] != 0]

        # 删除月度预测游戏计提比例计算状态列
        if '月度预测游戏计提比例计算状态' in df.columns:
            df = df.drop(columns=['月度预测游戏计提比例计算状态'])

        # 格式化月份列
        df = format_month_column(df)

        # 保存结果
        os.makedirs(os.path.dirname(output_file), exist_ok=True)
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)
        
        # 生成parquet文件
        output_parquet = output_file.replace('.xlsx', '.parquet')
        df.to_parquet(output_parquet, engine='pyarrow')
        
        print(f'✅ 处理完成，文件已保存至: {output_file}')
        print(f'✅ Parquet文件已保存: {output_parquet}')

    except Exception as e:
        print(f'数据处理出错: {str(e)}')
        raise

if __name__ == '__main__':
    main()