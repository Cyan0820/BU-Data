import pandas as pd
import numpy as np
from datetime import datetime
import os

def ensure_dir_exists(dir_path):
    """
    确保目录存在，如果不存在则创建
    """
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)

def read_revenue_percentage_sheet(file_path):
    """
    读取月度预测比例-已刷新.xlsx中的占游戏流水比例sheet
    """
    try:
        # 读取占游戏流水比例sheet
        df = pd.read_excel(file_path, sheet_name='占游戏流水比例')
        
        # 定义需要保留的标识列
        id_columns = ['二级游戏名称', '三级游戏名称', '四级游戏名称', '一级游戏名称', '入账科目', '入账科目二级分类']
        
        # 检查所需列是否存在
        if not all(col in df.columns for col in id_columns):
            raise Exception("占游戏流水比例sheet缺少必要的列")
            
        # 获取需要逆透视的所有非标识列
        value_columns = [col for col in df.columns if col not in id_columns]
        
        if not value_columns:
            raise Exception("没有找到需要逆透视的列")

        # 对月份列（横向）做前向填充：Excel中后续月份公式引用前月值时，
        # pd.read_excel 无法执行公式，会读到 NaN，ffill 将其还原为公式所指向的值
        df[value_columns] = df[value_columns].apply(pd.to_numeric, errors='coerce').ffill(axis=1)
            
        # 将数据转换为长格式（逆透视）
        df_unpivoted = pd.melt(
            df,
            id_vars=id_columns,
            value_vars=value_columns,
            var_name='月份',
            value_name='比例'
        )
        
        # 转换月份格式为日期
        def parse_month(month_str):
            try:
                # 处理Excel日期序列值（兼容1900和1904日期系统）
                if isinstance(month_str, (int, float)) or (isinstance(month_str, str) and month_str.isdigit()):
                    try:
                        # 将字符串转换为数字（如果是字符串的话）
                        excel_number = float(month_str)
                        # 使用修正后的Excel基准日期处理数值类型
                        date = pd.Timestamp('1899-12-30') + pd.Timedelta(days=excel_number)
                        return date
                    except Exception:
                        return pd.NaT
                
                # 处理pandas Timestamp对象
                if isinstance(month_str, pd.Timestamp):
                    return month_str
                
                # 处理字符串类型
                if isinstance(month_str, str):
                    # 支持多种日期格式
                    for fmt in ('%Y年%m月', '%Y年%m月%d日', '%Y/%m/%d', '%Y-%m/%d', '%m/%d/%Y', '%m-%d-%Y'):
                        try:
                            return pd.to_datetime(month_str, format=fmt)
                        except ValueError:
                            continue
                    # 处理纯年月格式（无日）
                    if '年' in month_str and '月' in month_str and '日' not in month_str:
                        try:
                            year = int(month_str.split('年')[0])
                            month = int(month_str.split('年')[1].replace('月', ''))
                            return pd.Timestamp(year=year, month=month, day=1)
                        except Exception:
                            pass
                
                return pd.NaT
            except Exception:
                return pd.NaT
                
        df_unpivoted['月份'] = df_unpivoted['月份'].apply(parse_month)
        
        return df_unpivoted
        
    except Exception as e:
        print(f"读取占游戏流水比例sheet出错: {str(e)}")
        return None

def read_revenue_forecast(file_path):
    """
    读取月度预测-不递延-第六步-追加台湾还原数据.xlsx
    只保留入账科目为流水的行
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 筛选入账科目为"流水"的行
        revenue_df = df[df['入账科目'] == '流水'].copy()
        
        if revenue_df.empty:
            raise Exception("未找到入账科目为'流水'的数据")
        
        # 确保月份列为datetime类型
        revenue_df['月份'] = pd.to_datetime(revenue_df['月份'])
        
        return revenue_df
        
    except Exception as e:
        print(f"读取月度预测游戏流水及市场投入出错: {str(e)}")
        return None

def match_and_copy_forecast_values(percentage_data, revenue_data, output_dir):
    """
    根据四级游戏名称+月份列为key，在透视后的比例sheet中匹配，抄入第五步的预测值列
    """
    try:
        # 合并数据
        merged_data = pd.merge(
            percentage_data,
            revenue_data[['四级游戏名称', '月份', '预测值']],
            on=['四级游戏名称', '月份'],
            how='left'
        )
        
        # 分离未匹配的数据和匹配到的数据
        unmatched_data = merged_data[merged_data['预测值'].isna()].copy()
        matched_data = merged_data[~merged_data['预测值'].isna()].copy()
        
        if not unmatched_data.empty:
            print(f"发现{len(unmatched_data)}条未匹配预测值的记录")
        else:
            print("所有数据均匹配到预测值。")
        
        # 计算分摊金额 (只对匹配到的数据计算)
        matched_data['分摊金额'] = matched_data['比例'] * matched_data['预测值']
        
        return matched_data, unmatched_data
        
    except Exception as e:
        print(f"匹配并抄入预测值时出错: {str(e)}")
        return None, None

def main():
    # 设置输入和输出路径
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    input_dir = os.path.join(base_dir, '输入', '预测')
    middle_output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_dir = middle_output_dir
    
    # 确保输出目录存在
    ensure_dir_exists(output_dir)
    
    # 设置输入文件路径
    percentage_file_path = os.path.join(input_dir, '月度预测比例-已刷新.xlsx')
    # 修改：直接使用第五步的输出，跳过第六步的台湾还原数据
    revenue_file_path = os.path.join(middle_output_dir, '月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx')
    
    # 1. 读取占游戏流水比例sheet
    print("正在读取占游戏流水比例数据...")
    percentage_data = read_revenue_percentage_sheet(percentage_file_path)
    if percentage_data is None:
        return

    # 2. 读取月度预测游戏流水及市场投入
    print("正在读取月度预测游戏流水及市场投入数据...")
    revenue_data = read_revenue_forecast(revenue_file_path)
    if revenue_data is None:
        return
    
    # 3. 匹配并抄入预测值
    print("正在匹配并抄入预测值...")
    matched_data, unmatched_data = match_and_copy_forecast_values(percentage_data, revenue_data, output_dir)
    if matched_data is None:
        return
    
    # 4. 保存处理后的数据（只包含匹配到的数据）
    output_filename = f'月度预测-不递延-第八步-占流水比例科目匹配.xlsx'
    output_path = os.path.join(output_dir, output_filename)
    
    matched_data.to_excel(output_path, index=False)
    print(f"✅ 数据处理完成，已保存至: {output_path}")
    
    # 5. 保存未匹配的数据
    if unmatched_data is not None and not unmatched_data.empty:
        unmatched_output_filename = f'月度预测-不递延-第八步-未匹配.xlsx'
        unmatched_output_path = os.path.join(output_dir, unmatched_output_filename)
        unmatched_data.to_excel(unmatched_output_path, index=False)
        print(f"✅ 未匹配数据已保存至: {unmatched_output_path}")

if __name__ == "__main__":
    main()