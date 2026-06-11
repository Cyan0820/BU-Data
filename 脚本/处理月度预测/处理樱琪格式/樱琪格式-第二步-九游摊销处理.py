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

def read_handle_mapping(file_path):
    """
    读取handle-mapping表中的游戏名称映射
    """
    try:
        # 读取handle-mapping表
        df = pd.read_excel(file_path, sheet_name='递延使用')
        
        # 获取四级游戏名称和樱琪输出九游sheet名的映射
        mapping_dict = dict(zip(df['四级游戏名称'], df['樱琪输出九游sheet名']))  # 修改列名
        
        return mapping_dict
    except Exception as e:
        print(f"读取handle-mapping表出错: {str(e)}")
        return None

def read_jiuyou_percentage_sheet(file_path):
    """
    读取九游比例sheet
    """
    try:
        # 读取九游比例sheet
        df = pd.read_excel(file_path, sheet_name='九游比例')
        
        # 定义需要保留的标识列
        id_columns = ['二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目', '入账科目二级分类']
        
        # 检查所需列是否存在
        if not all(col in df.columns for col in id_columns):
            raise Exception("九游比例sheet缺少必要的列")
            
        # 获取需要逆透视的所有非标识列
        value_columns = [col for col in df.columns if col not in id_columns]
        
        if not value_columns:
            raise Exception("没有找到需要逆透视的列")
            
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
                        excel_number = float(month_str)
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
        print(f"读取九游比例sheet出错: {str(e)}")
        return None

def read_revenue_forecast(file_path):
    """
    读取月度预测-不递延-第五步-月度预测游戏流水及市场投入.xlsx
    只保留入账科目为流水的行
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        
        # 筛选入账科目为"流水"的行
        revenue_df = df[df['入账科目'] == '流水'].copy()
        
        if revenue_df.empty:
            raise Exception("未找到入账科目为'流水'的数据")
        
        return revenue_df
        
    except Exception as e:
        print(f"读取月度预测游戏流水及市场投入出错: {str(e)}")
        return None

def match_and_calculate_jiuyou_values(percentage_data, revenue_data, output_dir):
    """
    根据四级游戏名称+月份列为key，在透视后的九游比例sheet中匹配，计算分摊金额
    """
    try:
        # 读取递延率数据
        deferred_rate_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/递延/月度预测-递延-第五步-月递延率.xlsx'
        deferred_rate_df = pd.read_excel(deferred_rate_path)
        
        # 确保月份格式一致
        deferred_rate_df['月份'] = pd.to_datetime(deferred_rate_df['月份'])
        
        # 合并数据
        merged_data = pd.merge(
            percentage_data,
            revenue_data[['四级游戏名称', '月份', '预测值']],
            on=['四级游戏名称', '月份'],
            how='left'
        )
        
        # 分离未匹配的数据和匹配到的数据
        matched_data = merged_data[~merged_data['预测值'].isna()].copy()
        
        # 计算九游流水
        matched_data['九游流水'] = matched_data['比例'] * matched_data['预测值']
        
        # 计算不含税渠道成本 (九游流水 * 33.5% / 1.06)
        matched_data['不含税渠道成本'] = matched_data['九游流水'] * 0.335 / 1.06
        
        # 合并递延率数据
        matched_data = matched_data.merge(
            deferred_rate_df[['月份', '四级游戏名称', '渠道成本递延率']],
            on=['月份', '四级游戏名称'],
            how='left'
        )
        
        # 计算九游摊销
        matched_data['九游摊销'] = matched_data['不含税渠道成本'] * matched_data['渠道成本递延率']
        
        # 计算九游收入摊销影响 (九游流水 - 不含税渠道成本)
        matched_data['九游收入摊销影响'] = matched_data['九游摊销'] - matched_data['不含税渠道成本']
        
        return matched_data
        
    except Exception as e:
        print(f"匹配并计算九游分摊金额时出错: {str(e)}")
        return None

def save_to_excel_by_game(data, mapping_dict, output_path):
    """
    按照游戏名称分别保存到不同的sheet，确保数据从2025/4/1开始
    """
    try:
        # 创建ExcelWriter对象
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            # 按四级游戏名称分组
            for game_name, game_data in data.groupby('四级游戏名称'):
                # 获取映射后的sheet名
                sheet_name = mapping_dict.get(game_name, game_name)
                
                # 获取最后一行的数据作为模板
                template_row = game_data.iloc[-1].copy()
                
                # 确保月份列是datetime类型
                game_data['月份'] = pd.to_datetime(game_data['月份'])
                
                # 设置目标起始日期
                target_start_date = pd.Timestamp('2025/4/1')
                
                # 获取数据的最早日期
                earliest_date = game_data['月份'].min()
                
                # 根据不同情况处理数据
                if earliest_date == target_start_date:
                    # 如果数据正好从2025/4/1开始，保持不变
                    extended_data = game_data
                elif earliest_date > target_start_date:
                    # 如果数据晚于2025/4/1开始，需要补充数据
                    # 生成需要补充的日期（不包含earliest_date）
                    new_dates = pd.date_range(start=target_start_date, end=earliest_date - pd.DateOffset(days=1), freq='MS')
                    
                    # 创建新的数据行
                    new_rows = []
                    for date in new_dates:
                        new_row = template_row.copy()
                        new_row['月份'] = date
                        new_row['比例'] = None
                        new_row['预测值'] = None
                        new_row['九游流水'] = None
                        new_row['不含税渠道成本'] = None
                        new_row['九游收入摊销影响'] = None
                        new_row['递延率'] = None
                        new_row['九游摊销'] = None
                        new_rows.append(new_row)
                    
                    # 将新行添加到原始数据中
                    new_data = pd.DataFrame(new_rows)
                    extended_data = pd.concat([new_data, game_data], ignore_index=True)
                else:
                    # 如果数据早于2025/4/1开始，只保留2025/4/1及之后的数据
                    extended_data = game_data[game_data['月份'] >= target_start_date].copy()
                
                # 按月份排序
                extended_data = extended_data.sort_values('月份')
                
                # 重新排列列顺序
                column_order = [
                    '二级游戏名称',
                    '三级游戏名称',
                    '四级游戏名称',
                    '入账科目',
                    '入账科目二级分类',
                    '月份',
                    '比例',
                    '预测值',
                    '递延率',
                    '九游摊销',
                    '九游流水',
                    '不含税渠道成本',
                    '九游收入摊销影响'
                ]
                
                # 确保所有列都存在，如果不存在则跳过
                existing_columns = [col for col in column_order if col in extended_data.columns]
                extended_data = extended_data[existing_columns]
                
                # 将数据写入Excel
                extended_data.to_excel(writer, sheet_name=sheet_name, index=False)
                
        return True
    except Exception as e:
        print(f"保存Excel文件时出错: {str(e)}")
        return False

def main():
    # 设置输入和输出路径
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    input_dir = os.path.join(base_dir, '输入', '预测')
    handle_dir = os.path.join(base_dir, '输入', 'handle', '初始参数')
    middle_output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '不递延')
    output_dir = os.path.join(base_dir, '输出中间数据', '处理月度预测', '处理樱琪格式')
    
    # 确保输出目录存在
    ensure_dir_exists(output_dir)
    
    # 设置输入文件路径
    percentage_file_path = os.path.join(input_dir, '月度预测比例-已刷新.xlsx')
    # 修改这一行，将第五步改为第七步
    revenue_file_path = os.path.join(middle_output_dir, '月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx')
    mapping_file_path = os.path.join(handle_dir, 'handle-mapping表.xlsx')
    
    # 1. 读取handle-mapping表
    print("正在读取handle-mapping表...")
    mapping_dict = read_handle_mapping(mapping_file_path)
    if mapping_dict is None:
        return
    
    # 2. 读取九游比例sheet
    print("正在读取九游比例数据...")
    percentage_data = read_jiuyou_percentage_sheet(percentage_file_path)
    if percentage_data is None:
        return

    # 3. 读取月度预测游戏流水及市场投入
    print("正在读取月度预测游戏流水及市场投入数据...")
    revenue_data = read_revenue_forecast(revenue_file_path)
    if revenue_data is None:
        return
    
    # 4. 匹配并计算分摊金额
    print("正在匹配并计算九游分摊金额...")
    matched_data = match_and_calculate_jiuyou_values(percentage_data, revenue_data, output_dir)
    if matched_data is None:
        return
    
    # 5. 按游戏名称分别保存到不同的sheet
    output_filename = f'樱琪格式-第二步-九游摊销处理.xlsx'
    output_path = os.path.join(output_dir, output_filename)
    
    if save_to_excel_by_game(matched_data, mapping_dict, output_path):
        print(f"✅ 数据处理完成，已保存至: {output_path}")
    else:
        print("❌ 保存数据时出错")

if __name__ == "__main__":
    main()