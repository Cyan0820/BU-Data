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

def read_monthly_forecast_excel(file_path):
    """
    读取月度流水预测excel文件，提取各个游戏的流水、买量成本、营销费用并合并
    """
    try:
        # 读取Excel文件中的所有sheet
        excel_file = pd.ExcelFile(file_path)
        all_sheets = []
        
        for sheet_name in excel_file.sheet_names:
            try:
                # 读取当前sheet
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
                
                # 检查是否包含所需列
                required_columns = ['二级游戏名称', '流水','月份', '买量成本', '营销费用']
                if all(col in df.columns for col in required_columns):
                    # 提取需要的列
                    df = df[required_columns]
                    # 添加sheet名称列，用于追踪数据来源
                    df['数据来源'] = sheet_name
                    all_sheets.append(df)
                else:
                    print(f"警告: Sheet '{sheet_name}' 缺少必要的列，已跳过")
                    continue
                    
            except Exception as e:
                print(f"警告: 读取Sheet '{sheet_name}' 时出错: {str(e)}")
                continue
        
        if not all_sheets:
            raise Exception("没有找到包含所需列的有效sheet")
            
        # 合并所有sheet的数据
        combined_df = pd.concat(all_sheets, ignore_index=True)
        
        # 将数据转换为长格式（逆透视）
        # 使用melt函数逆透视流水、买量成本和营销费用列
        id_vars = ['二级游戏名称', '数据来源', '月份']
        value_vars = ['流水', '买量成本', '营销费用']
        
        # 处理月份格式
        def parse_month(month_value):
            try:
                # 处理Excel日期序列值（兼容1900和1904日期系统）
                if isinstance(month_value, (int, float)) or (isinstance(month_value, str) and month_value.isdigit()):
                    try:
                        # 将字符串转换为数字（如果是字符串的话）
                        excel_number = float(month_value)
                        # 使用修正后的Excel基准日期处理数值类型
                        date = pd.Timestamp('1899-12-30') + pd.Timedelta(days=excel_number)
                        return date
                    except Exception as e:
                        return pd.NaT
                
                # 处理pandas Timestamp对象
                if isinstance(month_value, pd.Timestamp):
                    return month_value
                
                # 处理字符串类型
                if isinstance(month_value, str):
                    # 处理标准日期格式
                    for fmt in ('%Y/%m/%d', '%Y-%m-%d', '%Y年%m月%d日', '%Y.%m.%d', '%m/%d/%Y', '%m-%d-%Y'):
                        try:
                            date = pd.to_datetime(month_value, format=fmt)
                            return date
                        except ValueError:
                            continue
                    
                    # 处理纯年月格式（无日）
                    if '年' in month_value and '月' in month_value and '日' not in month_value:
                        try:
                            year = int(month_value.split('年')[0])
                            month = int(month_value.split('年')[1].replace('月', ''))
                            return pd.Timestamp(year=year, month=month, day=1)
                        except Exception:
                            pass
                
                return pd.NaT
            except Exception:
                return pd.NaT
        
        combined_df['月份'] = combined_df['月份'].apply(parse_month)
        
        # 逆透视数据
        transformed_df = pd.melt(
            combined_df,
            id_vars=id_vars,
            value_vars=value_vars,
            var_name='入账科目',
            value_name='数值'
        ).dropna(subset=['数值'])
        
        return transformed_df
        
    except Exception as e:
        print(f"读取月度流预测excel出错: {str(e)}")
        return None

def read_provision_ratio_forecast(file_path):
    """
    读取计提比例预测excel，处理分地区流水占比sheet
    """
    try:
        # 读取分地区流水占比sheet
        df = pd.read_excel(file_path, sheet_name='分地区流水占比')
        
        # 定义需要保留的标识列
        id_columns = ['一级游戏名称','二级游戏名称', '三级游戏名称', '四级游戏名称', '入账科目']
        
        # 检查所需列是否存在
        if not all(col in df.columns for col in id_columns):
            raise Exception("分地区流水占比sheet缺少必要的列")
            
        # 获取需要逆透视的所有非标识列
        value_columns = [col for col in df.columns if col not in id_columns]
        
        if not value_columns:
            raise Exception("没有找到需要逆透视的列")

        # 对月份列（横向）做前向填充：Excel中后续月份公式引用前月值时，
        # pd.read_excel 无法执行公式，会读到 NaN，ffill 将其还原为公式所指向的值
        df[value_columns] = df[value_columns].apply(pd.to_numeric, errors='coerce').ffill(axis=1)
        print(f"已对比例数据按月份方向做前向填充（共 {len(value_columns)} 个月份列）")
            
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
        print(f"读取计提比例预测excel出错: {str(e)}")
        return None

def calculate_monthly_forecast(monthly_data, ratio_data, output_dir):
    """
    计算月度预测游戏流水及市场投入
    """
    try:
        # 合并数据
        merged_data = pd.merge(
        ratio_data,
        monthly_data,
        left_on=['二级游戏名称', '月份'],
        right_on=['二级游戏名称', '月份'],
        how='right',
        suffixes=('_ratio', '_monthly'))

        # 筛选未匹配比例的流水数据
        unmatched_data = merged_data[merged_data['比例'].isna()]
        if not unmatched_data.empty:
            # 提取关键信息列便于排查
            unmatched_data = unmatched_data[['二级游戏名称', '月份', '入账科目_monthly', '数值', '比例']]
            # 重命名入账科目列
            unmatched_data = unmatched_data.rename(columns={'入账科目_monthly': '入账科目'})
            # 保存未匹配数据
            unmatched_output_filename = f'月度预测-不递延-第七步-未匹配比例的流水数据.xlsx'
            unmatched_output_path = os.path.join(output_dir, unmatched_output_filename)
            unmatched_data.to_excel(unmatched_output_path, index=False)
            print(f"发现{len(unmatched_data)}条未匹配比例的记录，已保存至: {unmatched_output_path}")
            
            # 从合并数据中移除未匹配的行
            merged_data = merged_data[merged_data['比例'].notna()]
        else:
            print("所有数据均匹配到比例。")

        # 计算最终值
        merged_data['预测值'] = merged_data['比例'] * merged_data['数值']
        
        # 选择需要的列
        result_columns = [
            '一级游戏名称','二级游戏名称', '三级游戏名称', '四级游戏名称',
            '入账科目_monthly', '月份', '数值', '比例', '预测值'
        ]
        # 重命名入账科目列
        result_data = merged_data[result_columns].rename(
            columns={'入账科目_monthly': '入账科目'}
        )
        
        return result_data
        
    except Exception as e:
        print(f"计算月度预测游戏流水及市场投入时出错: {str(e)}")
        return None

def append_actual_taiwan_restore_flow(result_data, actual_file_path):
    """
    台湾实际数月份没有预测流水输入时，台湾-还原流水需要沿用不带还原的台湾实际流水。
    后续步骤会再按配置表中的占游戏流水比例、占二级流水比例计算收入/渠道成本等科目。
    """
    try:
        if not os.path.exists(actual_file_path):
            print(f"警告: 第一步入账实际数文件不存在，跳过台湾-还原实际流水补充: {actual_file_path}")
            return result_data

        actual_df = pd.read_parquet(actual_file_path)
        required_columns = [
            '一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称',
            '入账科目', '入账月份', '金额'
        ]
        missing_columns = [col for col in required_columns if col not in actual_df.columns]
        if missing_columns:
            print(f"警告: 第一步入账实际数缺少列 {missing_columns}，跳过台湾-还原实际流水补充")
            return result_data

        actual_df = actual_df.copy()

        def parse_actual_month(month_value):
            if pd.isna(month_value):
                return pd.NaT
            if isinstance(month_value, pd.Timestamp):
                return pd.Timestamp(month_value.year, month_value.month, 1)
            month_text = str(month_value).strip()
            if '年' in month_text and '月' in month_text:
                try:
                    year = int(month_text.split('年')[0])
                    month = int(month_text.split('年')[1].replace('月', ''))
                    return pd.Timestamp(year=year, month=month, day=1)
                except Exception:
                    return pd.NaT
            parsed = pd.to_datetime(month_text, errors='coerce')
            if pd.isna(parsed):
                return pd.NaT
            return pd.Timestamp(parsed.year, parsed.month, 1)

        actual_df['月份'] = actual_df['入账月份'].apply(parse_actual_month)
        latest_actual_month = actual_df['月份'].max()
        if pd.isna(latest_actual_month):
            print("警告: 第一步入账实际数无法识别最新月份，跳过台湾-还原实际流水补充")
            return result_data

        taiwan_flow = actual_df[
            (actual_df['月份'] == latest_actual_month) &
            (actual_df['四级游戏名称'].isin(['M2G台湾', 'StarG台湾'])) &
            (actual_df['入账科目'] == '流水')
        ].copy()

        if taiwan_flow.empty:
            print(f"最新实际月份 {latest_actual_month:%Y-%m} 未找到台湾流水，跳过台湾-还原实际流水补充")
            return result_data

        group_columns = ['一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称', '月份']
        taiwan_flow = taiwan_flow.groupby(group_columns, as_index=False)['金额'].sum()
        taiwan_flow['四级游戏名称'] = taiwan_flow['四级游戏名称'].str.replace('台湾', '台湾-还原', regex=False)
        taiwan_flow['入账科目二级分类'] = '流水'
        taiwan_flow['入账科目'] = '流水'
        taiwan_flow['数值'] = taiwan_flow['金额']
        taiwan_flow['比例'] = 1.0
        taiwan_flow['预测值'] = taiwan_flow['金额']
        taiwan_flow = taiwan_flow.drop(columns=['金额'])

        output_columns = [
            '一级游戏名称', '二级游戏名称', '三级游戏名称', '四级游戏名称',
            '入账科目二级分类', '月份', '数值', '比例', '预测值', '入账科目'
        ]
        taiwan_flow = taiwan_flow[output_columns]

        existing_keys = set(
            zip(
                result_data['四级游戏名称'].astype(str),
                pd.to_datetime(result_data['月份'], errors='coerce').dt.strftime('%Y-%m'),
                result_data['入账科目'].astype(str)
            )
        )
        taiwan_flow['月份_key'] = taiwan_flow['月份'].dt.strftime('%Y-%m')
        rows_to_append = taiwan_flow[
            ~taiwan_flow.apply(
                lambda row: (str(row['四级游戏名称']), row['月份_key'], str(row['入账科目'])) in existing_keys,
                axis=1
            )
        ].drop(columns=['月份_key'])

        if rows_to_append.empty:
            print(f"台湾-还原 {latest_actual_month:%Y-%m} 实际流水已存在，跳过追加")
            return result_data

        print(f"追加台湾-还原 {latest_actual_month:%Y-%m} 实际流水 {len(rows_to_append)} 行")
        return pd.concat([result_data, rows_to_append], ignore_index=True)

    except Exception as e:
        print(f"警告: 追加台湾-还原实际流水失败，将继续使用原结果: {str(e)}")
        return result_data

def main():
    # 设置输入和输出路径
    base_dir = '/Users/yuqingchen/Desktop/LX系统化'
    input_dir = os.path.join(base_dir, '输入', '预测')
    output_dir = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/处理月度预测/不递延'
    
    # 确保输出目录存在
    ensure_dir_exists(output_dir)
    
    # 设置输入文件路径
    monthly_forecast_path = os.path.join(input_dir, '月度预测流水.xlsx')
    provision_ratio_path = os.path.join(input_dir, '月度预测比例-已刷新.xlsx')
    
    # 1. 读取月度流预测excel
    print("正在读取月度流预测数据...")
    monthly_data = read_monthly_forecast_excel(monthly_forecast_path)
    if monthly_data is None:
        return

    # 2. 读取计提比例预测excel
    print("正在读取计提比例预测数据...")
    ratio_data = read_provision_ratio_forecast(provision_ratio_path)
    if ratio_data is None:
        return
    
    # 3. 计算月度预测游戏流水及市场投入
    print("正在计算月度预测游戏流水及市场投入...")
    result_data = calculate_monthly_forecast(monthly_data, ratio_data, output_dir)
    if result_data is None:
        return
    
    # 在输出前修改列名和添加新列
    # 将"入账科目"重命名为"入账科目二级分类"
    result_data = result_data.rename(columns={'入账科目': '入账科目二级分类'})
    
    # 添加新的"入账科目"列
    result_data['入账科目'] = result_data['入账科目二级分类'].apply(
        lambda x: '流水' if x == '流水' else '市场投入'
    )

    # 删除台湾M2G和StarG的市场投入行
    taiwan_games_mask = result_data['四级游戏名称'].isin(['M2G台湾', 'StarG台湾'])
    market_cost_mask = result_data['入账科目'] == '市场投入'
    result_data = result_data[~(taiwan_games_mask & market_cost_mask)]

    # 补充最新实际月份的台湾-还原流水：复制不带还原的台湾实际流水，后续按配置比例计算其他科目
    actual_file_path = os.path.join(output_dir, '月度预测-不递延-第一步-入账数值.parquet')
    result_data = append_actual_taiwan_restore_flow(result_data, actual_file_path)

    # 4. 保存处理后的数据
    output_filename = f'月度预测-不递延-第七步-月度预测游戏流水及市场投入.xlsx'
    output_path = os.path.join(output_dir, output_filename)
    
    result_data.to_excel(output_path, index=False)
    print(f"✅ 数据处理完成，已保存至: {output_path}")

if __name__ == "__main__":
    main()
