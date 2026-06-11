#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
处理月报第一步：读取月度快报数据和自研业务数据
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
import shutil
import openpyxl

def get_region_mapping():
    """返回游戏名称和地区的映射关系"""
    return {
        '-港澳版': ('StarG港台', lambda x: x != 'TW'),
        '-台湾版': ('StarG港台', lambda x: x == 'TW'),
        'Star日本': ('StarG日本', lambda x: True),
        'Star港台': ('StarG港台', lambda x: True),
        'Star韩国': ('StarG韩国', lambda x: True),
        'Star欧美': ('StarG欧美', lambda x: True),
        '日本': ('M2G日本', lambda x: True),
        '韩国': ('M2G韩国', lambda x: True),
        '台湾': ('M2G港台', lambda x: x == 'TW'),
        '东南亚': ('M2G东南亚', lambda x: True),
        '港澳': ('M2G港台', lambda x: x != 'TW')
    }

def read_exchange_rates():
    """读取汇率文件"""
    try:
        exchange_rate_file = Path('输入/handle/初始参数/handle-汇率.xlsx')
        df_rates = pd.read_excel(exchange_rate_file)
        return df_rates.set_index('月份')['美元汇率'].to_dict()
    except Exception as e:
        print(f"读取汇率文件时发生错误：{str(e)}")
        return {}

def read_template_data():
    """读取月度快报模板数据，并复制模板"""
    try:
        template_file = Path('输入/报表模板/月度快报.xlsx')
        output_dir = Path('输出中间数据/展示报表')
        output_dir.mkdir(parents=True, exist_ok=True)
        
        timestamp = datetime.now().strftime('%Y%m%d')
        output_file = output_dir / f'展示报表-第三步-月度快报_{timestamp}.xlsx'
        
        # 删除桌面副本的复制（只在main里做最终输出）
        # desktop_path = Path.home() / 'Desktop'
        # desktop_file = desktop_path / f'月度快报_{timestamp}.xlsx'
        
        shutil.copy2(template_file, output_file)
        # shutil.copy2(template_file, desktop_file)
        
        df_huyu = pd.read_excel(template_file, sheet_name='互娱快报', header=None)
        df_ziyuan = pd.read_excel(template_file, sheet_name='其他自研业务指标收集', header=None)
        
        huyu_month_row = df_huyu.iloc[18]
        print("\n第19行日期信息:")
        huyu_dates = {}
        for col_idx, value in huyu_month_row.items():
            if pd.notna(value) and isinstance(value, (datetime, pd.Timestamp, str, int, float)):
                try:
                    if isinstance(value, (int, float)):
                        value = pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(value))
                    elif isinstance(value, str):
                        value = pd.to_datetime(value)
                    huyu_dates[col_idx] = value
                    print(f"列{chr(65+col_idx)}: {value.strftime('%Y-%m-%d')}")
                except:
                    pass
        
        huyu_cells = []
        for idx in range(len(df_huyu)):
            sheet_name = str(df_huyu.iloc[idx, 0]).strip()
            unit = str(df_huyu.iloc[idx, 1]).strip()
            if pd.notna(df_huyu.iloc[idx, 2]) and sheet_name != 'nan' and unit != 'nan':
                huyu_cells.append((idx, sheet_name, unit))
        
        ziyuan_month_row = df_ziyuan.iloc[1]
        ziyuan_dates = {}
        for col_idx, value in ziyuan_month_row.items():
            if pd.notna(value):
                if isinstance(value, (int, float)):
                    value = pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(value))
                if isinstance(value, (datetime, pd.Timestamp)):
                    ziyuan_dates[col_idx] = value
        
        ziyuan_games = []
        for idx in range(len(df_ziyuan)):
            game_name = str(df_ziyuan.iloc[idx, 0]).strip()
            if game_name != 'nan' and pd.notna(game_name):
                ziyuan_games.append((idx, game_name))
        
        return (output_file, huyu_cells, huyu_dates, df_huyu,
                ziyuan_games, ziyuan_dates, df_ziyuan)
    except:
        return None, None, None, None, None, None, None

def read_target_data():
    """读取目标数据文件"""
    try:
        target_file = Path('输出中间数据/展示报表/展示报表-第二步-可视化查询结果（日报）-临时数据版.xlsx')
        if not target_file.exists():
            print(f"目标文件不存在: {target_file}")
            return None
        
        print("\n开始读取目标数据文件...")
        exchange_rates = read_exchange_rates()
        print(f"汇率数据: {exchange_rates}")
        wb = openpyxl.load_workbook(target_file)
        sheet_names = wb.sheetnames
        wb.close()
        
        all_data = []
        for sheet_name in sheet_names:
            print(f"\n处理sheet: {sheet_name}")
            df_sheet = pd.read_excel(target_file, sheet_name=sheet_name, header=None)
            is_usd = "美元" in str(df_sheet.iloc[2, 0])
            print(f"  是否美元: {is_usd}")
            
            # 获取并处理日期行
            date_row = df_sheet.iloc[1].copy()  # 创建副本
            for col_idx, value in enumerate(date_row):
                if isinstance(value, (int, float)) and 40000 <= value <= 50000:
                    date_row[col_idx] = pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(value))
                elif isinstance(value, str) and any(str(year) in value for year in range(2020, 2030)):
                    date_row[col_idx] = pd.to_datetime(value)
            
            df_data = df_sheet.iloc[3:].copy()
            df_data = df_data.reset_index(drop=True)
            
            # 使用处理后的日期行重命名列
            date_columns = {}
            for col_idx, date_value in enumerate(date_row):
                if isinstance(date_value, (datetime, pd.Timestamp)):
                    date_columns[col_idx] = date_value
                    print(f"  列{col_idx}: {date_value}")
            df_data = df_data.rename(columns=date_columns)
            
            if is_usd:
                print("  进行汇率换算...")
                subjects = df_data.iloc[:, 0].astype(str)
                for idx, subject in enumerate(subjects):
                    if 'DAU' not in subject.upper():
                        for col in df_data.columns:
                            if isinstance(col, (datetime, pd.Timestamp)):
                                month_key = pd.Timestamp(col.year, col.month, 1)
                                if month_key in exchange_rates:
                                    rate = exchange_rates[month_key]
                                    # 修复：确保col是单个值
                                    try:
                                        cell_value = df_data.iloc[idx][col]
                                        if pd.notna(cell_value):
                                            original_value = cell_value
                                            df_data.iloc[idx, df_data.columns.get_loc(col)] = original_value * rate
                                            print(f"  换算: {subject} {col} {original_value} * {rate} = {df_data.iloc[idx, df_data.columns.get_loc(col)]}")
                                    except Exception as e:
                                        print(f"  处理单元格时出错: {e}")
                                else:
                                    print(f"  警告: 找不到{month_key}的汇率")
            
            df_data['sheet_name'] = sheet_name
            all_data.append(df_data)
        
        print("\n合并所有sheet数据...")
        result = pd.concat(all_data, ignore_index=True)
        print(f"合并后数据行数: {len(result)}")
        return result
    except Exception as e:
        print(f"读取目标数据文件时发生错误: {str(e)}")
        import traceback
        traceback.print_exc()
        return None

def read_source_data():
    """读取合并处理结果数据源"""
    try:
        source_file = Path('输出中间数据/日数据/日数据-第五步-合并处理结果.parquet')
        df_source = pd.read_parquet(source_file)
        
        # 筛选指标为流水的行
        df_source = df_source[df_source['指标'] == '流水'].copy()
        
        return df_source
        
    except Exception as e:
        print(f"读取数据源文件时发生错误：{str(e)}")
        return None

def update_huyu_data(output_file, update_cells, template_dates, df_target):
    """更新互娱快报数据"""
    try:
        if any(x is None for x in [output_file, update_cells, template_dates, df_target]):
            return
        
        print("\n开始更新互娱快报数据...")
        wb = openpyxl.load_workbook(output_file)
        ws = wb['互娱快报']
        
        date_mapping = {}
        for template_col, template_date in template_dates.items():
            target_date = pd.Timestamp(template_date.year, template_date.month, 1)
            for col in df_target.columns:
                if isinstance(col, (datetime, pd.Timestamp)):
                    if col.date() == target_date.date():
                        date_mapping[template_col] = col
                        break
        
        for row_idx, sheet_name, unit in update_cells:
            matched_data = df_target[
                (df_target['sheet_name'] == sheet_name) &
                (df_target.iloc[:, 0] == unit)
            ]
            
            if not matched_data.empty:
                for template_col, target_col in date_mapping.items():
                    cell_value = matched_data.iloc[0][target_col]
                    if pd.notna(cell_value):
                        ws.cell(row=row_idx + 1, column=template_col + 1, value=cell_value)
        
        wb.save(output_file)
        print("互娱快报数据更新完成")
    except:
        pass

def update_ziyuan_data(output_file, game_names, template_dates, df_source):
    """更新其他自研业务指标收集数据"""
    try:
        if any(x is None for x in [output_file, game_names, template_dates, df_source]):
            return
        
        print("\n开始更新自研业务数据...")
        exchange_rates = read_exchange_rates()
        region_mapping = get_region_mapping()
        
        wb = openpyxl.load_workbook(output_file)
        ws = wb['其他自研业务指标收集']
        
        for row_idx, game_name in game_names:
            if game_name not in region_mapping:
                continue
                
            source_game, region_filter = region_mapping[game_name]
            print(f"处理游戏: {game_name}")
            
            for template_col, template_date in template_dates.items():
                if isinstance(template_date, (int, float)):
                    template_date = pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(template_date))
                
                month_data = df_source[
                    (df_source['三级游戏名称'] == source_game) &
                    (pd.to_datetime(df_source['日期']).dt.to_period('M') == 
                     pd.to_datetime(template_date).to_period('M'))
                ]
                
                filtered_data = month_data[month_data['地区'].apply(region_filter)]
                
                if not filtered_data.empty:
                    usd_value = filtered_data['数值'].sum()
                    month_key = pd.Timestamp(template_date.replace(day=1))
                    if month_key in exchange_rates:
                        rmb_value = usd_value * exchange_rates[month_key]
                        if rmb_value > 0:
                            ws.cell(row=row_idx + 1, column=template_col + 1, value=rmb_value)
        
        wb.save(output_file)
        print("自研业务数据更新完成")
    except:
        pass

def main():
    print("开始处理月度快报数据...")
    output_file, huyu_cells, huyu_dates, df_huyu, ziyuan_games, ziyuan_dates, df_ziyuan = read_template_data()
    df_target = read_target_data()
    df_source = read_source_data()
    
    if all(x is not None for x in [output_file, huyu_cells, huyu_dates, df_target]):
        update_huyu_data(output_file, huyu_cells, huyu_dates, df_target)
    
    if all(x is not None for x in [output_file, ziyuan_games, ziyuan_dates, df_source]):
        update_ziyuan_data(output_file, ziyuan_games, ziyuan_dates, df_source)
    
    # 更新桌面副本
    desktop_path = Path.home() / 'Desktop'
    # desktop_file = desktop_path / output_file.name
    # shutil.copy2(output_file, desktop_file)
    #
    # print(f"\n✅ 数据已保存到：")
    # print(f"1. {output_file}")
    # print(f"2. {desktop_file}")
    #
    # 改为只输出最终版且重命名为"月度快报_YYYYMMDD.xlsx"
    timestamp = output_file.stem.split('_')[-1]
    final_desktop_file = desktop_path / f'月度快报_{timestamp}.xlsx'
    shutil.copy2(output_file, final_desktop_file)
    print(f"\n✅ 数据已保存到：")
    print(f"1. {output_file}")
    print(f"2. {final_desktop_file}")

if __name__ == "__main__":
    main()