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

DUCKDB_PATH = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/展示报表数据源/展示报表数据源-第六步-添加临时数据源.duckdb'
UNIT_FACTOR = 10000  # 万
MARKET_SUBJECTS = ['营销费用', '买量成本']
TAX_BASE_SUBJECTS = [
    '收入', '渠道成本', 'IP成本', 'CP成本', '运维成本',
    '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本'
]
GROSS_PROFIT_SUBJECTS = [
    '收入', '渠道成本', 'IP成本', 'CP成本', '运维成本',
    '客服&信息处理', '手续费', '其他费用', '营销费用', '买量成本', '税金'
]
TAX_RATE = 0.0072

def get_region_mapping():
    """返回游戏名称和地区的映射关系"""
    return {
        '-港澳版': ('StarG港台', lambda x: x != 'TW'),
        '-台湾版': ('StarG港台', lambda x: x == 'TW'),
        'Star日本': ('StarG日本', lambda x: True),
        'Star港台': ('StarG港台', lambda x: True),
        'Star韩国': ('StarG韩国', lambda x: True),
        'Star欧美': ('StarG欧美', lambda x: True),
        'Star东南亚': ('StarG东南亚', lambda x: True),
        '欧美': ('M2G欧美', lambda x: True),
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
        
        huyu_month_row = df_huyu.iloc[26]
        print("\n第27行日期信息:")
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

def _sum_subject_rows(pivot, subjects):
    """按科目行求和，缺失科目按0处理。pivot index 为考核科目，columns 为月份。"""
    existing_subjects = [subject for subject in subjects if subject in pivot.index]
    if not existing_subjects:
        return pd.Series(0, index=pivot.columns)
    return pivot.loc[existing_subjects].sum(axis=0)

def add_composite_subjects(pivot, is_domestic):
    """补充月度快报需要的复合字段。"""
    pivot.loc['市场投入'] = _sum_subject_rows(pivot, MARKET_SUBJECTS)
    if is_domestic:
        pivot.loc['税金'] = -_sum_subject_rows(pivot, TAX_BASE_SUBJECTS) * TAX_RATE
    else:
        pivot.loc['税金'] = pd.Series(0, index=pivot.columns)
    pivot.loc['发行毛利'] = _sum_subject_rows(pivot, GROSS_PROFIT_SUBJECTS)
    return pivot

def build_target_from_duckdb():
    """从DuckDB构建互娱快报目标数据（替代读取第二步Excel）"""
    import duckdb
    print("\n从 DuckDB 加载互娱快报数据...")
    try:
        con = duckdb.connect(DUCKDB_PATH, read_only=True)
        df = con.execute("SELECT * FROM data").df()
        con.close()
    except Exception as e:
        print(f"DuckDB加载失败：{str(e)}")
        return None

    print(f"   共 {len(df):,} 行")
    exchange_rates = read_exchange_rates()

    df['月份_dt'] = pd.to_datetime(df['月份'], errors='coerce').dt.to_period('M').dt.to_timestamp()
    is_domestic_by_game = (
        df.groupby('二级游戏名称')['是否国服']
        .agg(lambda s: (s == '是').any())
        .to_dict()
    )

    # 按二级游戏名称、考核科目、月份聚合
    agg = (
        df.groupby(['二级游戏名称', '考核科目', '月份_dt', '币种'], as_index=False)['数值']
        .sum()
    )

    all_data = []
    for game_2, grp in agg.groupby('二级游戏名称'):
        is_usd = grp['币种'].iloc[0] == '美元'

        pivot = grp.pivot_table(index='考核科目', columns='月份_dt', values='数值',
                                aggfunc='sum', fill_value=0)
        pivot = pivot / UNIT_FACTOR

        if is_usd:
            for col in pivot.columns:
                month_key = pd.Timestamp(col.year, col.month, 1)
                if month_key in exchange_rates:
                    pivot[col] = pivot[col] * exchange_rates[month_key]

        pivot = add_composite_subjects(pivot, is_domestic_by_game.get(game_2, False))

        pivot = pivot.reset_index()
        pivot.columns.name = None
        pivot['sheet_name'] = game_2
        all_data.append(pivot)

    if not all_data:
        print("   未找到有效数据")
        return pd.DataFrame()

    result = pd.concat(all_data, ignore_index=True)
    print(f"   构建完成: {result['sheet_name'].nunique()} 个游戏")
    return result

def read_source_data():
    """从DuckDB读取流水数据（供自研业务指标更新使用）"""
    import duckdb
    print("\n从 DuckDB 加载自研业务流水数据...")
    try:
        con = duckdb.connect(DUCKDB_PATH, read_only=True)
        df = con.execute("SELECT * FROM data").df()
        con.close()
    except Exception as e:
        print(f"DuckDB加载失败：{str(e)}")
        return None

    df = df[(df['考核科目'] == '流水') & (df['数据源标识'] == '数据源2')].copy()
    print(f"   流水数据共 {len(df):,} 行")
    return df

def update_huyu_data(output_file, update_cells, template_dates, df_target):
    """更新互娱快报数据"""
    try:
        if any(x is None for x in [output_file, update_cells, template_dates, df_target]):
            print("update_huyu_data: 输入参数为None，跳过更新")
            return
        
        print("\n开始更新互娱快报数据...")
        print(f"模板日期: {template_dates}")
        print(f"目标数据列: {list(df_target.columns)}")
        print(f"目标数据行数: {len(df_target)}")
        
        wb = openpyxl.load_workbook(output_file)
        ws = wb['互娱快报']
        
        date_mapping = {}
        for template_col, template_date in template_dates.items():
            target_date = pd.Timestamp(template_date.year, template_date.month, 1)
            for col in df_target.columns:
                if isinstance(col, (datetime, pd.Timestamp)):
                    if col.date() == target_date.date():
                        date_mapping[template_col] = col
                        print(f"日期映射: 模板列{template_col} -> 目标列{col}")
                        break
        
        print(f"日期映射结果: {date_mapping}")
        
        update_count = 0
        for row_idx, sheet_name, unit in update_cells:
            print(f"\n处理: 行{row_idx}, sheet={sheet_name}, 单位={unit}")
            
            matched_data = df_target[
                (df_target['sheet_name'] == sheet_name) &
                (df_target.iloc[:, 0] == unit)
            ]
            
            print(f"匹配到的数据行数: {len(matched_data)}")
            
            if not matched_data.empty:
                for template_col, target_col in date_mapping.items():
                    try:
                        cell_value = matched_data.iloc[0][target_col]
                        if pd.notna(cell_value):
                            ws.cell(row=row_idx + 1, column=template_col + 1, value=cell_value)
                            print(f"  更新单元格({row_idx + 1}, {template_col + 1}) = {cell_value}")
                            update_count += 1
                    except Exception as e:
                        print(f"  更新单元格时出错: {e}")
            else:
                print(f"  未找到匹配数据")
        
        wb.save(output_file)
        print(f"互娱快报数据更新完成，共更新{update_count}个单元格")
    except Exception as e:
        print(f"更新互娱快报数据时发生错误: {str(e)}")
        import traceback
        traceback.print_exc()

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
    
    # 读取模板数据
    print("\n1. 读取模板数据...")
    output_file, huyu_cells, huyu_dates, df_huyu, ziyuan_games, ziyuan_dates, df_ziyuan = read_template_data()
    if output_file is None:
        print("❌ 模板数据读取失败")
        return
    print(f"✅ 模板数据读取成功: {output_file}")
    print(f"   互娱快报单元格数: {len(huyu_cells) if huyu_cells else 0}")
    print(f"   自研业务游戏数: {len(ziyuan_games) if ziyuan_games else 0}")
    
    # 读取目标数据
    print("\n2. 读取目标数据...")
    df_target = build_target_from_duckdb()
    if df_target is None or (hasattr(df_target, 'empty') and df_target.empty):
        print("❌ 目标数据读取失败")
        return
    print(f"✅ 目标数据读取成功，行数: {len(df_target)}")
    
    # 读取源数据
    print("\n3. 读取源数据...")
    df_source = read_source_data()
    if df_source is None:
        print("❌ 源数据读取失败")
        return
    print(f"✅ 源数据读取成功，行数: {len(df_source)}")
    
    # 更新互娱快报数据
    print("\n4. 更新互娱快报数据...")
    if all(x is not None for x in [output_file, huyu_cells, huyu_dates, df_target]):
        update_huyu_data(output_file, huyu_cells, huyu_dates, df_target)
    else:
        print("❌ 互娱快报数据更新失败：缺少必要参数")
    
    # 更新自研业务数据
    print("\n5. 更新自研业务数据...")
    if all(x is not None for x in [output_file, ziyuan_games, ziyuan_dates, df_source]):
        update_ziyuan_data(output_file, ziyuan_games, ziyuan_dates, df_source)
    else:
        print("❌ 自研业务数据更新失败：缺少必要参数")
    
    # 更新桌面副本
    print("\n6. 复制到桌面...")
    try:
        desktop_path = Path.home() / 'Desktop'
        timestamp = output_file.stem.split('_')[-1]
        final_desktop_file = desktop_path / f'月度快报_{timestamp}.xlsx'
        shutil.copy2(output_file, final_desktop_file)
        print(f"\n✅ 数据已保存到：")
        print(f"1. {output_file}")
        print(f"2. {final_desktop_file}")
    except Exception as e:
        print(f"❌ 复制到桌面失败: {e}")

if __name__ == "__main__":
    main()
